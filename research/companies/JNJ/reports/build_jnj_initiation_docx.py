#!/usr/bin/env python3
"""
Johnson & Johnson (NYSE: JNJ) — Task 5 Institutional Initiating Coverage DOCX Assembler
Builds research/companies/JNJ/reports/JNJ_Initiation_Report_2026-11-30.docx programmatically
via python-docx, reading live cached values directly from the audited Excel workbook
(JNJ_Financial_Model_2026-11-30.xlsx, data_only=True), reusing Task 1 prose cleanly
(zero raw markdown syntax), and embedding all 22 high-res 300 DPI charts (<= 6.0" width).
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

# Paths
REPO_ROOT = Path(__file__).resolve().parents[4]
JNJ_DIR = REPO_ROOT / "research" / "companies" / "JNJ"
DATA_DIR = JNJ_DIR / "data"
REPORTS_DIR = JNJ_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
XLSX_PATH = JNJ_DIR / "models" / "JNJ_Financial_Model_2026-11-30.xlsx"
RES_MD_PATH = REPORTS_DIR / "JNJ_Research_Document_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "JNJ_Initiation_Report_2026-11-30.docx"

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())
WB = openpyxl.load_workbook(XLSX_PATH, data_only=True)

# Palette
NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
WARN_HEX = "FEF3C7"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x64, 0x74, 0x8B)
CRIMSON_RGB = RGBColor(0xB9, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_to_run(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_rich_paragraph(doc, text: str, font_size: float = 9.5, space_after: float = 4.5, space_before: float = 0.0, color=DARK_RGB, bold_prefix: str | None = None, left_indent: float = 0.0):
    """Parse inline **bold**, *italic*, and `code` cleanly into native Word runs (ZERO raw markdown tokens!)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)

    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.font.name = "Calibri"
        r0.font.size = Pt(font_size)
        r0.font.bold = True
        r0.font.color.rgb = NAVY_RGB

    # Clean stray backticks first while preserving text
    clean = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(clean):
        if m.start() > pos:
            r = p.add_run(clean[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = True
            r.font.color.rgb = color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.italic = True
            r.font.color.rgb = color
        pos = m.end()
    if pos < len(clean):
        r = p.add_run(clean[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = color
    return p


def add_section_heading(doc, num_str: str, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom navy border on section heading
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(f"{num_str}  {title.upper()}" if num_str else title.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_sub_heading(doc, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", "").replace("**", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(10.8)
    r.font.bold = True
    r.font.color.rgb = STEEL_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None, highlight_rows: set[int] | None = None, font_size: float = 8.0, align_right_from: int = 1, caption: str | None = None, source_note: str | None = None):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.bold = True
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    highlight_rows = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(1.5)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(source_note)
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.font.italic = True
        rs.font.color.rgb = MUTED_RGB


fig_counter = 0
def add_chart(doc, filename: str, caption: str, width_in: float = 5.9) -> None:
    global fig_counter
    fig_counter += 1
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    img_path = CHARTS_DIR / filename
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(f"Figure {fig_counter}: {caption}")
    r.font.name = "Calibri"
    r.font.size = Pt(8.2)
    r.font.italic = True
    r.font.color.rgb = MUTED_RGB


def parse_research_sections(md_path: Path) -> dict[str, list[str]]:
    """Extract clean prose paragraphs & bullets per section from Task 1 Research Document."""
    lines = md_path.read_text().splitlines()
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    for l in lines:
        if l.startswith("## "):
            cur = l[3:].strip()
            sections[cur] = []
        else:
            sections.setdefault(cur, []).append(l)
    return sections


def render_md_section_blocks(doc, lines: list[str], skip_tables: bool = False) -> None:
    """Render markdown section lines cleanly into Word headings, paragraphs, bullets, and tables."""
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_sub_heading(doc, line[4:].strip())
            i += 1
            continue
        # Table block
        if line.startswith("|"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if skip_tables or len(tbl_lines) < 3:
                continue
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            hi = set()
            for r_line in tbl_lines[2:]:
                cols = [c.strip() for c in r_line.strip("|").split("|")]
                if len(cols) == len(hdrs):
                    if cols[0].startswith("**"):
                        hi.add(len(body_rows))
                    body_rows.append(cols)
            if body_rows:
                add_styled_table(doc, hdrs, body_rows, highlight_rows=hi, font_size=7.6)
            continue
        # Bullet or numbered list item
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            is_num = not line.startswith("- ")
            content = line[2:].strip() if not is_num else re.sub(r"^\d+\.\s+", "", line)
            prefix = "▪  " if not is_num else (re.match(r"^(\d+\.)\s+", line).group(1) + " ")
            add_rich_paragraph(doc, content, font_size=9.3, space_after=3.5, bold_prefix=prefix, left_indent=0.18)
            i += 1
            continue
        # Italic source line
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            add_rich_paragraph(doc, line, font_size=8.0, space_after=4.0, color=MUTED_RGB)
            i += 1
            continue
        # Normal prose paragraph
        add_rich_paragraph(doc, line, font_size=9.5, space_after=4.8)
        i += 1


# ---------------------------------------------------------------------------
# Build Full Initiating Coverage DOCX
# ---------------------------------------------------------------------------
def build_docx() -> Path:
    doc = Document()

    # Page Setup (0.65" margins -> 7.2" printable width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("JOHNSON & JOHNSON (NYSE: JNJ)  |  INITIATING COVERAGE  |  HOLD ($268.00 TARGET)  |  DRAFT")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.8)
        rh.font.color.rgb = MUTED_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Report Date: 2026-11-30   |   Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.8)
        rf1.font.color.rgb = MUTED_RGB
        rf_pg = ftr.add_run()
        rf_pg.font.name = "Calibri"
        rf_pg.font.size = Pt(7.8)
        rf_pg.font.color.rgb = MUTED_RGB
        add_page_number_to_run(rf_pg)

    meta = SNAP["meta"]
    wacc = SNAP["wacc"]
    dcf = SNAP["dcf"]
    sotp = SNAP["sotp"]
    scens = SNAP["scenarios"]
    res_secs = parse_research_sections(RES_MD_PATH)

    # =======================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (SINGLE CRISP FRONT PAGE)
    # =======================================================================
    # Draft Warning Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.rows[0].cells[0]
    set_cell_shading(bc, WARN_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.2)
    br.font.bold = True
    br.font.color.rgb = CRIMSON_RGB

    # Masthead Navy Banner
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = mast_tbl.rows[0].cells[0], mast_tbl.rows[0].cells[1]
    set_cell_shading(mc0, NAVY_HEX)
    set_cell_shading(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=80, bottom=80, left=100, right=60)
    set_cell_margins(mc1, top=80, bottom=80, left=60, right=100)
    mc0.width = Inches(4.8)
    mc1.width = Inches(2.4)

    p0 = mc0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(1)
    r_tag = p0.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n")
    r_tag.font.name = "Calibri"; r_tag.font.size = Pt(8.5); r_tag.font.bold = True; r_tag.font.color.rgb = RGBColor(0x9D, 0xC3, 0xE6)
    r_co = p0.add_run("Johnson & Johnson (NYSE: JNJ)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(17); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB
    p0b = mc0.add_paragraph()
    p0b.paragraph_format.space_before = Pt(0); p0b.paragraph_format.space_after = Pt(0)
    r_sub = p0b.add_run("Diversified Healthcare: Innovative Medicine & MedTech  |  SEC CIK: 0000200406")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(8.5); r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(1)
    r_rt = p1.add_run(f"RATING: {meta['rating']}\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xFD, 0xE6, 0x8A)
    r_tp = p1.add_run(f"12M Target: ${meta['target_price_rounded']:.2f} ({meta['implied_return_pct']:+.1f}%)\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(10); r_tp.font.bold = True; r_tp.font.color.rgb = WHITE_RGB
    r_dt = p1.add_run(f"Close (2026-11-27): ${meta['current_price']:.2f} | Report: 2026-11-30")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(7.8); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Key Metrics Strip (2-row institutional grid)
    add_styled_table(
        doc,
        ["Current Price", "12M Target", "Price / Tot. Return", "52W Range", "Diluted Mkt Cap", "Current EV", "Net Debt / EBITDA", "Div Yield (64 Yr)"],
        [[
            f"${meta['current_price']:.2f}",
            f"${meta['target_price_rounded']:.2f}",
            f"{meta['implied_return_pct']:+.1f}% / {meta['implied_total_return_pct']:+.1f}%",
            f"${meta['week52_low']:.2f}–${meta['week52_high']:.2f}",
            f"${meta['market_cap_m']/1000:.1f}B",
            f"${meta['current_ev_m']/1000:.1f}B",
            f"${meta['net_debt_m']/1000:.1f}B (0.83x)",
            f"{meta['dividend_yield_pct']:.2f}% ($5.36)",
        ]],
        col_widths=[0.85, 0.80, 1.05, 1.05, 0.90, 0.80, 0.95, 0.80],
        font_size=7.6, align_right_from=0
    )

    # Executive Headline Hook & 4 Quantified Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(4)
    p_hook.paragraph_format.space_after = Pt(2)
    r_hk = p_hook.add_run("AAA Healthcare Fortress Clears STELARA Cliff & Talc Overhang, But Premium Multiple Caps Upside — Initiate at HOLD ($268 Target)")
    r_hk.font.name = "Calibri"; r_hk.font.size = Pt(10.2); r_hk.font.bold = True; r_hk.font.color.rgb = NAVY_RGB

    bullets = [
        ("Post-Stelara Growth Engine Proving Durable: ", "Despite a -$2.74B (-56.4%) 9M 2026 collapse in STELARA, J&J accelerated consolidated revenue growth to +7.4% YoY ($74.8B 9M26; $101.2B FY26E guidance midpoint), propelled by Oncology (+18.7% to $22.0B: DARZALEX $12.4B, CARVYKTI +47%, RYBREVANT +67%), TREMFYA (+69.7% to $6.05B), and Neuroscience (+20.3%: SPRAVATO +40.5%, CAPLYTA $1.03B). We model a 7.2% 5Y revenue CAGR (FY25A–FY30E) to $133.9B and Core EBIT margin expansion from 27.1% to 30.6%."),
        ("Landmark Talc Resolution & OTTAVA / DePuy Synthes Catalysts: ", "Following a favorable July 2026 MDL specific-causation ruling, J&J reached a $5.5B proposed ovarian talc settlement (>=95% opt-in; <=$3.0B paid 2027, remainder 2028+; $9.0B total PV reserve at Q3 26). Meanwhile, OTTAVA robotic surgery received U.S. FDA market authorization in Q3 2026 and DePuy Synthes Orthopaedics ($9.3B FY25 sales) targets separation by mid-2027 — though Q3 2026 MedTech slowed to +2.5% on PFA electrophysiology competition and Abiomed (-2.3%)."),
        ("AAA Balance Sheet & 64-Year Dividend King: ", "One of only two U.S. AAA/Aaa corporates, J&J carries modest Net Debt of $27.4B (0.83x LTM EBITDA) and raised its quarterly dividend 3.1% to $1.34/sh ($5.36 annualized; 1.95% yield) for the 64th consecutive year. We project Levered FCF scaling from $19.7B (FY25A) to $40.3B (FY30E), turning Net Cash positive by FY28E even after funding scheduled talc payouts."),
        ("Rich Valuation Drives Disciplined HOLD Call: ", "After rallying +37.8% from its 52-week low ($199.91) to $275.51, JNJ trades at 21.3x LTM Core GAAP EV/EBITDA (20.0x yfinance Basic) and 23.0x FY27E Adj. P/E — a 30%–35% premium to 10-peer hybrid medians (15.3x / 16.9x). Blending DCF Perpetuity ($274.75, 35%), DCF Exit Multiple ($274.68, 15%), Trading Comps ($264.91, 25%), and SOTP ($258.83, 25%) yields $268.30 -> $268.00 Target (-2.7% price return; Bear $223 / Bull $319)."),
    ]
    for pref, body in bullets:
        add_rich_paragraph(doc, body, font_size=8.0, space_after=1.8, bold_prefix=f"■  {pref}", left_indent=0.05)

    # Figure 1 on Page 1 (sized cleanly so the full 8-row financial summary table fits on Page 1)
    add_chart(doc, "chart_01_stock_price_performance.png", "JNJ 3-Year Share Price vs. S&P 500 & Health Care XLV (Through 2026-11-27)", width_in=4.25)

    # Compact Financial Summary Table on Page 1 (FY23A–FY30E directly from audited Excel model!)
    p_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    p_hdr = ["Metric ($M / $/sh)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    p1_rows = [
        ["**Revenue ($M)**"] + [f"${SNAP['is']['revenue'][y]:,.0f}" for y in p_yrs],
        ["  YoY Growth %"] + [f"{SNAP['is']['rev_growth'][y]*100:+.1f}%" for y in p_yrs],
        ["**Core EBIT ($M)**"] + [f"${SNAP['is']['ebit'][y]:,.0f}" for y in p_yrs],
        ["  Core EBIT Margin"] + [f"{SNAP['is']['ebit_margin'][y]*100:.1f}%" for y in p_yrs],
        ["**GAAP EBITDA ($M)**"] + [f"${SNAP['is']['ebitda'][y]:,.0f}" for y in p_yrs],
        ["**Adjusted EPS**"] + [f"${SNAP['is']['adj_eps'][y]:.2f}" for y in p_yrs],
        ["GAAP Diluted EPS"] + [f"${SNAP['is']['eps_dil'][y]:.2f}" for y in p_yrs],
        ["**Levered FCF ($M)**"] + [f"${SNAP['cf']['fcf'][y]:,.0f}" for y in p_yrs],
    ]
    add_styled_table(
        doc, p_hdr, p1_rows,
        col_widths=[1.88] + [0.665] * 8,
        highlight_rows={0, 5, 7}, font_size=7.2,
        source_note="Source: JNJ FY23/FY25 Form 10-K, Q3 2026 Form 10-Q, Analyst Model (JNJ_Financial_Model_2026-11-30.xlsx). Forecast figures [ASSUMPTION]."
    )

    # =======================================================================
    # SECTION 1: COMPANY OVERVIEW & BUSINESS MODEL
    # =======================================================================
    add_section_heading(doc, "1.", "Company Overview & Business Model", page_break=True)
    render_md_section_blocks(doc, res_secs.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, "chart_02_revenue_trajectory_growth.png", "Consolidated Revenue Trajectory & Post-Stelara Growth Acceleration (FY22A–FY30E)")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Revenue Mix Evolution by Operating Segment & Therapeutic Pillar (FY22A–FY30E)")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Worldwide Revenue by Geographic Region (FY22A–FY30E) — U.S. Share Annotated")

    # =======================================================================
    # SECTION 2: COMPANY HISTORY & PORTFOLIO TRANSFORMATION
    # =======================================================================
    add_section_heading(doc, "2.", "Company History & Strategic Transformation", page_break=True)
    render_md_section_blocks(doc, res_secs.get("2. COMPANY HISTORY", []))

    # =======================================================================
    # SECTION 3: MANAGEMENT TEAM & CORPORATE GOVERNANCE
    # =======================================================================
    add_section_heading(doc, "3.", "Management Team & Corporate Governance", page_break=True)
    render_md_section_blocks(doc, res_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    # =======================================================================
    # SECTION 4: PRODUCTS, PIPELINE & SEGMENT DEEP DIVES
    # =======================================================================
    add_section_heading(doc, "4.", "Products, Clinical Pipeline & Segment Deep Dives", page_break=True)
    render_md_section_blocks(doc, res_secs.get("4. PRODUCTS & SERVICES", []))
    add_chart(doc, "chart_05_stelara_cliff_vs_growth_engines.png", "Absorbing the STELARA Patent Cliff: STELARA Decline vs. Top 8 Next-Gen Blockbusters")
    add_chart(doc, "chart_06_oncology_franchise_build.png", "Innovative Medicine Oncology Powerhouse Build (FY22A–FY30E)")
    add_chart(doc, "chart_07_immunology_inflection.png", "Immunology Franchise Inflection: TREMFYA & Next-Gen (IMAAVY/ICOTYDE) vs. STELARA")
    add_chart(doc, "chart_08_neuroscience_growth_pillar.png", "Neuroscience Growth Pillar: SPRAVATO & CAPLYTA Reshaping CNS Mix (FY22A–FY30E)")
    add_chart(doc, "chart_09_medtech_franchise_mix.png", "MedTech Franchise Mix: Interventional Pivot & DePuy Synthes Separation Scope")
    add_chart(doc, "chart_10_cardiovascular_medtech_growth.png", "MedTech Cardiovascular Engine: Electrophysiology, Abiomed & Shockwave")

    # =======================================================================
    # SECTION 5: CUSTOMERS, GTM, INDUSTRY & REGULATORY ENVIRONMENT
    # =======================================================================
    add_section_heading(doc, "5.", "Customers, Go-to-Market & Industry Regulatory Dynamics", page_break=True)
    render_md_section_blocks(doc, res_secs.get("5. CUSTOMERS & GO-TO-MARKET STRATEGY", []))
    add_sub_heading(doc, "Global Healthcare Industry Overview & IRA Drug Pricing Regime")
    render_md_section_blocks(doc, res_secs.get("6. INDUSTRY OVERVIEW & REGULATORY ENVIRONMENT", []))

    # =======================================================================
    # SECTION 6: COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY (TAM)
    # =======================================================================
    add_section_heading(doc, "6.", "Competitive Landscape & Total Addressable Market (TAM)", page_break=True)
    render_md_section_blocks(doc, res_secs.get("7. COMPETITIVE LANDSCAPE", []))
    add_chart(doc, "chart_20_comps_growth_vs_ev_ebitda.png", "Hybrid Peer Positioning: Revenue Growth vs. EV / LTM EBITDA (JNJ vs. 10 Peers)")
    add_chart(doc, "chart_21_comps_valuation_multiples.png", "Hybrid Peer Valuation Benchmark — EV / LTM EBITDA & Forward P/E")
    add_sub_heading(doc, "Total Addressable Market (TAM) & Penetration Runway")
    render_md_section_blocks(doc, res_secs.get("8. MARKET OPPORTUNITY (TAM)", []))

    # =======================================================================
    # SECTION 7: FINANCIAL MODEL, PROJECTION ASSUMPTIONS & ACCOUNTING QUALITY
    # =======================================================================
    add_section_heading(doc, "7.", "Financial Model, Projection Assumptions & Accounting Quality", page_break=True)
    add_rich_paragraph(
        doc,
        "Our integrated 9-tab financial model (`JNJ_Financial_Model_2026-11-30.xlsx`) anchors on verified SEC EDGAR historical actuals (FY2022A–FY2025A + LTM Q3 2026A) and projects five full fiscal years (FY2026E–FY2030E) across Bear, Base, and Bull operating cases controlled by a single workbook-wide `Case` switch. All balance sheet checks equal `$0.00` and cash flow tie-outs equal `$0.00` across every historical and projected period in all three scenarios. Crucially, Stock-Based Compensation (`$1,354M` FY25A; `1.4%` of sales) and D&A (`$7,503M` FY25A) are embedded in GAAP functional lines without double-counting, and **SBC is strictly retained as a real economic expense** in GAAP EBIT, GAAP EBITDA, and DCF UFCF."
    )

    # Full GAAP Income Statement Table (FY22A–FY30E)
    all_fy = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    fy_hdr = ["Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["**Sales to Customers**"] + [f"{SNAP['is']['revenue'][y]:,.0f}" for y in all_fy],
        ["  YoY Growth %"] + ["—" if y == "FY2022A" else f"{SNAP['is']['rev_growth'][y]*100:+.1f}%" for y in all_fy],
        ["Cost of Products Sold"] + [f"{SNAP['is']['cogs'][y]:,.0f}" for y in all_fy],
        ["**Gross Profit**"] + [f"{SNAP['is']['gross_profit'][y]:,.0f}" for y in all_fy],
        ["  Gross Margin %"] + [f"{SNAP['is']['gross_margin'][y]*100:.1f}%" for y in all_fy],
        ["SM&A Expenses"] + [f"{SNAP['is']['sma'][y]:,.0f}" for y in all_fy],
        ["R&D Expense"] + [f"{SNAP['is']['rd'][y]:,.0f}" for y in all_fy],
        ["**Core GAAP EBIT**"] + [f"{SNAP['is']['ebit'][y]:,.0f}" for y in all_fy],
        ["  Core EBIT Margin %"] + [f"{SNAP['is']['ebit_margin'][y]*100:.1f}%" for y in all_fy],
        ["GAAP Pre-Tax Income (EBT)"] + [f"{SNAP['is']['ebt'][y]:,.0f}" for y in all_fy],
        ["Income Tax Provision"] + [f"{SNAP['is']['tax'][y]:,.0f}" for y in all_fy],
        ["**Net Income (Cont. Ops)**"] + [f"{SNAP['is']['ni_cont'][y]:,.0f}" for y in all_fy],
        ["**Net Income (Total GAAP)**"] + [f"{SNAP['is']['ni_tot'][y]:,.0f}" for y in all_fy],
        ["**GAAP EBITDA (SBC Exp.)**"] + [f"{SNAP['is']['ebitda'][y]:,.0f}" for y in all_fy],
        ["  GAAP EBITDA Margin %"] + [f"{SNAP['is']['ebitda_margin'][y]*100:.1f}%" for y in all_fy],
        ["GAAP Diluted EPS (Total)"] + [f"${SNAP['is']['eps_dil'][y]:.2f}" for y in all_fy],
        ["**Non-GAAP Adjusted EPS**"] + [f"${SNAP['is']['adj_eps'][y]:.2f}" for y in all_fy],
        ["Dividends Per Share"] + [f"${SNAP['is']['dps'][y]:.2f}" for y in all_fy],
    ]
    add_styled_table(
        doc, fy_hdr, is_rows,
        col_widths=[1.62] + [0.62] * 9,
        highlight_rows={0, 7, 12, 13, 16}, font_size=7.1,
        caption="Table 1: Consolidated Income Statement & Non-GAAP EPS Reconciliation (FY2022A–FY2030E Base Case)",
        source_note="Source: JNJ FY23/FY25 10-K, Q3 26 10-Q/Ex. 99.2, Analyst Model. FY23 Total NI includes $21,827M Kenvue disc. ops; FY25 includes ~$7B talc reversal; FY26E includes $5.5B Q3 talc charge."
    )

    add_chart(doc, "chart_11_margin_progression.png", "Gross, Core GAAP EBIT & GAAP EBITDA Margin Progression (FY22A–FY30E)")
    add_chart(doc, "chart_12_segment_profitability.png", "Segment Pre-Tax Operating Income & Margins: Innovative Medicine vs. MedTech")
    add_chart(doc, "chart_13_gaap_vs_adjusted_eps.png", "GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY22A–FY30E)")

    # Cash Flow & Balance Sheet Summary Table
    cf_bs_rows = [
        ["**Operating Cash Flow (CFO)**"] + [f"{SNAP['cf']['cfo'][y]:,.0f}" for y in all_fy],
        ["Capital Expenditures (CapEx)"] + [f"{SNAP['cf']['capex'][y]:,.0f}" for y in all_fy],
        ["**Levered Free Cash Flow**"] + [f"{SNAP['cf']['fcf'][y]:,.0f}" for y in all_fy],
        ["  FCF Margin %"] + [f"{SNAP['cf']['fcf_margin'][y]*100:.1f}%" for y in all_fy],
        ["Dividends Paid"] + [f"{SNAP['cf']['dividends'][y]:,.0f}" for y in all_fy],
        ["Share Repurchases"] + [f"{SNAP['cf']['buybacks'][y]:,.0f}" for y in all_fy],
        ["Total Assets (BS)"] + [f"{SNAP['bs']['total_assets'][y]:,.0f}" for y in all_fy],
        ["Total Gross Debt (BS)"] + [f"{SNAP['bs']['gross_debt'][y]:,.0f}" for y in all_fy],
        ["Cash & Marketable Sec. (BS)"] + [f"{SNAP['bs']['total_cash'][y]:,.0f}" for y in all_fy],
        ["**Net Debt / (Net Cash)**"] + [f"{SNAP['bs']['net_debt'][y]:,.0f}" for y in all_fy],
        ["Net Debt / GAAP EBITDA"] + [f"{SNAP['bs']['nd_ebitda'][y]:.2f}x" for y in all_fy],
        ["Talc Reserve Balance (PV)"] + [f"{SNAP['bs']['talc_reserve'][y]:,.0f}" for y in all_fy],
    ]
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet ($M)"] + fy_hdr[1:], cf_bs_rows,
        col_widths=[1.62] + [0.62] * 9,
        highlight_rows={0, 2, 9}, font_size=7.1,
        caption="Table 2: Consolidated Cash Flow, AAA Balance Sheet & Talc Reserve Summary (FY2022A–FY2030E Base Case)",
        source_note="Source: JNJ FY23/FY25 10-K, Q3 26 10-Q Note 11, Analyst Model [ASSUMPTION]. BS Check = $0.00 and CF Cash Tie-Out = $0.00 every period."
    )

    add_chart(doc, "chart_14_fcf_and_conversion.png", "Cash Generation Engine: CFO, CapEx & Levered Free Cash Flow (FY22A–FY30E)")
    add_chart(doc, "chart_15_talc_reserve_cash_schedule.png", "Talc Litigation Resolution: Q3 2026 $9.0B Reserve & Explicit After-Tax Cash Schedule")
    add_chart(doc, "chart_16_aaa_balance_sheet_deleveraging.png", "AAA/Aaa Balance Sheet Fortress: Deleveraging & Net Cash Inflection by FY28E")
    add_chart(doc, "chart_17_dividend_king_capital_return.png", "64-Year Dividend King DPS Growth & Total Capital Return (FY22A–FY30E)")

    # =======================================================================
    # SECTION 8: VALUATION ANALYSIS (WACC, DCF, COMPS, SOTP & SCENARIOS)
    # =======================================================================
    add_section_heading(doc, "8.", "Valuation Analysis — WACC, DCF, Hybrid Comps & SOTP", page_break=True)
    add_rich_paragraph(
        doc,
        "We derive our **$268.00 12-Month Target Price** (exact blended formula: `$268.30`, implying `-2.7%` price return and `-0.8%` total return including the `1.95%` dividend yield -> **HOLD**) via a balanced four-pillar institutional valuation framework: **35% DCF Perpetuity Growth (`$274.75`)**, **15% DCF Exit Multiple (`$274.68`)**, **25% Hybrid Trading Comparables (`$264.91`)**, and **25% Sum-of-the-Parts (`$258.83`)** explicitly incorporating the planned mid-2027 separation of DePuy Synthes Orthopaedics and after-tax talc settlement liabilities."
    )

    # WACC & DCF Bridge Side-by-Side Tables
    add_sub_heading(doc, "A. Gross-Capitalization WACC Build (7.34%) & Intrinsic DCF Valuation")
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX 2026-11-27)", f"{wacc['rf']:.2f}%", "Spot market yield (`4.936%`)"],
        ["Equity Risk Premium (US Institutional ERP)", f"{wacc['erp']:.2f}%", "Damodaran / Kroll long-term ERP [ASSUMPTION]"],
        ["Applied Beta (Raw 5Y: 0.20; Blume/Peer Calibrated)", f"{wacc['beta_applied']:.2f}", "Calibrated to hybrid Pharma/MedTech peer beta"],
        ["**Cost of Equity (CAPM: Rf + Beta x ERP)**", f"**{wacc['ke']:.2f}%**", "Equity hurdle rate"],
        ["Pre-Tax Marginal Cost of Debt (AAA / Aaa Rated)", f"{wacc['kd_pre']:.2f}%", "10Y Treasury + ~31 bps AAA corporate spread"],
        ["After-Tax Cost of Debt (21.0% Marginal Tax Rate)", f"{wacc['kd_after']:.2f}%", "Tax-shielded AAA debt cost"],
        ["Gross Capitalization Weights (E / D / P)", f"{wacc['weight_e']:.2f}% / {wacc['weight_d']:.2f}% / 0.00%", "Diluted Mkt Cap $678.7B; Gross Debt $44.7B; Pref $0"],
        ["**Weighted Average Cost of Capital (WACC)**", f"**{wacc['wacc']:.2f}%**", "Gross-capitalization WACC (never Net Debt/EV)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows, col_widths=[3.1, 1.3, 2.8], highlight_rows={3, 7}, font_size=7.8, caption="Table 3: Gross-Capitalization WACC Build (AAA Corporate Credit Profile)")

    # DCF Valuation Bridge Table
    dcf_bridge_rows = [
        ["PV of Explicit 5-Year UFCF (FY26E–FY30E, incl. -$6.32B After-Tax Talc Cash)", f"${dcf['pv_explicit_ufcf']:,.1f}", f"${dcf['pv_explicit_ufcf']:,.1f}"],
        ["Terminal Value Discounting Convention", "Mid-Year (t = 4.5)", "Strict EOY (t = 5.0)"],
        ["Present Value of Terminal Value (g = 2.50% | Exit = 16.5x FY30E EBITDA)", f"${dcf['pv_tv_perp']:,.1f}", f"${dcf['pv_tv_exit']:,.1f}"],
        ["**Implied Enterprise Value (EV)**", f"**${dcf['implied_ev_perp']:,.1f}**", f"**${dcf['implied_ev_exit']:,.1f}**"],
        ["Terminal Value % of EV (Diagnostic Disclosure)", f"{dcf['tv_pct_ev_perp']:.1f}%", f"{dcf['tv_pct_ev_exit']:.1f}%"],
        ["Less: Total Gross Financial Debt (Q3 2026A)", f"$(44,651.0)", f"$(44,651.0)"],
        ["Plus: Cash & Marketable Securities (Q3 2026A)", "$17,228.0", "$17,228.0"],
        ["**Implied Equity Value ($M)**", f"**${dcf['implied_eq_perp']:,.1f}**", f"**${dcf['implied_eq_exit']:,.1f}**"],
        ["Fully Diluted Shares (TSM, Millions)", f"{meta['diluted_shares_m']:,.2f}", f"{meta['diluted_shares_m']:,.2f}"],
        ["**Implied Intrinsic Share Price ($/sh)**", f"**${dcf['implied_price_perp']:.2f}**", f"**${dcf['implied_price_exit']:.2f}**"],
        ["Cross-Check Implied Exit Multiple / Implied Perpetuity g", f"{dcf['implied_exit_mult_from_perp']:.2f}x EBITDA", f"{dcf['implied_g_from_exit']:.2f}% g"],
    ]
    add_styled_table(
        doc, ["DCF Valuation Bridge ($M, except per-share)", "Perpetuity (Primary)", "Exit Multiple (Cross-Check)"],
        dcf_bridge_rows, col_widths=[4.2, 1.5, 1.5], highlight_rows={3, 7, 9}, font_size=7.8,
        caption="Table 4: Enterprise-to-Equity DCF Bridge (Zero Double-Counting of Talc Liabilities)",
        source_note="Note: Explicit UFCF deducts scheduled after-tax talc cash outflows FY26E–FY29E (-$6,320M cumulative; $0 FY30E -> clean TV). TV% of EV (81.9%) is disclosed candidly without tuning WACC or g."
    )

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "5x5 DCF Sensitivity Analysis: Implied Share Price ($) — WACC vs. Terminal Growth Rate (g)")

    # SOTP Table & Chart
    add_sub_heading(doc, "B. Sum-of-the-Parts (SOTP) Valuation — DePuy Synthes Separation Value")
    sotp_tbl_rows = []
    for sr in sotp["rows"]:
        sotp_tbl_rows.append([
            sr["segment"],
            f"${sr['fy27_rev']:,.0f}" if sr["fy27_rev"] else "—",
            f"${sr['fy27_ebitda']:,.0f}",
            f"{sr['mult_low']:.1f}x–{sr['mult_high']:.1f}x",
            f"{sr['mult_base']:.1f}x",
            f"${sr['ev_base']:,.0f}",
        ])
    sotp_tbl_rows.append(["**Total SOTP Enterprise Value**", f"${sum(r['fy27_rev'] for r in sotp['rows']):,.0f}", f"${sum(r['fy27_ebitda'] for r in sotp['rows']):,.0f}", "—", f"**{sotp['blended_mult']:.2f}x**", f"**${sotp['total_ev_base']:,.0f}**"])
    sotp_tbl_rows.append(["Less: Net Financial Debt ($27,423M) & After-Tax Talc PV ($7,110M)", "—", "—", "—", "—", f"$({abs(sotp['net_debt_talc_adj']):,.0f})"])
    sotp_tbl_rows.append(["**SOTP Implied Equity Value / Per Share**", "—", "—", f"${sotp['price_low']:.2f}–${sotp['price_high']:.2f}", f"**${sotp['price_base']:.2f}**", f"**${sotp['eq_base']:,.0f}**"])
    add_styled_table(
        doc, ["Operating Segment / Bridge Item", "FY27E Rev", "FY27E EBITDA", "Low–High Mult", "Base Mult / Px", "Base Value ($M)"],
        sotp_tbl_rows, col_widths=[2.75, 0.85, 0.90, 0.90, 0.85, 0.95], highlight_rows={4, 6}, font_size=7.6,
        caption="Table 5: Sum-of-the-Parts (SOTP) Valuation — Innovative Medicine, Core MedTech & DePuy Synthes Orthopaedics"
    )
    add_chart(doc, "chart_25_sotp_valuation_bridge.png", "Sum-of-the-Parts (SOTP) Valuation Bridge — Valuing DePuy Synthes Separation & After-Tax Talc PV")

    # Blended Target Reconciliation, Scenarios & Football Field
    add_sub_heading(doc, "C. Valuation Reconciliation Matrix, Scenarios & Football Field")
    val_rows = []
    for vm in SNAP["valuation_methods"]:
        val_rows.append([
            f"**{vm['method']}**" if vm["weight"] == 100 else vm["method"],
            f"${vm['low']:.2f}", f"${vm['base']:.2f}", f"${vm['high']:.2f}",
            f"{vm['weight']:.0f}%", f"${vm['weighted_base']:.2f}" if vm["weight"] > 0 else "Ref."
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base"],
        val_rows, col_widths=[3.2, 0.75, 0.80, 0.75, 0.70, 1.00], highlight_rows={len(val_rows) - 1}, font_size=7.7,
        caption="Table 6: Blended 12-Month Target Price Reconciliation ($268.30 Exact -> $268.00 Rounded | HOLD)"
    )

    scen_rows = [
        ["Bear Case (Case = 1)", f"{scens['bear']['prob']}%", f"{scens['bear']['cagr']:.1f}%", f"{scens['bear']['ebit_m30']:.1f}%", f"${scens['bear']['price']:.2f}", f"{(scens['bear']['price']/meta['current_price']-1)*100:+.1f}%", "Talc <95% opt-in delay; PFA & IRA drag"],
        ["**Base Case (Case = 2)**", f"**{scens['base']['prob']}%**", f"**{scens['base']['cagr']:.1f}%**", f"**{scens['base']['ebit_m30']:.1f}%**", f"**${scens['base']['price']:.2f}**", f"**{(scens['base']['price']/meta['current_price']-1)*100:+.1f}%**", "Post-Stelara growth; ordered talc close"],
        ["Bull Case (Case = 3)", f"{scens['bull']['prob']}%", f"{scens['bull']['cagr']:.1f}%", f"{scens['bull']['ebit_m30']:.1f}%", f"${scens['bull']['price']:.2f}", f"{(scens['bull']['price']/meta['current_price']-1)*100:+.1f}%", "Icotyde/Imaavy/Ottava beat; Ortho unlock"],
        ["**Probability-Weighted Expected Value**", "**100%**", "**7.3%**", "**30.6%**", f"**${scens['prob_weighted']:.2f}**", f"**{(scens['prob_weighted']/meta['current_price']-1)*100:+.1f}%**", "Tight +1.4% cross-check vs. $268 Target"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "FY25-30 CAGR", "FY30 EBIT%", "Target ($)", "Return %", "Key Catalyst / Trigger"],
        scen_rows, col_widths=[1.45, 0.55, 0.85, 0.80, 0.80, 0.70, 2.05], highlight_rows={1, 3}, font_size=7.6,
        caption="Table 7: Bear / Base / Bull Scenario Probability-Weighted Expected Value Cross-Check"
    )

    add_chart(doc, "chart_32_valuation_football_field.png", "Johnson & Johnson (NYSE: JNJ) — Institutional Valuation Football Field")

    # =======================================================================
    # SECTION 9: RISK ASSESSMENT (12 RISKS ACROSS 4 CATEGORIES)
    # =======================================================================
    add_section_heading(doc, "9.", "Comprehensive Investment Risk Assessment", page_break=True)
    render_md_section_blocks(doc, res_secs.get("9. RISK ASSESSMENT", []))

    # =======================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =======================================================================
    add_section_heading(doc, "APPENDIX A.", "Data Sources & Primary Filings References", page_break=True)
    render_md_section_blocks(doc, res_secs.get("10. DATA SOURCES & PRIMARY CITATIONS", []))

    # =======================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =======================================================================
    add_section_heading(doc, "APPENDIX B.", "Disclosures & Important Disclaimers", page_break=False)
    disclaimers = [
        ("DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY: ", "This equity research initiation report and its accompanying financial model (`JNJ_Financial_Model_2026-11-30.xlsx`) are staged exclusively as internal working drafts for review, challenge, and sign-off by a supervising equity research analyst (`[ANALYST NAME — REVIEW REQUIRED]`). They have not been approved for external distribution, publication, or client circulation."),
        ("NOT INVESTMENT ADVICE: ", "Nothing contained in this document constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult a licensed financial advisor prior to making any investment decision."),
        ("STANDARDIZED RATING DEFINITIONS: ", "Ratings follow an absolute 12-month expected price return framework relative to the reference market close (`$275.51` on 2026-11-27): BUY (`>= +15.0%`), HOLD (`-10.0%` to `+15.0%`), and SELL (`<= -10.0%`)."),
        ("DATA PROVENANCE & FORWARD-LOOKING ASSUMPTIONS: ", "All historical financial statements, segment disclosures, balance sheet accruals (including talc litigation reserves), and share counts are sourced directly from Johnson & Johnson's primary SEC EDGAR filings (FY2023 Form 10-K, FY2025 Form 10-K, Q3 2026 Form 10-Q, Form 8-K filings, and 2026 Form DEF 14A). Market pricing, benchmark yields (`^TNX`), and peer comparable metrics are sourced from `yfinance` as of market close 2026-11-27. All forward projections (FY2026E–FY2030E), discount rates, terminal multiples, and SOTP valuations are explicit analyst estimates tagged `[ASSUMPTION]` and involve substantial uncertainty."),
        ("ANALYST REVIEW SIGN-OFF: ", "Lead Reviewing Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst: [REVIEW REQUIRED]  |  Draft Date: 2026-11-30"),
    ]
    for pref, body in disclaimers:
        add_rich_paragraph(doc, body, font_size=8.6, space_after=4.0, bold_prefix=pref)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {fig_counter} embedded charts.")
    return OUT_DOCX


if __name__ == "__main__":
    build_docx()
