#!/usr/bin/env python3
"""
Constellation Software Inc. (OTCMKTS: CNSWF / TSX: CSU.TO)
Task 5: Institutional Initiating Coverage DOCX Assembler
Reads directly from:
  - research/companies/CNSWF/models/CNSWF_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/CNSWF/reports/CNSWF_Research_Document_2026-11-30.md
  - research/companies/CNSWF/reports/CNSWF_Valuation_Analysis_2026-11-30.md
  - research/companies/CNSWF/reports/charts/*.png (20 charts @ 300 DPI)
Produces:
  - research/companies/CNSWF/reports/CNSWF_Initiation_Report_2026-11-30.docx
Zero raw markdown tokens guaranteed.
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

MODEL_PATH = Path("research/companies/CNSWF/models/CNSWF_Financial_Model_2026-11-30.xlsx")
RES_MD = Path("research/companies/CNSWF/reports/CNSWF_Research_Document_2026-11-30.md")
CHARTS_DIR = Path("research/companies/CNSWF/reports/charts")
OUT_DOCX = Path("research/companies/CNSWF/reports/CNSWF_Initiation_Report_2026-11-30.docx")

NAVY_HEX = "1F4E79"
LIGHT_BLUE_HEX = "D9E1F2"
PALE_GREY_HEX = "F2F4F8"
TOT_BLUE_HEX = "BDD7EE"
RED_BANNER_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1F, 0x1F, 0x1F)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
GREEN_RGB = RGBColor(0x1E, 0x84, 0x49)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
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


def add_rich_runs(p, text: str, font_size: float = 9.5, default_color=DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into Word runs — ZERO raw tokens."""
    # Strip markdown links [label](url) -> label (url) or label
    text = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', r'\1', text)
    # Remove backticks
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r'(\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_section_heading(doc: Document, text: str) -> None:
    text = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', r'\1', text).replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_sub_heading(doc: Document, text: str) -> None:
    text = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', r'\1', text).replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, glyph: str = "▪", font_size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rg = p.add_run(f"{glyph} ")
    rg.font.name = "Calibri"
    rg.font.size = Pt(font_size)
    rg.font.bold = True
    rg.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None, bold_rows: set[int] | None = None,
                     font_size: float = 8.2, right_align_from: int = 1, source_note: str | None = None,
                     cell_pad: int = 32) -> None:
    bold_rows = bold_rows or set()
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
        set_cell_margins(cell, top=max(24, cell_pad + 6), bottom=max(24, cell_pad + 6), left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(re.sub(r'\*\*|\*|`', '', str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_b = i in bold_rows
        bg = TOT_BLUE_HEX if is_b else (PALE_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = re.sub(r'\*\*|\*|`', '', str(val))
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (j == 0 and is_b)
            r.font.color.rgb = NAVY_RGB if is_b else DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source_note:
        pn = doc.add_paragraph()
        pn.paragraph_format.space_before = Pt(2)
        pn.paragraph_format.space_after = Pt(5)
        rn = pn.add_run(source_note)
        rn.font.name = "Calibri"
        rn.font.size = Pt(7.5)
        rn.font.italic = True
        rn.font.color.rgb = SLATE_RGB


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.95) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHARTS_DIR / filename), width=Inches(width_in))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.2)
    rc.font.italic = True
    rc.font.color.rgb = SLATE_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse numbered top-level '## N. TITLE' sections from Task 1 Research Document."""
    sections: dict[str, list[str]] = {}
    curr = None
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        elif curr is not None:
            sections[curr].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render clean prose, sub-headings, bullets, and markdown tables into styled DOCX elements."""
    i = 0
    while i < len(lines):
        raw = lines[i].rstrip()
        s = raw.strip()
        if not s or s == "---" or s.startswith("> "):
            i += 1
            continue
        # Table block
        if s.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            bold_idx = set()
            for r_idx, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if any(c.startswith("**") and c.endswith("**") for c in cells[:2]):
                    bold_idx.add(r_idx)
                body_rows.append(cells)
            # Determine right align start (text cols left, numeric cols right)
            ra = 1
            if len(headers) >= 4 and not any(ch.isdigit() for ch in body_rows[0][1]):
                ra = 2
            add_styled_table(doc, headers, body_rows, bold_rows=bold_idx, font_size=7.8, right_align_from=ra)
            continue
        if s.startswith("#### "):
            add_sub_heading(doc, s[5:].strip())
        elif s.startswith("### "):
            add_sub_heading(doc, s[4:].strip())
        elif s.startswith("- ") or s.startswith("* "):
            add_bullet_p(doc, s[2:].strip())
        elif re.match(r"^\d+\.\s+", s):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", s), glyph="▪")
        else:
            add_body_p(doc, s)
        i += 1


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_val = wb["Valuation Summary"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_rev = wb["Revenue Model"]
    ws_dcf = wb["DCF"]
    ws_wacc = wb["WACC"]
    ws_comp = wb["Comparable Companies"]

    doc = Document()
    # Configure dense institutional page layout (0.65" margins -> 7.2" printable width)
    for sec in doc.sections:
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running Header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO)  |  INITIATING COVERAGE (BUY, PT $2,870)  |  DRAFT — REVIEW ONLY")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.5)
        rh.font.color.rgb = SLATE_RGB
        # Running Footer
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Report Date: 2026-11-30  |  [ANALYST NAME — REVIEW REQUIRED]")
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.5)
        rf.font.color.rgb = SLATE_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
    # =========================================================================
    # Prominent Draft Disclaimer Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.rows[0].cells[0]
    shade_cell(bc, RED_BANNER_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR REVIEW BY: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.0)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Navy Masthead Banner
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.rows[0].cells
    c_l.width = Inches(4.7)
    c_r.width = Inches(2.5)
    shade_cell(c_l, NAVY_HEX)
    shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=70, bottom=70, left=100, right=60)
    set_cell_margins(c_r, top=70, bottom=70, left=60, right=100)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE  |  VERTICAL MARKET SOFTWARE\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Constellation Software Inc.\n")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(17); rl2.font.bold = True; rl2.font.color.rgb = WHITE_RGB
    rl3 = pl.add_run("OTCMKTS: CNSWF (USD)  |  TSX: CSU.TO (CAD)  |  IFRS (USD)")
    rl3.font.name = "Calibri"; rl3.font.size = Pt(9.0); rl3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0xA9, 0xDF, 0xBF)
    rr2 = pr.add_run("12M Target: $2,870.00 (C$4,088.32)\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(10.0); rr2.font.bold = True; rr2.font.color.rgb = WHITE_RGB
    rr3 = pr.add_run("Price (2026-11-27): $2,167.82 (C$3,070.25)\nImplied Upside: +32.39%  |  Date: 2026-11-30")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.3); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Headline Hook
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(6)
    p_hook.paragraph_format.space_after = Pt(4)
    rhk = p_hook.add_run("Buying a World-Class Compounding Machine Near Zero-M&A Runoff Value After a 46% AI & Succession Drawdown")
    rhk.font.name = "Calibri"; rhk.font.size = Pt(11.5); rhk.font.bold = True; rhk.font.color.rgb = NAVY_RGB

    # Key Market & Valuation Strip (Compact 2-row summary table)
    add_styled_table(
        doc,
        ["CNSWF Price", "CSU.TO Price", "12M Target (USD / CAD)", "Market Cap", "Economic EV*", "52W Range (USD)", "WACC / g / Exit", "FY27E EV/EBITDA"],
        [["$2,167.82", "C$3,070.25", "$2,870 / C$4,088 (+32.4%)", "$45,939M", "$54,360M", "$1,610 – $2,520", "8.40% / 3.00% / 15.0x", "12.3x (15.0x LTM)"]],
        font_size=7.4, right_align_from=0, cell_pad=20,
        source_note="*Economic EV includes $7,751.5M Market-Value NCI (Topicus 68.7% incl. Joday IRGA + Lumine 38.6% + Adapt-IT) vs. $49,126.4M IFRS Book EV. Market close 2026-11-27; USD/CAD 1.4245."
    )

    # 4 Quantified Executive Bullets
    for b_txt in [
        "**Initiate at BUY with $2,870.00 USD (C$4,088.32 CAD) 12M Target (+32.39% Upside):** Down 45.7% from its May 2025 peak ($3,991.26) on generative-AI fears and founder Mark Leonard's departure, CNSWF trades just 4.5% above its zero-future-M&A organic runoff value ($2,075/sh), pricing virtually zero NPV for a proven serial-acquirer platform.",
        "**Fundamental Engine Is Accelerating, Not Breaking:** 9M 2026 revenue surged +18.7% YoY to $10,027M (76.9% recurring), core maintenance (ex-Altera) grew +4% organically FX-adjusted (Topicus +7%, Lumine +6%), and net cash M&A reached a record $1,986M in 9M 2026 plus $673M in post-Q3 commitments (on pace for $2.48B in FY26E).",
        "**Post-Leonard Continuity & Unmatched Governance Alignment:** New President Mark Miller (30+ years at CSI, co-founder of Trapeze—CSI's first 1995 acquisition) holds 254,533 CSI shares ($551.8M) and voluntarily waived 100% of his salary and bonus starting Jan 1, 2026; zero equity dilution (21.192M shares unchanged since IPO).",
        "**Tight Multi-Methodology Convergence & Asymmetric 2.6x Bull/Bear Skew:** Deducting 100% of projected M&A outflows ($12.78B over FY26E–FY30E) and marking NCI to market yields $2,838 Perpetuity DCF (50% wt), $2,993 Exit DCF (20% wt), and $2,827 NTM EV/EBITDA Comps (30% wt). Bear/Base/Bull: $1,885 / $2,866 / $3,645.",
    ]:
        add_bullet_p(doc, b_txt, glyph="■", font_size=8.3, space_after=1.8)

    # Figure 1 Stock Price Chart (Compact for Page 1)
    add_chart(doc, "chart_01_stock_price_vs_benchmarks.png", "Figure 1: CNSWF 5-Year Share Price Performance, Drawdown Catalysts & $2,870 12M Target (Source: yfinance 2026-11-27).", width_in=4.35)

    # Compact Financial Summary Table directly from recalculated Excel (fits cleanly on Page 1)
    fin_cols = [5, 6, 9, 10, 11, 12, 13]  # FY24A, FY25A, FY26E..FY30E
    fin_hdr = ["Financial Summary ($M, ex. per sh.)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    def fmt_m(v): return f"${v:,.0f}"
    def fmt_p(v): return f"{v*100:.1f}%"
    def fmt_e(v): return f"${v:,.2f}"
    fin_rows = [
        ["Total Revenue (IFRS)"] + [fmt_m(ws_is.cell(5, c).value) for c in fin_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in fin_cols],
        ["IFRS EBITDA (Zero SBC Add-Back)"] + [fmt_m(ws_is.cell(15, c).value) for c in fin_cols],
        ["  IFRS EBITDA Margin (%)"] + [fmt_p(ws_is.cell(16, c).value) for c in fin_cols],
        ["Operating Income (IFRS EBIT)"] + [fmt_m(ws_is.cell(22, c).value) for c in fin_cols],
        ["Net Income to CSI Common (IFRS)"] + [fmt_m(ws_is.cell(37, c).value) for c in fin_cols],
        ["Diluted EPS (IFRS, USD)"] + [fmt_e(ws_is.cell(40, c).value) for c in fin_cols],
        ["FCFA2S ($M / per Diluted Sh.)"] + [f"${ws_cf.cell(40, c).value:,.0f} / ${ws_cf.cell(41, c).value:,.0f}" for c in fin_cols],
        ["Net Cash M&A Deployed ($M)"] + [fmt_m(ws_rev.cell(9, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdr, fin_rows, col_widths=[2.15, 0.72, 0.72, 0.72, 0.72, 0.72, 0.72, 0.73],
                     bold_rows={0, 2, 6, 7}, font_size=7.3, cell_pad=14,
                     source_note="Source: CSI Audited IFRS Reports (FY24A–FY25A); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION]. Full 3-statement tables in Section 9.")

    doc.add_page_break()

    # =========================================================================
    # BODY SECTIONS: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    md_sections = parse_md_sections(RES_MD.read_text())

    section_charts = {
        "1. COMPANY OVERVIEW": [("chart_02_relative_performance_spinouts.png", "Figure 2: 3-Year Relative Performance — CNSWF vs. Topicus, Lumine, S&P 500 & S&P/TSX.")],
        "2. COMPANY HISTORY & STRATEGIC EVOLUTION": [("chart_06_ma_capital_deployment.png", "Figure 3: Annual Net Cash M&A Deployment Scaling to a Record $2.48B Pace in FY2026E.")],
        "4. PRODUCTS, OPERATING GROUPS & VERTICAL SOFTWARE ARCHITECTURE": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 4: Revenue by Type Stacked Area (FY2021A–FY2030E) & Recurring Mix Expansion."),
            ("chart_08_entity_mix_topicus_lumine.png", "Figure 5: Consolidated Revenue by Entity Structure (CSI Core, Topicus.com & Lumine Group)."),
        ],
        "5. CUSTOMERS, CONTRACT ECONOMICS & GO-TO-MARKET MODEL": [
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 6: Revenue by Geography Stacked Bar (FY2021A–FY2030E, IFRS Note 23 Basis)."),
            ("chart_13_deferred_revenue_float.png", "Figure 7: Deferred Revenue Customer-Funded Negative Working Capital Float ($1.16B to $4.76B)."),
        ],
        "6. INDUSTRY OVERVIEW: VERTICAL MARKET SOFTWARE & SERIAL ACQUIRERS": [
            ("chart_09_organic_growth_core_vs_altera.png", "Figure 8: FX-Adjusted Organic Maintenance Growth (Q3 & 9M 2026) — Core VMS vs. Altera Drag."),
        ],
        "7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT": [
            ("chart_16_peer_ev_ebitda_comparison.png", "Figure 9: Peer EV / EBITDA Valuation Benchmarking vs. CNSWF Economic EV/EBITDA."),
            ("chart_17_peer_growth_vs_multiple_scatter.png", "Figure 10: Growth-Adjusted Dislocation — VMS Peer Revenue Growth vs. LTM EV/EBITDA."),
        ],
    }

    for sec_title in [
        "1. COMPANY OVERVIEW",
        "2. COMPANY HISTORY & STRATEGIC EVOLUTION",
        "3. MANAGEMENT TEAM, LEADERSHIP TRANSITION & CORPORATE GOVERNANCE",
        "4. PRODUCTS, OPERATING GROUPS & VERTICAL SOFTWARE ARCHITECTURE",
        "5. CUSTOMERS, CONTRACT ECONOMICS & GO-TO-MARKET MODEL",
        "6. INDUSTRY OVERVIEW: VERTICAL MARKET SOFTWARE & SERIAL ACQUIRERS",
        "7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT",
        "8. MARKET OPPORTUNITY (TAM) & CAPITAL DEPLOYMENT RUNWAY",
    ]:
        if sec_title in md_sections:
            add_section_heading(doc, sec_title)
            render_md_lines(doc, md_sections[sec_title])
            for c_fn, c_cap in section_charts.get(sec_title, []):
                add_chart(doc, c_fn, c_cap)

    doc.add_page_break()

    # =========================================================================
    # FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & FULL 3-STATEMENT TABLES
    # =========================================================================
    add_section_heading(doc, "9. HISTORICAL FINANCIAL ANALYSIS & PROJECTION ASSUMPTIONS (FY2026E–FY2030E)")
    add_body_p(doc, "Our 5-year integrated IFRS model (CNSWF_Financial_Model_2026-11-30.xlsx) anchors on audited FY2021A–FY2025A financials and unaudited 9M 2026A / LTM Q3 2026 actuals, explicitly modeling Constellation Software's two distinct compounding engines: (1) Organic VMS growth across its recurring maintenance base, and (2) Inorganic M&A capital deployment across nine autonomous Operating Groups [ASSUMPTION].")
    add_bullet_p(doc, "**Revenue Trajectory ($11,623M FY25A to $22,976M FY30E | 14.6% 5Y CAGR):** Following 9M 2026 revenue of $10,027M (+18.7% YoY), we project FY2026E revenue of $13,749M (+18.3%), decelerating prudently to 14.9% (FY27E), 13.8% (FY28E), 13.3% (FY29E), and 12.7% (FY30E) as larger scale tempers percentage growth. Organic growth recovers from 2.3% in FY26E to 3.2%–3.8% in FY27E–FY30E as Altera's legacy EHR attrition fades, while Net Cash M&A scales from $2,480M (FY26E) to $2,800M (FY30E) at a conservative blended 1.50x EV/Revenue acquisition multiple ($12.78B 5Y cumulative deployment) [ASSUMPTION].")
    add_bullet_p(doc, "**Margin Expansion Without SBC Add-Backs (28.2% to 29.1% IFRS EBITDA Margin):** Staff expense ($5,924M in FY25A; 51.0% of revenue) includes 100% of CSI's cash bonus / open-market share-purchase plan. We project gradual staff leverage from 50.8% (FY26E) to 49.5% (FY30E) driven by recurring mix reaching 79.8% and internal AI coding/support efficiency, lifting IFRS EBITDA margin +90 bps to 29.1% and Adjusted EBITA margin to 27.4% [ASSUMPTION].")
    add_bullet_p(doc, "**IFRS 3 Working Capital Rigor & Zero-Dilution FCFA2S Compounding:** To avoid overstating cash flow from acquired deferred revenue, our model separates organic working capital inflows (+0.2% of revenue) from acquired net working capital assumed in IFRS 3 business combinations (absorbed into Goodwill/Intangibles on the Balance Sheet). Under this disciplined framework, FCFA2S compounds from $1,683M ($79.42/sh) in FY25A to $4,126M ($194.68/sh) by FY30E (19.6% CAGR), while Balance Sheet checks equal 0.00 across Bear, Base, and Bull cases [ASSUMPTION].")

    add_chart(doc, "chart_07_quarterly_revenue_and_fcfa2s.png", "Figure 11: Quarterly Revenue Scaling & Q1 Maintenance Renewal Cash Flow Seasonality (Q3 2024 – Q3 2026).")
    add_chart(doc, "chart_05_revenue_growth_organic_vs_ma.png", "Figure 12: Revenue Growth Decomposition — Organic vs. Inorganic M&A Contribution (FY2021A–FY2030E).")
    add_chart(doc, "chart_10_profitability_margins.png", "Figure 13: IFRS EBITDA, Non-IFRS Adjusted EBITA & IFRS EBIT Margin Trajectory (FY2021A–FY2030E).")
    add_chart(doc, "chart_11_opex_structure_staff_leverage.png", "Figure 14: Cash Operating Expense Mix & AI-Driven Staff Productivity Leverage (FY2021A–FY2030E).")
    add_chart(doc, "chart_12_cfo_fcf_fcfa2s_compounding.png", "Figure 15: Cash Generation Compounding — CFO, FCFA2S & Zero-Dilution FCFA2S per Share.")
    add_chart(doc, "chart_14_capital_structure_debt_maturity.png", "Figure 16: Balance Sheet Leverage — Recourse vs. Non-Recourse Debt, Cash & Net Debt / EBITDA.")

    # Full Income Statement Table (FY23A–FY30E)
    add_sub_heading(doc, "Consolidated Income Statement Summary (FY2023A–FY2030E, USD Millions)")
    t_cols = [4, 5, 6, 9, 10, 11, 12, 13]
    t_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_tbl_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in t_cols],
        ["Staff Expense (Incl. Cash Bonus Plan)"] + [fmt_m(ws_is.cell(8, c).value) for c in t_cols],
        ["Other Cash Operating Expenses"] + [fmt_m(ws_is.cell(14, c).value - ws_is.cell(8, c).value) for c in t_cols],
        ["IFRS EBITDA (Zero SBC Add-Back)"] + [fmt_m(ws_is.cell(15, c).value) for c in t_cols],
        ["  EBITDA Margin (%)"] + [fmt_p(ws_is.cell(16, c).value) for c in t_cols],
        ["Depreciation (PP&E & ROU)"] + [fmt_m(ws_is.cell(17, c).value) for c in t_cols],
        ["Adjusted EBITA (Non-IFRS)"] + [fmt_m(ws_is.cell(18, c).value) for c in t_cols],
        ["Amortization of Intangibles"] + [fmt_m(ws_is.cell(20, c).value) for c in t_cols],
        ["Operating Income (IFRS EBIT)"] + [fmt_m(ws_is.cell(22, c).value) for c in t_cols],
        ["Finance Costs & Net Non-Op / IRGA"] + [fmt_m(ws_is.cell(22, c).value - ws_is.cell(30, c).value) for c in t_cols],
        ["Income Before Income Taxes (EBT)"] + [fmt_m(ws_is.cell(30, c).value) for c in t_cols],
        ["Income Tax Expense (IFRS)"] + [fmt_m(ws_is.cell(33, c).value) for c in t_cols],
        ["Consolidated Net Income (IFRS)"] + [fmt_m(ws_is.cell(35, c).value) for c in t_cols],
        ["Net Income Attributable to CSI Common"] + [fmt_m(ws_is.cell(37, c).value) for c in t_cols],
        ["Diluted EPS (IFRS, USD)"] + [fmt_e(ws_is.cell(40, c).value) for c in t_cols],
        ["Adjusted Diluted EPS (Non-IFRS, USD)"] + [fmt_e(ws_is.cell(42, c).value) for c in t_cols],
    ]
    add_styled_table(doc, t_hdrs, is_tbl_rows, bold_rows={0, 3, 6, 8, 13, 14}, font_size=7.4,
                     source_note="Source: CSI Audited IFRS Income Statements (FY23A–FY25A); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")

    # Full Cash Flow & Balance Sheet Summary Tables
    add_sub_heading(doc, "Consolidated Cash Flow & Balance Sheet Highlights (FY2023A–FY2030E, USD Millions)")
    bs_t_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    cf_bs_rows = [
        ["Cash Flows from Operations (CFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in t_cols],
        ["Capital Expenditures (PP&E)"] + [fmt_m(ws_cf.cell(18, c).value) for c in t_cols],
        ["Standard Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(36, c).value) for c in t_cols],
        ["FCFA2S (Non-IFRS)"] + [fmt_m(ws_cf.cell(40, c).value) for c in t_cols],
        ["Net Cash M&A + Holdback Settlements"] + [fmt_m(ws_cf.cell(19, c).value + ws_cf.cell(20, c).value) for c in t_cols],
        ["Cash & Cash Equivalents (Period-End)"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_t_cols],
        ["Intangible Assets & Goodwill, net"] + [fmt_m(ws_bs.cell(16, c).value) for c in bs_t_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in bs_t_cols],
        ["Total Gross Financial Debt (Excl. IRGA/Leases)"] + [fmt_m(ws_bs.cell(50, c).value) for c in bs_t_cols],
        ["Deferred Revenue (Customer Float)"] + [fmt_m(ws_bs.cell(25, c).value) for c in bs_t_cols],
        ["Total Shareholders' Equity (Incl. Book NCI)"] + [fmt_m(ws_bs.cell(46, c).value) for c in bs_t_cols],
        ["Balance Sheet Check (Assets - L&E)"] + [f"${ws_bs.cell(48, c).value:,.2f}" for c in bs_t_cols],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
                     cf_bs_rows, bold_rows={0, 2, 3, 7, 10, 11}, font_size=7.4,
                     source_note="Source: CSI Audited IFRS Statements (FY23A–FY25A); CNSWF Financial Model Base Case FY26E–FY30E [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # VALUATION ANALYSIS, DCF, COMPS & SCENARIO SENSITIVITIES
    # =========================================================================
    add_section_heading(doc, "10. VALUATION ANALYSIS: REINVESTMENT-ADJUSTED DCF, COMPS & EV BRIDGE")
    add_body_p(doc, "We value Constellation Software using an institutional three-methodology blend in USD (with exact CAD parity at USD/CAD 1.4245): (1) 50% Reinvestment-Adjusted Perpetuity Growth DCF ($2,838.14/sh), (2) 20% Reinvestment-Adjusted Exit Multiple DCF ($2,993.45/sh), and (3) 30% Trading Comparables on NTM FY2027E EV/EBITDA ($2,826.70/sh). This yields a blended unrounded target of $2,865.77/sh—rounded to our $2,870.00 USD (C$4,088.32 CAD) 12-Month Target Price (+32.39% upside, BUY).")

    add_sub_heading(doc, "Enterprise Value Bridge: Economic Market-Value NCI ($54.36B) vs. IFRS Book ($49.13B)")
    add_body_p(doc, "Constellation consolidates 100% of Topicus.com Inc. (31.3% CSI economic stake; 68.7% non-CSI comprising 39.35% Public TOI.V + 29.35% Joday Group IRGA) and Lumine Group Inc. (61.4% CSI economic stake; 38.6% public NCI). To prevent double-counting Joday Group's stake in BOTH Debt ($1,295M IRGA liability) and Market-Value NCI, our Economic EV Bridge excludes the $1,295M IRGA liability and $451M IFRS 16 leases (since cash lease payments are deducted directly in UFCF) from Gross Debt ($3,999.0M), and deducts full Market-Value NCI of $7,751.5M ($5,843.2M Topicus 68.7% + $1,893.4M Lumine 38.6% + $15.0M Adapt-IT). This results in a conservative Economic EV of $54,359.9M—$5,233.5M higher than IFRS carrying-value EV ($49,126.4M).")
    add_chart(doc, "chart_15_ev_bridge_economic_vs_ifrs.png", "Figure 17: Enterprise Value Bridge Comparison — Economic Market-Value NCI ($54.4B) vs. IFRS Book ($49.1B).")

    add_sub_heading(doc, "WACC Build (8.40% USD) & Zero-Double-Counting Reinvestment-Adjusted DCF")
    add_body_p(doc, "Our USD gross-capitalization WACC of 8.40% reflects a 4.936% US 10Y Treasury yield (^TNX close 2026-11-27), 0.724 5Y monthly beta (yfinance), and 5.25% developed-market ERP (Ke = 8.74%), blended with a 4.48% after-tax cost of debt (6.10% pre-tax Kd, 26.5% statutory tax rate) at gross weights of 91.99% Equity ($45,939.4M) and 8.01% Gross Financial Debt ($3,999.0M). Crucially, our DCF deducts 100% of projected Net Cash M&A outflows ($12.78B over FY26E–FY30E) from explicit UFCF during Years 1–5 (EOY discounting t=1..5, PV = $4,840.2M), then transitions to a zero-NPV M&A steady-state fade at Year 5 where Terminal Steady-State UFCF equals FY30E Pre-M&A Operating UFCF ($4,996.3M) growing perpetually at g = 3.00% (EOY t=5.0 PV of TV = $63,724.9M, implying a modest 14.3x FY30E EV/EBITDA exit multiple). Diagnostic Disclosure: Because CSI reinvests ~70% of explicit Years 1–5 operating UFCF into M&A, Terminal Value represents 92.9% of EV (above the 50%–70% mature-company benchmark); rather than tuning WACC or g, we retain fundamental assumptions and cross-check directly via Exit Multiple DCF ($2,993.45), Trading Comps ($2,826.70), and our Zero-Future-M&A Organic Runoff Floor ($2,075.13).")

    add_chart(doc, "chart_18_dcf_ufcf_reinvestment_bridge.png", "Figure 18: Reinvestment-Adjusted DCF UFCF Bridge — Deducting 100% of Projected M&A Outflows (FY26E–FY30E).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 19: Dual 5×5 Live-Formula DCF Sensitivity Heatmaps (WACC vs. Terminal g & WACC vs. Exit Multiple).")

    # Valuation Methodology Reconciliation Table
    add_sub_heading(doc, "Multi-Methodology Valuation Reconciliation & Scenario Cross-Check")
    val_rows = []
    for r in range(23, 30):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            f"${ws_val.cell(r, 2).value:,.2f}",
            f"${ws_val.cell(r, 3).value:,.2f}",
            f"${ws_val.cell(r, 4).value:,.2f}",
            f"{ws_val.cell(r, 5).value*100:.0f}%",
            f"${ws_val.cell(r, 6).value:,.2f}",
            f"C${ws_val.cell(r, 7).value:,.2f}",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low (USD)", "Base (USD)", "High (USD)", "Weight", "Weighted Base", "Base CAD"],
        val_rows, bold_rows={0, 1, 2, 6}, font_size=7.6,
        source_note="Source: CNSWF Financial Model (Valuation Summary Tab). Unrounded Blended Target $2,865.77 -> Headline Target $2,870.00 USD (C$4,088.32 CAD)."
    )

    scen_rows = []
    for r in range(34, 38):
        scen_rows.append([
            str(ws_val.cell(r, 1).value),
            f"{ws_val.cell(r, 2).value*100:.0f}%",
            f"{ws_val.cell(r, 3).value*100:.1f}%",
            f"{ws_val.cell(r, 4).value*100:.1f}%",
            f"${ws_val.cell(r, 5).value:,.2f}",
            f"C${ws_val.cell(r, 6).value:,.2f}",
            f"${ws_val.cell(r, 7).value:,.2f}",
        ])
    add_styled_table(
        doc,
        ["Scenario Case", "Prob.", "5Y Rev CAGR", "FY30E EBITDA%", "Implied (USD)", "CAD Parity", "Weighted ($)"],
        scen_rows, bold_rows={1, 3}, font_size=7.8,
        source_note="Source: CNSWF Financial Model (Scenarios & Valuation Summary Tabs — verified across Case 1 Bear, Case 2 Base & Case 3 Bull) [ASSUMPTION]."
    )

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20: Valuation Football Field — Constellation Software Inc. (CNSWF USD per Share vs. Current $2,167.82 & Target $2,870.00).")

    # Comparable Companies Table (from recalculated Excel)
    add_sub_heading(doc, "Comparable Companies Peer Spread (USD Millions, Market Close 2026-11-27)")
    comp_rows = []
    for r in list(range(14, 23)) + [24, 25, 26, 27, 28, 30]:
        mc_v = ws_comp.cell(r, 3).value
        ev_v = ws_comp.cell(r, 4).value
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            str(ws_comp.cell(r, 2).value or ""),
            f"${mc_v:,.0f}" if isinstance(mc_v, (int, float)) else "—",
            f"${ev_v:,.0f}" if isinstance(ev_v, (int, float)) else "—",
            f"{ws_comp.cell(r, 6).value*100:.1f}%" if isinstance(ws_comp.cell(r, 6).value, (int, float)) else "NM",
            f"{ws_comp.cell(r, 9).value*100:.1f}%" if isinstance(ws_comp.cell(r, 9).value, (int, float)) else "NM",
            f"{ws_comp.cell(r, 11).value:.1f}x" if isinstance(ws_comp.cell(r, 11).value, (int, float)) else "NM",
            f"{ws_comp.cell(r, 12).value:.1f}x" if isinstance(ws_comp.cell(r, 12).value, (int, float)) else "NM",
            f"{ws_comp.cell(r, 13).value:.1f}x" if isinstance(ws_comp.cell(r, 13).value, (int, float)) else "NM",
        ])
    add_styled_table(
        doc,
        ["Company", "Ticker", "Mkt Cap", "EV ($M)", "Rev Gr%", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
        comp_rows, bold_rows={11, 14}, font_size=7.4, right_align_from=2,
        source_note="Source: yfinance 2026-11-27 close (CAD/USD 1.4245, SEK/USD 10.2076); CNSWF uses Economic MV-NCI EV ($54,360M) & LTM IFRS EBITDA ($3,620M)."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 11: RISK ASSESSMENT (FROM TASK 1) & APPENDICES
    # =========================================================================
    if "9. COMPREHENSIVE RISK ASSESSMENT" in md_sections:
        add_section_heading(doc, "11. INVESTMENT RISKS & THESIS MONITORING FRAMEWORK")
        render_md_lines(doc, md_sections["9. COMPREHENSIVE RISK ASSESSMENT"])

    # Appendix A: Data Sources & References
    add_section_heading(doc, "APPENDIX A: DATA SOURCES & PRIMARY REFERENCES")
    for src_item in [
        "Constellation Software Inc. Q3 2026 Unaudited Interim Financial Report & MD&A (Three and Nine Months Ended September 30, 2026; released November 6, 2026) — https://www.csisoftware.com/wp-content/uploads/2026/11/Q3-2026-Shareholder-Report.pdf",
        "Constellation Software Inc. FY2025 Audited Annual Financial Report & MD&A (Year Ended December 31, 2025; released March 9, 2026) — https://www.csisoftware.com/wp-content/uploads/2026/04/Q4-2025-Shareholder-Report.pdf",
        "Constellation Software Inc. FY2023 & FY2022 Audited Annual Financial Reports — https://www.csisoftware.com/wp-content/uploads/2026/04/Q4-2023-Shareholder-Report.pdf and Q4-2022-Shareholder-Report.pdf",
        "Constellation Software Inc. 2026 Management Information Circular (AGM May 15, 2026; dated March 28, 2026) — https://www.csisoftware.com/wp-content/uploads/2026/04/MIC-EN-2026.pdf",
        "Constellation Software Inc. Press Releases: Resignation of Mark Leonard & Appointment of Mark Miller (September 25, 2025) and Mark Leonard Board Transition & PEMS Advisor Role (March 27, 2026) — https://www.csisoftware.com/investor-relations/",
        "Topicus.com Inc. Q3 2026 MD&A (129,841,818 Topicus Coop Ordinary Units; November 5, 2026) and CEO Succession Announcement (September 14, 2026) — https://topicus.com/news",
        "Live Market Data, FX, US 10Y Treasury (^TNX = 4.936%) & Peer Financials: yfinance market close November 27, 2026 (CNSWF, CSU.TO, TOI.V, LMN.V, CAD=X 1.4245, SEK=X 10.2076, ROP, TYL, DSGX, SSNC, MANH, LIFCO-B.ST, INTU, OTEX, ENGH.TO).",
    ]:
        add_bullet_p(doc, src_item, glyph="▪", font_size=8.3, space_after=2.5)

    # Appendix B: Disclosures & Important Disclaimers
    add_section_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body_p(doc, "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE): This document is an internal institutional research draft prepared exclusively for review, verification, and sign-off by [ANALYST NAME — REVIEW REQUIRED]. It has NOT been approved for external distribution, publication, or solicitation, and does NOT constitute personalized investment advice, a recommendation to buy or sell any security, or an offer of financial services.", font_size=8.4)
    add_body_p(doc, "METHODOLOGY & ASSUMPTION DISCLOSURE: All historical financial data are sourced from Constellation Software Inc.'s publicly filed IFRS financial statements and MD&A on SEDAR+ and csisoftware.com, while market prices, exchange rates, Treasury yields, and peer multiples reflect closing values as of November 27, 2026 via yfinance. Forward financial projections (FY2026E–FY2030E), M&A deployment schedules, acquisition multiples, WACC inputs, and scenario probabilities represent explicit analyst estimates marked [ASSUMPTION] and are subject to substantial uncertainty. Non-IFRS measures (Adjusted EBITA, FCFA2S, Underlying FCFA2S, and Economic Market-Value NCI Enterprise Value) are explicitly labeled and reconciled to IFRS GAAP figures throughout this report and the accompanying Excel workbook.", font_size=8.4)
    add_body_p(doc, "RATING SYSTEM: Standardized 12-Month Expected Return Scale — BUY: >= +15.0% implied return; HOLD: -10.0% to +15.0% implied return; SELL: <= -10.0% implied return. Analyst Review Sign-Off: [ANALYST NAME — REVIEW REQUIRED] | Date: 2026-11-30.", font_size=8.4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional DOCX report -> {OUT_DOCX}")


if __name__ == "__main__":
    main()
