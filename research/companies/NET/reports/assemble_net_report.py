#!/usr/bin/env python3
"""
Cloudflare, Inc. (NYSE: NET) — Institutional Initiating Coverage Report Assembler (.docx)
Reads live recalculated figures from NET_Financial_Model_2026-11-30.xlsx (data_only=True),
incorporates Task 1 Research Document & Task 3 Valuation Analysis prose cleanly (zero raw markdown),
and embeds all 21 300-DPI PNG charts (<= 6.0" width) into an institutional 35-45 page Word document.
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

ROOT = Path("research/companies/NET")
MODEL_PATH = ROOT / "models/NET_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
REPORTS_DIR = ROOT / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
OUT_DOCX = REPORTS_DIR / "NET_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
HDR_HEX = "D9E1F2"
TOT_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
CRIMSON_HEX = "C00000"
BANNER_BG = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
CRIMSON_RGB = RGBColor(0xC0, 0x00, 0x00)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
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


def set_table_borders(table, border_color="CCCCCC") -> None:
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


def add_inline_formatted(p, text: str, base_size=9.5, base_color=DARK_RGB, base_bold=False, base_italic=False):
    """Parse **bold**, *italic*, and `code` cleanly so zero raw markdown tokens remain."""
    # Remove any stray backticks first (replace `text` with plain text)
    text = re.sub(r"`([^`]+)`", r"\1", text)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.italic = base_italic
        else:
            r = p.add_run(tok[1:-1])
            r.bold = base_bold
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
        r.bold = base_bold
        r.italic = base_italic


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title.upper())
        r.font.name = "Calibri"
        r.font.size = Pt(12.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.8)
        r.font.bold = True
        r.font.color.rgb = STEEL_RGB
    else:
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_para(doc: Document, text: str, space_after=4.5, size=9.4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted(p, text, base_size=size, base_color=DARK_RGB)
    return p


def add_bullet(doc: Document, text: str, marker: str = "• ", size=9.2, space_after=3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rm = p.add_run(marker)
    rm.font.name = "Calibri"
    rm.font.size = Pt(size)
    rm.font.bold = True
    rm.font.color.rgb = NAVY_RGB
    add_inline_formatted(p, text, base_size=size, base_color=DARK_RGB)
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None, font_size: float = 8.0,
                     right_align_from: int = 1, bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None, footnote: str | None = None):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(re.sub(r"[*`]", "", str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = TOT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            add_inline_formatted(p, str(val), base_size=font_size, base_color=DARK_RGB, base_bold=is_b)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(6)
        r = pf.add_run(footnote)
        r.font.name = "Calibri"
        r.font.size = Pt(7.6)
        r.font.italic = True
        r.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(caption)
    r.font.name = "Calibri"
    r.font.size = Pt(8.0)
    r.font.italic = True
    r.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str) -> dict[str, str]:
    """Split a markdown document by top-level ## headings into ordered sections."""
    sections = {}
    cur_key = "_preamble"
    buf = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            sections[cur_key] = "\n".join(buf).strip()
            cur_key = line[3:].strip()
            buf = []
        else:
            buf.append(line)
    sections[cur_key] = "\n".join(buf).strip()
    return sections


def render_md_block(doc: Document, md_body: str):
    """Render clean prose, ### subheadings, bullet lists, and markdown tables with zero raw markdown tokens."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        # Markdown table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            bold_r = {idx for idx, r in enumerate(trows) if any(k in r[0] for k in ("Total", "Blended", "Probability-Weighted", "Peer Median", "Cloudflare (NET)", "Implied Share Price", "Implied Enterprise", "Implied Equity", "Unlevered Free"))}
            hl_r = {idx for idx, r in enumerate(trows) if any(k in r[0] for k in ("Blended 12-Month", "Rounded 12-Month", "Probability-Weighted", "Cloudflare (NET)", "Implied Share Price"))}
            fsize = 7.4 if len(hdrs) >= 9 else (7.8 if len(hdrs) >= 6 else 8.2)
            add_styled_table(doc, hdrs, trows, font_size=fsize, right_align_from=1, bold_rows=bold_r, highlight_rows=hl_r)
            continue
        # Bullet or numbered list
        if re.match(r"^(\*|-)\s+", line):
            add_bullet(doc, re.sub(r"^(\*|-)\s+", "", line), marker="• ")
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", line)
        if m_num:
            add_bullet(doc, m_num.group(2), marker=m_num.group(1) + " ")
            i += 1
            continue
        # Plain paragraph (merge consecutive plain lines)
        p_lines = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt == "---" or nxt.startswith("#") or nxt.startswith("|") or re.match(r"^(\*|-|\d+\.)\s+", nxt):
                break
            p_lines.append(nxt)
            i += 1
        add_body_para(doc, " ".join(p_lines))


def add_page_number_footer(section):
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = fp.add_run("Cloudflare, Inc. (NYSE: NET) — Initiating Coverage (DRAFT — INTERNAL ANALYST REVIEW ONLY)  |  Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(7.8)
    r1.font.color.rgb = GREY_RGB
    fld = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    fp._p.append(fld)

    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  NYSE: NET  |  2026-11-30")
    rh.font.name = "Calibri"
    rh.font.size = Pt(7.5)
    rh.font.italic = True
    rh.font.color.rgb = GREY_RGB


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_p(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_px(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def assemble():
    # Read live recalculated Excel workbook (data_only=True) directly!
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_val = wb["Valuation Summary"]
    ws_dcf = wb["DCF"]
    ws_wacc = wb["WACC"]

    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    hl = snap["headline"]
    val = snap["valuation_summary"]

    res_md = (REPORTS_DIR / "NET_Research_Document_2026-11-30.md").read_text()
    val_md = (REPORTS_DIR / "NET_Valuation_Analysis_2026-11-30.md").read_text()
    res_sec = parse_md_sections(res_md)
    val_sec = parse_md_sections(val_md)

    doc = Document()
    # Set margins to 0.65" (text width = 7.20")
    for sec in doc.sections:
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        add_page_number_footer(sec)

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (Dense 1-Page Executive Cover)
    # ==========================================================================
    # Prominent Draft Warning Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = btbl.rows[0].cells[0]
    shade_cell(bcell, BANNER_BG)
    set_cell_margins(bcell, top=35, bottom=35, left=80, right=80)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(9.0)
    br.font.bold = True
    br.font.color.rgb = CRIMSON_RGB

    # Top Title & Rating Strip Table (2 Columns)
    htbl = doc.add_table(rows=1, cols=2)
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = htbl.rows[0].cells[0], htbl.rows[0].cells[1]
    c_left.width, c_right.width = Inches(4.85), Inches(2.35)
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, CRIMSON_HEX)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_right, top=70, bottom=70, left=80, right=100)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Cloudflare, Inc. (NYSE: NET)\n")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(17.0); rl2.font.bold = True; rl2.font.color.rgb = WHITE_RGB
    rl3 = pl.add_run("Elite Connectivity Cloud Compounder Priced Beyond Perfection; Initiate SELL\n")
    rl3.font.name = "Calibri"; rl3.font.size = Pt(9.5); rl3.font.italic = True; rl3.font.color.rgb = WHITE_RGB
    rl4 = pl.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]")
    rl4.font.name = "Calibri"; rl4.font.size = Pt(7.8); rl4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: SELL\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14.0); rr1.font.bold = True; rr1.font.color.rgb = WHITE_RGB
    rr2 = pr.add_run(f"12M Target Price: ${ws_val['C7'].value:,.2f}\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11.0); rr2.font.bold = True; rr2.font.color.rgb = WHITE_RGB
    rr3 = pr.add_run(f"Current Price: ${ws_val['C5'].value:,.2f}\n")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(9.5); rr3.font.color.rgb = WHITE_RGB
    rr4 = pr.add_run(f"Implied Return: {ws_val['C8'].value*100:+.1f}%")
    rr4.font.name = "Calibri"; rr4.font.size = Pt(10.0); rr4.font.bold = True; rr4.font.color.rgb = RGBColor(0xFF, 0xF2, 0xCC)

    # Compact Market & Valuation Snapshot Ribbon (2x4 Grid)
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(3)
    sp0.paragraph_format.space_after = Pt(1)
    snap_headers = ["Market & Capitalization", "Value", "Valuation & Multiples", "Value"]
    snap_rows = [
        ["52-Week Trading Range", f"${ws_dcf['C8'].value:,.2f} – ${ws_dcf['C9'].value:,.2f}", "EV / FY2026E Revenue", f"{ws_val['G10'].value:.1f}x"],
        ["Fully Diluted Shares (TSM) / Basic", f"{ws_val['G5'].value:,.2f}M / {ws_dcf['C10'].value:,.2f}M", "EV / NTM (FY27E) Rev (Peer Med)", f"{ws_val['H10'].value:.1f}x (10.1x)"],
        ["Market Cap (FD) / Enterprise Value", f"${ws_val['G6'].value/1000:,.2f}B / ${ws_val['G9'].value/1000:,.2f}B", "WACC / Term. g / Exit EBITDA", f"{ws_wacc['C27'].value*100:.2f}% / {ws_dcf['C20'].value*100:.2f}% / {ws_dcf['C21'].value:.0f}x"],
        ["Gross Debt (Q3 26) / Cash & STI", f"${ws_val['G7'].value:,.1f}M / ${ws_val['G8'].value:,.1f}M", "Bear / Base / Bull Blended Value", f"$67.65 / $135.37 / $199.06"],
    ]
    add_styled_table(doc, snap_headers, snap_rows, col_widths=[1.95, 1.65, 1.95, 1.65], font_size=7.9, right_align_from=1)

    # 4 Quantified Investment Thesis Bullets (■)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(2)
    p_th.paragraph_format.space_after = Pt(2)
    rth = p_th.add_run("INVESTMENT SUMMARY — GREAT COMPANY, EXTREME VALUATION DISCONNECT")
    rth.font.name = "Calibri"; rth.font.size = Pt(9.8); rth.font.bold = True; rth.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiate SELL ($135.00 PT, -54.5% downside):** Cloudflare's four-act Connectivity Cloud is executing superbly—Q3 2026 revenue accelerated to +39.2% YoY ($782.5M, >$3B annualized run-rate), DBNR reached 122%, Large Customers (>$100K) crossed 5,006 (75% of revenue), and active Workers developers surpassed 10M. Yet at $296.79/share ($109.52B EV), the stock trades at 28.2x NTM Revenue (2.8x the 10.1x peer median) and implicitly discounts $20.68B in FY2030E revenue (57.0% 5Y CAGR) and $6.20B in FY30E GAAP EBITDA (3.0x Base).",
        "**Gross Margin Compression & Real Cost of ~20% SBC Limit Intrinsic Cash Flow:** GAAP gross margin compressed 610 bps from 77.3% (FY24A) to 71.2% (Q3 26A) on edge GPU depreciation and Workers traffic mix. Meanwhile, SBC totaled $565.4M LTM (20.7% of revenue), keeping GAAP EBIT deeply negative (-$207.2M FY25A; -$384.9M LTM incl. $161.7M May 2026 RIF). Keeping SBC strictly expensed in DCF yields $29.11/sh (Perpetuity, g=3.25%, WACC=11.50%) and $102.28/sh (30.0x FY30E GAAP EBITDA).",
        "**Generous Relative Multiple Still Implies Steep Downside:** Even granting NET an 18.0x EV/NTM Revenue multiple (matching Palo Alto Networks' premium and +78% above the 10.1x peer median) yields $190.42/share (-35.8% downside), while Datadog grows 35.2% with 79.6% gross margin and 24.9% FCF margin at just 10.1x. Even our Bull Case ($199.06/sh; 31.1% 5Y CAGR, 26% FY30E GAAP EBIT) sits 32.9% below today's price.",
        "**Fortress Balance Sheet & Clean Convertible Treatment, But Governance Overhang:** Q3 2026 net cash stands at $686.8M ($5.13B cash/AFS vs. $4.44B carrying / $4.50B face 0% 2030 & 2031 Notes, with Capped Calls hedging dilution up to $469.73 and $854.12). However, co-founders control 52.4% of voting power, further entrenched by June 2026 stockholder approval of a non-voting Class C Split.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, marker="■ ", size=8.0, space_after=1.6)

    # Embed Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: Cloudflare (NYSE: NET) 2-Year Share Price vs. $135.00 Target Price & Relative Indexing (Source: Yahoo Finance, 2026-11-27).",
              width_in=5.05)

    # Compact Financial Summary Table on Page 1 (Pulled live from Excel data_only=True!)
    p1_cols = [3, 4, 5, 7, 8, 9, 11]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY30E
    p1_hdr = ["Financial Summary ($M, except EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT, $M)"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["Non-GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(40, c).value) for c in p1_cols],
        ["GAAP / Non-GAAP Diluted EPS"] + [f"{fmt_px(ws_is.cell(30, c).value)} / {fmt_px(ws_is.cell(42, c).value)}" for c in p1_cols],
        ["Company-Defined FCF ($M / %)"] + [f"{fmt_m(ws_cf.cell(37, c).value)} ({fmt_p(ws_cf.cell(38, c).value)})" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdr, p1_rows, font_size=7.1, right_align_from=1, bold_rows={0, 3, 6},
                     footnote="Source: Cloudflare FY24/FY25 Form 10-K, Q3 2026 Form 10-Q; FY26E–FY30E Equity Research Model [ASSUMPTION].")

    doc.add_page_break()

    # ==========================================================================
    # BODY SECTIONS (Task 1 Company 101 Verbatim + Task 2/3 Deep Financials & Valuation + All 21 Charts)
    # ==========================================================================
    add_section_heading(doc, "1. Investment Thesis, Valuation Disconnect & Catalyst Roadmap", level=1)
    render_md_block(doc, res_sec.get("Executive Summary", ""))
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 20: Multi-Methodology Valuation Football Field Showing $135.00 Blended Target vs. $296.79 Market Close.")

    add_section_heading(doc, "2. Company Overview & Business Model", level=1)
    render_md_block(doc, res_sec.get("1. Company Overview", ""))
    add_chart(doc, "chart_03_revenue_by_customer_tier_stacked_area.png",
              "Figure 3: Revenue Mix by Customer Tier — Large Enterprise (>$100K AR) Expansion to 82% by FY2030E.")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Geographic Revenue Disaggregation (United States, EMEA, APAC, Other; FY2022A–FY2030E).")

    add_section_heading(doc, "3. Company History & 2025–2026 Strategic Inflection", level=1)
    render_md_block(doc, res_sec.get("2. Company History & Strategic Evolution", ""))

    add_section_heading(doc, "4. Management Team & Corporate Governance", level=1)
    render_md_block(doc, res_sec.get("3. Management Team & Corporate Governance", ""))

    add_section_heading(doc, "5. Products & Services — The 4-Act Connectivity Cloud", level=1)
    render_md_block(doc, res_sec.get("4. Products & Services (The 4-Act Connectivity Cloud)", ""))

    add_section_heading(doc, "6. Customers, Cohort Economics & Go-to-Market Strategy", level=1)
    render_md_block(doc, res_sec.get("5. Customers & Go-to-Market Strategy", ""))
    add_chart(doc, "chart_05_large_customers_dbnr.png",
              "Figure 5: Large Customer (> $100K AR) Count & Dollar-Based Net Retention Rate (DBNR) Re-Acceleration.")
    add_chart(doc, "chart_06_rpo_crpo_growth.png",
              "Figure 6: Contractual Backlog — Remaining Performance Obligations (RPO) & Current RPO Trajectory.")

    add_section_heading(doc, "7. Industry Overview, Competitive Landscape & Market Opportunity (TAM)", level=1)
    render_md_block(doc, res_sec.get("6. Industry Overview", ""))
    add_section_heading(doc, "Competitive Landscape & Peer Positioning", level=2)
    render_md_block(doc, res_sec.get("7. Competitive Landscape", ""))
    add_section_heading(doc, "Total Addressable Market (TAM) & Penetration Assessment", level=2)
    render_md_block(doc, res_sec.get("8. Market Opportunity (TAM)", ""))

    doc.add_page_break()
    # ==========================================================================
    # SECTION 8: FINANCIAL ANALYSIS & INTEGRATED 3-STATEMENT MODEL (LIVE EXCEL TABLES)
    # ==========================================================================
    add_section_heading(doc, "8. Financial Analysis & 3-Statement Projections (FY2022A–FY2030E)", level=1)
    add_body_para(
        doc,
        "Our integrated 9-tab financial model (NET_Financial_Model_2026-11-30.xlsx) projects Cloudflare across five explicit forecast years (FY2026E–FY2030E) anchored on audited FY2022A–FY2025A actuals, Q3 2026 Form 10-Q actuals (LTM Q3 2026A), and management's Q4/FY2026 financial outlook. All forward assumptions are tagged [ASSUMPTION], Stock-Based Compensation (SBC) is kept strictly expensed in GAAP profitability and DCF Unlevered Free Cash Flow, and Balance Sheet checks equal 0.00 across Bear, Base, and Bull scenarios."
    )
    add_chart(doc, "chart_02_revenue_trajectory_growth.png",
              "Figure 2: Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E Base Case [ASSUMPTION]).")

    # Table 8A: Full Income Statement (Pulled live from Excel!)
    add_section_heading(doc, "8.1 Consolidated Income Statement & Non-GAAP Reconciliation", level=2)
    full_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdr = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value.replace("FY20", "FY").replace("LTM Q3 26A", "LTM Q3") for c in full_cols]
    is_row_specs = [
        (6, "Revenue", fmt_m), (7, "  YoY Growth %", fmt_p), (8, "Cost of Revenue", fmt_m),
        (9, "GAAP Gross Profit", fmt_m), (10, "  GAAP Gross Margin %", fmt_p),
        (11, "Sales & Marketing", fmt_m), (12, "Research & Development", fmt_m),
        (13, "General & Administrative", fmt_m), (14, "Restructuring & Other Charges", fmt_m),
        (16, "GAAP Operating Income (EBIT)", fmt_m), (17, "  GAAP Operating Margin %", fmt_p),
        (22, "Total Non-Operating Income, Net", fmt_m), (24, "Provision for Income Taxes", fmt_m),
        (25, "GAAP Net Income (Loss)", fmt_m), (30, "GAAP Diluted EPS ($/sh)", fmt_px),
        (33, "Memo: Depreciation & Amortization", fmt_m), (34, "Memo: GAAP EBITDA (SBC Expensed)", fmt_m),
        (36, "Memo: Stock-Based Comp (Embedded)", fmt_m), (37, "  SBC % of Revenue", fmt_p),
        (39, "Non-GAAP Operating Income", fmt_m), (40, "  Non-GAAP Operating Margin %", fmt_p),
        (42, "Non-GAAP Diluted EPS ($/sh)", fmt_px),
    ]
    is_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in full_cols] for r, lbl, fn in is_row_specs]
    add_styled_table(doc, is_hdr, is_rows, font_size=6.8, right_align_from=1,
                     bold_rows={0, 3, 9, 13, 16, 19}, highlight_rows={9, 19},
                     footnote="Source: SEC Forms 10-K/10-Q (FY22A–LTM Q3 26A); Equity Research Model [ASSUMPTION] (FY26E–FY30E). SBC & D&A embedded in GAAP functional lines.")

    add_chart(doc, "chart_07_gross_margin_compression_recovery.png",
              "Figure 7: GAAP Gross Margin Compression from GPU/Workers Mix Shift & Modeled Recovery Path.")
    add_chart(doc, "chart_08_opex_leverage_breakdown.png",
              "Figure 8: GAAP Operating Expense Ratios Highlighting Post-May 2026 RIF Leverage.")
    add_chart(doc, "chart_09_gaap_vs_nongaap_ebit_bridge.png",
              "Figure 9: GAAP vs. Non-GAAP Operating Margin Chasm & SBC Trajectory (FY2022A–FY2030E).")
    add_chart(doc, "chart_10_sbc_dilution_analysis.png",
              "Figure 10: Stock-Based Compensation Expense ($M) vs. GAAP Operating Income ($M).")

    # Table 8B: Cash Flow Statement & Capital Intensity (Pulled live from Excel!)
    add_section_heading(doc, "8.2 Cash Flow Statement, Network CapEx & Free Cash Flow Quality", level=2)
    cf_hdr = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value.replace("FY20", "FY").replace("LTM Q3 26A", "LTM Q3") for c in full_cols]
    cf_row_specs = [
        (6, "GAAP Net Income (Loss)", fmt_m), (7, "Depreciation & Amortization", fmt_m),
        (8, "Stock-Based Compensation", fmt_m), (14, "Change in Deferred Revenue", fmt_m),
        (16, "Operating Cash Flow (CFO)", fmt_m), (18, "PP&E Capital Expenditures", fmt_m),
        (19, "Capitalized Internal-Use Software", fmt_m), (20, "Acquisitions, Net of Cash", fmt_m),
        (22, "Cash Flow from Investing (CFI)", fmt_m), (24, "Convertible Notes Iss./(Repay.), Net", fmt_m),
        (25, "Capped Calls Sett./(Purch.), Net", fmt_m), (28, "Cash Flow from Financing (CFF)", fmt_m),
        (31, "Ending Cash & Restricted Cash", fmt_m), (35, "GAAP Free Cash Flow (CFO - PP&E)", fmt_m),
        (37, "Company-Defined FCF", fmt_m), (38, "  Company FCF Margin %", fmt_p),
    ]
    cf_rows = [[lbl] + [fn(ws_cf.cell(r, c).value) for c in full_cols] for r, lbl, fn in cf_row_specs]
    add_styled_table(doc, cf_hdr, cf_rows, font_size=6.8, right_align_from=1,
                     bold_rows={4, 8, 11, 12, 13, 14}, highlight_rows={4, 14},
                     footnote="Source: SEC Forms 10-K/10-Q; Equity Research Model [ASSUMPTION]. Company-Defined FCF deducts both PP&E CapEx & Capitalized Software.")

    add_chart(doc, "chart_11_cfo_capex_fcf.png",
              "Figure 11: Operating Cash Flow, Total CapEx & Company-Defined Free Cash Flow Trajectory.")
    add_chart(doc, "chart_12_capex_intensity_breakdown.png",
              "Figure 12: Edge Server/GPU CapEx & Capitalized Internal-Use Software Intensity (% of Revenue).")

    # Table 8C: Consolidated Balance Sheet & Convertible Debt Schedule (Pulled live from Excel!)
    add_section_heading(doc, "8.3 Consolidated Balance Sheet, Liquidity & Convertible Senior Notes", level=2)
    bs_hdr = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value.replace("FY20", "FY") for c in full_cols]
    bs_row_specs = [
        (6, "Cash and Cash Equivalents", fmt_m), (7, "Available-for-Sale Securities", fmt_m),
        (8, "Accounts Receivable, Net", fmt_m), (12, "Total Current Assets", fmt_m),
        (13, "Property & Equipment, Net", fmt_m), (14, "Goodwill", fmt_m),
        (15, "Acquired Intangible Assets, Net", fmt_m), (17, "Deferred Contract Acq. Costs", fmt_m),
        (21, "TOTAL ASSETS", fmt_m), (27, "Deferred Revenue, Current", fmt_m),
        (28, "Current Portion Conv. Notes, Net", fmt_m), (29, "Total Current Liabilities", fmt_m),
        (30, "Long-Term Convertible Notes, Net", fmt_m), (35, "TOTAL LIABILITIES", fmt_m),
        (38, "Additional Paid-In Capital", fmt_m), (39, "Accumulated Deficit", fmt_m),
        (41, "TOTAL STOCKHOLDERS' EQUITY", fmt_m), (43, "Balance Sheet Check (= 0.0)", fmt_m),
        (46, "Memo: Unrestricted Cash & STI", fmt_m), (47, "Memo: Gross Debt (Carrying)", fmt_m),
        (49, "Memo: Net Debt / (Net Cash)", fmt_m),
    ]
    bs_rows = [[lbl] + [fn(ws_bs.cell(r, c).value) for c in full_cols] for r, lbl, fn in bs_row_specs]
    add_styled_table(doc, bs_hdr, bs_rows, font_size=6.8, right_align_from=1,
                     bold_rows={3, 8, 11, 13, 16, 17, 20}, highlight_rows={8, 16, 20},
                     footnote="Source: SEC Forms 10-K/10-Q (FY22A–Q3 26A); Equity Research Model [ASSUMPTION] (FY26E–FY30E). Balance Sheet Check = 0.00 all periods.")

    add_chart(doc, "chart_13_balance_sheet_liquidity_debt.png",
              "Figure 13: Q3 2026 Liquidity Position ($5.13B Cash/STI) & 0% Convertible Senior Notes Maturity Wall.")

    # ==========================================================================
    # SECTION 9: SCENARIO ANALYSIS (Bear / Base / Bull)
    # ==========================================================================
    add_section_heading(doc, "9. Scenario Analysis — Bear, Base & Bull Cases", level=1)
    add_body_para(
        doc,
        "Our model operates from a single workbook-wide scenario control (Scenarios!C4: 1=Bear, 2=Base, 3=Bull) that dynamically updates all 3 financial statements, DCF Unlevered Free Cash Flow, and valuation bridges. Across all three scenarios, Balance Sheet checks and Cash Tie-Outs equal exactly 0.00."
    )
    add_chart(doc, "chart_14_scenario_revenue_paths.png",
              "Figure 14: Bear, Base & Bull 5-Year Revenue Trajectories (FY2025A–FY2030E).")
    add_chart(doc, "chart_15_scenario_gaap_ebit_margins.png",
              "Figure 15: Bear, Base & Bull GAAP Operating Margin Trajectories (SBC Strictly Expensed).")

    # ==========================================================================
    # SECTION 10: MULTI-METHODOLOGY VALUATION, WACC, DCF, COMPS & REVERSE DCF
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "10. Multi-Methodology Valuation Analysis & Recommendation", level=1)
    for sec_key in [
        "1. Executive Valuation Summary & Recommendation",
        "3. Capital Structure, Convertible Senior Notes & Diluted Share Audit",
        "4. WACC Build (Gross-Capitalization Weights `E + D + P`)",
        "5. Intrinsic Valuation: Discounted Cash Flow (DCF) Analysis",
    ]:
        if sec_key in val_sec:
            clean_title = re.sub(r"^\d+\.\s+", "", sec_key).replace("`", "")
            add_section_heading(doc, clean_title, level=2)
            render_md_block(doc, val_sec[sec_key])

    add_chart(doc, "chart_18_dcf_ufcf_waterfall.png",
              "Figure 18: Intrinsic DCF Valuation Bridges — Perpetuity Growth ($29.11) vs. Exit Multiple ($102.28).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19: Dual 5x5 Live-Formula DCF Sensitivity Heatmaps (WACC x Terminal g & WACC x Exit EBITDA Multiple).")

    if "6. Relative Valuation: Comparable Company Analysis" in val_sec:
        add_section_heading(doc, "Relative Valuation: Comparable Company Analysis", level=2)
        render_md_block(doc, val_sec["6. Relative Valuation: Comparable Company Analysis"])
    add_chart(doc, "chart_16_peer_ev_ntm_revenue.png",
              "Figure 16: EV / NTM Revenue Peer Comparison — NET (28.2x) vs. 9 Cybersecurity & Cloud Peers (10.1x Median).")
    add_chart(doc, "chart_17_peer_rule_of_40_scatter.png",
              "Figure 17: EV / NTM Revenue vs. Rule of 40 Scatter Confirming Cloudflare's Extreme Valuation Outlier Status.")

    if "7. Blended Target Price, Scenario Analysis & Reverse DCF" in val_sec:
        add_section_heading(doc, "Blended Target Price, Scenario Cross-Check & Reverse DCF", level=2)
        render_md_block(doc, val_sec["7. Blended Target Price, Scenario Analysis & Reverse DCF"])
    add_chart(doc, "chart_19_reverse_dcf_gap.png",
              "Figure 21: Reverse DCF Expectations Gap — Model Cases vs. Market-Implied FY2030E Revenue ($20.7B) & GAAP EBITDA ($6.2B).")

    if "8. Catalysts & Key Risks to Our SELL Rating" in val_sec:
        add_section_heading(doc, "Upcoming Catalysts & Upside Risks to Our SELL Rating", level=2)
        render_md_block(doc, val_sec["8. Catalysts & Key Risks to Our SELL Rating"])

    # ==========================================================================
    # SECTION 11: COMPREHENSIVE RISK ASSESSMENT
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "11. Comprehensive Risk Assessment", level=1)
    render_md_block(doc, res_sec.get("9. Risk Assessment", ""))

    # ==========================================================================
    # APPENDIX A: DATA SOURCES & PRIMARY CITATIONS
    # ==========================================================================
    add_section_heading(doc, "Appendix A: Data Sources & Primary Citations", level=1)
    render_md_block(doc, res_sec.get("10. Data Sources & Primary Citations", ""))

    # ==========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**DRAFT STATUS — NOT FOR EXTERNAL DISTRIBUTION:** This document is an internal equity research draft prepared exclusively for human analyst review (`[ANALYST NAME — REVIEW REQUIRED]`) and has NOT been approved for external publication, client distribution, or trading execution.",
        "**NOT INVESTMENT ADVICE:** Nothing in this report constitutes personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security (including Cloudflare, Inc., NYSE: NET). All investment decisions carry risk of capital loss.",
        "**METHODOLOGY & RATING SCALE:** Standardized 12-month total return thresholds applied consistently across this report and companion financial model: **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), and **SELL** (`<= -10.0%`). All forward estimates and projections are explicitly tagged `[ASSUMPTION]` and derived from live Excel formulas in `NET_Financial_Model_2026-11-30.xlsx`.",
        "**GAAP vs. NON-GAAP & SBC POLICY:** Historical GAAP financial figures are reconciled directly to SEC EDGAR filings (CIK `0001477333`). Stock-Based Compensation (SBC) is treated strictly as a real economic operating expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow (never added back to DCF UFCF), while management Non-GAAP metrics are presented separately and reconciled explicitly.",
        "**DATA INTEGRITY & CONFLICTS:** Quantitative historical figures and market prices (as of November 27, 2026 close) have been verified via deterministic automated validation (`scripts/verify_coverage.py`) against SEC EDGAR XBRL and Yahoo Finance feeds. No analyst or contributor holds a personal investment banking relationship with the subject issuer.",
    ]
    for d in disclaimers:
        add_bullet(doc, d, marker="▪ ", size=8.3, space_after=3.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    assemble()
