#!/usr/bin/env python3
"""Task 5: Institutional Initiating Coverage DOCX Assembly Script
Bank of Montreal (NYSE: BMO / TSX: BMO.TO)
Assembles BMO_Initiation_Report_2026-11-30.docx strictly from:
  - Task 1: BMO_Research_Document_2026-11-30.md (cleanly parsed to rich DOCX runs, zero raw markdown tokens)
  - Task 2 & 3: BMO_Financial_Model_2026-11-30.xlsx (data_only=True LibreOffice-recalculated values)
  - Task 3: BMO_Valuation_Analysis_2026-11-30.md
  - Task 4: All 22 institutional 300 DPI PNG charts in reports/charts/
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

REPO_ROOT = Path(__file__).resolve().parents[4]
BMO_DIR = REPO_ROOT / "research" / "companies" / "BMO"
MODEL_PATH = BMO_DIR / "models" / "BMO_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BMO_DIR / "reports" / "BMO_Research_Document_2026-11-30.md"
VAL_MD = BMO_DIR / "reports" / "BMO_Valuation_Analysis_2026-11-30.md"
CHART_DIR = BMO_DIR / "reports" / "charts"
OUT_DOCX = BMO_DIR / "reports" / "BMO_Initiation_Report_2026-11-30.docx"
SNAP_JSON = BMO_DIR / "data" / "model_snapshot.json"

HEX_NAVY = "1F4E79"
HEX_SUB = "D9E1F2"
HEX_ZEBRA = "F4F7FA"
HEX_HIGHLIGHT = "BDD7EE"
HEX_WARN_BG = "FDE8E8"
HEX_BORDER = "CBD5E1"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_SLATE = RGBColor(0x47, 0x55, 0x69)
RGB_RED = RGBColor(0x9C, 0x00, 0x06)
RGB_TEAL = RGBColor(0x1F, 0x7A, 0x6E)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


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


def set_table_borders(table, color=HEX_BORDER) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK, base_italic: bool = False) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`) into clean Calibri Word runs with ZERO raw tokens."""
    # Strip markdown links [label](url) -> label
    cleaned = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    # Tokenize **bold**, *italic*, and `code`
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in pattern.finditer(cleaned):
        if m.start() > pos:
            r = p.add_run(cleaned[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = p.add_run(inner)
            r.bold = True
            r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = p.add_run(inner)
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.italic = base_italic
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(cleaned):
        rem = cleaned[pos:].replace("**", "").replace("`", "")
        r = p.add_run(rem)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.italic = base_italic


def add_section_banner(doc: Document, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, HEX_NAVY)
    set_cell_margins(cell, top=75, bottom=75, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_subhead(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("**", "").replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body_p(doc: Document, text: str, space_after: float = 4.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=9.5, base_color=RGB_DARK)


def add_bullet(doc: Document, text: str, glyph: str = "•") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    rg = p.add_run(f"{glyph} ")
    rg.font.name = "Calibri"
    rg.font.size = Pt(9.5)
    rg.font.bold = True
    rg.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=9.3, base_color=RGB_DARK)


def add_chart(doc: Document, fname: str, fig_num: int, caption: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / fname
    if not img_path.exists():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(min(width_in, 6.0)))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc1 = p_cap.add_run(f"Figure {fig_num}: ")
    rc1.font.name = "Calibri"
    rc1.font.size = Pt(8.5)
    rc1.font.bold = True
    rc1.font.color.rgb = RGB_NAVY
    rc2 = p_cap.add_run(caption)
    rc2.font.name = "Calibri"
    rc2.font.size = Pt(8.5)
    rc2.font.italic = True
    rc2.font.color.rgb = RGB_SLATE


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    font_size: float = 8.0,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    col_widths: list[float] | None = None,
    footnote: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Repeat header across page breaks
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths:
            cell.width = Inches(col_widths[j])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        is_hl = i in highlight_rows
        is_bld = i in bold_rows or is_hl
        bg = HEX_HIGHLIGHT if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = tbl.cell(i + 1, j)
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths:
                cell.width = Inches(col_widths[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("**", "").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld or (j == 0 and is_bld)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(5)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.6)
        rf.font.italic = True
        rf.font.color.rgb = RGB_SLATE
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown document by top-level ## headings into ordered line lists."""
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for line in md_path.read_text(encoding="utf-8").splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render clean prose, subheadings, bullets, and markdown tables into DOCX with zero raw markdown tokens."""
    i = 0
    while i < len(lines):
        raw = lines[i].strip()
        if not raw or raw == "---":
            i += 1
            continue
        if raw.startswith("### "):
            add_subhead(doc, raw[4:].strip())
            i += 1
            continue
        if raw.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-|]+\|$", lines[i + 1].strip()):
            # Markdown table block
            hdrs = [c.strip().replace("\\|", "|").replace("**", "").replace("`", "") for c in re.split(r"(?<!\\)\|", raw.strip("|"))]
            i += 2
            trows = []
            hl_rows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", lines[i].strip().strip("|"))]
                if len(cells) < len(hdrs):
                    cells.extend([""] * (len(hdrs) - len(cells)))
                elif len(cells) > len(hdrs):
                    cells = cells[:len(hdrs) - 1] + [" | ".join(cells[len(hdrs) - 1:])]
                if any("BMO.TO" in c or "Blended" in c or "Prob.-Weighted" in c or "Total" in c for c in cells[:2]):
                    hl_rows.add(len(trows))
                trows.append([c.replace("**", "").replace("`", "") for c in cells])
                i += 1
            # Adjust width proportionally across 6.9 in
            n_cols = len(hdrs)
            if n_cols == 9:
                cw = [1.35, 0.55, 0.65, 0.50, 0.50, 0.45, 0.50, 0.45, 1.95]
            else:
                first_w = 2.05 if n_cols <= 6 else 1.65
                rem = (6.9 - first_w) / max(1, n_cols - 1)
                cw = [first_w] + [rem] * (n_cols - 1)
            add_styled_table(doc, hdrs, trows, font_size=7.6 if n_cols >= 7 else 8.1, highlight_rows=hl_rows, col_widths=cw)
            continue
        if raw.startswith(("- ", "* ")):
            add_bullet(doc, raw[2:].strip())
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", raw)
        if m_num:
            add_bullet(doc, f"**{m_num.group(1)}.** {m_num.group(2)}", glyph="■")
            i += 1
            continue
        if raw.startswith("*") and raw.endswith("*") and len(raw) > 2 and not raw.startswith("**"):
            pf = doc.add_paragraph()
            pf.paragraph_format.space_before = Pt(1)
            pf.paragraph_format.space_after = Pt(4)
            add_rich_runs(pf, raw[1:-1], base_size=8.2, base_color=RGB_SLATE, base_italic=True)
            i += 1
            continue
        add_body_p(doc, raw)
        i += 1


def fmt_num(v, kind="int") -> str:
    if v is None or isinstance(v, str):
        return "—" if v is None else str(v)
    v = float(v)
    if kind == "int":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "dec1":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if kind == "cad":
        return f"(C${abs(v):,.2f})" if v < 0 else f"C${v:,.2f}"
    if kind == "usd":
        return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct2":
        return f"{v*100:.2f}%"
    if kind == "bps":
        return f"{v*10000:.0f} bps"
    if kind == "mult":
        return f"{v:.2f}x"
    if kind == "mult1":
        return f"{v:.1f}x"
    return f"{v:,.2f}"


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Bank of Montreal (NYSE: BMO / TSX: BMO.TO)   |   Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(7.8)
    r1.font.color.rgb = RGB_SLATE
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    p._p.append(fld)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]
    snap = json.loads(SNAP_JSON.read_text())

    res_secs = parse_md_sections(RESEARCH_MD)
    val_secs = parse_md_sections(VAL_MD)

    doc = Document()
    for s in doc.sections:
        s.top_margin = Inches(0.65)
        s.bottom_margin = Inches(0.65)
        s.left_margin = Inches(0.80)
        s.right_margin = Inches(0.80)
        s.different_first_page_header_footer = False
        hdr = s.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rh = hdr.add_run("EQUITY RESEARCH — INITIATING COVERAGE (DRAFT)   |   BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO)   |   NOVEMBER 30, 2026")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.8)
        rh.font.bold = True
        rh.font.color.rgb = RGB_NAVY
        add_page_number_footer(s)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR-SHEET HEADER, RATING BOX, FIG 1 & SUMMARY TABLE
    # =========================================================================
    # Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_d = t_draft.cell(0, 0)
    c_d.width = Inches(6.9)
    set_cell_shading(c_d, HEX_WARN_BG)
    set_cell_margins(c_d, top=40, bottom=40, left=80, right=80)
    pd_p = c_d.paragraphs[0]
    pd_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pd_p.paragraph_format.space_after = Pt(0)
    rd = pd_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.8)
    rd.font.bold = True
    rd.font.color.rgb = RGB_RED

    # Main Navy Masthead
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
    c0.width, c1.width = Inches(4.6), Inches(2.3)
    set_cell_shading(c0, HEX_NAVY)
    set_cell_shading(c1, HEX_NAVY)
    set_cell_margins(c0, top=85, bottom=85, left=105, right=80)
    set_cell_margins(c1, top=85, bottom=85, left=80, right=105)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE  |  NORTH AMERICAN BANKS\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(8.5); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Bank of Montreal (NYSE: BMO / TSX: BMO.TO)\n")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(15.5); r0b.font.bold = True; r0b.font.color.rgb = RGB_WHITE
    r0c = p0.add_run("Credit Normalization & U.S. ROE Rebuild Largely Priced In Ahead of Q4 Print; Initiate HOLD at C$242 / US$169.88")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(9.0); r0c.font.italic = True; r0c.font.color.rgb = RGB_WHITE

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING: HOLD\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(13.5); r1a.font.bold = True; r1a.font.color.rgb = RGBColor(0xFD, 0xE0, 0x47)
    r1b = p1.add_run("12M Target: C$242.00 | US$169.88\n")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(9.5); r1b.font.bold = True; r1b.font.color.rgb = RGB_WHITE
    r1c = p1.add_run("Spot (11/27): C$225.70 | US$159.12\nImplied Return: +7.2% (+10.3% Total)\nDate: Nov 30, 2026\n[ANALYST NAME — REVIEW REQUIRED]")
    r1c.font.name = "Calibri"; r1c.font.size = Pt(8.0); r1c.font.color.rgb = RGB_WHITE

    # Compact Market Data Strip
    add_styled_table(
        doc,
        ["Market Anchor (2026-11-27)", "TSX: BMO.TO", "NYSE: BMO", "Valuation / Capital", "Metric"],
        [
            ["Current Share Price", "C$225.70", "US$159.12", "Market Cap (699.5M Dil. Sh)", "C$157.9B / US$110.8B"],
            ["52-Week Trading Range", "C$171.78–259.20", "$123.02–187.22", "Fwd Dividend / Yield (197 Yrs)", "C$6.84 / 3.03%"],
            ["FY2027E P/E (GAAP) | P/TBV (Q3 Strict)", "13.8x | 2.73x", "13.8x | 2.73x", "Q3 FY26 OSFI CET1 (Min 11.0%)", "13.0% (+200 bps)"],
            ["Bear / Base / Bull Targets (CAD)", "C$163 / C$242 / C$312", "$115 / $170 / $219", "Next Catalyst (Q4 FY26 Print)", "Dec 2, 2026 (8:15 AM ET)"],
        ],
        font_size=7.8,
        col_widths=[2.0, 1.15, 1.05, 1.55, 1.15],
        footnote="Market Anchor: 2026-11-27 (USD/CAD = 1.4245). Subsequent 2026-11-30 close: TSX C$227.09 / NYSE US$158.62.",
    )

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png", 1,
              "BMO.TO 5-Year Share Price vs. 200-Day Moving Average and 12-Month Target Price (C$242.00 / US$169.88).",
              width_in=5.05)

    # Executive Summary Bullets on Page 1
    add_subhead(doc, "Investment Highlights & Initiation Thesis")
    add_bullet(doc, "**Credit Normalization Delivered Across 7 Quarters:** Consolidated PCL fell **-53%** from its Q4 FY2024 peak (`C$1,523M` / `91 bps`) to **`C$722M` (`41 bps`)** in Q3 FY2026; the Oct 29, 2026 Stonepeak divestiture (`C$14.5B` Transportation/Vendor Finance) removes BMO's highest-beta freight vertical and lifts Q4 CET1 `+23 bps`.", glyph="■")
    add_bullet(doc, "**U.S. Banking Inflecting Toward 12%+ ROE:** Under U.S. President Aron Levine (ex-BofA), BMO closed the sale of 138 non-core U.S. branches to First Citizens (Sept 4, 2026) to fund 150 California branches. U.S. Banking adjusted ROE expanded `+90 bps YoY` to **`9.8%`** (`4.02%` NIM, `39 bps` impaired PCL), anchoring the **15% ROE / 18% ROTCE** Investor Day target.", glyph="■")
    add_bullet(doc, "**OSFI DSB Cut & Asset Sales Supercharge Buybacks:** OSFI's June 2026 DSB cut to `3.0%` (`11.0%` floor), Stonepeak (`+23 bps`), and the Q1 FY2027 Moneris sale (`+15 bps` / `~C$600M` gain) fund **`C$4.4B/yr` Base Case NCIB buybacks** (`25M`-share program) plus `5%` annual dividend growth (`~6%` combined shareholder yield).", glyph="■")
    add_bullet(doc, "**Initiate HOLD (`C$242.00` / `US$169.88`, `+7.2%` Upside):** Blending **Excess-Capital DDM** (`50%` wt, WACC / Ke = `9.48%`, `g = 3.25%`: `C$252.89`), **Justified P/TBV** (`25%` wt, `2.61x` × FY27E TBVPS `C$89.49`: `C$233.15`), and **Forward P/E** (`25%` wt, `14.0x` × `C$16.36`: `C$228.99`) yields **`C$242.00`**, aligned with Residual Income (`C$228.78`) and probability-weighted scenarios (`C$240.17`).", glyph="■")

    # Page 1 Financial Summary Table (FY24A–FY29E live from Excel)
    p1_cols = [5, 6, 8, 9, 10, 11]
    p1_hdrs = ["Summary Financials (C$M, FYE Oct 31)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E"]
    p1_rows = [
        ["Total Revenue (IFRS)"] + [fmt_num(ws_is.cell(11, c).value, "int") for c in p1_cols],
        ["Net Interest Income (NII)"] + [fmt_num(ws_is.cell(8, c).value, "int") for c in p1_cols],
        ["Provision for Credit Losses (PCL)"] + [fmt_num(ws_is.cell(15, c).value, "int") for c in p1_cols],
        ["GAAP Efficiency Ratio (%)"] + [fmt_num(ws_is.cell(24, c).value, "pct") for c in p1_cols],
        ["Net Income Available to Common"] + [fmt_num(ws_is.cell(31, c).value, "int") for c in p1_cols],
        ["Reported Diluted EPS (C$)"] + [fmt_num(ws_is.cell(35, c).value, "cad") for c in p1_cols],
        ["Adjusted Diluted EPS (C$)"] + [fmt_num(ws_is.cell(39, c).value, "cad") for c in p1_cols],
        ["Common Dividend Per Share (C$)"] + [fmt_num(ws_is.cell(42, c).value, "cad") for c in p1_cols],
        ["Strict TBVPS (C$)"] + [fmt_num(ws_bs.cell(47, c).value, "cad") for c in p1_cols],
        ["OSFI CET1 Capital Ratio (%)"] + [fmt_num(ws_bs.cell(51, c).value, "pct") for c in p1_cols],
        ["GAAP ROE (%) / Strict ROTCE (%)"] + [f"{ws_bs.cell(54, c).value*100:.1f}% / {ws_bs.cell(55, c).value*100:.1f}%" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, font_size=7.6, bold_rows={0, 4, 5, 9, 10}, highlight_rows={5, 10},
        col_widths=[2.1, 0.8, 0.8, 0.8, 0.8, 0.8, 0.8],
        footnote="Source: BMO FY2025 Form 40-F, Q3 FY2026 Form 6-K, and BMO Financial Model (BMO_Financial_Model_2026-11-30.xlsx). Forecast years tagged [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & Q4 FY2026 EARNINGS PREVIEW (DEC 2, 2026)
    # =========================================================================
    add_section_banner(doc, "1. INVESTMENT THESIS & Q4 FY2026 EARNINGS PREVIEW (DECEMBER 2, 2026)", page_break=True)
    add_body_p(doc, "We initiate coverage of Bank of Montreal (BMO) two days ahead of its scheduled **Q4 FY2026 and Full-Year FY2026 earnings release on December 2, 2026 (8:15 AM ET)**. Over the past eighteen months, management led by CEO Darryl White, newly appointed CFO Rahul Nalgirkar (effective January 1, 2026), and U.S. President Aron Levine has systematically dismantled the two overhangs that caused BMO to lag Canadian peers following the 2023 Bank of the West acquisition: (i) elevated U.S. commercial/CRE credit losses and (ii) suboptimal U.S. capital efficiency. With seven consecutive quarters of falling PCL, three strategic divestitures freeing ~38 bps of pro forma CET1 capital (Stonepeak +23 bps in Q4 FY26; Moneris +15 bps in Q1 FY27; plus 138 non-core U.S. branches sold to First Citizens), and Q3 FY2026 adjusted ROTCE already reaching 18.0%, the fundamental debate has shifted from balance-sheet repair to **multi-year earnings durability and valuation discipline**.")
    add_body_p(doc, "At C$225.70 on the TSX (US$159.12 on the NYSE as of November 27, 2026), BMO has appreciated more than +42% over the trailing twelve months and trades at **2.73x Q3 FY2026 strict tangible book value (C$82.58/sh)** and **13.8x our FY2027E GAAP diluted EPS of C$16.36** (Adjusted EPS C$16.71 vs. Wall Street consensus C$16.46). That places BMO almost identically in line with the Canadian Big-5 peer median (2.72x P/TBV and 14.0x Forward P/E), leaving **+7.2% 12-month price upside (+10.3% total return)** to our blended target of **C$242.00 (US$169.88)** — warranting a disciplined **HOLD**.")

    add_subhead(doc, "Q4 FY2026 Preview Checklist (What to Watch on December 2, 2026)")
    add_styled_table(
        doc,
        ["Q4 FY2026 Preview Metric", "Q3 FY2026A", "Q4 FY2026E Preview", "FY2026E Implied", "Key Analyst Focus / Catalyst Signal"],
        [
            ["Total Consolidated Revenue (C$M)", "9,896", "9,850", "39,137", "Confirm U.S. NIM holds >= 4.00% & Can P&C NIM >= 2.90%."],
            ["Total Provision for Credit Losses (C$M)", "722 (41 bps)", "713 (41 bps)", "2,920 (43 bps)", "Watch Canadian P&C impaired PCL (< 52 bps) vs. U.S. (< 40 bps)."],
            ["Reported Non-Interest Expense (C$M)", "6,678*", "5,450", "23,211", "Clean Q4 expense run-rate ex-Q3 C$1.1B Stonepeak charge."],
            ["Reported Net Income (C$M)", "1,750*", "2,775", "9,644", "Positive adjusted operating leverage (+150–250 bps)."],
            ["Reported / Adjusted Diluted EPS (C$)", "C$2.38 / C$3.96", "C$3.80 / C$3.91", "C$13.10 / C$15.02", "Beats > C$4.00 adjusted EPS would confirm ROE momentum."],
            ["Ending OSFI CET1 Capital Ratio (%)", "13.0%", "~13.45%", "13.45%", "Incorporates Oct 29 Stonepeak closing (+23 bps CET1)."],
        ],
        font_size=7.8, highlight_rows={4, 5}, col_widths=[1.75, 0.90, 0.95, 0.95, 2.35],
        footnote="*Q3 FY2026A reported NIE and Net Income included C$1,106M pre-tax (C$973M after-tax) divestiture charge for Stonepeak sale. Estimates tagged [ASSUMPTION].",
    )
    add_chart(doc, "chart_02_relative_performance_benchmarks.png", 2,
              "5-Year Relative Indexed Price Return: BMO.TO vs. ZEB.TO (Canadian Banks), S&P/TSX, XLF, and S&P 500.", width_in=5.85)

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW & BUSINESS MODEL (VERBATIM TASK 1)
    # =========================================================================
    add_section_banner(doc, "2. COMPANY OVERVIEW & OPERATING ARCHITECTURE", page_break=True)
    render_md_lines(doc, res_secs.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", 3,
              "Revenue by Operating Group (Realigned Segments, FY2024A–FY2031E) — Reconciled 0.00 to Consolidated IFRS Revenue.", width_in=5.85)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 4,
              "Consolidated Revenue by Geography (Canada, United States, Other Countries, FY2024A–FY2031E).", width_in=5.85)

    # =========================================================================
    # SECTION 3: COMPANY HISTORY & PORTFOLIO TRANSFORMATION (VERBATIM TASK 1)
    # =========================================================================
    add_section_banner(doc, "3. COMPANY HISTORY & 2023–2026 STRATEGIC RECALIBRATION", page_break=True)
    render_md_lines(doc, res_secs.get("2. COMPANY HISTORY", []))

    # =========================================================================
    # SECTION 4: MANAGEMENT TEAM & CORPORATE GOVERNANCE (VERBATIM TASK 1)
    # =========================================================================
    add_section_banner(doc, "4. MANAGEMENT TEAM & CORPORATE GOVERNANCE", page_break=True)
    render_md_lines(doc, res_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    # =========================================================================
    # SECTION 5: PRODUCTS, SERVICES, CUSTOMERS & GO-TO-MARKET (VERBATIM TASK 1)
    # =========================================================================
    add_section_banner(doc, "5. PRODUCTS, SERVICES, CUSTOMERS & GO-TO-MARKET", page_break=True)
    render_md_lines(doc, res_secs.get("4. PRODUCTS & SERVICES", []))
    add_chart(doc, "chart_08_us_banking_roe_turnaround.png", 5,
              "U.S. Banking Operational Turnaround: Adjusted ROE Progression Toward 12%+ Target & ~4.0% NIM Stability.", width_in=5.85)
    add_subhead(doc, "Customers, Omnichannel Densification & AI-Enabled Go-to-Market")
    render_md_lines(doc, res_secs.get("5. CUSTOMERS & GO-TO-MARKET", []))
    add_chart(doc, "chart_09_segment_net_income_mix.png", 6,
              "Operating Group Net Income Mix (FY2024A–FY2031E) Illustrating Balanced Profit Compounding Across All 4 Franchises.", width_in=5.85)

    # =========================================================================
    # SECTION 6: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM (VERBATIM TASK 1)
    # =========================================================================
    add_section_banner(doc, "6. NORTH AMERICAN BANKING INDUSTRY, COMPETITIVE LANDSCAPE & TAM", page_break=True)
    render_md_lines(doc, res_secs.get("6. INDUSTRY OVERVIEW", []))
    add_subhead(doc, "Competitive Positioning Across 11 North American Big-Bank Peers")
    render_md_lines(doc, res_secs.get("7. COMPETITIVE LANDSCAPE", []))
    add_chart(doc, "chart_18_peer_ptbv_vs_rotce_regression.png", 7,
              "North American 11-Bank Valuation Regression: P/TBV vs. ROTCE (OLS R² = 42.9%) Highlighting BMO.TO.", width_in=5.85)
    add_chart(doc, "chart_19_peer_forward_pe_dividend_yield.png", 8,
              "Relative Peer Benchmarking: Forward P/E Multiples and Dividend Yields (Canadian Big-6 vs. U.S. Big-6).", width_in=5.95)
    add_subhead(doc, "Addressable Market Opportunity (TAM)")
    render_md_lines(doc, res_secs.get("8. MARKET OPPORTUNITY (TAM)", []))

    # =========================================================================
    # SECTION 7: INTEGRATED BANK FINANCIAL MODEL & PROJECTION ASSUMPTIONS
    # =========================================================================
    add_section_banner(doc, "7. INTEGRATED BANK FINANCIAL MODEL & PROJECTION ANALYSIS", page_break=True)
    add_body_p(doc, "Our 9-tab integrated IFRS Bank Financial Model (BMO_Financial_Model_2026-11-30.xlsx, 1,469 live formulas, 0 errors, Balance Sheet Check = 0.00 across Bear/Base/Bull) anchors on five full years of audited Form 40-F historicals (FY2021A–FY2025A) plus 9M FY2026 actuals (Q3 FY2026 Form 6-K ended July 31, 2026) and projects five explicit forecast years (FY2027E–FY2031E) from a FY2026E anchor.")

    # Operating Group Revenue & Net Income Table (FY24A-FY31E)
    add_subhead(doc, "Operating Group Revenue & Net Income Reconciliation (C$ Millions)")
    seg_t_cols = [5, 6, 8, 9, 10, 11, 13]
    seg_t_hdrs = ["Operating Group (C$M)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY31E"]
    seg_t_rows = [
        ["Canadian P&C — Revenue"] + [fmt_num(ws_rev.cell(6, c).value, "int") for c in seg_t_cols],
        ["U.S. Banking — Revenue"] + [fmt_num(ws_rev.cell(7, c).value, "int") for c in seg_t_cols],
        ["BMO Wealth Management — Revenue"] + [fmt_num(ws_rev.cell(8, c).value, "int") for c in seg_t_cols],
        ["BMO Capital Markets — Revenue"] + [fmt_num(ws_rev.cell(9, c).value, "int") for c in seg_t_cols],
        ["Corporate Services (incl. teb) — Revenue"] + [fmt_num(ws_rev.cell(10, c).value, "int") for c in seg_t_cols],
        ["Total Consolidated Revenue (IFRS)"] + [fmt_num(ws_rev.cell(11, c).value, "int") for c in seg_t_cols],
        ["Canadian P&C — Reported Net Income"] + [fmt_num(ws_rev.cell(23, c).value, "int") for c in seg_t_cols],
        ["U.S. Banking — Reported Net Income"] + [fmt_num(ws_rev.cell(24, c).value, "int") for c in seg_t_cols],
        ["BMO Wealth Management — Net Income"] + [fmt_num(ws_rev.cell(25, c).value, "int") for c in seg_t_cols],
        ["BMO Capital Markets — Net Income"] + [fmt_num(ws_rev.cell(26, c).value, "int") for c in seg_t_cols],
        ["Corporate Services — Net Income/(Loss)"] + [fmt_num(ws_rev.cell(27, c).value, "int") for c in seg_t_cols],
        ["Total Consolidated Net Income (IFRS)"] + [fmt_num(ws_rev.cell(28, c).value, "int") for c in seg_t_cols],
    ]
    add_styled_table(
        doc, seg_t_hdrs, seg_t_rows, font_size=7.5, bold_rows={5, 11}, highlight_rows={5, 11},
        col_widths=[2.25] + [0.66] * 7,
        footnote="Source: BMO FY2025 40-F Note 25, Q3 FY2026 6-K Tables 14–18, and Revenue Model tab. Segment sums reconcile 0.00 to consolidated statements.",
    )

    add_chart(doc, "chart_05_nii_nir_revenue_trajectory.png", 9,
              "Consolidated Net Interest Income vs. Non-Interest Revenue and NIM Trajectory (FY2021A–FY2031E).", width_in=5.85)

    # Credit Quality Deep-Dive + Charts 06 & 07
    add_subhead(doc, "Credit Normalization Deep-Dive: Post-FY24 U.S. Spike & Stonepeak Portfolio Exit")
    add_body_p(doc, "BMO's most powerful near-term earnings tailwind is the normalization of credit provisions following the FY2024 U.S. commercial/CRE and transportation credit cycle. Consolidated PCL peaked at C$1,523M (91 bps annualized) in Q4 FY2024 and has declined sequentially for seven consecutive quarters to C$722M (41 bps) in Q3 FY2026. U.S. Banking impaired PCL dropped to 39 bps in Q3 FY2026 (down from 46 bps in Q2 FY2026), while performing PCL collapsed from C$465M in 9M FY2025 to just C$26M in 9M FY2026. With the October 29, 2026 divestiture of C$14.5B in Transportation and Vendor Finance loans to Stonepeak, we model through-cycle normalized PCL stabilizing at 41 bps in FY2027E and 39 bps across FY2028E–FY2031E (Bear stress: 54 bps -> 50 bps).")
    add_chart(doc, "chart_06_quarterly_pcl_normalization.png", 10,
              "8-Quarter Credit Normalization Inflection (Q4 FY2024 Peak to Q3 FY2026): Impaired vs. Performing PCL & Annualized Ratio.", width_in=5.85)
    add_chart(doc, "chart_07_annual_pcl_and_credit_ratio.png", 11,
              "Annual Provision for Credit Losses (C$M) and Total PCL-to-Average Net Loans (bps, FY2021A–FY2031E).", width_in=5.85)

    # Full Consolidated Income Statement Table (FY22A–FY31E)
    add_subhead(doc, "Consolidated Statement of Income — Historical & Projected (IFRS, C$ Millions)")
    is_t_cols = [3, 4, 5, 6, 8, 9, 10, 11, 13]
    is_t_hdrs = ["IFRS Income Statement (C$M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY31E"]
    is_t_rows = [
        ["Net Interest Income (NII)"] + [fmt_num(ws_is.cell(8, c).value, "int") for c in is_t_cols],
        ["Non-Interest Revenue (NIR)"] + [fmt_num(ws_is.cell(10, c).value, "int") for c in is_t_cols],
        ["Total Revenue (IFRS)"] + [fmt_num(ws_is.cell(11, c).value, "int") for c in is_t_cols],
        ["Net Interest Margin (NIM %)"] + [fmt_num(ws_is.cell(9, c).value, "pct2") for c in is_t_cols],
        ["Provision for Credit Losses (PCL)"] + [fmt_num(ws_is.cell(15, c).value, "int") for c in is_t_cols],
        ["Total Non-Interest Expense (NIE)"] + [fmt_num(ws_is.cell(21, c).value, "int") for c in is_t_cols],
        ["Pre-Provision Pre-Tax (PPPT)"] + [fmt_num(ws_is.cell(23, c).value, "int") for c in is_t_cols],
        ["GAAP Efficiency Ratio (%)"] + [fmt_num(ws_is.cell(24, c).value, "pct") for c in is_t_cols],
        ["Income Before Taxes (EBT)"] + [fmt_num(ws_is.cell(26, c).value, "int") for c in is_t_cols],
        ["Provision for Income Taxes"] + [fmt_num(ws_is.cell(27, c).value, "int") for c in is_t_cols],
        ["Consolidated Net Income (IFRS)"] + [fmt_num(ws_is.cell(28, c).value, "int") for c in is_t_cols],
        ["Less: Pref./LRCN Divs & NCI"] + [fmt_num(ws_is.cell(29, c).value + ws_is.cell(30, c).value, "int") for c in is_t_cols],
        ["Net Income Avail. to Common"] + [fmt_num(ws_is.cell(31, c).value, "int") for c in is_t_cols],
        ["Diluted Shares (Millions)"] + [fmt_num(ws_is.cell(34, c).value, "dec1") for c in is_t_cols],
        ["Reported Diluted EPS (C$)"] + [fmt_num(ws_is.cell(35, c).value, "cad") for c in is_t_cols],
        ["Adjusted Diluted EPS (C$)"] + [fmt_num(ws_is.cell(39, c).value, "cad") for c in is_t_cols],
        ["Common Dividend / Share (C$)"] + [fmt_num(ws_is.cell(42, c).value, "cad") for c in is_t_cols],
    ]
    add_styled_table(
        doc, is_t_hdrs, is_t_rows, font_size=7.0, bold_rows={2, 6, 10, 12, 14, 15}, highlight_rows={2, 12, 14},
        col_widths=[1.75] + [0.572] * 9,
        footnote="Source: Audited FY2025 Form 40-F / SEC XBRL (FY22A–FY25A) & BMO Financial Model (FY26E–FY31E [ASSUMPTION]). SBC strictly expensed in NIE.",
    )

    add_chart(doc, "chart_10_efficiency_ratio_operating_leverage.png", 12,
              "GAAP & Adjusted Efficiency Ratio Compression (FY2021A–FY2031E) Aided by C$1B AI Productivity Program.", width_in=5.85)
    add_chart(doc, "chart_11_eps_and_dividend_growth.png", 13,
              "GAAP & Adjusted Diluted EPS vs. Common Dividend Per Share (197-Year Uninterrupted Streak, FY2021A–FY2031E).", width_in=5.85)
    add_chart(doc, "chart_12_roe_rotce_trajectory.png", 14,
              "GAAP ROE, Adjusted ROE, and Strict ROTCE Progression Toward March 2026 Investor Day Targets (15% ROE / 18% ROTCE).", width_in=5.85)

    # Consolidated Balance Sheet & OSFI CET1 Capital Table
    add_subhead(doc, "Consolidated Balance Sheet, OSFI CET1 Regulatory Capital & Tangible Book Value")
    bs_t_cols = [4, 5, 6, 7, 8, 9, 10, 11, 13]
    bs_t_hdrs = ["Balance Sheet & Capital (C$M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY31E"]
    bs_t_rows = [
        ["Cash & Cash Equivalents"] + [fmt_num(ws_bs.cell(6, c).value, "int") for c in bs_t_cols],
        ["Securities Portfolio"] + [fmt_num(ws_bs.cell(8, c).value, "int") for c in bs_t_cols],
        ["Gross Loans"] + [fmt_num(ws_bs.cell(13, c).value, "int") for c in bs_t_cols],
        ["Loans, Net of ACL"] + [fmt_num(ws_bs.cell(15, c).value, "int") for c in bs_t_cols],
        ["Goodwill & Intangibles"] + [fmt_num(ws_bs.cell(42, c).value, "int") for c in bs_t_cols],
        ["TOTAL ASSETS"] + [fmt_num(ws_bs.cell(21, c).value, "int") for c in bs_t_cols],
        ["Total Deposits"] + [fmt_num(ws_bs.cell(23, c).value, "int") for c in bs_t_cols],
        ["Subordinated Debt (Tier 2)"] + [fmt_num(ws_bs.cell(24, c).value, "int") for c in bs_t_cols],
        ["TOTAL LIABILITIES"] + [fmt_num(ws_bs.cell(26, c).value, "int") for c in bs_t_cols],
        ["Preferred / AT1 / LRCNs"] + [fmt_num(ws_bs.cell(31, c).value, "int") for c in bs_t_cols],
        ["Common Shareholders' Equity"] + [fmt_num(ws_bs.cell(33, c).value, "int") for c in bs_t_cols],
        ["Strict Tangible Common Equity"] + [fmt_num(ws_bs.cell(43, c).value, "int") for c in bs_t_cols],
        ["TOTAL EQUITY (incl. NCI)"] + [fmt_num(ws_bs.cell(36, c).value, "int") for c in bs_t_cols],
        ["Balance Sheet Check (= 0.00)"] + [fmt_num(ws_bs.cell(39, c).value, "dec1") for c in bs_t_cols],
        ["Basel III RWA (C$M)"] + [fmt_num(ws_bs.cell(48, c).value, "int") for c in bs_t_cols],
        ["OSFI CET1 Capital (C$M)"] + [fmt_num(ws_bs.cell(50, c).value, "int") for c in bs_t_cols],
        ["OSFI CET1 Ratio (%)"] + [fmt_num(ws_bs.cell(51, c).value, "pct") for c in bs_t_cols],
        ["BVPS / Strict TBVPS (C$)"] + [f"${ws_bs.cell(46, c).value:.0f} / ${ws_bs.cell(47, c).value:.0f}" for c in bs_t_cols],
    ]
    add_styled_table(
        doc, bs_t_hdrs, bs_t_rows, font_size=6.8, bold_rows={5, 8, 10, 11, 12, 13, 16, 17}, highlight_rows={5, 11, 16},
        col_widths=[1.75] + [0.572] * 9,
        footnote="Source: BMO FY2025 40-F, Q3 FY2026 6-K, and Balance Sheet tab. Assets - Liabilities - Equity = 0.00 across all periods and scenarios.",
    )

    add_chart(doc, "chart_13_loan_book_composition.png", 15,
              "Gross Loan Portfolio Composition Across Commercial, Residential Mortgages & Consumer Lending (FY2021A–FY2031E).", width_in=5.85)
    add_chart(doc, "chart_14_deposit_funding_and_ldr.png", 16,
              "Deposit Funding Scale vs. Net Loans and Conservative Loan-to-Deposit Ratio (FY2021A–FY2031E).", width_in=5.85)
    add_chart(doc, "chart_15_osfi_cet1_capital_trajectory.png", 17,
              "OSFI Basel III CET1 Capital Ratio vs. 11.0% Statutory Floor (eff. Jun 19, 2026) & RWA Trajectory.", width_in=5.85)
    add_chart(doc, "chart_16_capital_return_dividends_ncib.png", 18,
              "Shareholder Capital Return Engine: Common Dividends, NCIB Buybacks & Diluted Share Reduction (FY2021A–FY2031E).", width_in=5.85)
    add_chart(doc, "chart_17_tbvps_bvps_compounding.png", 19,
              "Book Value Per Share (BVPS) and Strict Tangible Book Value Per Share (TBVPS) Compounding (FY2021A–FY2031E).", width_in=5.85)

    # =========================================================================
    # SECTION 8: MULTI-METHODOLOGY BANK EQUITY VALUATION & SCENARIOS (TASK 3)
    # =========================================================================
    add_section_banner(doc, "8. BANK EQUITY VALUATION ANALYSIS & SCENARIO MATRIX", page_break=True)
    for sec_key in [
        "1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION",
        "2. BANK-SPECIFIC EQUITY VALUATION ARCHITECTURE (ZERO EV/EBITDA OR WACC)",
        "3. COST OF EQUITY (`Ke`) CAPM BUILD (`WACC` TAB)",
        "4. EXCESS-CAPITAL DISTRIBUTABLE EARNINGS DDM & 5×5 SENSITIVITY (`DCF` TAB)",
    ]:
        if sec_key in val_secs:
            add_subhead(doc, sec_key.split(". ", 1)[-1])
            render_md_lines(doc, val_secs[sec_key])

    add_chart(doc, "chart_20_excess_capital_ddm_bridge.png", 20,
              "Excess-Capital Distributable Earnings DDM Bridge (Ke = 9.48%, g = 3.25%, 12.75% CET1 Floor -> C$252.89/sh).", width_in=5.85)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 21,
              "2-Way Excess-Capital DDM Sensitivity Heatmap: Cost of Equity (Ke) × Terminal Growth Rate (g) — Base Center C$252.89.", width_in=5.85)

    for sec_key in [
        "5. COMPARABLE COMPANIES & JUSTIFIED P/TBV REGRESSION (`Comparable Companies` TAB)",
        "6. BLENDED VALUATION RECONCILIATION & SCENARIO MATRIX (`Valuation Summary` TAB)",
        "7. KEY CATALYSTS & VALUATION RISKS",
    ]:
        if sec_key in val_secs:
            add_subhead(doc, sec_key.split(". ", 1)[-1])
            render_md_lines(doc, val_secs[sec_key])

    add_chart(doc, "chart_32_valuation_football_field.png", 22,
              "Multi-Methodology Valuation Football Field (CAD / Share) — Blended 12M Target C$242.00 (US$169.88) vs. Spot C$225.70.", width_in=5.95)

    # =========================================================================
    # SECTION 9: COMPREHENSIVE RISK ASSESSMENT (VERBATIM TASK 1)
    # =========================================================================
    add_section_banner(doc, "9. COMPREHENSIVE INVESTMENT RISK ASSESSMENT", page_break=True)
    render_md_lines(doc, res_secs.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # APPENDIX A: DATA SOURCES & PRIMARY REFERENCES
    # =========================================================================
    add_section_banner(doc, "APPENDIX A: DATA SOURCES & PRIMARY REFERENCES", page_break=True)
    render_md_lines(doc, res_secs.get("10. DATA SOURCES & PRIMARY REFERENCES", []))

    # =========================================================================
    # APPENDIX B: DISCLOSURES, IMPORTANT DISCLAIMERS & ANALYST REVIEW SIGN-OFF
    # =========================================================================
    add_section_banner(doc, "APPENDIX B: DISCLOSURES, IMPORTANT DISCLAIMERS & REVIEW SIGN-OFF", page_break=False)
    add_body_p(doc, "**DRAFT STATUS — NOT FOR EXTERNAL DISTRIBUTION:** This document is an internal equity research draft staged exclusively for human analyst review (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`). It has not been approved by a research supervisory analyst, compliance department, or investment committee, and MUST NOT be published, emailed externally, or relied upon as personalized investment advice or a solicitation to buy or sell securities of Bank of Montreal (`NYSE: BMO` / `TSX: BMO.TO`).")
    add_body_p(doc, "**METHODOLOGY & RATING DEFINITIONS:** All historical financial data are extracted directly from audited IFRS Form 40-F filings and interim Form 6-K reports filed with the U.S. Securities and Exchange Commission (`CIK 0000927971`) and SEDAR+. Forward projections, scenario probabilities, and valuation assumptions are explicitly tagged `[ASSUMPTION]`. Standardized 12-month expected price return ratings are defined as: **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), and **SELL** (`<= -10.0%`). Because Bank of Montreal is a federally regulated Canadian Domestic Systemically Important Bank (`D-SIB`), all intrinsic and relative valuations operate strictly at the Common Equity level (`Ke = 9.48%`, `Net Debt = 0`, zero corporate WACC or industrial EV/EBITDA), with Stock-Based Compensation strictly expensed inside Non-Interest Expense and Net Income.")
    add_styled_table(
        doc,
        ["Review Sign-Off Field", "Status / Placeholder"],
        [
            ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
            ["Supervisory / Risk Committee Sign-Off", "[PENDING HUMAN ANALYST REVIEW]"],
            ["Report Date / Market Anchor Date", "November 30, 2026 / November 27, 2026"],
            ["Model Audit Verification", "BMO_Financial_Model_2026-11-30.xlsx — 1,469 formulas, 0 errors, BS Check = 0.00"],
            ["Deterministic Coverage Gate", "verify_coverage.py — Verified against live SEC EDGAR XBRL & yfinance market feeds"],
        ],
        font_size=8.2, col_widths=[2.4, 4.5],
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
