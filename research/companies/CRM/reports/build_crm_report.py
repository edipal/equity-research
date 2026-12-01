#!/usr/bin/env python3
"""
Task 5: Assemble institutional-grade Initiating Coverage Report (.docx) for Salesforce, Inc. (NYSE: CRM)
Reads directly from:
  - research/companies/CRM/models/CRM_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/CRM/data/model_snapshot.json
  - research/companies/CRM/reports/CRM_Research_Document_2026-11-30.md
  - research/companies/CRM/reports/CRM_Valuation_Analysis_2026-11-30.md
  - research/companies/CRM/reports/charts/*.png (all 20 300-DPI PNG charts)
Outputs:
  - research/companies/CRM/reports/CRM_Initiation_Report_2026-11-30.docx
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

ROOT = Path("research/companies/CRM")
MODEL_PATH = ROOT / "models" / "CRM_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = ROOT / "data" / "model_snapshot.json"
RESEARCH_MD = ROOT / "reports" / "CRM_Research_Document_2026-11-30.md"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "CRM_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
STRIPE_HEX = "F4F7FB"
TOTAL_HEX = "BDD7EE"
AMBER_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = DARK_RGB, base_italic: bool = False) -> None:
    """Parse **bold**, *italic*, and code cleanly so zero raw markdown tokens ever appear in DOCX/PDF."""
    # Strip markdown links [label](url) -> label (url)
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Split on **...** first
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            run = p.add_run(part[2:-2])
            run.bold = True
            run.italic = base_italic
            run.font.name = "Calibri"
            run.font.size = Pt(base_size)
            run.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold chunks
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                is_it = base_italic
                txt = sp
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    is_it = True
                    txt = sp[1:-1]
                run = p.add_run(txt)
                run.italic = is_it
                run.font.name = "Calibri"
                run.font.size = Pt(base_size)
                run.font.color.rgb = base_color


def add_heading_bar(doc: Document, title: str) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.2)
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, NAVY_HEX)
    set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(2)
    sp.paragraph_format.keep_with_next = True


def add_subhead(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = NAVY_RGB


def add_body(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, glyph: str = "■ ", size: float = 9.2) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    rg = p.add_run(glyph)
    rg.bold = True
    rg.font.name = "Calibri"
    rg.font.size = Pt(size)
    rg.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.bold = True
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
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
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Body rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[1 + i]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        fill = TOTAL_HEX if is_hl else (STRIPE_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.font.color.rgb = SLATE_RGB


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.9) -> None:
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.0)
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(str(CHARTS_DIR / filename), width=Inches(width_in))


def parse_research_sections(md_path: Path) -> dict[str, list[str]]:
    """Split Task 1 Research Document into numbered sections (1..10) preserving paragraphs & subheadings."""
    txt = md_path.read_text()
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for line in txt.splitlines():
        m = re.match(r"^##\s+(\d+)\.\s+(.+)$", line.strip())
        if m:
            cur = m.group(1)
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render Task 1 markdown prose, subheadings, lists, and tables cleanly into native Word elements."""
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith("### "):
            add_subhead(doc, s[4:].strip())
            i += 1
            continue
        if s.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            # Parse markdown table
            hdrs = [c.strip().replace("**", "") for c in s.strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells[:2]):
                    brows.add(len(trows))
                trows.append([c.replace("**", "").replace("*", "") for c in raw_cells])
                i += 1
            w_tot = 7.2
            ncols = len(hdrs)
            if ncols == 7:
                cws = [1.55, 0.72, 0.72, 0.72, 0.62, 0.62, 2.25]
            else:
                cws = [round(w_tot / ncols, 2)] * ncols
            add_styled_table(doc, hdrs, trows, col_widths=cws, right_align_from=1, bold_rows=brows, font_size=7.6)
            continue
        if s.startswith("- ") or re.match(r"^\d+\.\s+", s):
            txt = re.sub(r"^(?:-\s+|\d+\.\s+)", "", s)
            add_bullet(doc, txt, glyph="▪ ", size=9.2)
            i += 1
            continue
        if s.startswith("*") and s.endswith("*") and len(s) > 4 and not s.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(s.strip("*"))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.font.color.rgb = SLATE_RGB
            i += 1
            continue
        add_body(doc, s)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < -0.5 else f"{v:,.0f}"


def fmt_p(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_d2(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):,.2f}"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads(SNAP_PATH.read_text())
    base, bear, bull = snap["base"], snap["bear"], snap["bull"]
    sections = parse_research_sections(RESEARCH_MD)

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    # Page setup: tight institutional margins (0.65" all around -> 7.2" text width)
    for sec in doc.sections:
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running header & footer (Pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("SALESFORCE, INC. (NYSE: CRM) — INITIATING COVERAGE | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = SLATE_RGB
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf = ftr.add_run("Equity Research Initiation Draft | Date: 2026-11-30 | Market Close: 2026-11-27 ($198.21) | Target: $252.00 (BUY) | Not Investment Advice")
        rf.font.name = "Calibri"; rf.font.size = Pt(7.5); rf.font.color.rgb = SLATE_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET
    # =========================================================================
    # Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_draft.columns[0].width = Inches(7.2)
    cd = t_draft.cell(0, 0)
    set_cell_shading(cd, AMBER_HEX)
    set_cell_margins(cd, top=30, bottom=30, left=80, right=80)
    pd_draft = cd.paragraphs[0]
    pd_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pd_draft.paragraph_format.space_after = Pt(0)
    rd = pd_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR REVIEW BY: [ANALYST NAME — REVIEW REQUIRED]")
    rd.bold = True; rd.font.name = "Calibri"; rd.font.size = Pt(8.0); rd.font.color.rgb = RED_RGB

    # Masthead
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_mast.autofit = False
    t_mast.columns[0].width = Inches(4.7)
    t_mast.columns[1].width = Inches(2.5)
    c_left, c_right = t_mast.cell(0, 0), t_mast.cell(0, 1)
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=75, bottom=75, left=100, right=80)
    set_cell_margins(c_right, top=75, bottom=75, left=80, right=100)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  ENTERPRISE SOFTWARE\n")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Salesforce, Inc. (NYSE: CRM)\n")
    r2.bold = True; r2.font.name = "Calibri"; r2.font.size = Pt(17.0); r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r3 = pl.add_run("Agentforce & Data 360 Offset Seat Fears; $25B ASR Supercharges Per-Share Compounding")
    r3.italic = True; r3.font.name = "Calibri"; r3.font.size = Pt(9.2); r3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.bold = True; rr1.font.name = "Calibri"; rr1.font.size = Pt(15.0); rr1.font.color.rgb = RGBColor(0xA9, 0xE5, 0xBB)
    rr2 = pr.add_run("12M Target Price: $252.00\n")
    rr2.bold = True; rr2.font.name = "Calibri"; rr2.font.size = Pt(11.5); rr2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr3 = pr.add_run("Price (2026-11-27): $198.21\nImplied Return: +27.1% (+28.0% Total)\nReport Date: 2026-11-30")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Market & Valuation Snapshot Strip
    snap_hdrs = ["Current Price", "12M Target", "Implied Upside", "52-Week Range", "Market Cap", "Enterprise Value", "FY27E EV/EBITDA", "Bear / Base / Bull"]
    snap_vals = [["$198.21", "$252.00", "+27.1% (BUY)", "$146.32–$269.11", "$165.1B", "$181.6B", "13.6x", "$159 / $252 / $349"]]
    add_styled_table(doc, snap_hdrs, snap_vals, col_widths=[0.85, 0.80, 0.90, 1.05, 0.82, 0.92, 0.86, 1.00], right_align_from=0, highlight_rows={0}, font_size=7.8)

    # 4 Quantified Executive Bullets
    add_subhead(doc, "Executive Investment Highlights")
    add_bullet(doc, "**Initiate BUY with $252.00 12M Price Target (+27.1% Price / +28.0% Total Return):** Salesforce shares have de-rated to $198.21 (13.6x FY27E GAAP EV/EBITDA, 12.0x FY27E Non-GAAP P/E, 9.2% LTM Levered FCF yield) on market fears that generative AI will cannibalize seat-based SaaS. Our $252.00 target (50% DCF Perpetuity $261.52 / 25% DCF Exit Multiple $269.02 / 25% Trading Comps $215.21) remains 11% below Street consensus ($282.37) while offering a ~3.8:1 Bull/Bear risk-reward skew ($349 Bull vs. $159 Bear).")
    add_bullet(doc, "**Agentforce, Data 360 & Informatica Inflect Backlog (+14% cRPO):** Contrary to seat-erosion bears, Q2 FY2027 cRPO accelerated to $33.5B (+14% YoY CC), Data 360/Headless Platform surged +22.5% YoY in H1 FY27 ($7.3B), combined AI & Data ARR is approaching $4.0B, and Informatica (closed Nov 2025; $456M Q2 contribution) resolves enterprise data governance bottlenecks needed to scale autonomous agents.")
    add_bullet(doc, "**$25.0B Leveraged ASR Supercharges Per-Share Compounding:** In March 2026, management issued $25.0B of Senior Notes (4.50%–6.70%) to execute $27.3B of H1 FY27 buybacks (103M initial ASR shares at $198.34, ~23M more settling in Q3 FY27), shrinking diluted shares from 956M (FY26) to 838M (FY27E) and ~755M by FY31E while $15B–$22B/yr Levered FCF funds $11.25B of organic 2028–2031 debt retirement.")
    add_bullet(doc, "**Strict Accounting Rigor (SBC Expensed & Strategic Investments Ring-Fenced):** Unlike consensus SaaS models, our DCF strictly expenses 100% of Stock-Based Compensation ($4.16B–$4.87B/yr; zero SBC add-back to UFCF), excludes $2.46B ASC 842 operating leases from debt, assumes $0 future MTM gains on Salesforce Ventures ($11.3B portfolio), and stress-tests both a 25% Ventures haircut (-$3.40/sh) and the pending $5.66B cash Braze acquisition (FY28 close).")

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1: Salesforce (CRM) 2-Year Share Price Performance vs. S&P 500 & 12-Month Price Target ($252.00)", width_in=5.75)

    # Compact Financial Summary Table on Page 1
    fs_cols = [3, 4, 5, 7, 8, 9, 10, 11]  # FY24A..FY31E
    fs_hdrs = ["Financial Summary ($M, FY Jan 31)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    fs_rows = [
        ["Total Revenue ($M)", *[fmt_m(ws_is.cell(8, c).value) for c in fs_cols]],
        ["YoY Revenue Growth %", *[fmt_p(ws_is.cell(9, c).value) for c in fs_cols]],
        ["GAAP Gross Margin %", *[fmt_p(ws_is.cell(14, c).value) for c in fs_cols]],
        ["GAAP Operating Income (EBIT, $M)", *[fmt_m(ws_is.cell(20, c).value) for c in fs_cols]],
        ["GAAP Operating Margin %", *[fmt_p(ws_is.cell(21, c).value) for c in fs_cols]],
        ["Non-GAAP Operating Margin %", *[fmt_p(ws_is.cell(44, c).value) for c in fs_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_d2(ws_is.cell(34, c).value) for c in fs_cols]],
        ["Non-GAAP Diluted EPS ($)", *[fmt_d2(ws_is.cell(45, c).value) for c in fs_cols]],
        ["Levered Free Cash Flow ($M)", *[fmt_m(ws_cf.cell(40, c).value) for c in fs_cols]],
        ["SBC-Adjusted Economic FCF ($M)", *[fmt_m(ws_cf.cell(43, c).value) for c in fs_cols]],
    ]
    add_styled_table(
        doc, fs_hdrs, fs_rows,
        col_widths=[2.16] + [0.63] * 8,
        right_align_from=1, bold_rows={0, 3, 8}, highlight_rows={9}, font_size=7.4,
        caption="Table 1: Financial Summary & Base Case Forecast (FY2024A–FY2031E, SBC Strictly Expensed in GAAP & Economic FCF)",
        source="SEC Form 10-K (FY24, FY26), Q2 FY27 Form 10-Q/ER, CRM_Financial_Model_2026-11-30.xlsx [ASSUMPTION]"
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & CENTRAL MARKET DEBATE
    # =========================================================================
    add_heading_bar(doc, "1. INVESTMENT THESIS & CENTRAL MARKET DEBATE")
    add_body(doc, "Salesforce enters calendar 2027 at the most consequential strategic and valuation inflection point since its 2004 IPO. Despite growing trailing twelve-month revenue to **$43,938 million** (+12.0% YoY in H1 FY2027), expanding GAAP operating margins by 1,680 basis points since FY2023 to **20.1%**, and generating **$15,154 million** in LTM Levered Free Cash Flow, CRM shares have compressed from prior highs above $350 to **$198.21** as of November 27, 2026. The market is debating a binary narrative: will autonomous AI agents shrink per-seat CRM headcount faster than Salesforce can monetize digital labor?")
    add_body(doc, "**Why the Market Is Over-Discounting Seat Compression:** Our primary filing audit reveals four concrete counter-signals that contradict the structural-decline bear thesis. First, Salesforce's high-growth AI and data pillar (**Data 360, Headless Platform, and Other**) grew **+22.5% YoY** in H1 FY2027 ($7,299 million) with combined AI and Data ARR approaching **$4.0 billion** as of Q2 FY2027 (Q2 FY2027 Earnings Release). Second, contracted forward visibility is accelerating rather than decaying: **cRPO rose +14% YoY** in constant currency to **$33.5 billion** in Q2 FY2027 while total RPO reached **$66.3 billion** (+11% YoY). Third, the completed November 2025 **Informatica** acquisition ($456 million Q2 FY2027 revenue) and newly launched **AIforce** enterprise harness directly neutralize the threat of third-party AI startups disintermediating Salesforce's workflow layer by monetizing enterprise metadata, master data governance, and deterministic action execution regardless of which LLM sits on top. Fourth, management turned the equity sell-off into a generational share-count catalyst — borrowing **$25.0 billion** in investment-grade Senior Notes in March 2026 to fund a **$25.0 billion Accelerated Share Repurchase (ASR)** at an initial average price of **$198.34/share**, retiring ~14% of the company's equity base at a ~9%+ free cash flow yield.")
    add_chart(doc, "chart_05_cloud_mix_shift_ai_pivot.png", "Figure 2: Structural Subscription Mix Pivot — AI, Platform & Data Surpass 50% of Mix by FY2031E", width_in=5.8)
    add_chart(doc, "chart_06_rpo_and_crpo_backlog.png", "Figure 3: Contracted Backlog Visibility — Current RPO ($33.5B Q2 FY27, +14% YoY) & Total RPO ($66.3B)", width_in=5.8)
    add_chart(doc, "chart_13_capital_allocation_waterfall.png", "Figure 4: Cumulative Capital Deployment FY2023A–H1 FY2027A ($83.9B Deployed; 71% to Share Repurchases)", width_in=5.8)
    add_chart(doc, "chart_15_share_count_compression.png", "Figure 5: Diluted Share Count Trajectory (FY2023A–FY2031E; -24% Cumulative Compression)", width_in=5.8)

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW & HISTORY (Task 1 Sections 1 & 2)
    # =========================================================================
    add_heading_bar(doc, "2. COMPANY OVERVIEW & CORPORATE HISTORY")
    add_subhead(doc, "2.1 Company Overview")
    render_md_lines(doc, sections.get("1", []))
    add_chart(doc, "chart_02_total_revenue_and_growth.png", "Figure 6: Total Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2031E Base Case)", width_in=5.8)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 7: Disaggregated Revenue by Cloud Offering (FY2023A–FY2031E, $B Stacked Area)", width_in=5.9)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 8: Revenue by Geographic Region — Americas, Europe & APAC (FY2023A–FY2031E, $B)", width_in=5.8)
    add_subhead(doc, "2.2 Corporate History & Strategic Evolution")
    render_md_lines(doc, sections.get("2", []))

    # =========================================================================
    # SECTION 3: MANAGEMENT TEAM & CORPORATE GOVERNANCE (Task 1 Section 3)
    # =========================================================================
    add_heading_bar(doc, "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE")
    render_md_lines(doc, sections.get("3", []))

    # =========================================================================
    # SECTION 4: PRODUCTS, SERVICES & GO-TO-MARKET (Task 1 Sections 4 & 5)
    # =========================================================================
    add_heading_bar(doc, "4. PRODUCTS, SERVICES & GO-TO-MARKET STRATEGY")
    add_subhead(doc, "4.1 Multi-Cloud Product Portfolio & Agentic AI Architecture")
    render_md_lines(doc, sections.get("4", []))
    add_subhead(doc, "4.2 Customers, Partner Ecosystem & Go-to-Market Execution")
    render_md_lines(doc, sections.get("5", []))

    # =========================================================================
    # SECTION 5: INDUSTRY, COMPETITIVE LANDSCAPE & TAM (Task 1 Sections 6, 7, 8)
    # =========================================================================
    add_heading_bar(doc, "5. INDUSTRY DYNAMICS, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY")
    add_subhead(doc, "5.1 Enterprise Cloud & Agentic Software Industry Overview")
    render_md_lines(doc, sections.get("6", []))
    add_subhead(doc, "5.2 Competitive Positioning & Moat Assessment")
    render_md_lines(doc, sections.get("7", []))
    add_chart(doc, "chart_17_peer_rule_of_40_vs_multiple.png", "Figure 9: Enterprise Software Peers — Rule of 40 vs. EV/NTM EBITDA Valuation Positioning", width_in=5.8)
    add_chart(doc, "chart_18_peer_valuation_multiples.png", "Figure 10: Relative Valuation Multiples vs. Enterprise Cloud Software Peers (2026-11-27)", width_in=5.9)
    add_subhead(doc, "5.3 Total Addressable Market (TAM) & Digital Labor Expansion")
    render_md_lines(doc, sections.get("8", []))

    # =========================================================================
    # SECTION 6: FINANCIAL MODEL PROJECTIONS & ACCOUNTING QUALITY
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "6. FINANCIAL MODEL PROJECTIONS & ACCOUNTING QUALITY ANALYSIS")
    add_body(doc, "Our integrated 9-tab financial model (CRM_Financial_Model_2026-11-30.xlsx, 1,548 live formulas, zero errors, exact $0.00 Balance Sheet balance across all periods and scenarios) projects standalone Salesforce operations from FY2027E through FY2031E, anchored to four full years of audited SEC Form 10-K historicals (FY2023A–FY2026A) and LTM Q2 FY2027 actuals (ended July 31, 2026). The pending $5.66 billion all-cash Braze acquisition (announced October 20, 2026, expected FY2028 close) is excluded from standalone base statements and evaluated separately on a pro-forma leverage basis.")
    add_body(doc, "**Base Case Operating Projection Drivers [ASSUMPTION]:** FY2027E revenue of **$46,247 million** (+11.4% YoY) sits squarely at the midpoint of raised management guidance ($46.1B–$46.4B), reflecting ~3.2 points of Informatica inorganic contribution in Integration & Analytics (+26.5% FY27E) and +20.2% expansion in Agentforce 360 Platform, Slack & Other. Over FY2026A–FY2031E, revenue compounds at a **9.1% CAGR** to **$64,026 million** as AI/Data clouds scale to >50% of subscription mix while Sales (+4.5% CAGR) and Service (+5.5% CAGR) moderate gracefully. GAAP gross margin dips modestly to 77.0% in FY2027E on Informatica intangible amortization and AI inference compute before expanding to **79.8%** by FY2031E. Operating discipline reduces S&M from 34.5% (FY26A) to 31.5% (FY31E) and G&A from 7.2% to 6.0%, lifting **GAAP operating margin from 20.1% (FY26A/FY27E) to 27.8% (FY31E)** — with **100% of SBC strictly expensed**.")

    # Full Income Statement Table (FY23A..FY31E, skip LTM for clean 9-col fit)
    stmt_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    stmt_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_table_rows = [
        ["Subscription & Support Rev.", *[fmt_m(ws_is.cell(6, c).value) for c in stmt_cols]],
        ["Prof. Services & Other Rev.", *[fmt_m(ws_is.cell(7, c).value) for c in stmt_cols]],
        ["Total Revenue", *[fmt_m(ws_is.cell(8, c).value) for c in stmt_cols]],
        ["YoY Growth %", "—", *[fmt_p(ws_is.cell(9, c).value) for c in stmt_cols[1:]]],
        ["Total Cost of Revenue", *[fmt_m(ws_is.cell(12, c).value) for c in stmt_cols]],
        ["GAAP Gross Profit", *[fmt_m(ws_is.cell(13, c).value) for c in stmt_cols]],
        ["GAAP Gross Margin %", *[fmt_p(ws_is.cell(14, c).value) for c in stmt_cols]],
        ["Research & Development", *[fmt_m(ws_is.cell(15, c).value) for c in stmt_cols]],
        ["Sales & Marketing", *[fmt_m(ws_is.cell(16, c).value) for c in stmt_cols]],
        ["General & Administrative", *[fmt_m(ws_is.cell(17, c).value) for c in stmt_cols]],
        ["Restructuring", *[fmt_m(ws_is.cell(18, c).value) for c in stmt_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is.cell(20, c).value) for c in stmt_cols]],
        ["GAAP EBIT Margin %", *[fmt_p(ws_is.cell(21, c).value) for c in stmt_cols]],
        ["Interest Expense", *[fmt_m(ws_is.cell(22, c).value) for c in stmt_cols]],
        ["Strategic Inv. Gains/(Losses)", *[fmt_m(ws_is.cell(23, c).value) for c in stmt_cols]],
        ["Other / Interest Income", *[fmt_m(ws_is.cell(24, c).value) for c in stmt_cols]],
        ["Income Tax Provision", *[fmt_m(ws_is.cell(26, c).value) for c in stmt_cols]],
        ["GAAP Net Income", *[fmt_m(ws_is.cell(28, c).value) for c in stmt_cols]],
        ["Diluted Shares (M)", *[f"{ws_is.cell(32, c).value:,.0f}" for c in stmt_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_d2(ws_is.cell(34, c).value) for c in stmt_cols]],
        ["Memo: GAAP EBITDA (SBC Exp.)", *[fmt_m(ws_is.cell(38, c).value) for c in stmt_cols]],
        ["Memo: SBC Expense (Embedded)", *[fmt_m(ws_is.cell(40, c).value) for c in stmt_cols]],
        ["Memo: Non-GAAP EBIT Margin %", *[fmt_p(ws_is.cell(44, c).value) for c in stmt_cols]],
        ["Memo: Non-GAAP Diluted EPS ($)", *[fmt_d2(ws_is.cell(45, c).value) for c in stmt_cols]],
    ]
    add_styled_table(
        doc, stmt_hdrs, is_table_rows,
        col_widths=[1.80] + [0.60] * 9,
        right_align_from=1, bold_rows={2, 5, 11, 17, 19, 20, 23}, highlight_rows={11, 17}, font_size=7.0,
        caption="Table 2: Consolidated GAAP Income Statement & Explicit Non-GAAP Reconciliation (FY2023A–FY2031E, $M)",
        source="FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q/ER, CRM_Financial_Model_2026-11-30.xlsx [ASSUMPTION]"
    )

    add_chart(doc, "chart_07_gross_profit_and_margin.png", "Figure 11: GAAP Gross Profit ($B) & Gross Margin Trajectory (FY2023A–FY2031E)", width_in=5.8)
    add_chart(doc, "chart_08_opex_structure_leverage.png", "Figure 12: GAAP Operating Expense % of Revenue Structure & Leverage (FY2023A–FY2031E)", width_in=5.8)
    add_chart(doc, "chart_09_gaap_vs_nongaap_margin_bridge.png", "Figure 13: GAAP vs. Non-GAAP Operating Margin Bridge & Stock-Based Compensation Burden", width_in=5.8)
    add_chart(doc, "chart_10_ebitda_and_ebit_trajectory.png", "Figure 14: GAAP EBITDA & GAAP Operating Income Trajectory (SBC Strictly Expensed)", width_in=5.8)
    add_chart(doc, "chart_11_eps_gaap_vs_nongaap.png", "Figure 15: GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2024A–FY2031E)", width_in=5.8)

    # Cash Flow Statement Table
    cf_hdrs = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["GAAP Net Income", *[fmt_m(ws_cf.cell(6, c).value) for c in stmt_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_cf.cell(7, c).value) for c in stmt_cols]],
        ["Stock-Based Compensation", *[fmt_m(ws_cf.cell(9, c).value) for c in stmt_cols]],
        ["(Gains)/Losses Strategic Inv.", *[fmt_m(ws_cf.cell(10, c).value) for c in stmt_cols]],
        ["Working Cap. & Contract Costs", *[fmt_m(ws_cf.cell(8, c).value + sum(ws_cf.cell(r, c).value for r in range(11, 17))) for c in stmt_cols]],
        ["Operating Cash Flow (CFO)", *[fmt_m(ws_cf.cell(17, c).value) for c in stmt_cols]],
        ["Capital Expenditures", *[fmt_m(ws_cf.cell(20, c).value) for c in stmt_cols]],
        ["Acquisitions (Net of Cash)", *[fmt_m(ws_cf.cell(21, c).value) for c in stmt_cols]],
        ["Investing Cash Flow (CFI)", *[fmt_m(ws_cf.cell(24, c).value) for c in stmt_cols]],
        ["Debt Issuance / (Repayment)", *[fmt_m(ws_cf.cell(27, c).value + ws_cf.cell(28, c).value) for c in stmt_cols]],
        ["Share Repurchases (incl. ASR)", *[fmt_m(ws_cf.cell(29, c).value) for c in stmt_cols]],
        ["Cash Dividends Paid", *[fmt_m(ws_cf.cell(30, c).value) for c in stmt_cols]],
        ["Financing Cash Flow (CFF)", *[fmt_m(ws_cf.cell(32, c).value) for c in stmt_cols]],
        ["Ending Cash & Equivalents", *[fmt_m(ws_cf.cell(37, c).value) for c in stmt_cols]],
        ["Levered FCF (CFO - CapEx)", *[fmt_m(ws_cf.cell(40, c).value) for c in stmt_cols]],
        ["SBC-Adjusted Economic FCF", *[fmt_m(ws_cf.cell(43, c).value) for c in stmt_cols]],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[1.80] + [0.60] * 9,
        right_align_from=1, bold_rows={5, 8, 12, 13, 14, 15}, highlight_rows={5, 14, 15}, font_size=7.0,
        caption="Table 3: Consolidated Cash Flow Statement & Free Cash Flow Reconciliation (FY2023A–FY2031E, $M)",
        source="FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q, CRM_Financial_Model_2026-11-30.xlsx [ASSUMPTION]"
    )
    add_chart(doc, "chart_12_fcf_vs_sbc_adjusted_fcf.png", "Figure 16: Cash Flow Quality — Levered FCF vs. SBC-Adjusted True Economic FCF (FY2023A–FY2031E)", width_in=5.8)

    # Balance Sheet Table (include Q2 FY27A!)
    bs_cols_t = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY24A, FY25A, FY26A, Q2 FY27A, FY27E..FY31E
    bs_hdrs = ["Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q2 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents", *[fmt_m(ws_bs.cell(6, c).value) for c in bs_cols_t]],
        ["Marketable Securities", *[fmt_m(ws_bs.cell(7, c).value) for c in bs_cols_t]],
        ["Accounts Receivable, Net", *[fmt_m(ws_bs.cell(8, c).value) for c in bs_cols_t]],
        ["Total Current Assets", *[fmt_m(ws_bs.cell(11, c).value) for c in bs_cols_t]],
        ["Strategic Investments (Ventures)", *[fmt_m(ws_bs.cell(15, c).value) for c in bs_cols_t]],
        ["Goodwill & Acquired Intangibles", *[fmt_m(ws_bs.cell(16, c).value + ws_bs.cell(17, c).value) for c in bs_cols_t]],
        ["TOTAL ASSETS", *[fmt_m(ws_bs.cell(19, c).value) for c in bs_cols_t]],
        ["Unearned (Deferred) Revenue", *[fmt_m(ws_bs.cell(23, c).value) for c in bs_cols_t]],
        ["Total Current Liabilities", *[fmt_m(ws_bs.cell(25, c).value) for c in bs_cols_t]],
        ["Total Financial Debt (Curr.+LT)", *[fmt_m(ws_bs.cell(41, c).value) for c in bs_cols_t]],
        ["Operating Lease Liab. (ASC 842)", *[fmt_m(ws_bs.cell(46, c).value) for c in bs_cols_t]],
        ["TOTAL LIABILITIES", *[fmt_m(ws_bs.cell(29, c).value) for c in bs_cols_t]],
        ["TOTAL STOCKHOLDERS' EQUITY", *[fmt_m(ws_bs.cell(36, c).value) for c in bs_cols_t]],
        ["Balance Check (Assets - L&E)", *[f"{ws_bs.cell(38, c).value:.2f}" for c in bs_cols_t]],
        ["Net Financial Debt / (Cash)", *[fmt_m(ws_bs.cell(43, c).value) for c in bs_cols_t]],
        ["Net Debt / GAAP EBITDA (x)", *[f"{ws_bs.cell(45, c).value:.1f}x" for c in bs_cols_t]],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[1.80] + [0.60] * 9,
        right_align_from=1, bold_rows={3, 6, 8, 9, 11, 12, 13, 14}, highlight_rows={6, 13}, font_size=7.0,
        caption="Table 4: Consolidated Balance Sheet & Deleveraging Trajectory (FY2024A–FY2031E, $M; Exact Balance Check = 0.00)",
        source="FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q (Jul 31, 2026), CRM_Financial_Model_2026-11-30.xlsx [ASSUMPTION]"
    )
    add_chart(doc, "chart_14_debt_maturity_and_deleveraging.png", "Figure 17: Balance Sheet Recapitalization & Organic Deleveraging Path (FY2023A–FY2031E)", width_in=5.8)

    # =========================================================================
    # SECTION 7: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    add_heading_bar(doc, "7. SCENARIO ANALYSIS (BEAR / BASE / BULL)")
    add_body(doc, "Our workbook incorporates a single dynamic **Case selector** (Scenarios!B4: 1=Bear, 2=Base, 3=Bull) propagating live through all nine tabs. Across all three scenarios, the Balance Sheet balances to $0.00 in every historical and projected period. Weighting the scenarios **20% Bear / 60% Base / 20% Bull** yields a probability-weighted expected value of **$252.79/share**, corroborating our **$252.00** 12-month Price Target with a highly asymmetric **~3.8:1 upside/downside skew**.")
    sc_hdrs = ["Scenario (Case)", "Prob.", "FY26–31E Rev CAGR", "FY31E Rev ($B)", "FY31E GAAP EBIT M", "Term. g / Exit", "DCF Perp ($)", "Blended Target ($)", "vs. $198.21"]
    sc_rows = [
        ["Bear (Case 1 — Seat Compression)", "20%", f"{bear['rev_cagr_5y']:.1f}%", f"${bear['rev_fy23_31'][9]/1000:.1f}B", f"{bear['ebit_m_fy23_31'][9]:.1f}%", "2.00% / 11.0x", f"${bear['dcf_perp_px']:.2f}", f"${bear['target_rounded']:.2f}", f"{bear['implied_ret_pct']:+.1f}%"],
        ["Base (Case 2 — AI/Data Offset)",   "60%", f"{base['rev_cagr_5y']:.1f}%", f"${base['rev_fy23_31'][9]/1000:.1f}B", f"{base['ebit_m_fy23_31'][9]:.1f}%", "2.75% / 13.5x", f"${base['dcf_perp_px']:.2f}", f"${base['target_rounded']:.2f}", f"{base['implied_ret_pct']:+.1f}%"],
        ["Bull (Case 3 — Agentic Inflect.)", "20%", f"{bull['rev_cagr_5y']:.1f}%", f"${bull['rev_fy23_31'][9]/1000:.1f}B", f"{bull['ebit_m_fy23_31'][9]:.1f}%", "3.25% / 16.5x", f"${bull['dcf_perp_px']:.2f}", f"${bull['target_rounded']:.2f}", f"{bull['implied_ret_pct']:+.1f}%"],
        ["Probability-Weighted Expected",    "100%", "—", "—", "—", "—", "$261.17", "$252.79", "+27.5%"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[1.65, 0.45, 0.72, 0.68, 0.75, 0.82, 0.70, 0.75, 0.68],
        right_align_from=1, bold_rows={1, 3}, highlight_rows={3}, font_size=7.4,
        caption="Table 5: Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value",
        source="CRM_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs) [ASSUMPTION]"
    )
    add_chart(doc, "chart_16_scenario_comparison_rev_ebit.png", "Figure 18: Bear / Base / Bull Revenue & GAAP Operating Margin Trajectories (FY2026A–FY2031E)", width_in=5.9)

    # =========================================================================
    # SECTION 8: MULTI-METHODOLOGY VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "8. MULTI-METHODOLOGY VALUATION ANALYSIS")
    add_body(doc, "We value Salesforce using three anchored methodologies: **(1) DCF Perpetuity Growth (50% weight)**, **(2) DCF Exit EV/EBITDA Multiple (25% weight)**, and **(3) Enterprise Software Trading Comparables on EV/FY2027E GAAP EBITDA (25% weight)** — with Forward Non-GAAP P/E and Precedent Software M&A displayed as 0%-weighted cross-checks. Our valuation strictly expenses 100% of SBC ($4.16B–$4.87B/yr) inside GAAP EBIT and DCF UFCF, discounts cash flows on an End-of-Year (t = 1.0–5.0) schedule at a **9.27% gross-capitalization WACC**, excludes **$2,455 million** of ASC 842 operating lease liabilities from debt, and cleanly reconciles **$11,324 million** of non-operating Salesforce Ventures strategic investments in the EV bridge with zero double-counting.")

    # WACC Table
    w_rows = [
        ["Risk-Free Rate (US 10Y Treasury ^TNX, 2026-11-27)", "Rf", f"{ws_wacc['C6'].value*100:.2f}%", "Yahoo Finance ^TNX close 4.936%"],
        ["Equity Beta (5-Year Monthly vs. S&P 500)", "β", f"{ws_wacc['C7'].value:.2f}x", "Yahoo Finance 5Y monthly beta (1.233)"],
        ["Equity Risk Premium (US Implied ERP)", "ERP", f"{ws_wacc['C8'].value*100:.2f}%", "Damodaran US implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β × ERP)", "Ke", f"{ws_wacc['C9'].value*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (IG Senior Notes / Term Loan)", "Kd", f"{ws_wacc['C12'].value*100:.2f}%", "March 2026 Senior Notes 4.50%-6.70% & Term Loan 4.24%"],
        ["Marginal Corporate Tax Rate", "T", f"{ws_wacc['C13'].value*100:.2f}%", "Aligned with FY26A 21.7% effective rate"],
        ["After-Tax Cost of Debt = Kd × (1 - T)", "Kd(AT)", f"{ws_wacc['C14'].value*100:.2f}%", "Tax-adjusted cost of debt"],
        ["Gross Equity Weight = E / (E + D + P)", "We", f"{ws_wacc['D19'].value*100:.2f}%", "Market Cap $165,068M / Total Cap $204,356M"],
        ["Gross Debt Weight = D / (E + D + P)", "Wd", f"{ws_wacc['D20'].value*100:.2f}%", "Gross Financial Debt $39,288M (P = $0M, 0.00%)"],
        ["Weighted Average Cost of Capital (WACC)", "WACC", f"{ws_wacc['C30'].value*100:.2f}%", "80.77% × 10.47% + 19.23% × 4.21% = 9.27%"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Symbol", "Value", "Source / Basis"], w_rows,
        col_widths=[2.75, 0.65, 0.85, 2.95], right_align_from=2, bold_rows={3, 6, 9}, highlight_rows={9}, font_size=7.6,
        caption="Table 6: Gross-Capitalization WACC Build (E + D + P, As of 2026-11-27)",
        source="Yahoo Finance (^TNX, CRM beta), Q2 FY27 Form 10-Q Note 7, CRM_Financial_Model_2026-11-30.xlsx (WACC Tab)"
    )

    # DCF Explicit UFCF Table
    dcf_hdrs = ["DCF Explicit UFCF Build ($M)", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "5Y Sum"]
    dcf_cols = [2, 3, 4, 5, 6, 7]
    dcf_rows = [
        ["Total Revenue", *[fmt_m(ws_dcf.cell(26, c).value) for c in dcf_cols], f"{ws_dcf['H26'].value*100:.1f}% CAGR"],
        ["GAAP EBIT (After SBC & D&A)", *[fmt_m(ws_dcf.cell(27, c).value) for c in dcf_cols], f"{ws_dcf['H27'].value*100:.1f}% CAGR"],
        ["Less: Cash Taxes on EBIT (22.0%)", *[fmt_m(ws_dcf.cell(30, c).value) for c in dcf_cols], "—"],
        ["NOPAT (EBIAT)", *[fmt_m(ws_dcf.cell(31, c).value) for c in dcf_cols], fmt_m(ws_dcf["H31"].value)],
        ["Plus: Total D&A", *[fmt_m(ws_dcf.cell(32, c).value) for c in dcf_cols], fmt_m(sum(ws_dcf.cell(32, c).value for c in range(3, 8)))],
        ["Less: Capital Expenditures", *[fmt_m(ws_dcf.cell(33, c).value) for c in dcf_cols], fmt_m(sum(ws_dcf.cell(33, c).value for c in range(3, 8)))],
        ["Plus/(Less): Net Working Cap. CF", *[fmt_m(ws_dcf.cell(34, c).value) for c in dcf_cols], fmt_m(sum(ws_dcf.cell(34, c).value for c in range(3, 8)))],
        ["Unlevered FCF (SBC Expensed)", *[fmt_m(ws_dcf.cell(35, c).value) for c in dcf_cols], fmt_m(ws_dcf["H35"].value)],
        ["EOY Discount Factor (9.27%)", "—", *[f"{ws_dcf.cell(38, c).value:.4f}" for c in range(3, 8)], "—"],
        ["PV of Explicit UFCF ($M)", "—", *[fmt_m(ws_dcf.cell(39, c).value) for c in range(3, 8)], fmt_m(ws_dcf["H39"].value)],
        ["Memo: SBC Expensed ($0 Add-Back)", *[fmt_m(ws_dcf.cell(41, c).value) for c in dcf_cols], fmt_m(ws_dcf["H41"].value)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.00] + [0.72] * 6 + [0.88], right_align_from=1, bold_rows={3, 7, 9}, highlight_rows={7, 9}, font_size=7.3,
        caption="Table 7: Base Case 5-Year Explicit UFCF & EOY Present Value Schedule (SBC Strictly Expensed)",
        source="CRM_Financial_Model_2026-11-30.xlsx (DCF Tab) [ASSUMPTION]"
    )

    add_body(doc, "**Terminal Value Concentration Disclosure:** Under Base Case Perpetuity Growth (g = 2.75%, strictly below both WACC = 9.27% and Rf = 4.94%), PV of Terminal Value is **$178,306 million** (76.1% of $234,354 million implied EV), exceeding the 50%–70% mature-company diagnostic benchmark due to Salesforce's durable 9.1% top-line compounding and expanding GAAP margin trajectory. Per institutional best practice, we do NOT artificially alter WACC or g to suppress this informational diagnostic; instead, we cross-check directly against Exit EV/EBITDA (13.5x FY31E GAAP EBITDA discounted strictly at EOY t = 5.0 → **$269.02/share**, implying 2.96% perpetual growth) and 8-peer Trading Comparables (**$215.21/share**).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 19: 5×5 DCF Sensitivity Heatmap — Implied Share Price ($) by WACC & Terminal Growth (g)", width_in=5.6)

    # Trading Comps Table
    c_hdrs = ["Peer Company", "Mkt Cap ($B)", "EV ($B)", "NTM Gr.", "Gross M", "EBITDA M", "Rule 40", "EV/NTM Rev", "EV/NTM EBITDA", "Fwd P/E"]
    c_rows = []
    for r in range(6, 14):
        c_rows.append([
            ws_comps.cell(r, 1).value,
            f"${ws_comps.cell(r, 3).value/1000:,.1f}",
            f"${ws_comps.cell(r, 6).value/1000:,.1f}",
            fmt_p(ws_comps.cell(r, 9).value),
            fmt_p(ws_comps.cell(r, 10).value),
            fmt_p(ws_comps.cell(r, 12).value),
            fmt_p(ws_comps.cell(r, 14).value),
            f"{ws_comps.cell(r+18, 6).value:.1f}x",
            f"{ws_comps.cell(r+18, 8).value:.1f}x",
            f"{ws_comps.cell(r+18, 9).value:.1f}x",
        ])
    c_rows.append(["Peer 75th Percentile", "—", "—", fmt_p(ws_comps["I16"].value), fmt_p(ws_comps["J16"].value), fmt_p(ws_comps["L16"].value), fmt_p(ws_comps["N16"].value), f"{ws_comps['F34'].value:.1f}x", f"{ws_comps['H34'].value:.1f}x", f"{ws_comps['I34'].value:.1f}x"])
    c_rows.append(["Peer Median", "—", "—", fmt_p(ws_comps["I17"].value), fmt_p(ws_comps["J17"].value), fmt_p(ws_comps["L17"].value), fmt_p(ws_comps["N17"].value), f"{ws_comps['F35'].value:.1f}x", f"{ws_comps['H35'].value:.1f}x", f"{ws_comps['I35'].value:.1f}x"])
    c_rows.append(["Peer 25th Percentile", "—", "—", fmt_p(ws_comps["I18"].value), fmt_p(ws_comps["J18"].value), fmt_p(ws_comps["L18"].value), fmt_p(ws_comps["N18"].value), f"{ws_comps['F36'].value:.1f}x", f"{ws_comps['H36'].value:.1f}x", f"{ws_comps['I36'].value:.1f}x"])
    c_rows.append(["Salesforce (CRM) — Subject", "$165.1", "$181.6", "11.4%*", fmt_p(ws_comps["J20"].value), fmt_p(ws_comps["L20"].value), "45.9%*", f"{ws_comps['F38'].value:.1f}x", f"{ws_comps['H38'].value:.1f}x", f"{ws_comps['I38'].value:.1f}x"])
    add_styled_table(
        doc, c_hdrs, c_rows,
        col_widths=[1.48, 0.65, 0.65, 0.56, 0.56, 0.62, 0.58, 0.68, 0.78, 0.64],
        right_align_from=1, bold_rows={9, 11}, highlight_rows={11}, font_size=7.0,
        caption="Table 8: Enterprise Software Comparable Company Analysis (As of 2026-11-27 Close; *CRM FY27E YoY & Rule of 40)",
        source="Yahoo Finance (2026-11-27; SAP EUR normalized @ 1.0884 USD/EUR), CRM_Financial_Model_2026-11-30.xlsx"
    )

    # Valuation Summary Reconciliation Table
    vs_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Key Basis / Rationale"]
    vs_rows = [
        ["DCF — Perpetuity Growth (SBC Exp.)", fmt_d2(ws_val["B13"].value), fmt_d2(ws_val["C13"].value), fmt_d2(ws_val["D13"].value), "50%", fmt_d2(ws_val["F13"].value), "WACC 9.27%, g 2.75%, EOY t=1..5"],
        ["DCF — Exit EV/EBITDA (13.5x)", fmt_d2(ws_val["B14"].value), fmt_d2(ws_val["C14"].value), fmt_d2(ws_val["D14"].value), "25%", fmt_d2(ws_val["F14"].value), "13.5x FY31E GAAP EBITDA (EOY t=5)"],
        ["Trading Comps — EV/FY27E EBITDA", fmt_d2(ws_val["B15"].value), fmt_d2(ws_val["C15"].value), fmt_d2(ws_val["D15"].value), "25%", fmt_d2(ws_val["F15"].value), "14.68x (-5% disc. vs. 15.45x med.)"],
        ["Trading Comps — Fwd Non-GAAP P/E", fmt_d2(ws_val["B16"].value), fmt_d2(ws_val["C16"].value), fmt_d2(ws_val["D16"].value), "0%", "$0.00", "Cross-check only (excludes SBC)"],
        ["Precedent Software M&A (16x–22x)", fmt_d2(ws_val["B18"].value), fmt_d2(ws_val["C18"].value), fmt_d2(ws_val["D18"].value), "0%", "$0.00", "0% weight (mega-cap unlikely takeout)"],
        ["Blended 12M Target (Rounded $252)", fmt_d2(ws_val["B19"].value), fmt_d2(ws_val["C19"].value), "$294.89", "100%", fmt_d2(ws_val["F19"].value), "Rounded: $252.00 (+27.1% | BUY)"],
    ]
    add_styled_table(
        doc, vs_hdrs, vs_rows,
        col_widths=[1.85, 0.68, 0.72, 0.72, 0.55, 0.88, 1.80],
        right_align_from=1, bold_rows={0, 1, 2, 5}, highlight_rows={5}, font_size=7.4,
        caption="Table 9: Multi-Methodology Valuation Reconciliation & 12-Month Target Price ($252.00)",
        source="CRM_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab) [ASSUMPTION]"
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20: Multi-Methodology Valuation Football Field ($/Share vs. $198.21 Current & $252.00 Target)", width_in=5.9)
    add_body(doc, "**Stress Tests — Strategic Investments Haircut & Pending Braze Acquisition:** Applying a conservative 25% private-market illiquidity and tax haircut to Salesforce Ventures' $11,324 million portfolio (-$2,831 million) reduces our target price by just **-$3.40/share** to **$248.60** (+25.4% upside, BUY rating intact). Separately, funding the pending **$5.66 billion** all-cash Braze acquisition (expected FY2028 close) out of balance sheet cash or incremental debt raises pro-forma Net Financial Debt / FY2027E GAAP EBITDA modestly from **2.09x** to **2.51x** — comfortably manageable given $15B–$22B annual Levered FCF.")

    # =========================================================================
    # SECTION 9: CATALYSTS & RISK ASSESSMENT (Task 1 Section 9)
    # =========================================================================
    add_heading_bar(doc, "9. CATALYSTS & COMPREHENSIVE RISK ASSESSMENT")
    add_subhead(doc, "9.1 Upcoming Investment Catalysts")
    add_bullet(doc, "**Early December 2026 — Q3 FY2027 Earnings Release (Imminent):** Key proof point on ~14% cRPO growth guidance, crossing $4.0B combined AI & Data ARR, and final ~23M share delivery completing the $25.0B ASR.")
    add_bullet(doc, "**Late February / Early March 2027 — FY2027 Results & Initial FY2028 Guidance:** Establishes first post-Informatica organic growth baseline and Agentforce consumption revenue contribution.")
    add_bullet(doc, "**H1 Calendar 2027 — Braze Stockholder Vote & Regulatory Approval:** Progress toward FY2028 closing to revitalize Marketing & Commerce growth above mid-single digits.")
    add_bullet(doc, "**FY2028–FY2029 — Organic Debt Retirement:** Cash accumulation ahead of $6.0B in 2028 Senior Note maturities removes post-ASR leverage overhang.")
    add_subhead(doc, "9.2 Comprehensive Risk Matrix (12 Risks Across 4 Categories)")
    render_md_lines(doc, sections.get("9", []))

    # =========================================================================
    # APPENDICES: DATA SOURCES & MANDATORY DISCLOSURES
    # =========================================================================
    add_heading_bar(doc, "APPENDIX A: DATA SOURCES & PRIMARY FILING REFERENCES")
    render_md_lines(doc, sections.get("10", []))

    add_heading_bar(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE):** This initiating coverage report, accompanying financial model (CRM_Financial_Model_2026-11-30.xlsx), valuation analysis, and investment thesis are staged strictly as internal research drafts prepared for human analyst verification and sign-off ([ANALYST NAME — REVIEW REQUIRED]). Nothing contained herein constitutes personalized investment advice, an offer to buy or sell any security, or a solicitation of any investment strategy.")
    add_body(doc, "**Methodology & Rating Definitions:** Ratings follow a standardized 12-month expected price return scale: **BUY** (>= +15.0%), **HOLD** (-10.0% to +15.0%), and **SELL** (<= -10.0%). All forward financial projections, growth rates, margin assumptions, terminal multiples, and discount-rate inputs marked [ASSUMPTION] reflect analyst estimates subject to material revision as market conditions, macroeconomic interest rates, competitive dynamics, and M&A outcomes evolve. Historical financial figures are extracted verbatim from SEC EDGAR primary filings (CIK 0001108524) and verified market data as of November 27, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in all intrinsic DCF Unlevered Free Cash Flow calculations.")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved Word initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
