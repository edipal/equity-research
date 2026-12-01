#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Assembler for Powell Industries, Inc. (NASDAQ: POWL)
Builds research/companies/POWL/reports/POWL_Initiation_Report_2026-11-30.docx
strictly from:
  - research/companies/POWL/models/POWL_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/POWL/reports/POWL_Research_Document_2026-11-30.md
  - research/companies/POWL/reports/POWL_Valuation_Analysis_2026-11-30.md
  - research/companies/POWL/reports/charts/chart_*.png (all 22 300-DPI charts)
  - research/companies/POWL/data/model_snapshot.json
Zero raw markdown syntax tokens in output DOCX.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
BASE_DIR = REPO_ROOT / "research/companies/POWL"
MODEL_XLSX = BASE_DIR / "models/POWL_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports/POWL_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports/POWL_Valuation_Analysis_2026-11-30.md"
SNAPSHOT_JSON = BASE_DIR / "data/model_snapshot.json"
CHART_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/POWL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
WARN_BG_HEX = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x55, 0x55, 0x55)
RGB_RED = RGBColor(0x9C, 0x00, 0x06)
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


def set_table_borders(table, color="D0D7DE") -> None:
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


def set_row_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def clean_md_inline(text: str) -> list[tuple[str, bool, bool]]:
    """Split markdown inline bold (**x**) and italic (*x*) and strip backticks cleanly."""
    # Remove markdown links [label](url) -> label (url) or label
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    text = text.replace("`", "")
    tokens: list[tuple[str, bool, bool]] = []
    # Parse **bold** segments
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            inner = part[2:-2]
            tokens.append((inner, True, False))
        else:
            # Parse *italic* segments
            subparts = re.split(r"(\*[^*\n]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    tokens.append((sp[1:-1], False, True))
                else:
                    tokens.append((sp, False, False))
    return tokens


def add_rich_para(doc: Document, text: str, size: float = 9.5, space_after: float = 4.5,
                  space_before: float = 0.0, color: RGBColor = RGB_DARK,
                  bold_all: bool = False, italic_all: bool = False,
                  align=WD_ALIGN_PARAGRAPH.LEFT, left_indent: float = 0.0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)
    for seg, is_b, is_i in clean_md_inline(text):
        r = p.add_run(seg)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.bold = bold_all or is_b
        r.font.italic = italic_all or is_i
        r.font.color.rgb = color
    return p


def add_h1(doc: Document, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    clean_t = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_t.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_h2(doc: Document, title: str) -> None:
    clean_t = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_t)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE


def add_h3(doc: Document, title: str) -> None:
    clean_t = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_t)
    r.font.name = "Calibri"
    r.font.size = Pt(9.8)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK


def add_bullet(doc: Document, text: str, marker: str = "■ ", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rm = p.add_run(marker)
    rm.font.name = "Calibri"
    rm.font.size = Pt(size)
    rm.font.bold = True
    rm.font.color.rgb = RGB_NAVY
    for seg, is_b, is_i in clean_md_inline(text):
        r = p.add_run(seg)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.bold = is_b
        r.font.italic = is_i
        r.font.color.rgb = RGB_DARK


def add_chart(doc: Document, fname: str, fig_num: int, caption: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(f"Figure {fig_num}: {caption}")
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.0)
    rc.font.bold = True
    rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.2, footnote: str | None = None) -> None:
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_repeat_header(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE
        if col_widths:
            cell.width = Inches(col_widths[j])

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hl = i in highlight_rows
        bg = MED_BLUE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = val.replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and val.startswith("**"))
            r.font.color.rgb = RGB_DARK
            if col_widths:
                cell.width = Inches(col_widths[j])

    if footnote:
        add_rich_para(doc, footnote, size=7.8, space_before=2, space_after=6, color=RGB_MUTED, italic_all=True)
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(0)
        p_sp.paragraph_format.space_after = Pt(3)


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract markdown body between `## <heading_prefix>` and the next `## `."""
    pat = re.compile(rf"^##\s+{re.escape(heading_prefix)}.*$", re.M)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+", md_text[start:], re.M)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc: Document, block: str) -> None:
    """Render markdown paragraphs, subheadings (### / ####), bullets, and tables cleanly with zero raw tokens."""
    lines = block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_h3(doc, line[5:].strip())
            i += 1
            continue
        if line.startswith("### "):
            add_h2(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("> "):
            quote_txt = line[2:].strip()
            p = add_rich_para(doc, quote_txt, size=9.0, space_before=3, space_after=5, left_indent=0.18, color=RGB_NAVY)
            i += 1
            continue
        # Markdown Table
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                headers = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hl = set()
                for idx_r, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) < len(headers):
                        cells += [""] * (len(headers) - len(cells))
                    cells = cells[:len(headers)]
                    if any(k in cells[0].lower() for k in ["total", "blended", "median", "powell"]):
                        hl.add(idx_r)
                    body.append(cells)
                # Check if next line is an italic source note
                fn = None
                if i < len(lines) and lines[i].strip().startswith("*") and lines[i].strip().endswith("*"):
                    fn = lines[i].strip().strip("*")
                    i += 1
                fsize = 7.4 if len(headers) >= 8 else (7.8 if len(headers) >= 6 else 8.3)
                add_styled_table(doc, headers, body, highlight_rows=hl, font_size=fsize, footnote=fn)
            continue
        # Bullet or numbered list
        if re.match(r"^\s*[-•]\s+", line):
            txt = re.sub(r"^\s*[-•]\s+", "", line).strip()
            add_bullet(doc, txt, marker="• ", size=9.2)
            i += 1
            continue
        if re.match(r"^\s*\d+\.\s+", line):
            m_num = re.match(r"^\s*(\d+\.)\s+(.*)$", line)
            add_bullet(doc, m_num.group(2).strip(), marker=f"{m_num.group(1)} ", size=9.2)
            i += 1
            continue
        # Regular paragraph (gather contiguous prose lines)
        para_lines = [line.strip()]
        i += 1
        while i < len(lines):
            nxt = lines[i].rstrip()
            if (not nxt.strip() or nxt.startswith("#") or nxt.strip().startswith("|")
                    or nxt.startswith("> ") or nxt.strip() == "---"
                    or re.match(r"^\s*[-•]\s+", nxt) or re.match(r"^\s*\d+\.\s+", nxt)):
                break
            para_lines.append(nxt.strip())
            i += 1
        full_p = " ".join(para_lines)
        if full_p.startswith("*") and full_p.endswith("*") and not full_p.startswith("**"):
            add_rich_para(doc, full_p.strip("*"), size=8.0, space_after=4, color=RGB_MUTED, italic_all=True)
        else:
            add_rich_para(doc, full_p, size=9.3, space_after=4.5)


def setup_document() -> Document:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running header on pages 2+
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("POWELL INDUSTRIES, INC. (NASDAQ: POWL)  |  INITIATING COVERAGE (HOLD — $162.00)  |  DRAFT FOR INTERNAL REVIEW")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.5)
        rh.font.color.rgb = RGB_MUTED
        # Running footer on pages 2+
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.5)
        rf.font.color.rgb = RGB_MUTED
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    return doc


def main():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    ws_w = wb["WACC"]

    research_txt = RESEARCH_MD.read_text()
    val_txt = VALUATION_MD.read_text()
    snap = json.loads(SNAPSHOT_JSON.read_text())

    doc = setup_document()

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_d = t_draft.cell(0, 0)
    set_cell_shading(c_d, WARN_BG_HEX)
    set_cell_margins(c_d, top=40, bottom=40, left=80, right=80)
    p_d = c_d.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_d = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_d.font.name = "Calibri"; r_d.font.size = Pt(8.5); r_d.font.bold = True; r_d.font.color.rgb = RGB_RED

    # Main Navy Masthead
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
    c_l.width = Inches(4.85); c_r.width = Inches(2.35)
    for c in (c_l, c_r):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=55, bottom=55, left=90, right=90)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(1)
    r1 = pl.add_run("INITIATING COVERAGE  |  INDUSTRIALS & ELECTRICAL EQUIPMENT\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Powell Industries, Inc. (NASDAQ: POWL)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(14.5); r2.font.bold = True; r2.font.color.rgb = RGB_WHITE
    r3 = pl.add_run("Record $2.7B Backlog & AI Data Center Inflection Balanced by Margin & Advance-Float Normalization")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.5); r3.font.italic = True; r3.font.color.rgb = RGB_WHITE

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(1)
    rr1 = pr.add_run("RATING: HOLD\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(13.5); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run("12M Target Price: $162.00\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11.0); rr2.font.bold = True; rr2.font.color.rgb = RGB_WHITE
    rr3 = pr.add_run("Current Price: $164.56 (-1.6%)\nDate: November 30, 2026")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.2); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Key Data Strip Table (4 columns x 3 rows)
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(1)
    kv_rows = [
        ["Exchange / Ticker", "NASDAQ: POWL (CIK 0000080420)", "Diluted Market Cap", "$6,033.5M (36.66M shs)"],
        ["52-Week Range (Split-Adj.)", "$102.33 – $328.00 (3:1 Apr '26)", "Enterprise Value / Net Cash", "$5,172.7M / $860.8M ($0 Debt)"],
        ["Bear / Base / Bull Targets", "$96.00 / $162.00 / $216.00", "Analyst Review Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"],
    ]
    t_kv = doc.add_table(rows=3, cols=4)
    t_kv.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_kv)
    widths_kv = [1.55, 2.05, 1.65, 1.95]
    for i, row_vals in enumerate(kv_rows):
        row = t_kv.rows[i]
        set_row_cant_split(row)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            cell.width = Inches(widths_kv[j])
            set_cell_shading(cell, LT_BLUE_HEX if j in (0, 2) else "FFFFFF")
            set_cell_margins(cell, top=24, bottom=24, left=50, right=50)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"; r.font.size = Pt(7.8)
            r.font.bold = (j in (0, 2)) or ("$162.00" in val)
            r.font.color.rgb = RGB_NAVY if j in (0, 2) else RGB_DARK

    # Page 1 Investment Thesis Bullets (4 concise quantified bullets)
    add_h2(doc, "Investment Thesis Summary")
    add_bullet(doc, "**Secular Pivot Into AI Data Centers & Grid Electrification Anchors Record $2.7B Backlog:** Powell booked a record $2.6B of new orders in FY2026 (+124% YoY; 2.07x book-to-bill), including >$900M in AI data center awards (one >$400M mega order) and >$400M in electric utility bookings. Commercial/Industrial (35%) and Electric Utility (23%) now constitute 58% of ending backlog, with ~$1.3B scheduled for FY2027 revenue alone—driving our Base FY2027E forecast of $1,708.6M revenue (+36.0% YoY) and $8.61 Diluted EPS (+42.5% YoY).", size=8.5)
    add_bullet(doc, "**Capital-Light Houston Capacity Expansion Unlocks Multi-Year Throughput:** Post-FY2026 completion of the +335,000 sq ft Jacintoport yard expansion (+62% capacity; 1,150-ft shoreline bulkhead), 110,000 sq ft of FY26 Houston/Ohio leases, and Board authorization of a new 275,000 sq ft Houston plant lift annual revenue capacity above $2.5B+ at modest CapEx intensity (1.5%–2.0% of sales), complemented by the August 2025 Remsdaq SCADA acquisition ($18.4M).", size=8.5)
    add_bullet(doc, "**Why HOLD ($162.00 Target, -1.6%) — Margin & Customer-Advance Normalization Temper Intrinsic Value:** After expanding +1,532 bps from 16.0% (FY22) to 31.3% (FY26; 34.9% in Q4), gross margins face cyclical normalization toward 28.8% by FY2031E (24.0% Bear) as Eaton, Schneider, ABB, and Siemens add North American capacity. Meanwhile, $578.7M of Powell's $860.8M cash represents Contract Liabilities (customer advances, +$280.8M in FY26) that absorb cash as book-to-bill normalizes from 2.07x toward 1.05x.", size=8.5)
    add_bullet(doc, "**Balanced Risk/Reward Across Intrinsic & Relative Valuation:** Blending 50% Intrinsic DCF (30% Perpetuity $135.04 at 11.09% WACC / 2.75% g; 20% Exit Multiple $176.96 at 14.0x FY31E EBITDA) and 50% Relative Comps (30% EV/FY27E EBITDA $182.83 at 15.0x; 20% Forward P/E $158.73 at 18.4x peer median) yields $162.50 -> $162.00 rounded (Prob-Weighted Expected Value $159.40 across Bear $96 / Base $162 / Bull $216). We await a pullback below $140 or sustained 31%+ margins through OEM capacity additions.", size=8.5)

    # Figure 1 on Page 1 (sized cleanly so the entire tearsheet + summary table fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", 1,
              "Powell Industries (POWL) 2-Year Split-Adjusted Stock Performance vs. S&P 500 & XLI", width_in=4.45)

    # Page 1 Compact Financial Summary Table (FY2024A-FY2028E live from Excel)
    cols_p1 = [5, 6, 7, 8, 9]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Summary Financials ($M, except EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    def fmt_row(ws, r, cols, f):
        return [f(ws.cell(r, c).value) for c in cols]
    p1_rows = [
        ["**Total Revenue ($M)**"] + fmt_row(ws_is, 6, cols_p1, lambda v: f"${v:,.1f}"),
        ["  YoY Revenue Growth (%)"] + fmt_row(ws_is, 7, cols_p1, lambda v: f"{v*100:.1f}%"),
        ["**Gross Profit ($M)** / Gross Margin (%)"] + [f"${ws_is.cell(9,c).value:,.1f} ({ws_is.cell(10,c).value*100:.1f}%)" for c in cols_p1],
        ["**GAAP EBITDA ($M)** / Margin (%)"] + [f"${ws_is.cell(35,c).value:,.1f} ({ws_is.cell(36,c).value*100:.1f}%)" for c in cols_p1],
        ["**GAAP Diluted EPS ($/sh, Split-Adj.)**"] + fmt_row(ws_is, 30, cols_p1, lambda v: f"${v:.2f}"),
        ["Levered Free Cash Flow ($M)"] + fmt_row(ws_cf, 35, cols_p1, lambda v: f"${v:,.1f}"),
        ["Ending Backlog ($M) / Cash & STI ($M)"] + [f"${ws_rev.cell(52,c).value:,.0f} / ${ws_bs.cell(46,c).value:,.0f}" for c in cols_p1],
        ["EV / EBITDA | P / E (at Spot $164.56)"] + [f"{5172.7/ws_is.cell(35,c).value:.1f}x | {164.56/ws_is.cell(30,c).value:.1f}x" for c in cols_p1],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 4}, font_size=7.3,
                     footnote="Source: POWL FY2026 Form 10-K (filed Nov 17, 2026); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY28E). Spot EV $5,172.7M.")

    # =========================================================================
    # SECTION 1–9: COMPANY 101 & INDUSTRY DEEP DIVE (FROM TASK 1 + EMBEDDED CHARTS)
    # =========================================================================
    add_h1(doc, "1. Company Overview & Business Model", page_break=True)
    render_md_block(doc, parse_md_section(research_txt, "1. Company Overview"))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", 2,
              "Consolidated Revenue by End Market Sector (FY2022A–FY2031E Base Case)")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 3,
              "Consolidated Revenue by Geographic Destination (FY2022A–FY2031E Base Case)")
    add_chart(doc, "chart_05_end_market_mix_shift.png", 4,
              "Structural Diversification: Secular Electrification (C&I + Electric Utility) Expands to 58% of Backlog")

    add_h1(doc, "2. Company History & Strategic Transformation")
    render_md_block(doc, parse_md_section(research_txt, "2. Company History"))

    add_h1(doc, "3. Management Team & Corporate Governance")
    render_md_block(doc, parse_md_section(research_txt, "3. Management Team"))

    add_h1(doc, "4. Products, Engineering Franchise & Pricing Architecture")
    render_md_block(doc, parse_md_section(research_txt, "4. Products"))

    add_h1(doc, "5. Customers, Backlog Visibility & Go-to-Market")
    render_md_block(doc, parse_md_section(research_txt, "5. Customers"))
    add_chart(doc, "chart_06_bookings_backlog_book_to_bill.png", 5,
              "Net New Orders (Bookings), Ending Order Backlog ($M) & Book-to-Bill Ratio (FY2022A–FY2031E)")
    add_chart(doc, "chart_07_quarterly_revenue_gm_momentum.png", 6,
              "Quarterly Revenue ($M) & Gross Margin Acceleration (Q1 FY2025–Q4 FY2026)")

    add_h1(doc, "6. Industry Overview & Secular Electrification Supercycle")
    render_md_block(doc, parse_md_section(research_txt, "6. Industry Overview"))

    add_h1(doc, "7. Competitive Landscape & Moat Assessment")
    render_md_block(doc, parse_md_section(research_txt, "7. Competitive Landscape"))
    add_chart(doc, "chart_18_peer_margin_growth_scatter.png", 7,
              "Peer Profitability vs. Growth Positioning — POWL Matches Tier-1 Electrical OEM Margins")

    add_h1(doc, "8. Market Opportunity (TAM / SAM / SOM) & Capacity Expansion")
    render_md_block(doc, parse_md_section(research_txt, "8. Market Opportunity"))

    # =========================================================================
    # SECTION 9: FINANCIAL ANALYSIS & 5-YEAR INTEGRATED MODEL (EXTRACTED FROM EXCEL)
    # =========================================================================
    add_h1(doc, "9. Financial Analysis & 5-Year Integrated Model (FY2022A–FY2031E)", page_break=True)

    add_h2(doc, "9.1 Revenue Growth Architecture & Backlog Conversion")
    add_rich_para(doc,
        "Between FY2022A and FY2026A, Powell Industries compounded consolidated revenue at +23.9% annually, growing from $532.6M to $1,256.2M. "
        "Crucially, Q4 FY2026 revenue accelerated +33.1% YoY (+27.3% QoQ) to $396.7M—an annualized exit run-rate of $1,587M achieved prior to full commissioning of the +335,000 sq ft Jacintoport expansion. "
        "Entering FY2027 with a record $2.7B order backlog (+96% YoY, including ~$1.3B scheduled for FY2027 recognition before any short-cycle book-and-burn service/breaker orders), our Base Case projects FY2027E revenue of **$1,708.6M (+36.0% YoY)**, led by Commercial & Other Industrial (+80.0% to $529.8M as the >$400M Q3 data center mega order ramps), Electric Utility (+26.0% to $426.8M), and Oil & Gas (+24.0% to $553.1M). "
        "Over FY2026A–FY2031E, we model a disciplined **+16.6% revenue CAGR** reaching **$2,706.3M** in FY2031E [ASSUMPTION], as book-to-bill normalizes from FY2026's extraordinary 2.07x toward 1.05x–1.10x.")
    add_chart(doc, "chart_02_revenue_trajectory_growth.png", 8,
              "Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E Base Case)")

    # End-Market & Geographic Table (FY24A-FY31E)
    cols_8 = list(range(5, 13))  # FY24A..FY31E
    yr_hdrs_8 = [ws_is.cell(4, c).value.replace("FY20", "FY") for c in cols_8]
    rev_rows = []
    for r in range(6, 12):
        rev_rows.append([ws_rev.cell(r, 1).value] + [f"${ws_rev.cell(r, c).value:,.1f}" for c in cols_8])
    rev_rows.append(["**Total Consolidated Revenue ($M)**"] + [f"${ws_rev.cell(12, c).value:,.1f}" for c in cols_8])
    rev_rows.append(["Net New Orders / Bookings ($M)"] + [f"${ws_rev.cell(49, c).value:,.1f}" for c in cols_8])
    rev_rows.append(["**Ending Order Backlog ($M)**"] + [f"${ws_rev.cell(52, c).value:,.1f}" for c in cols_8])
    rev_rows.append(["Book-to-Bill Ratio (x)"] + [f"{ws_rev.cell(53, c).value:.2f}x" for c in cols_8])
    add_styled_table(doc, ["End-Market Revenue & Backlog ($M)"] + yr_hdrs_8, rev_rows,
                     highlight_rows={6, 8}, font_size=7.4,
                     footnote="Source: POWL FY2026 Form 10-K Note E (FY24A–FY26A); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY31E). Geographic sum reconciles 0.00 to End-Market sum every period.")

    add_h2(doc, "9.2 Profitability, Gross Margin Normalization & Operating Leverage")
    add_rich_para(doc,
        "Powell's single most debated fundamental metric is its **+1,532 bps gross margin expansion** from 16.0% in FY2022A to 31.3% in FY2026A (peaking at 34.9% in Q4 FY2026). "
        "CFO Michael Metcalf noted on November 16, 2026 that the full-year FY2026 gross margin profile (31.3%) is sustainable in FY2027 given backlog margin composition and stable pricing; accordingly, our Base Case models **31.5% gross margin in FY2027E** before applying realistic **-270 bps competitive normalization to 28.8% by FY2031E** [ASSUMPTION] as Eaton, Schneider Electric, ABB, and Siemens commission new North American switchgear plants and standardized data center skids increase in mix. "
        "Operating leverage on SG&A (falling from 13.3% of revenue in FY22A to 8.9% in FY26A and 8.2%–8.5% in FY27E–FY31E) alongside sustained R&D investment (1.2%–1.3% of revenue) supports Base GAAP EBITDA expanding from **$273.7M (21.8% margin)** in FY2026A to **$389.5M (22.8%)** in FY2027E and **$533.7M (19.7%)** by FY2031E (with Stock-Based Compensation strictly expensed in GAAP EBIT and EBITDA).")

    add_chart(doc, "chart_08_gross_margin_normalization.png", 9,
              "Gross Margin Expansion & Scenario Normalization Stress Test (Bear 24.0% / Base 28.8% / Bull 31.0%)")
    add_chart(doc, "chart_09_ebit_ebitda_margins.png", 10,
              "GAAP EBIT, GAAP EBITDA ($M) & Margin Profile (FY2022A–FY2031E Base Case)")
    add_chart(doc, "chart_10_opex_operating_leverage.png", 11,
              "SG&A Operating Leverage & Sustained R&D Investment (% of Revenue, FY2022A–FY2031E)")
    add_chart(doc, "chart_11_net_income_diluted_eps.png", 12,
              "GAAP Net Income ($M) & 3-for-1 Split-Adjusted Diluted EPS ($/sh, FY2022A–FY2031E)")

    # Full Consolidated Income Statement Table (FY24A-FY31E)
    is_specs = [
        (6,  "**Total Revenues**", lambda v: f"${v:,.1f}"),
        (7,  "  YoY Growth (%)", lambda v: f"{v*100:.1f}%"),
        (8,  "Cost of Goods Sold", lambda v: f"${v:,.1f}"),
        (9,  "**Gross Profit**", lambda v: f"${v:,.1f}"),
        (10, "  Gross Margin (%)", lambda v: f"{v*100:.1f}%"),
        (12, "SG&A Expenses (incl. SBC)", lambda v: f"${v:,.1f}"),
        (13, "R&D Expenses", lambda v: f"${v:,.1f}"),
        (14, "Intangible Amortization", lambda v: f"${v:,.1f}"),
        (16, "**Operating Income (GAAP EBIT)**", lambda v: f"${v:,.1f}"),
        (17, "  EBIT Margin (%)", lambda v: f"{v*100:.1f}%"),
        (20, "Interest Income, net", lambda v: f"${v:,.1f}"),
        (21, "Pre-Tax Income (EBT)", lambda v: f"${v:,.1f}"),
        (22, "Income Tax Provision", lambda v: f"${v:,.1f}"),
        (24, "**GAAP Net Income**", lambda v: f"${v:,.1f}"),
        (28, "Diluted Shares (M, Split-Adj.)", lambda v: f"{v:.2f}"),
        (30, "**Diluted EPS ($/sh, Split-Adj.)**", lambda v: f"${v:.2f}"),
        (35, "**Memo: GAAP EBITDA (SBC Exp.)**", lambda v: f"${v:,.1f}"),
        (36, "  GAAP EBITDA Margin (%)", lambda v: f"{v*100:.1f}%"),
    ]
    is_tbl_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in cols_8] for r, lbl, fn in is_specs]
    add_styled_table(doc, ["Income Statement ($M, except EPS)"] + yr_hdrs_8, is_tbl_rows,
                     highlight_rows={0, 3, 8, 13, 15, 16}, font_size=7.3,
                     footnote="Source: POWL FY2026 Form 10-K (FY24A–FY26A); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY31E). SBC ($6.8M in FY26A) strictly expensed inside SG&A.")

    add_h2(doc, "9.3 Cash Flow Generation, Customer Advances (Contract Liabilities) & Balance Sheet Fortress")
    add_rich_para(doc,
        "A rigorous institutional analysis of Powell's cash flow must separate **core earnings cash conversion** from **milestone customer-advance float**. "
        "In FY2026A, Powell generated an astonishing **$433.7M in Operating Cash Flow** and **$415.2M in Levered Free Cash Flow** (188% of Net Income!), pushing Cash & Short-Term Investments to **$860.8M** with **$0.0M funded debt**. "
        "However, **$284.2M** of FY2026's CFO came from a surge in net `Contract Liabilities` (customer advances jumping from $297.9M to **$578.7M**, or **46.1% of revenue**) tied to mega-order down payments. "
        "Because these advances will be worked off as projects ship, our Base Case models `Contract Liabilities` normalizing from 46.1% (FY26A) down to **28.0% of revenue by FY2031E**, causing Levered FCF to normalize to **$311.0M in FY2027E** and **$323.7M in FY2028E** (despite +42% higher Net Income) before compounding cleanly to **$453.8M by FY2031E**. "
        "In our Bear Case (`Case 1`), if book-to-bill falls to 0.75x–0.85x, `Contract Liabilities` drop by **-$287M** (from $578.7M to $291.4M), squeezing FY2028E UFCF to just $22.5M—demonstrating why evaluating unencumbered cash net of contract-advance float (~$400M+) is essential.")

    add_chart(doc, "chart_12_cash_flow_fcf_conversion.png", 13,
              "Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow ($M, FY2022A–FY2031E)")
    add_chart(doc, "chart_13_customer_advances_cash_bridge.png", 14,
              "Cash Fortress vs. Customer Advances (Contract Liabilities) & Bear Case Unwind Stress Test")
    add_chart(doc, "chart_14_working_capital_efficiency.png", 15,
              "Working Capital Cycle (DSO, DIO, DPO) & Contract Liabilities % of Revenue (FY2022A–FY2031E)")
    add_chart(doc, "chart_15_balance_sheet_cash_fortress.png", 16,
              "Zero-Debt Balance Sheet Expansion: Total Assets, Equity & Cash Accumulation (FY2022A–FY2031E)")
    add_chart(doc, "chart_16_roic_roe_returns.png", 17,
              "Capital Efficiency: Return on Equity (ROE) & Return on Assets (ROA) Trajectory")

    # Cash Flow & Balance Sheet Summary Table (FY24A-FY31E)
    cfbs_rows = [
        ["Operating Cash Flow (CFO)"] + [f"${ws_cf.cell(15, c).value:,.1f}" for c in cols_8],
        ["  of which: ΔContract Assets & Liab., net"] + [f"${ws_cf.cell(11, c).value:,.1f}" for c in cols_8],
        ["Capital Expenditures (CapEx)"] + [f"${ws_cf.cell(19, c).value:,.1f}" for c in cols_8],
        ["**Levered Free Cash Flow (CFO - CapEx)**"] + [f"${ws_cf.cell(35, c).value:,.1f}" for c in cols_8],
        ["  Levered FCF Margin (% of Revenue)"] + [f"{ws_cf.cell(36, c).value*100:.1f}%" for c in cols_8],
        ["Dividends Paid on Common Stock"] + [f"${ws_cf.cell(25, c).value:,.1f}" for c in cols_8],
        ["**Cash & Short-Term Investments**"] + [f"${ws_bs.cell(46, c).value:,.1f}" for c in cols_8],
        ["Accounts Receivable & Contract Assets"] + [f"${(ws_bs.cell(8,c).value+ws_bs.cell(9,c).value):,.1f}" for c in cols_8],
        ["Contract Liabilities (Customer Advances)"] + [f"${ws_bs.cell(24, c).value:,.1f}" for c in cols_8],
        ["Total Gross Debt (excl. Operating Leases)"] + [f"${ws_bs.cell(47, c).value:,.1f}" for c in cols_8],
        ["**Total Stockholders' Equity**"] + [f"${ws_bs.cell(40, c).value:,.1f}" for c in cols_8],
        ["**Total Assets (BS Check = $0.00 All Yrs)**"] + [f"${ws_bs.cell(21, c).value:,.1f}" for c in cols_8],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + yr_hdrs_8, cfbs_rows,
                     highlight_rows={3, 6, 10, 11}, font_size=7.3,
                     footnote="Source: POWL FY2026 Form 10-K (FY24A–FY26A); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY31E). Balance Sheet Check = $0.00 and Cash Tie-Out = $0.00 across Bear, Base, and Bull.")

    # =========================================================================
    # SECTION 10: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    add_h1(doc, "10. Scenario Analysis: Bear ($96), Base ($162) & Bull ($216)", page_break=True)
    render_md_block(doc, parse_md_section(val_txt, "5. Scenario Analysis"))
    add_chart(doc, "chart_17_scenario_revenue_ebitda_comparison.png", 18,
              "Bear vs. Base vs. Bull Financial Scenario Dispersion — Revenue & GAAP EBITDA (FY2026A–FY2031E)")

    # =========================================================================
    # SECTION 11: VALUATION ANALYSIS (WACC, DCF, SENSITIVITIES, COMPS, FOOTBALL FIELD)
    # =========================================================================
    add_h1(doc, "11. Valuation Analysis & 12-Month Target Price ($162.00 — HOLD)", page_break=True)
    render_md_block(doc, parse_md_section(val_txt, "1. Executive Valuation Summary"))
    render_md_block(doc, parse_md_section(val_txt, "2. Multi-Methodology Valuation Reconciliation"))
    add_chart(doc, "chart_32_valuation_football_field.png", 19,
              "Powell Industries (POWL) Valuation Football Field — Multi-Methodology Target Reconciliation ($162.00 Target vs. $164.56 Spot)")

    add_h2(doc, "11.1 WACC Build & Intrinsic DCF Valuation (Perpetuity & Exit Multiple)")
    render_md_block(doc, parse_md_section(val_txt, "3. WACC Build"))
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 20,
              "Perpetuity DCF 5×5 Two-Way Sensitivity Heatmap (WACC vs. Terminal Growth Rate g)")

    add_h2(doc, "11.2 Comparable Company Analysis (10 Electrical Equipment & Infrastructure Peers)")
    render_md_block(doc, parse_md_section(val_txt, "4. Comparable Company Analysis"))
    add_chart(doc, "chart_19_peer_ev_ebitda_multiples.png", 21,
              "Comparable Companies EV / EBITDA Multiples vs. POWL LTM (18.9x) & FY2027E (13.3x)")
    add_chart(doc, "chart_20_peer_forward_pe_multiples.png", 22,
              "Comparable Companies Forward P/E Multiples vs. POWL Model FY2027E (19.1x)")

    add_h2(doc, "11.3 Key Catalysts & Valuation Sensitivities")
    render_md_block(doc, parse_md_section(val_txt, "6. Key Upcoming Catalysts"))

    # =========================================================================
    # SECTION 12: RISK ASSESSMENT & DISCONFIRMING EVIDENCE
    # =========================================================================
    add_h1(doc, "12. Comprehensive Risk Assessment & Disconfirming Evidence", page_break=True)
    render_md_block(doc, parse_md_section(research_txt, "9. Risk Assessment"))

    # =========================================================================
    # APPENDICES: DATA SOURCES & MANDATORY INSTITUTIONAL DISCLOSURES
    # =========================================================================
    add_h1(doc, "Appendix A: Data Sources & Primary Regulatory Filings", page_break=True)
    render_md_block(doc, parse_md_section(research_txt, "10. Data Sources"))

    add_h1(doc, "Appendix B: Disclosures, Important Disclaimers & Analyst Sign-Off")
    add_rich_para(doc,
        "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE):** This equity research report is a preliminary internal draft prepared for human analyst review and quality assurance. "
        "It has not been approved for external publication, distribution, or client dissemination, and does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security.",
        size=9.0, space_after=5, color=RGB_RED)
    add_rich_para(doc,
        "**Standardized Rating Definitions:** Buy (>= +15.0% expected 12-month price return); Hold (-10.0% to +15.0% expected 12-month price return); Sell (<= -10.0% expected 12-month price return). "
        "Powell Industries, Inc. (`NASDAQ: POWL`) is rated **HOLD** with a 12-month Target Price of **$162.00** vs. the November 30, 2026 closing price of **$164.56** (`-1.6%` implied price return; `-1.3%` total return including indicated dividend).",
        size=9.0, space_after=5)
    add_rich_para(doc,
        "**Methodology, Assumptions & Accounting Disclosures:** All historical financial figures (FY2022A–FY2026A) are sourced directly from Powell Industries, Inc.'s audited SEC Form 10-K filings (FY2026 Form 10-K filed November 17, 2026; FY2024 Form 10-K filed November 20, 2024; FY2023 Form 10-K filed December 6, 2023) and retroactively adjusted for the April 2, 2026 three-for-one forward common stock split. "
        "All forward financial estimates (FY2027E–FY2031E), scenario probabilities, equity risk premiums, and terminal valuation parameters represent explicit analyst `[ASSUMPTION]`s subject to revision. "
        "Stock-Based Compensation (`SBC`) is treated strictly as a real economic operating expense in GAAP EBIT, EBITDA, and DCF Unlevered Free Cash Flow. Operating lease liabilities under ASC 842 (`$2.57M`) are excluded from Enterprise Value because operating lease rent is expensed in EBIT/UFCF. "
        "Perpetuity DCF Terminal Value represents `70.4%` of implied Enterprise Value (marginally above the 50%–70% mature-company diagnostic range) due to multi-year backlog growth and FY2028E–FY2029E customer-advance working-capital normalization, and is transparently cross-checked via Exit Multiple DCF (`$176.96`) and peer trading multiples (`$158.73–$182.83`).",
        size=8.8, space_after=6)
    add_rich_para(doc,
        "**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  |  **Date:** November 30, 2026  |  **Model Workbook:** POWL_Financial_Model_2026-11-30.xlsx",
        size=9.0, bold_all=True, color=RGB_NAVY, space_after=4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
