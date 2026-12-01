#!/usr/bin/env python3
"""
Assemble the institutional Initiating Coverage DOCX report for Comcast Corporation (NASDAQ: CMCSA).

Integrates:
  - Task 1 prose (CMCSA_Research_Document_2026-11-30.md) converted cleanly to native Word styles
  - Task 2 & Task 3 live-extracted tables (CMCSA_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 3 Valuation Analysis & SOTP / Comps / Scenarios
  - Task 4 24 institutional 300 DPI PNG charts (all <= 6.0" wide)
  - Mandatory Appendices (Extended Model Tables, Clickable Hyperlink Sources, Disclosures & Important Disclaimers)

Output: research/companies/CMCSA/reports/CMCSA_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CMCSA_DIR = REPO_ROOT / "research/companies/CMCSA"
MODEL_PATH = CMCSA_DIR / "models/CMCSA_Financial_Model_2026-11-30.xlsx"
RES_MD_PATH = CMCSA_DIR / "reports/CMCSA_Research_Document_2026-11-30.md"
VAL_MD_PATH = CMCSA_DIR / "reports/CMCSA_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = CMCSA_DIR / "reports/charts"
SNAP_PATH = CMCSA_DIR / "data/model_snapshot.json"
OUT_DOCX = CMCSA_DIR / "reports/CMCSA_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
HL_HEX = "BDD7EE"
BORDER_HEX = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_SLATE = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xB0, 0x00, 0x20)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_GREEN = RGBColor(0x1B, 0x5E, 0x20)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_scen = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

snap = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
base = snap["base"]


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX) -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_banner_bar(doc: Document, text: str, fill_hex=NAVY_HEX, text_rgb=RGB_WHITE, font_size=10.5) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.0)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.bold = True
    run.font.color.rgb = text_rgb


def add_heading1(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    # Subtle bottom rule under H1
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_heading2(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY


def add_rich_paragraph(doc: Document, text: str, *, space_after=4.5, font_size=9.5, left_indent=0.0, bullet_prefix: str | None = None):
    """Render inline **bold** and *italic* cleanly without leaving any raw markdown tokens."""
    # Strip backticks and markdown links [label](url) -> label (urls handled explicitly in Appendix B)
    cleaned = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    cleaned = cleaned.replace("`", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    if bullet_prefix:
        rb = p.add_run(bullet_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(font_size)
        rb.font.bold = True
        rb.font.color.rgb = RGB_NAVY

    # Parse **bold** and *italic* segments
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", cleaned)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_DARK
    return p


def add_chart(doc: Document, fname: str, caption: str, source: str, width_inches: float = 5.95) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    r_cap = cap_p.add_run(caption)
    r_cap.font.name = "Calibri"
    r_cap.font.size = Pt(9.5)
    r_cap.font.bold = True
    r_cap.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    r_src = src_p.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(8.0)
    r_src.font.italic = True
    r_src.font.color.rgb = RGB_SLATE


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    subtotal_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str | None = None,
    source: str | None = None,
    right_align_from: int = 1,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        rc = cp.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.bold = True
        rc.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Repeat header row across page breaks
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=42, bottom=42, left=50, right=50)
        if col_widths:
            cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    highlight_rows = highlight_rows or set()
    subtotal_rows = subtotal_rows or set()

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_sub = i in subtotal_rows
        bg = HL_HEX if is_hl else (SUBHDR_HEX if is_sub else (GREY_HEX if i % 2 == 1 else "FFFFFF"))
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
            if col_widths:
                cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or is_sub or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.font.italic = True
        rs.font.color.rgb = RGB_SLATE


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return "N/A"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fmt_mult(v) -> str:
    if v is None or isinstance(v, str):
        return "NM"
    return f"{float(v):.1f}x"


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse top-level ## N. SECTION blocks from Task 1 Research Document."""
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None):
    """Convert markdown prose, ### headings, bullets, and tables cleanly into native Word elements."""
    inline_charts = inline_charts or {}
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            hdr = ln[4:].strip()
            add_heading2(doc, hdr)
            i += 1
            continue
        # Markdown pipe table
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            ncol = len(hdrs)
            widths = [1.55] + [(7.0 - 1.55) / (ncol - 1)] * (ncol - 1) if ncol > 1 else [7.0]
            add_styled_table(doc, hdrs, trows, col_widths=widths, font_size=7.8, right_align_from=1 if ncol > 4 else 99)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                body = ln[2:].strip()
                add_rich_paragraph(doc, body, space_after=3.2, font_size=9.3, left_indent=0.18, bullet_prefix="▪ ")
            else:
                m = re.match(r"^(\d+\.\s+)(.*)", ln)
                add_rich_paragraph(doc, m.group(2).strip(), space_after=3.5, font_size=9.3, left_indent=0.18, bullet_prefix=m.group(1))
            i += 1
            continue
        # Standard paragraph
        add_rich_paragraph(doc, ln, space_after=4.5, font_size=9.5)
        # Check if any inline chart triggers on substring
        for trigger, (fn, cap, src) in list(inline_charts.items()):
            if trigger.lower() in ln.lower():
                add_chart(doc, fn, cap, src)
                del inline_charts[trigger]
        i += 1


def build_report() -> None:
    doc = Document()

    # Configure Margins (0.75" left/right, 0.65" top/bottom -> 7.0" printable width!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.top_margin = Inches(0.60)
        section.bottom_margin = Inches(0.60)
        section.different_first_page_header_footer = False

        # Running Header (subtle institutional bar)
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Comcast Corporation (NASDAQ: CMCSA) | Initiating Coverage")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.italic = True
        hr.font.color.rgb = RGB_SLATE

        # Running Footer with Draft Warning + Live Page X of Y fields
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Comcast Corp. (CMCSA)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RGB_SLATE
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = RGB_SLATE
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = RGB_SLATE
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = RGB_SLATE
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Warning Top Strip
    add_banner_bar(
        doc,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   INITIATING COVERAGE",
        fill_hex="B00020", text_rgb=RGB_WHITE, font_size=8.5
    )
    add_banner_bar(
        doc,
        "COMCAST CORPORATION (NASDAQ: CMCSA)  |  INITIATING COVERAGE  |  NOVEMBER 30, 2026",
        fill_hex=NAVY_HEX, text_rgb=RGB_WHITE, font_size=11.0
    )

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(1)
    sp.paragraph_format.space_after = Pt(1)

    # Top 2-Column Split: Left = Rating Box + Analyst Review Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    c_left, c_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    c_left.width = Inches(2.55)
    c_right.width = Inches(4.45)
    set_cell_shading(c_left, GREY_HEX)
    set_cell_margins(c_left, top=40, bottom=40, left=65, right=65)
    set_cell_margins(c_right, top=15, bottom=15, left=40, right=15)

    # Left rating box content
    rating_items = [
        ("Rating:", "BUY", True, RGB_GREEN),
        ("Price (2026-11-30):", "$25.60", True, RGB_DARK),
        ("12M Target Price:", "$41.00 (+60.2%)", True, RGB_NAVY),
        ("Total Return (incl. Div):", "+65.3% (5.16% Yld)", True, RGB_GREEN),
        ("52-Week Range:", "$20.48 – $32.86", False, RGB_DARK),
        ("Market Capitalization:", "$91.1B (3,560M sh)", False, RGB_DARK),
        ("Enterprise Value:", "$163.2B (4.8x LTM)", False, RGB_DARK),
        ("Net Debt / LTM EBITDA:", "2.36x ($87.4B Debt)", False, RGB_DARK),
        ("WACC / Terminal g:", "7.33% / 1.25%", False, RGB_DARK),
        ("Bear / Base / Bull:", "$33.08 / $41.45 / $51.34", False, RGB_DARK),
    ]
    p0 = c_left.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r_hdr = p0.add_run("RATING & VALUATION SNAPSHOT")
    r_hdr.font.name = "Calibri"
    r_hdr.font.size = Pt(8.5)
    r_hdr.font.bold = True
    r_hdr.font.color.rgb = RGB_NAVY

    for lbl, val, is_b, rgb in rating_items:
        pr = c_left.add_paragraph()
        pr.paragraph_format.space_before = Pt(0)
        pr.paragraph_format.space_after = Pt(1.0)
        r1 = pr.add_run(f"{lbl} ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.9)
        r1.font.bold = True
        r1.font.color.rgb = RGB_SLATE
        r2 = pr.add_run(val)
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.1 if is_b else 7.9)
        r2.font.bold = is_b
        r2.font.color.rgb = rgb

    pa = c_left.add_paragraph()
    pa.paragraph_format.space_before = Pt(3)
    pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Review By: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: DRAFT")
    ra.font.name = "Calibri"
    ra.font.size = Pt(7.3)
    ra.font.italic = True
    ra.font.color.rgb = RGB_SLATE

    # Right Figure 1 Stock Chart (sized cleanly inside 4.45" cell -> zero clipping!)
    pr1 = c_right.paragraphs[0]
    pr1.paragraph_format.space_after = Pt(1)
    r_f1 = pr1.add_run("Figure 1 - CMCSA 24M Stock Performance vs. S&P 500")
    r_f1.font.name = "Calibri"
    r_f1.font.size = Pt(8.2)
    r_f1.font.bold = True
    r_f1.font.color.rgb = RGB_NAVY
    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_after = Pt(1)
    pr2.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.05))
    pr3 = c_right.add_paragraph()
    pr3.paragraph_format.space_after = Pt(0)
    r_s1 = pr3.add_run("Source: yfinance market data as of 2026-11-30; internal draft target.")
    r_s1.font.name = "Calibri"
    r_s1.font.size = Pt(7.0)
    r_s1.font.italic = True
    r_s1.font.color.rgb = RGB_SLATE

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_before = Pt(1)
    sp2.paragraph_format.space_after = Pt(1)

    # Page 1 Headline Section Bar
    add_banner_bar(
        doc,
        "INITIATING COVERAGE — BUY | MID-2027 NBCUNIVERSAL + SKY SPIN-OFF & PEACOCK INFLECTION UNLOCK 4.8x CONGLOMERATE DISCOUNT",
        fill_hex=SUBHDR_HEX, text_rgb=RGB_NAVY, font_size=8.5
    )

    p1_bullets = [
        "**Initiating Buy with $41.00 12M Target (+60.2% Price / +65.3% Total Return).** At $25.60/sh (4.82x LTM Adjusted EBITDA, 6.79x LTM Adj. P/E, 18.7% LTM FCF yield), CMCSA prices in our Bear Case exit valuation ($24.49/sh) while ignoring a transformative breakup. Having closed the tax-free Versant cable spin-off (VSNT, Jan 2026) and Sky Germany sale (May 2026), Comcast announced on June 29, 2026 the tax-free spin-off of NBCUniversal + Sky (expected mid-2027) and the return of former CFO Michael Angelakis as Comcast CEO.",
        "**Broadband Commercial Reset & 10.6M Xfinity Mobile Lines Anchor Cash Flow.** While FTTH fiber overbuilds and 5G FWA drove -654k domestic broadband net losses in FY25 and -4.7% YoY Q3 2026 domestic broadband revenue from 5-year price guarantees, early reset results are tangible: broadband net losses narrowed +117k YoY in Q1 2026 and +34k YoY in Q2 2026. Xfinity Mobile hit 10.6M lines (+1.6M LTM, +14.7% Q3 service rev) at just 18% broadband household penetration, alongside 55.9%-margin Business Services ($10.5B LTM rev).",
        "**Peacock Profitability, $5B+ Box Office & Epic Universe Validate SpinCo Value.** Post-Versant, Peacock achieved two consecutive profitable quarters (+$189M Q2 and +$261M Q3 2026 EBITDA, +$478M YoY swing) at 48M paid subs (+17% YoY). Universal Studios became the first studio to exceed $5B at the 2026 global box office (led by The Odyssey ~$1.8B), while Epic Universe (opened May 2025) supports Theme Parks margin recovery toward 32.0% by FY30E once 2026 launch promos normalize [ASSUMPTION].",
        "**$11.6B YTD Deleveraging, 5.16% Covered Dividend & Convergent Valuation Floor.** Management retired $11.6B of gross debt in 9M 2026 ($98.9B -> $87.4B, 2.36x Net Debt/EBITDA) to fund two investment-grade post-spin balance sheets, while our $1.32/sh dividend consumes ~31% of FY26E–FY27E FCF ahead of H2 2027 buyback resumption. Blended target ($41.45 -> $41.00) combines 40% DCF ($50.44; 7.33% WACC, 1.25% g), 30% SOTP ($34.56 net of 10% dual-class haircut), and 30% Comps ($36.36). Key risks: persistent broadband churn, spin-off tax/debt execution, and Class B 33.3% voting control.",
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, b, space_after=2.0, font_size=7.9, left_indent=0.12, bullet_prefix="■ ")

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A-FY28E — compact so all 10 rows stay on Page 1!)
    p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue (GAAP)",       *[fmt_m(ws_is.cell(5, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth (%)",          *[fmt_pct(ws_is.cell(6, c).value) for c in p1_cols]],
        ["Adjusted EBITDA (Non-GAAP)",        *[fmt_m(ws_is.cell(34, c).value) for c in p1_cols]],
        ["  Adjusted EBITDA Margin (%)",      *[fmt_pct(ws_is.cell(35, c).value) for c in p1_cols]],
        ["GAAP Operating Income (EBIT)",      *[fmt_m(ws_is.cell(15, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($)",              *[fmt_eps(ws_is.cell(28, c).value) for c in p1_cols]],
        ["Adjusted Diluted EPS (Non-GAAP, $)",*[fmt_eps(ws_is.cell(39, c).value) for c in p1_cols]],
        ["Management Free Cash Flow ($M)",    *[fmt_m(ws_cf.cell(24, c).value) for c in p1_cols]],
        ["EV / Adjusted EBITDA (at $25.60)",  *[fmt_mult(base["curr_ev"] / float(ws_is.cell(34, c).value)) for c in p1_cols]],
        ["P / Adjusted EPS (at $25.60)",      *[fmt_mult(25.60 / float(ws_is.cell(39, c).value)) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.50, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
        highlight_rows={2, 6, 7}, subtotal_rows={0},
        font_size=7.1,
        source="Comcast FY2023–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION]. FY26E+ excludes Versant (Jan 2026) & Sky Germany (May 2026)."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    add_rich_paragraph(
        doc,
        "**Report Navigation Summary:** This Initiating Coverage draft covers (1) Investment Thesis, Scorecard & Risk Assessment; (2) Company 101 — Business Overview, 63-Year History, Management & Class B Governance, Products, Customers & GTM, Industry Dynamics, 8-Peer Competitive Landscape, and TAM Opportunity; (3) Historical Financial Analysis, 5-Year Operating Projections (FY2026E–FY2030E), Capital Allocation & Bear/Base/Bull Scenarios; (4) Multi-Method Valuation Analysis (Gross-Cap WACC, Dual-Method DCF & 5×5 Sensitivities, Mid-2027 Spin-Off SOTP, 8-Peer SEC Trading Comps, Football Field & Catalysts); and (5) Mandatory Appendices (Extended 3-Statement Model Extracts, Clickable Data Sources & Disclosures).",
        space_after=8, font_size=9.0
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading1(doc, "1. Investment Thesis & Key Risks")

    add_heading2(doc, "Core Investment Thesis: A Historic Conglomerate Breakup Priced for Distress")
    add_rich_paragraph(
        doc,
        "We initiate coverage of **Comcast Corporation (NASDAQ: CMCSA)** with a **Buy** rating and a **$41.00 12-Month Target Price**, representing **+60.2% price upside** and **+65.3% total return** including a well-covered **5.16% cash dividend yield** ($1.32/share annualized). At $25.60/share, the market values Comcast at **4.82x LTM Adjusted EBITDA**, **6.79x LTM Adjusted P/E**, and an **18.7% LTM Management FCF yield**—the steepest discount among all eight cable, telecom, media, and theme-park peers in our coverage universe (Cable/Telecom peer median: 7.23x EV/EBITDA; Media/Parks peer median: 9.56x EV/EBITDA). While investor skepticism around U.S. residential broadband competition from 5G Fixed Wireless Access (FWA) and Fiber-to-the-Home (FTTH) overbuilds is warranted, our modeling indicates the market is effectively capitalizing our **Bear Case exit valuation ($24.49/sh)** while giving zero credit for Comcast's decisive 2026–2027 structural transformation."
    )

    thesis_pillars = [
        "**Pillar 1 — Mid-2027 Tax-Free NBCUniversal + Sky Spin-Off Attacks the Conglomerate Discount:** Within six months of closing the January 2, 2026 tax-free spin-off of legacy cable networks (**Versant Media Group, NASDAQ: VSNT**) and divesting **Sky Germany** (May 31, 2026), management announced on June 29, 2026 its intention to execute a tax-free spin-off of **NBCUniversal and Sky** (expected completion mid-2027), while retaining up to a 19.9% monetizable stake (`Form 8-K`, 2026-06-29). Returning former CFO **Michael J. Angelakis** will lead pure-play Connectivity RemainCo Comcast, while Co-CEO **Michael J. Cavanagh** will lead standalone NBCUniversal + Sky. Even applying conservative multiples (5.75x FY27E C&P EBITDA, 10.5x Theme Parks, 6.5x Media/Studios) AND a 10% governance haircut for dual-class Class B control yields **$34.56/sh** (+35.0% upside; $38.40/sh pre-haircut) [ASSUMPTION].",
        "**Pillar 2 — Broadband Commercial Reset + 10.6M Xfinity Mobile Convergence Engine:** Management responded aggressively to FY2025's -654,000 domestic broadband net losses by replacing promotional roll-off hikes with 5-year price guarantees, simplified tiers, DOCSIS 4.0 multi-gigabit upgrades (45% of subs now on Gig-Plus tiers), and bundled Xfinity Mobile lines. Early execution is already visible: domestic broadband net losses improved +117k YoY in Q1 2026 and +34k YoY in Q2 2026, while **Xfinity Mobile surged +1.6M LTM lines to 10.6 million** (Q3 2026 wireless service revenue +14.7% YoY) at only 18% broadband household penetration. Paired with 55.9%-margin **Business Services Connectivity** ($10.5B LTM revenue), Connectivity & Platforms remains a ~$30B+ annual Adjusted EBITDA cash cow.",
        "**Pillar 3 — Peacock Profitability Inflection, Record $5B+ Box Office & Epic Universe Multi-Year Ramp:** Stripped of Versant's declining cable networks, Content & Experiences delivered dramatic 2026 operational proof points. **Peacock achieved its first-ever profitable quarter in Q2 2026 (+$189M EBITDA) and expanded EBITDA to +$261M in Q3 2026** (+$478M YoY swing) at 48 million paid subscribers (+17% YoY), validating its NBA + Olympics + live-sports scale. Universal Studios became the first studio to cross **$5 billion** at the 2026 global box office (*The Odyssey* ~$1.8B, *Super Mario Galaxy* >$1B), and **Universal Epic Universe** (opened May 2025) positions Theme Parks for multi-year margin recovery from 27.6% (FY26E) toward 32.0% by FY30E once launch promotions normalize [ASSUMPTION].",
        "**Pillar 4 — Fortress Cash Flow, $11.6B YTD Deleveraging & Re-Accelerating Capital Returns:** Comcast retired **$11.6 billion of gross debt** in 9M 2026 ($98.9B -> $87.4B, lowering Net Debt/EBITDA to 2.36x on path to 1.94x by FY30E) while generating $12.7B of 9M 2026 Management FCF ($17.4B FY26E; $14.1B–$14.8B/yr FY27E–FY30E continuing FCF). The temporary Q3 2026–mid-2027 share buyback pause fortifies two investment-grade post-spin balance sheets without threatening the 5.16% cash dividend (~31% FCF payout), setting up $3.5B–$8.0B/year buyback resumption in H2 2027–FY30E [ASSUMPTION].",
    ]
    for tp in thesis_pillars:
        add_rich_paragraph(doc, tp, space_after=4.0, font_size=9.3, left_indent=0.16, bullet_prefix="▪ ")

    # Thesis Scorecard Table
    sc_hdrs = ["Thesis Pillar", "Model Benchmark (Base)", "Current Q3 2026 Proof Point", "Disconfirming Trigger (Thesis Break)"]
    sc_rows = [
        ["NBCU + Sky Spin-Off", "Form 10 H1 27; close mid-27; <=2.15x Net Lev", "Announced Jun 2026; $11.6B YTD debt retired", "Cancellation, tax-free ruling denial, or >2.75x RemainCo leverage"],
        ["Broadband & Wireless", "BB losses narrow <=-150k FY27E; +1.5M/yr Mobile", "Q1/Q2 BB losses improved YoY; 10.6M Mobile lines", "BB net losses re-widen >-700k/yr or ARPU drops >-4%/yr past FY27E"],
        ["Peacock & Theme Parks", "Peacock +$240M->+$1.35B; Parks margin 32% FY30E", "Peacock +$189M Q2 & +$261M Q3; Epic Univ. live", "Peacock reverts >-$500M/yr loss on NBA costs; Parks margin <26%"],
        ["Capital Return & Debt", "$1.32+ div (+3%/yr); buybacks resume H2 2027", "$3.6B 9M26 divs; buybacks paused through spin", "Dividend freeze/cut or dilutive debt-funded M&A under Class B"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[1.40, 1.85, 1.85, 1.90],
        font_size=8.0, right_align_from=99,
        caption="Table 1 - Living Investment Thesis Scorecard & Disconfirming Triggers",
        source="Comcast Q3 2026 Form 10-Q, Form 8-K (2026-06-29), internal thesis tracker [ASSUMPTION]."
    )

    # Parse Task 1 Markdown Sections
    res_sections = parse_md_sections(RES_MD_PATH.read_text(encoding="utf-8"))

    # Include Section 9 (Risk Assessment) right here in Section 1 for balanced institutional presentation!
    add_heading2(doc, "Key Investment Risks & Disconfirming Evidence (12 Risks Across 4 Categories)")
    for k, lines in res_sections.items():
        if k.startswith("9."):
            render_md_lines(doc, lines)
            break

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading1(doc, "2. Company Overview & Industry Landscape (Company 101)")

    sec_chart_map = {
        "1.": {
            "connectivity & platforms": (
                "chart_05_segment_ebitda_mix.png",
                "Figure 5 - Segment Adjusted EBITDA Evolution & FY2030E Margins (FY25A vs. FY27E vs. FY30E)",
                "Comcast 2026-03-16 Revised Trending Schedule 8-K & internal model [ASSUMPTION]."
            ),
        },
        "2.": {
            "proposed tax-free spin-off": (
                "chart_06_corporate_milestones_timeline.png",
                "Figure 6 - Comcast Strategic Evolution: From Vertical Integration to Pure-Play Separation (1963–2027E)",
                "Comcast SEC Form 10-K & 2025–2026 Form 8-K filings."
            ),
            "june 29, 2026": (
                "chart_06_corporate_milestones_timeline.png",
                "Figure 6 - Comcast Strategic Evolution: From Vertical Integration to Pure-Play Separation (1963–2027E)",
                "Comcast SEC Form 10-K & 2025–2026 Form 8-K filings."
            ),
        },
        "4.": {
            "xfinity mobile": (
                "chart_07_cp_revenue_mix_evolution.png",
                "Figure 7 - Residential C&P Structural Shift: Connectivity Mix Rises from 43% to 65%",
                "Comcast 2026-03-16 Revised Trending Schedule 8-K, Q3 2026 10-Q, internal model [ASSUMPTION]."
            ),
        },
        "5.": {
            "broadband + wireless convergence": (
                "chart_08_broadband_vs_wireless_kpis.png",
                "Figure 8 - Domestic Broadband Stabilization vs. Xfinity Mobile Wireless Convergence (FY22A–FY30E)",
                "Comcast 2026-03-16 Revised Trending Schedule 8-K, Q3 2026 PR, internal model [ASSUMPTION]."
            ),
            "masergy": (
                "chart_09_business_services_growth.png",
                "Figure 9 - Business Services Connectivity: Steady Enterprise Compounding at ~56% Margin",
                "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q Note 2, internal model [ASSUMPTION]."
            ),
        },
        "7.": {
            "competitive advantages": (
                "chart_16_competitive_positioning_matrix.png",
                "Figure 16 - Competitive Positioning Matrix: Revenue Growth vs. EBITDA Margin (Bubble = EV)",
                "SEC EDGAR XBRL LTM Q3 2026 / FY2026 filings & yfinance closes as of 2026-11-30."
            ),
        },
        "8.": {
            "wireless convergence runway": (
                "chart_15_tam_addressable_markets.png",
                "Figure 15 - Addressable Market Opportunity (>$650B Aggregate TAM) vs. Comcast Scale",
                "Comcast SEC filings; industry TAM/SAM estimates [ASSUMPTION]."
            ),
        },
    }

    rendered_charts: set[str] = set()
    for sec_num in ["1.", "2.", "3.", "4.", "5.", "6.", "7.", "8."]:
        for k, lines in res_sections.items():
            if k.startswith(sec_num):
                add_heading2(doc, f"2.{sec_num[0]} {k[3:].strip()}")
                c_triggers = dict(sec_chart_map.get(sec_num, {}))
                render_md_lines(doc, lines, inline_charts=c_triggers)
                # Ensure any mapped chart that didn't trigger gets placed right at the end of its section
                for _, (fn, cap, src) in c_triggers.items():
                    if fn not in rendered_charts:
                        add_chart(doc, fn, cap, src)
                        rendered_charts.add(fn)
                # Also record triggered charts
                for _, (fn, _, _) in sec_chart_map.get(sec_num, {}).items():
                    rendered_charts.add(fn)
                break

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading1(doc, "3. Financial Analysis, Projection Assumptions & Scenarios")

    add_heading2(doc, "3.1 Historical Financial Performance & 2026 Portfolio Perimeter Reset")
    add_rich_paragraph(
        doc,
        "Evaluating Comcast's historical financials from FY2022A through LTM Q3 2026A requires separating **statutory GAAP consolidated results** from the **post-Versant and post-Sky Germany continuing perimeter**. Because neither the January 2, 2026 Versant spin-off ($6.96B FY25 revenue; $2.85B FY25 Adjusted EBITDA) nor the May 31, 2026 Sky Germany sale ($2.20B FY25 revenue; $966M 5M 2026 stub) met GAAP discontinued-operations thresholds under ASC 205-20, statutory revenue stayed flat at **$121,427M (FY22A) -> $123,707M (FY25A)** and **$123,005M (LTM Q3 26A)**. On a clean pro forma continuing basis excluding Versant and Sky Germany, however, 9M 2026 revenue grew **+5.3% YoY to $89,758M** (`Q3 2026 Earnings Release, Table 8`), propelled by Media (+32.7% YoY on Milan Cortina Olympics, Super Bowl LX, World Cup, NBA, and Peacock), Studios (+14.2% YoY on >$5B global box office), Theme Parks (+5.7% YoY on Epic Universe), and Business Services (+4.0% YoY)."
    )
    add_chart(
        doc, "chart_02_revenue_trajectory.png",
        "Figure 2 - Consolidated vs. Pro Forma Continuing Revenue Trajectory (FY22A–FY30E)",
        "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q, 2026-03-16 Revised Trending Schedule 8-K, internal model [ASSUMPTION]."
    )

    # Segment Revenue & Adjusted EBITDA Table (FY24A-FY30E)
    seg_cols = [5, 6, 7, 8, 9, 10, 12]  # FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E, FY30E
    seg_hdrs = ["Segment Revenue & Adj. EBITDA ($M)", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY30E"]
    seg_rows = [
        ["Residential Connectivity & Platforms Rev", *[fmt_m(ws_rev.cell(13, c).value) for c in seg_cols]],
        ["Business Services Connectivity Rev",       *[fmt_m(ws_rev.cell(14, c).value) for c in seg_cols]],
        ["Total Connectivity & Platforms Rev",       *[fmt_m(ws_rev.cell(15, c).value) for c in seg_cols]],
        ["Media (ex-Versant) Revenue",               *[fmt_m(ws_rev.cell(16, c).value) for c in seg_cols]],
        ["Studios Revenue",                          *[fmt_m(ws_rev.cell(17, c).value) for c in seg_cols]],
        ["Theme Parks Revenue",                      *[fmt_m(ws_rev.cell(18, c).value) for c in seg_cols]],
        ["Total Content & Experiences Rev (net)",    *[fmt_m(ws_rev.cell(21, c).value) for c in seg_cols]],
        ["Divested (Versant & Sky Germany) Rev",     *[fmt_m(float(ws_rev.cell(22, c).value or 0) + float(ws_rev.cell(23, c).value or 0)) for c in seg_cols]],
        ["Corporate, Other & Interco Elims",         *[fmt_m(float(ws_rev.cell(24, c).value or 0) + float(ws_rev.cell(25, c).value or 0)) for c in seg_cols]],
        ["Total Consolidated Revenue (GAAP)",        *[fmt_m(ws_rev.cell(26, c).value) for c in seg_cols]],
        ["Connectivity & Platforms Adj. EBITDA",     *[fmt_m(ws_rev.cell(34, c).value) for c in seg_cols]],
        ["Content & Experiences Adj. EBITDA",        *[fmt_m(ws_rev.cell(39, c).value) for c in seg_cols]],
        ["Total Consolidated Adj. EBITDA",           *[fmt_m(ws_rev.cell(42, c).value) for c in seg_cols]],
        ["  Consolidated Adj. EBITDA Margin (%)",    *[fmt_pct(ws_rev.cell(43, c).value) for c in seg_cols]],
    ]
    add_styled_table(
        doc, seg_hdrs, seg_rows,
        col_widths=[2.45, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
        highlight_rows={9, 12}, subtotal_rows={2, 6, 10, 11},
        font_size=7.6,
        caption="Table 2 - Segment Revenue & Adjusted EBITDA Build (FY2024A–FY2030E Base Case [ASSUMPTION])",
        source="Comcast 2026-03-16 Revised Trending Schedule 8-K, Q3 2026 10-Q Note 2, internal model."
    )

    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 - Revenue by Reportable Segment & Divested Operations (FY22A–FY30E)",
        "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q Note 2, internal model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 - Consolidated Revenue by Geography (FY22A–FY30E)",
        "Comcast FY2023 & FY2025 Form 10-K Note 3; FY26E–FY30E internal model [ASSUMPTION]."
    )

    add_heading2(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2030E Base Case [ASSUMPTION])")
    add_rich_paragraph(
        doc,
        "Consistent with Comcast's Q3 2026 Form 10-Q disclosure, our base 5-year operating model forecasts **Consolidated Pre-Spin Comcast (ex-Versant & ex-Sky Germany)** through FY2030E—isolating fundamental cash generation without guessing unannounced spin-off debt splits—while our SOTP valuation captures the mid-2027 separation re-rating explicitly. Key Base Case `[ASSUMPTION]` drivers:"
    )
    proj_bullets = [
        "**Connectivity & Platforms (C&P) Stabilization:** Domestic Residential Broadband revenue moderates **-3.2% in FY26E** (reflecting 9M26 5-year price guarantees) and **-1.5%/year in FY27E–FY30E** as fiber overlap reaches ~65%–70% of passings while broadband net losses narrow from -654k (FY25A) toward breakeven by FY29E. Domestic Wireless Service compounds **+10.0%/year** (reaching 16.4M lines by FY30E), offsetting secular Video decline (-9.0%/yr). Business Services grows **+3.5%/year** at a durable **55.8% Adjusted EBITDA margin**. Overall Residential C&P Adjusted EBITDA margin stabilizes at **36.0%** as falling linear programming fees and AI customer-care savings offset wireless handset mix.",
        "**Content & Experiences (C&E) Margin Inflection:** Media revenue peaks at **$24.5B in FY26E** (Olympics/Super Bowl/World Cup + NBA), normalizes -5.5% in non-Olympic FY27E, spikes +8.5% for the **2028 Los Angeles Summer Olympics**, and stabilizes at +2.0% core growth. Crucially, Media Adjusted EBITDA expands from **$164M (FY25A PF)** to **$1.9B+ (8.0% margin by FY30E)** as **Peacock compounds from +$240M FY26E EBITDA to +$1.35B by FY30E** (60M paid subs). Theme Parks grows **+5.5%–7.0%/year** with EBITDA margins recovering from 27.6% (FY26E launch ops) to **32.0% by FY30E**. Studios normalizes -4.5% in FY27E off 2026's historic $5B+ box office before compounding +2.5%/year at a **10.5% margin**.",
        "**GAAP Cost Structure, SBC Treatment & Amortization Step-Down:** Stock-Based Compensation (~$1.4B/yr, 1.15% of revenue) is **strictly expensed** in GAAP EBIT and DCF UFCF. Intangible amortization steps down sharply from **$6,884M (FY25A)** to **$5,480M (FY26E)** and **$4,250M (FY30E)** following the removal of $9.0B gross customer-relationship intangibles in the Versant spin-off (`Q3 2026 10-Q, Note 8`), lifting **GAAP EBIT margin from 15.3% (FY26E) to 17.2% (FY30E)** and driving **Adjusted Diluted EPS from $3.68 (FY26E) to $4.59 (FY30E)**.",
        "**CapEx Intensity, Cash Flow & Balance Sheet Deleveraging:** Combined PP&E CapEx (**9.4% of revenue**, ~$11.1B/yr) and Capitalized Software/Intangibles (**2.1%**, ~$2.5B/yr) remain disciplined at 11.5% combined (down from 12.8% in FY23A) while funding DOCSIS 4.0 and Universal UK/Texas theme park development. Continuing **Management Free Cash Flow** averages **$14.1B–$14.8B/year in FY27E–FY30E** ($17.4B in FY26E). Following $11.6B of YTD 2026 gross debt reduction ($98.9B -> $87.4B), we model **$2.0B/year of ongoing net debt paydown** (reducing Net Debt/EBITDA from **2.36x to 1.94x by FY30E**), +3%/year dividend growth ($1.32 -> $1.48/sh), and share buyback resumption at **$3.5B in H2 2027 scaling to $8.0B/year by FY30E**."
    ]
    for pb in proj_bullets:
        add_rich_paragraph(doc, pb, space_after=3.8, font_size=9.3, left_indent=0.16, bullet_prefix="▪ ")

    add_chart(doc, "chart_10_ebit_and_ebitda_margins.png", "Figure 10 - Consolidated Profitability: GAAP EBIT vs. Adjusted EBITDA Margins (FY22A–FY30E)", "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q, internal model [ASSUMPTION].")
    add_chart(doc, "chart_11_peacock_inflection.png", "Figure 11 - Peacock Turnaround: 48M Paid Subs & Inflection to Sustainable EBITDA Profit", "Comcast 2026-03-16 Revised Trending Schedule 8-K, Q2–Q3 2026 Earnings Releases, internal model [ASSUMPTION].")
    add_chart(doc, "chart_13_theme_parks_epic_universe.png", "Figure 13 - Universal Theme Parks: Epic Universe Ramp & Margin Recovery (FY22A–FY30E)", "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q Note 2, internal model [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_capex_intensity.png", "Figure 12 - Cash Flow Generation & Reinvestment Intensity (FY22A–FY30E)", "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q, internal model [ASSUMPTION].")
    add_chart(doc, "chart_17_capital_allocation_and_deleveraging.png", "Figure 17 - Balance Sheet Deleveraging & Shareholder Capital Allocation (FY22A–FY30E)", "Comcast FY23–FY25 10-Ks, Q3 2026 10-Q & PR, internal model [ASSUMPTION].")
    add_chart(doc, "chart_18_debt_maturity_profile.png", "Figure 18 - Debt Maturity Ladder: Long-Dated Fixed-Rate Profile vs. Liquidity & FCF", "Comcast FY2025 Form 10-K Note 6 (Debt); Q3 2026 Form 10-Q.")
    add_chart(doc, "chart_19_eps_gaap_vs_adjusted.png", "Figure 19 - GAAP vs. Adjusted Diluted EPS & Dividend Trajectory (FY22A–FY30E)", "Comcast FY23–FY25 10-Ks, Q3 2026 PR Table 5, internal model [ASSUMPTION].")

    add_heading2(doc, "3.3 Scenario Analysis (Bear / Base / Bull — Single Workbook Case Toggle)")
    scen_hdrs = ["Driver / Output Metric [ASSUMPTION]", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    scen_rows = [
        ["Domestic Broadband Rev Growth (FY27E–FY30E)", "-3.5%", "-1.5%", "+0.5%"],
        ["Domestic Wireless Service Growth (FY27E–FY30E)", "+6.5%", "+10.0%", "+13.5%"],
        ["Business Services Growth / Margin", "+1.8% / 54.0%", "+3.5% / 55.8%", "+5.2% / 57.5%"],
        ["Residential C&P Adj. EBITDA Margin (FY30E)", "34.0%", "36.0%", "38.0%"],
        ["Media / Theme Parks Adj. EBITDA Margin (FY30E)", "4.5% / 27.0%", "8.0% / 32.0%", "11.5% / 35.5%"],
        ["PP&E CapEx + Software (% of Revenue)", "12.2%", "11.5%", "10.7%"],
        ["FY2030E Consolidated Revenue ($M)", fmt_m(snap["bear"]["rev_30"]), fmt_m(base["rev_22_30"][-1]), fmt_m(snap["bull"]["rev_30"])],
        ["FY2030E Consolidated Adjusted EBITDA ($M)", fmt_m(snap["bear"]["ebitda_30"]), fmt_m(base["ebitda_22_30"][-1]), fmt_m(snap["bull"]["ebitda_30"])],
        ["FY2030E Management Free Cash Flow ($M)", fmt_m(snap["bear"]["fcf_30"]), fmt_m(base["fcf_mgmt_22_30"][-1]), fmt_m(snap["bull"]["fcf_30"])],
        ["FY2030E Adjusted Diluted EPS ($/sh)", fmt_eps(snap["bear"]["eps_adj_30"]), fmt_eps(base["eps_adj_22_30"][-1]), fmt_eps(snap["bull"]["eps_adj_30"])],
        ["Standalone DCF Perpetuity / Exit Price ($/sh)", f"${snap['bear']['dcf_px_perp']:.2f} / ${snap['bear']['dcf_px_exit']:.2f}", f"${base['dcf_px_perp']:.2f} / ${base['dcf_px_exit']:.2f}", f"${snap['bull']['dcf_px_perp']:.2f} / ${snap['bull']['dcf_px_exit']:.2f}"],
        ["Blended Target Price Range ($/sh)", f"${base['blended_low_base_high'][0]:.2f}", f"${base['blended_low_base_high'][1]:.2f}", f"${base['blended_low_base_high'][2]:.2f}"],
    ]
    add_styled_table(
        doc, scen_hdrs, scen_rows,
        col_widths=[3.10, 1.30, 1.30, 1.30],
        highlight_rows={7, 8, 11}, subtotal_rows={6},
        font_size=8.0,
        caption="Table 3 - Bear / Base / Bull Scenario Drivers & FY2030E Financial Outcomes",
        source="CMCSA Financial Model Scenarios & Valuation Summary tabs (verified BS check = $0.00 across all 3 scenarios) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_comparison_bars.png", "Figure 14 - Bear / Base / Bull Scenario Financial Comparison (FY2030E)", "CMCSA Financial Model Scenarios tab [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading1(doc, "4. Valuation Analysis & 12-Month Price Target")

    add_heading2(doc, "4.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Analysis")
    add_rich_paragraph(
        doc,
        "We derive Comcast's **7.33% WACC** strictly on a **3-tranche gross-capitalization basis** (Equity Market Cap $91.14B [51.06% weight] + Total Gross Debt $87.37B [48.94% weight] + Preferred Stock $0M [0.0%], excluding Noncontrolling Interests which are deducted in the equity bridge). Using the live 10-Year U.S. Treasury yield (**4.923%**, `^TNX` 2026-11-30), a risk-adjusted levered equity beta of **0.95** (conservatively above Comcast's 5-year monthly empirical beta of 0.68 and Blume-adjusted 0.79 to reflect broadband competition and leverage), and a **5.50%** U.S. Equity Risk Premium yields a **10.15% Cost of Equity**. Pairing a **5.85%** pre-tax marginal A-/A3 refinancing cost of debt (+93 bps over 10Y UST, well above Comcast's 4.0% embedded coupon) with a **25.0%** marginal tax rate yields a **4.39% after-tax cost of debt** and a blended **7.33% WACC** (`WACC` tab)."
    )

    # DCF UFCF & Bridge Table
    dcf_hdrs = ["Explicit UFCF & DCF Bridge ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total"]
    dcf_rows = [
        ["Consolidated Revenue",            *[fmt_m(ws_dcf.cell(25, c).value) for c in range(3, 9)]],
        ["GAAP EBIT (SBC Expensed)",        *[fmt_m(ws_dcf.cell(26, c).value) for c in range(3, 9)]],
        ["Less: Cash Taxes on EBIT (25%)",  *[fmt_m(ws_dcf.cell(28, c).value) for c in range(3, 9)]],
        ["NOPAT",                           *[fmt_m(ws_dcf.cell(29, c).value) for c in range(3, 9)]],
        ["Plus: D&A",                       *[fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 9)]],
        ["Less: CapEx & Capitalized Intang.", *[fmt_m(float(ws_dcf.cell(31, c).value) + float(ws_dcf.cell(32, c).value)) for c in range(3, 9)]],
        ["Plus/(Less): ΔNWC & Film/TV",     *[fmt_m(ws_dcf.cell(33, c).value) for c in range(3, 9)]],
        ["Unlevered Free Cash Flow (UFCF)", *[fmt_m(ws_dcf.cell(34, c).value) for c in range(3, 9)]],
        ["Mid-Year Discount Period (t-0.5)", "0.5", "1.5", "2.5", "3.5", "4.5", "—"],
        ["PV of Explicit UFCF (7.33% WACC)",*[fmt_m(ws_dcf.cell(39, c).value) for c in range(3, 9)]],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.20, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        highlight_rows={7, 9}, subtotal_rows={3},
        font_size=7.8,
        caption="Table 4 - 5-Year Explicit Unlevered Free Cash Flow (UFCF) Schedule (Base Case [ASSUMPTION])",
        source="CMCSA Financial Model DCF tab; SBC strictly expensed in GAAP EBIT/UFCF."
    )

    add_rich_paragraph(
        doc,
        "Discounting explicit UFCFs at mid-year (`t - 0.5`) produces **$64,852.7M** in explicit PV. Applying a conservative **1.25% perpetuity terminal growth rate (`g`)** (aligned with mature cable/media flat-to-low-single-digit nominal revenue growth) discounted consistently at mid-year `N - 0.5 = 4.5` yields a PV of Terminal Value of **$186,752.7M** (**74.2% of Enterprise Value**—above the 50%–70% mature-company diagnostic benchmark solely due to Comcast's low 7.33% investment-grade WACC and stable post-Epic Universe cash flow; per research integrity standards, we disclose this TV concentration explicitly without tuning WACC or `g` and cross-check via Exit Multiple TV, SOTP, and Trading Comps). Total Implied EV of **$251,605.3M** (implying a reasonable **7.47x FY30E Adjusted EBITDA exit multiple**) minus **$87,366.0M** Gross Debt, minus **$138.0M** Net NCI, plus **$7,596.0M** Cash and **$7,860.0M** Non-Operating Investments (primarily **$5.2B Atairos**) yields **$179,559.3M** Implied Equity Value, or **$50.44/share** on 3,560.1M TSM diluted shares. Cross-checking via our **Exit Multiple Method (6.00x FY30E Adjusted EBITDA, strictly end-of-year `N = 5.0` discounting)** yields **$38.63/share** (+50.9% upside)."
    )

    # DCF 5x5 Sensitivity Table (WACC x g)
    s1_hdrs = ["WACC \\ Terminal Growth (g)", *[f"{g*100:.2f}%" for g in base["sens1_g"]]]
    s1_rows = []
    for i, w in enumerate(base["sens1_wacc"]):
        lbl = f"{w*100:.2f}% (Base)" if i == 2 else f"{w*100:.2f}%"
        row_v = [f"[${v:.2f}]" if (i == 2 and j == 2) else f"${v:.2f}" for j, v in enumerate(base["sens1_grid"][i])]
        s1_rows.append([lbl] + row_v)
    add_styled_table(
        doc, s1_hdrs, s1_rows,
        col_widths=[2.00, 1.00, 1.00, 1.00, 1.00, 1.00],
        highlight_rows={2}, font_size=8.2,
        caption="Table 5 - Live 5×5 DCF Sensitivity Matrix ($/share): WACC vs. Terminal Growth (g)",
        source="CMCSA Financial Model DCF tab (live SUMPRODUCT 5×5 grid; center cell $50.44 = DCF!C58)."
    )

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20 - DCF 5×5 Sensitivity Analysis ($/share): WACC vs. Terminal Growth (g)", "CMCSA Financial Model DCF tab (live SUMPRODUCT 5×5 sensitivity grid).")
    add_chart(doc, "chart_29_dcf_and_sotp_value_bridge.png", "Figure 21 - Enterprise-to-Equity Valuation Bridges: DCF Perpetuity & Mid-2027 Spin-Off SOTP", "CMCSA Financial Model DCF & Valuation Summary tabs [ASSUMPTION].")

    add_heading2(doc, "4.2 Sum-of-the-Parts (SOTP) Valuation — Mid-2027 NBCUniversal + Sky Spin-Off")
    sotp_hdrs = ["Segment / Balance Sheet Item", "FY27E EBITDA", "Low Mult", "Base Mult", "High Mult", "Low EV ($M)", "Base EV ($M)", "High EV ($M)"]
    sotp_rows = [
        ["Connectivity & Platforms (C&P)", fmt_m(ws_val.cell(14, 2).value), "5.00x", "5.75x", "6.50x", fmt_m(ws_val.cell(14, 6).value), fmt_m(ws_val.cell(14, 7).value), fmt_m(ws_val.cell(14, 8).value)],
        ["Theme Parks (Universal / Epic Univ.)", fmt_m(ws_val.cell(15, 2).value), "8.50x", "10.50x", "12.00x", fmt_m(ws_val.cell(15, 6).value), fmt_m(ws_val.cell(15, 7).value), fmt_m(ws_val.cell(15, 8).value)],
        ["Media (ex-Versant) & Studios", fmt_m(ws_val.cell(16, 2).value), "5.00x", "6.50x", "8.00x", fmt_m(ws_val.cell(16, 6).value), fmt_m(ws_val.cell(16, 7).value), fmt_m(ws_val.cell(16, 8).value)],
        ["Less: Corporate, HQ & Eliminations", fmt_m(ws_val.cell(17, 2).value), "6.50x", "6.00x", "5.50x", fmt_m(ws_val.cell(17, 6).value), fmt_m(ws_val.cell(17, 7).value), fmt_m(ws_val.cell(17, 8).value)],
        ["Total Operating SOTP EV", fmt_m(ws_val.cell(18, 2).value), "5.41x", "6.23x", "7.06x", fmt_m(ws_val.cell(18, 6).value), fmt_m(ws_val.cell(18, 7).value), fmt_m(ws_val.cell(18, 8).value)],
        ["Less: Net Debt, NCI & Plus Atairos Inv.", "—", "—", "—", "—", fmt_m(-72048), fmt_m(-72048), fmt_m(-72048)],
        ["Pre-Discount SOTP Equity Value", "—", "—", "—", "—", fmt_m(ws_val.cell(22, 6).value), fmt_m(ws_val.cell(22, 7).value), fmt_m(ws_val.cell(22, 8).value)],
        ["Less: Dual-Class / Spin-Off Haircut", "—", "-15.0%", "-10.0%", "-5.0%", fmt_m(ws_val.cell(23, 6).value), fmt_m(ws_val.cell(23, 7).value), fmt_m(ws_val.cell(23, 8).value)],
        ["Net SOTP Implied Share Price ($/sh)", "—", "—", "—", "—", fmt_eps(ws_val.cell(25, 6).value), fmt_eps(ws_val.cell(25, 7).value), fmt_eps(ws_val.cell(25, 8).value)],
    ]
    add_styled_table(
        doc, sotp_hdrs, sotp_rows,
        col_widths=[2.10, 0.78, 0.62, 0.65, 0.65, 0.73, 0.74, 0.73],
        highlight_rows={8}, subtotal_rows={4, 6},
        font_size=7.6,
        caption="Table 6 - Sum-of-the-Parts (SOTP) Valuation: Mid-2027 NBCUniversal + Sky Spin-Off Catalyst [ASSUMPTION]",
        source="CMCSA Financial Model Valuation Summary tab; Q3 2026 10-Q balance sheet bridge."
    )

    add_heading2(doc, "4.3 Comparable Company Analysis (8 Verified SEC EDGAR Peers)")
    comp_hdrs = ["Company (Ticker)", "Cohort", "Price", "EV ($B)", "LTM Rev ($B)", "EBITDA Mgn", "EV/EBITDA", "LTM P/E", "FCF Yield"]
    comp_rows = []
    for r in range(5, 13):
        comp_rows.append([
            ws_comp.cell(r, 1).value,
            ws_comp.cell(r, 2).value,
            fmt_eps(ws_comp.cell(r, 3).value),
            f"${float(ws_comp.cell(r, 7).value)/1000:.1f}B",
            f"${float(ws_comp.cell(r, 8).value)/1000:.1f}B",
            fmt_pct(ws_comp.cell(r, 11).value),
            fmt_mult(ws_comp.cell(r, 14).value),
            fmt_mult(ws_comp.cell(r, 15).value),
            fmt_pct(ws_comp.cell(r, 16).value),
        ])
    for r in [14, 15, 16, 17, 18, 19, 20]:
        comp_rows.append([
            ws_comp.cell(r, 1).value, "—", "—", "—", "—",
            fmt_pct(ws_comp.cell(r, 11).value),
            fmt_mult(ws_comp.cell(r, 14).value),
            fmt_mult(ws_comp.cell(r, 15).value),
            fmt_pct(ws_comp.cell(r, 16).value),
        ])
    comp_rows.append([
        "Comcast Corp. (CMCSA) — LTM Q3 26", "Subject", "$25.60",
        f"${float(ws_comp.cell(22, 7).value)/1000:.1f}B",
        f"${float(ws_comp.cell(22, 8).value)/1000:.1f}B",
        fmt_pct(ws_comp.cell(22, 11).value),
        fmt_mult(ws_comp.cell(22, 14).value),
        fmt_mult(ws_comp.cell(22, 15).value),
        fmt_pct(ws_comp.cell(22, 16).value),
    ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.85, 0.85, 0.58, 0.62, 0.68, 0.66, 0.62, 0.56, 0.58],
        highlight_rows={10, 15}, subtotal_rows={13, 14},
        font_size=7.4,
        caption="Table 7 - Comparable Company Valuation & Mandatory Statistical Summary (As of 2026-11-30)",
        source="SEC EDGAR XBRL LTM Q3 2026 / FY2026 filings & yfinance closing prices (2026-11-30). CHTR EBITDA adds back $6,326M non-cash impairment; CMCSA P/E uses LTM Adjusted NI."
    )
    add_chart(doc, "chart_30_comps_ev_ebitda_and_fcf_yield.png", "Figure 22 - Peer Trading Multiples: CMCSA Trades at 4.8x EV/EBITDA & 18.7% FCF Yield", "SEC EDGAR XBRL filings & yfinance closes as of 2026-11-30.")

    add_heading2(doc, "4.4 Blended 12-Month Target Price Reconciliation, Football Field & Catalysts")
    rec_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied vs. $25.60"]
    rec_rows = []
    for r in range(29, 34):
        rec_rows.append([
            ws_val.cell(r, 1).value,
            fmt_eps(ws_val.cell(r, 2).value),
            fmt_eps(ws_val.cell(r, 3).value),
            fmt_eps(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_eps(ws_val.cell(r, 6).value),
            f"{float(ws_val.cell(r, 7).value)*100:+.1f}%",
        ])
    rec_rows.append([
        "Blended 12M Price Target (Unrounded)",
        fmt_eps(ws_val.cell(34, 2).value), fmt_eps(ws_val.cell(34, 3).value), fmt_eps(ws_val.cell(34, 4).value),
        "100.0%", fmt_eps(ws_val.cell(34, 6).value), f"{float(ws_val.cell(34, 7).value)*100:+.1f}%"
    ])
    rec_rows.append([
        "Headline 12M Target Price (Rounded) — BUY",
        fmt_eps(ws_val.cell(35, 2).value), fmt_eps(ws_val.cell(35, 3).value), fmt_eps(ws_val.cell(35, 4).value),
        "Buy", fmt_eps(ws_val.cell(35, 6).value), f"{float(ws_val.cell(35, 7).value)*100:+.1f}%"
    ])
    add_styled_table(
        doc, rec_hdrs, rec_rows,
        col_widths=[2.65, 0.72, 0.72, 0.72, 0.65, 0.77, 0.77],
        highlight_rows={6}, subtotal_rows={5},
        font_size=7.8,
        caption="Table 8 - Weighted 12-Month Target Price Reconciliation & Rating Derivation",
        source="CMCSA Financial Model Valuation Summary tab; Precedent M&A excluded (0% weight; Class B 33.3% control precludes hostile takeover)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 23 - Valuation Football Field: Multi-Method Target Price Reconciliation", "CMCSA Financial Model Valuation Summary tab; NASDAQ close 2026-11-30 [ASSUMPTION].")
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 24 - Scenario Valuation & Asymmetric Risk/Reward Profile ($/share)", "CMCSA Financial Model Valuation Summary tab (20% Bear / 60% Base / 20% Bull) [ASSUMPTION].")

    add_rich_paragraph(
        doc,
        "**Catalyst Timeline (Next 12–18 Months):** (1) **January 2027 — Q4 2026 Earnings & FY2027 Outlook:** First clean post-Versant full-year baseline and confirmation of broadband net-loss stabilization; (2) **Q1–Q2 2027 — NBCUniversal + Sky Form 10 Filing:** Discloses standalone financials, investment-grade debt allocation across RemainCo vs. SpinCo, and 19.9% retained stake monetization mechanics; (3) **Mid-2027 — Tax-Free Spin-Off Completion & CEO Transition:** Michael Angelakis assumes CEO of RemainCo Comcast while Michael Cavanagh launches standalone NBCUniversal + Sky; (4) **H2 2027 — Share Repurchase Resumption:** Lifts temporary Q3 2026 buyback pause, restoring $3.5B–$8.0B/year share-count accretion atop the 5.16% cash dividend; and (5) **2027–2028 — Epic Universe Year-2 Normalization, Universal Kids Resort (Frisco, TX) & LA 2028 Summer Olympics.**"
    )

    # =========================================================================
    # APPENDICES (EXTENDED MODEL TABLES, CLICKABLE SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading1(doc, "Appendix A: Extended Financial Model Extracts (FY2022A–FY2030E)")

    app_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    app_hdrs = ["Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_app_rows = [
        ["Consolidated Revenue",        *[fmt_m(ws_is.cell(5, c).value) for c in app_cols]],
        ["Programming & Production",    *[fmt_m(ws_is.cell(7, c).value) for c in app_cols]],
        ["Marketing & Promotion",       *[fmt_m(ws_is.cell(8, c).value) for c in app_cols]],
        ["Other Operating & Admin.",    *[fmt_m(ws_is.cell(9, c).value) for c in app_cols]],
        ["Depreciation",                *[fmt_m(ws_is.cell(11, c).value) for c in app_cols]],
        ["Amortization",                *[fmt_m(ws_is.cell(12, c).value) for c in app_cols]],
        ["Goodwill / Asset Impairment", *[fmt_m(ws_is.cell(13, c).value) for c in app_cols]],
        ["Operating Income (EBIT)",     *[fmt_m(ws_is.cell(15, c).value) for c in app_cols]],
        ["Interest Expense",            *[fmt_m(ws_is.cell(17, c).value) for c in app_cols]],
        ["Investment & Other Inc., Net",*[fmt_m(ws_is.cell(18, c).value) for c in app_cols]],
        ["Income Tax Expense",          *[fmt_m(ws_is.cell(20, c).value) for c in app_cols]],
        ["Net Income Attr. to Comcast", *[fmt_m(ws_is.cell(24, c).value) for c in app_cols]],
        ["GAAP Diluted EPS ($)",        *[fmt_eps(ws_is.cell(28, c).value) for c in app_cols]],
        ["Adjusted EBITDA (Non-GAAP)",  *[fmt_m(ws_is.cell(34, c).value) for c in app_cols]],
        ["Adjusted Diluted EPS ($)",    *[fmt_eps(ws_is.cell(39, c).value) for c in app_cols]],
    ]
    add_styled_table(
        doc, app_hdrs, is_app_rows,
        col_widths=[1.87] + [0.57] * 9,
        highlight_rows={7, 11, 13, 14}, subtotal_rows={0},
        font_size=7.0,
        caption="Table A-1 - Consolidated Income Statement (FY2022A–FY2030E Base Case)",
        source="CMCSA Financial Model Income Statement tab (FY22A–FY25A SEC 10-Ks; FY26E–FY30E [ASSUMPTION])."
    )

    cf_app_hdrs = ["Cash Flow & Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_app_rows = [
        ["Operating Cash Flow (CFO)",      *[fmt_m(ws_cf.cell(17, c).value) for c in app_cols]],
        ["Capital Expenditures (PP&E)",    *[fmt_m(ws_cf.cell(20, c).value) for c in app_cols]],
        ["Cash Paid for Software/Intang.", *[fmt_m(ws_cf.cell(21, c).value) for c in app_cols]],
        ["Management Free Cash Flow",      *[fmt_m(ws_cf.cell(24, c).value) for c in app_cols]],
        ["Dividends Paid",                 *[fmt_m(ws_cf.cell(31, c).value) for c in app_cols]],
        ["Share Repurchases",              *[fmt_m(ws_cf.cell(30, c).value) for c in app_cols]],
        ["Ending Cash & Equivalents",      *[fmt_m(ws_bs.cell(6, c).value) for c in app_cols]],
        ["Total Assets",                   *[fmt_m(ws_bs.cell(17, c).value) for c in app_cols]],
        ["Total Gross Debt",               *[fmt_m(ws_bs.cell(40, c).value) for c in app_cols]],
        ["Total Equity",                   *[fmt_m(ws_bs.cell(36, c).value) for c in app_cols]],
        ["Net Debt / Adjusted EBITDA",     *[fmt_mult(ws_bs.cell(43, c).value) for c in app_cols]],
        ["Balance Sheet Check ($0.00)",    *[fmt_m(ws_bs.cell(38, c).value) for c in app_cols]],
    ]
    add_styled_table(
        doc, cf_app_hdrs, cf_app_rows,
        col_widths=[1.87] + [0.57] * 9,
        highlight_rows={0, 3, 8, 11}, subtotal_rows={6, 7, 9},
        font_size=7.0,
        caption="Table A-2 - Consolidated Cash Flow & Balance Sheet Highlights (FY2022A–FY2030E Base Case)",
        source="CMCSA Financial Model Cash Flow Statement & Balance Sheet tabs (Balance Check = $0.00 every period)."
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_heading1(doc, "Appendix B: Data Sources & References")
    sources_list = [
        ("Comcast Q3 2026 Form 10-Q (period ended 2026-09-30, filed 2026-10-22)", "https://www.sec.gov/Archives/edgar/data/1166691/000162828026066863/cmcsa-20260930.htm"),
        ("Comcast Q3 2026 Earnings Release Form 8-K & Exhibit 99.1 (filed 2026-10-22)", "https://www.sec.gov/Archives/edgar/data/1166691/000162828026066783/ex991-9302026.htm"),
        ("Comcast Proposed NBCUniversal & Sky Tax-Free Spin-Off Form 8-K (filed 2026-06-29)", "https://www.sec.gov/Archives/edgar/data/1166691/000095010326009591/dp249094_ex9901.htm"),
        ("Comcast 2026 Definitive Proxy Statement Form DEF 14A (filed 2026-04-24)", "https://www.sec.gov/Archives/edgar/data/1166691/000119312526177138/cmcsa-20260424.htm"),
        ("Comcast Revised Pro Forma Trending Schedule Form 8-K — Post-Versant Recast (filed 2026-03-16)", "https://www.sec.gov/Archives/edgar/data/1166691/000162828026017950/trendingscheduleasrevisedo.htm"),
        ("Comcast FY2025 Annual Report Form 10-K (year ended 2025-12-31, filed 2026-02-03)", "https://www.sec.gov/Archives/edgar/data/1166691/000162828026004994/cmcsa-20251231.htm"),
        ("Comcast Versant Separation Completion Form 8-K (event date 2026-01-02, filed 2026-01-05)", "https://www.sec.gov/Archives/edgar/data/1166691/000095010326000079/dp239108_ex9901.htm"),
        ("Comcast Co-CEO Appointment Form 8-K (filed 2025-09-29)", "https://www.sec.gov/Archives/edgar/data/1166691/000162828025043014/co-ceoannouncement.htm"),
        ("Comcast Corporation SEC EDGAR Master Filing Index (CIK 0001166691 — FY2023–FY2026)", "https://www.sec.gov/edgar/browse/?CIK=0001166691"),
        ("Peer SEC EDGAR XBRL Filings (CHTR, VZ, T, TMUS, DIS, FOXA, NFLX, PRKS, VSNT — accessed 2026-11-30)", "https://www.sec.gov/edgar/searchedgar/companysearch"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.16)
        r_b = p.add_run("▪ ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_rich_paragraph(
        doc,
        "Market Data: NASDAQ/NYSE daily closing prices, unadjusted 52-week trading ranges, 5-year monthly equity return regressions (CMCSA vs. S&P 500), and 10-Year U.S. Treasury yield (^TNX = 4.923%) retrieved via yfinance as of 2026-11-30. Consensus feeds (FactSet, Bloomberg, S&P Capital IQ: subscription required — not connected).",
        space_after=6, font_size=8.8
    )

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has NOT been reviewed, verified, approved, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, emailed to clients, or published in any form.",
        "**Not Investment Advice:** This draft is prepared solely for internal informational and analytical review purposes and does not constitute personalized investment advice, a solicitation, or an offer to buy or sell Comcast Corporation (NASDAQ: CMCSA) or any other security.",
        "**Data Integrity, GAAP vs. Non-GAAP & Assumption Notice:** All historical financial figures are sourced directly from primary SEC filings cited herein (FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, Form DEF 14A, and 2025–2026 Form 8-Ks) and cross-verified deterministically against SEC EDGAR XBRL companyfacts. GAAP and Non-GAAP metrics (including Adjusted EBITDA, Adjusted Diluted EPS, and Management Free Cash Flow) are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial projections, TAM sizing, and valuation multiples represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review.",
        "**Rating System Definitions:** Buy: >= +15.0% expected 12-month price return; Hold: -10.0% to +15.0% expected 12-month price return; Sell: <= -10.0% expected 12-month price return.",
    ]
    for d in disclaimers:
        add_rich_paragraph(doc, d, space_after=4.5, font_size=8.8)

    sign_hdrs = ["Review Role", "Assigned Reviewer", "Status", "Date"]
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "DRAFT — PENDING REVIEW", "2026-11-30"],
        ["Supervisory Analyst (SA)", "[SUPERVISORY REVIEW — PENDING]", "NOT APPROVED FOR DISTRIBUTION", "[DATE]"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, col_widths=[1.80, 2.30, 1.90, 1.00], font_size=8.3, right_align_from=99)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report at {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
