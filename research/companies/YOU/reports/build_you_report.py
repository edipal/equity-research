#!/usr/bin/env python3
"""
Programmatically assemble the institutional-grade Initiating Coverage Report (.docx)
for CLEAR Secure, Inc. (NYSE: YOU, SEC CIK: 0001856314).

Integrates:
  - Task 1 prose verbatim (converted cleanly to native python-docx styles; zero raw markdown tokens)
  - Task 2 & Task 3 live-cached tables extracted directly from YOU_Financial_Model_2026-11-30.xlsx
  - Task 4 23 institutional 300-DPI PNG charts (all <= 6.0" width)
  - Mandatory Page 1 INITIATING COVERAGE tearsheet, Word TOC field, Clickable Source Hyperlinks,
    and Appendix C Disclosures & Important Disclaimers.

Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27 ($55.71 close)
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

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

REPO_ROOT = Path(__file__).resolve().parents[4]
YOU_DIR = REPO_ROOT / "research" / "companies" / "YOU"
MODEL_PATH = YOU_DIR / "models" / "YOU_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = YOU_DIR / "reports" / "YOU_Research_Document_2026-11-30.md"
VALUATION_MD = YOU_DIR / "reports" / "YOU_Valuation_Analysis_2026-11-30.md"
CHART_DIR = YOU_DIR / "reports" / "charts"
OUT_DOCX = YOU_DIR / "reports" / "YOU_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
BORDER_HEX = "BFBFBF"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x1F, 0x1F, 0x1F)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
CRIMSON_RGB = RGBColor(0x9C, 0x00, 0x06)


# =============================================================================
# XML & STYLING HELPERS
# =============================================================================
def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(u)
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


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Convert markdown inline **bold**, *italic*, `code`, and [text](url) into clean native Word runs."""
    # Strip any lingering raw markdown link syntax into clickable links or clean text
    token_re = re.compile(r"(\[([^\]]+)\]\((https?://[^)]+)\)|\*\*([^*]+)\*\*|\*([^*]+)\*|`([^`]+)`)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        if m.group(2) and m.group(3):
            add_hyperlink(paragraph, m.group(2), m.group(3))
        elif m.group(4):
            r = paragraph.add_run(m.group(4).replace("`", ""))
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        elif m.group(5):
            r = paragraph.add_run(m.group(5).replace("`", ""))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        elif m.group(6):
            r = paragraph.add_run(m.group(6))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:].replace("`", "").replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    clean_title = title.replace("`", "").replace("**", "")
    h = doc.add_heading(clean_title, level=level)
    h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    h.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    h.paragraph_format.keep_with_next = True
    for run in h.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB if level == 1 else STEEL_RGB
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        run.bold = True
    if level == 1:
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, glyph: str = "• ", font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    r_g = p.add_run(glyph)
    r_g.bold = True
    r_g.font.name = "Calibri"
    r_g.font.size = Pt(font_size)
    r_g.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     source_note: str | None = None,
                     font_size: float = 8.2) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt).replace("`", "").replace("**", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])

    # Data rows
    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        bg = MEDBLUE_HEX if is_hi else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            # Clean any accidental markdown bold/code markers inside table cells
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            is_bold = is_hi or ("**" in str(val))
            r = p.add_run(clean_val)
            r.bold = is_bold
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = MUTED_RGB


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing required chart: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown file into top-level ## sections."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    curr = "_HEADER"
    sections[curr] = []
    for ln in lines:
        if ln.startswith("## "):
            curr = ln[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(ln)
    return sections


def render_md_block(doc: Document, lines: list[str], inline_charts: dict[int, tuple[str, str, str]] | None = None) -> None:
    """Render markdown paragraphs, ### subheadings, bullets, and tables into clean native DOCX (zero raw markdown)."""
    i = 0
    para_idx = 0
    inline_charts = inline_charts or {}
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < len(lines) and "|---" in lines[i + 1]:
            # Parse markdown table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hi = {idx for idx, r in enumerate(trows) if any(k in r[0].upper() for k in ("MEDIAN", "BLENDED", "PROB", "TOTAL", "CLEAR SECURE"))}
            add_styled_table(doc, hdrs, trows, highlight_rows=hi, font_size=7.8)
            continue
        if re.match(r"^(\-|\*)\s+", ln):
            add_bullet_p(doc, re.sub(r"^(\-|\*)\s+", "", ln))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            m_num = re.match(r"^(\d+\.\s+)(.*)", ln)
            add_bullet_p(doc, m_num.group(2), glyph=m_num.group(1))
            i += 1
            continue
        # Italic footnote line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*").replace("**", "†").replace("`", ""))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        # Normal prose paragraph
        add_body_p(doc, ln)
        para_idx += 1
        if para_idx in inline_charts:
            fn, cap, src = inline_charts[para_idx]
            add_chart(doc, fn, cap, src)
        i += 1


# =============================================================================
# EXCEL TABLE FORMATTERS
# =============================================================================
def f_usd(v, dec=1):
    if v is None: return "—"
    return f"(${abs(v):,.{dec}f})" if v < 0 else f"${v:,.{dec}f}"

def f_pct(v, dec=1):
    if v is None: return "—"
    return f"{v*100:.{dec}f}%"

def f_mult(v):
    if v is None or isinstance(v, str): return str(v) if v else "—"
    return f"{v:.1f}x"

def f_px(v):
    if v is None: return "—"
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page margins (0.75" left/right -> 7.0" usable width; 0.65" top/bottom for dense institutional feel)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | CLEAR Secure, Inc. (NYSE: YOU) | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = MUTED_RGB

        # Running Footer with Draft Banner + Live PAGE / NUMPAGES fields
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # Set default Normal style to Calibri
    normal_st = doc.styles["Normal"]
    normal_st.font.name = "Calibri"
    normal_st.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (Institutional First Page)
    # =========================================================================
    # Top Draft Compliance Banner
    ban_tbl = doc.add_table(rows=2, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = ban_tbl.cell(0, 0)
    set_cell_shading(c0, "FCE4D6")
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = CRIMSON_RGB

    c1 = ban_tbl.cell(1, 0)
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=75, bottom=75, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r_ic = p1.add_run("INITIATING COVERAGE  |  CLEAR Secure, Inc. (NYSE: YOU)")
    r_ic.bold = True; r_ic.font.name = "Calibri"; r_ic.font.size = Pt(14); r_ic.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(2); p1b.paragraph_format.space_after = Pt(0)
    r_sub = p1b.add_run("Date: November 30, 2026  |  Market Anchor: November 27, 2026  |  Sector: Technology / Secure Identity & Travel Subscriptions")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(8.5); r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating Box & Analyst Block; Right = Figure 1 Stock Chart
    split = doc.add_table(rows=1, cols=2)
    split.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = split.cell(0, 0), split.cell(0, 1)
    left_c.width = Inches(2.65); right_c.width = Inches(4.35)
    set_cell_shading(left_c, GREY_HEX)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=40, bottom=40, left=60, right=40)

    rating = ws_val["B6"].value
    spot = ws_val["B7"].value
    tgt_r = ws_val["B8"].value
    tgt_raw = ws_val["B10"].value
    imp_ret = ws_val["B9"].value
    mcap = ws_dcf["C14"].value
    ev_cur = ws_dcf["C20"].value
    dil_sh = ws_dcf["C13"].value

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(3)
    rl = lp.add_run(f"RATING: {rating.upper()}")
    rl.bold = True; rl.font.name = "Calibri"; rl.font.size = Pt(13); rl.font.color.rgb = NAVY_RGB

    kv_lines = [
        ("Price (2026-11-27):", f"${spot:.2f} (Nov 30: $56.78)"),
        ("12M Target Price:", f"${tgt_r:.2f} (Raw: ${tgt_raw:.2f})"),
        ("Implied Price Return:", f"{imp_ret*100:+.1f}% (Total: {(imp_ret+0.0108)*100:+.1f}%)"),
        ("52-Week Range:", "$30.55 – $68.83"),
        ("Econ. Diluted Shares:", f"{dil_sh:.2f}M (Up-C If-Conv.)"),
        ("Total Econ. Mkt Cap:", f"${mcap/1000:.2f}B (${mcap:,.1f}M)"),
        ("Current Enterprise Val:", f"${ev_cur/1000:.2f}B (${ev_cur:,.1f}M)"),
        ("Cash / Gross Debt:", "$633.0M / $0.0M"),
        ("Dividend Yield:", "1.08% ($0.60/sh reg.)"),
        ("Prepared for Review:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Status:", "DRAFT — INTERNAL ONLY"),
    ]
    for k, v in kv_lines:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0.5); p.paragraph_format.space_after = Pt(1.5)
        rk = p.add_run(f"{k} "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = DARK_RGB

    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(2)
    r_f1 = rp.add_run("Figure 1 - CLEAR Secure (YOU) 24-Month Share Price vs. S&P 500")
    r_f1.bold = True; r_f1.font.name = "Calibri"; r_f1.font.size = Pt(8.5); r_f1.font.color.rgb = NAVY_RGB
    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_before = Pt(0); rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.0))
    rp_src = right_c.add_paragraph()
    rp_src.paragraph_format.space_before = Pt(0); rp_src.paragraph_format.space_after = Pt(0)
    r_s1 = rp_src.add_run("Source: Yahoo Finance (yfinance) daily closes through Nov 27, 2026; draft model.")
    r_s1.italic = True; r_s1.font.name = "Calibri"; r_s1.font.size = Pt(7.0); r_s1.font.color.rgb = MUTED_RGB

    # Thesis Headline Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar_tbl.cell(0, 0)
    set_cell_shading(bc, LTBLUE_HEX)
    set_cell_margins(bc, top=32, bottom=32, left=75, right=75)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — HOLD ($54.00 PT) | eGates Margin Inflection & CLEAR1 Optionality Balanced by Up-C Valuation & TSA Touchless ID Risk")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(8.8); br.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at Hold with $54.00 12M Target (-3.1% Implied Return).** CLEAR Secure is a debt-free ($633.0M cash & marketable securities, $0 funded debt) biometric identity compounder surpassing $1.06B LTM revenue (+24.6% YoY) and 8.47M Active CLEAR+ Members (+14.5% YoY). After an +82% rally from its Feb 2026 low ($30.55), shares at $55.71 fairly reflect Base Case fundamentals once all 135.51M Up-C diluted economic shares and strict post-SBC, full-taxed UFCF are modeled cleanly [ASSUMPTION].",
        "**Automated eGates & Multi-Year Amex Renewal Drive Structural Margin Inflection.** Deploying eGates across 53 of 63 airports by Nov 2026 bent Direct Salaries down -450 bps YoY in 9M 2026A (17.6% of rev), lifting GAAP EBIT margin to 27.7% (+760 bps YoY). Feb 2026's multi-year Amex renewal removed June 2026 cliff risk, supported July's $219/yr price hike, and transitions CLEAR to quarterly partnership settlements in Q1 2027.",
        "**CLEAR1 Enterprise Inflection vs. TSA PreCheck Touchless ID Headwinds.** CLEAR1 nearly tripled Q3 2026 bookings YoY, reaching ~10% of U.S. health systems alongside Epic Toolbox integrations (Nov 9, 2026), CMS/Medicare renewal, and a VA.gov pilot (Oct 2026). Conversely, TSA's expansion of free PreCheck Touchless ID to 65 airports across five U.S. airlines poses a genuine disintermediation risk to CLEAR+ retention (86.4% FY25A GDR) and pricing power.",
        "**Disciplined Up-C & Post-SBC Valuation Convergence.** Our blended $54.00 target weights Perpetuity DCF ($54.63 at 9.69% WACC, 2.75% g; 50%), Exit Multiple DCF ($58.74 at 14.0x FY30E GAAP EBITDA; 20%), and 9-peer Trading Comps ($49.84 EV/NTM GAAP EBITDA & $49.26 EV/NTM Rev; 30%), matching our 25/50/25 scenario expected value ($54.00; Bear $35 / Bull $73). We await a pullback below ~$47.00 or disclosed CLEAR1 ARR breakout.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, glyph="■ ", font_size=8.1)

    # Page 1 Bottom Financial & Valuation Summary Table (FY2023A–FY2027E, compact 9 rows -> fits 100% on Page 1!)
    p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Financial & Valuation Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["GAAP Revenue ($M) / YoY Growth (%)"] + [f"{f_usd(ws_is.cell(6, c).value)} ({f_pct(ws_is.cell(7, c).value)})" for c in p1_cols],
        ["Total Bookings ($M)"] + [f_usd(ws_rev.cell(20, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M) & Margin"] + [f"{f_usd(ws_is.cell(15, c).value)} ({f_pct(ws_is.cell(16, c).value)})" for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [f_usd(ws_is.cell(32, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA ($M, Ex-SBC)"] + [f_usd(ws_is.cell(35, c).value) for c in p1_cols],
        ["Headline FCF ($M, CFO - CapEx)"] + [f_usd(ws_cf.cell(32, c).value) for c in p1_cols],
        ["Economic If-Converted Diluted EPS ($)"] + [f_px(ws_is.cell(39, c).value) for c in p1_cols],
        ["EV / GAAP Revenue (x)  |  EV / GAAP EBITDA (x)"] + [f"{f_mult(ev_cur / ws_is.cell(6, c).value)} | {f_mult(ev_cur / ws_is.cell(32, c).value)}" for c in p1_cols],
        ["P / Economic Diluted EPS (x) @ $55.71"] + [f_mult(spot / ws_is.cell(39, c).value) if ws_is.cell(39, c).value > 0.5 else "NM" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.50, 0.90, 0.90, 0.90, 0.90, 0.90],
        highlight_rows={0, 2, 3, 6},
        source_note="CLEAR SEC Filings (FY2025 10-K, Q3 2026 10-Q); internal draft model [ASSUMPTION]. 'A'=Actual, 'E'=Estimate. EV=$6,916.4M on 135.512M diluted economic shares.",
        font_size=7.4,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    toc_note = doc.add_paragraph()
    rn = toc_note.add_run("Note: Right-click and select 'Update Field' in Microsoft Word (or convert via LibreOffice) to refresh page numbers automatically.")
    rn.italic = True; rn.font.size = Pt(8.2); rn.font.color.rgb = MUTED_RGB

    # Clean visual roadmap table on Page 2 so Page 2 looks sharp even in static viewers
    toc_rows = [
        ["1. Investment Thesis & Key Risk Factors", "Core 4-pillar thesis, disconfirming evidence & 12-risk matrix across 4 categories"],
        ["2. Company Overview & History (Company 101)", "Business model, Up-C structure, founding turnaround & 2026 milestones"],
        ["3. Management Team & Corporate Governance", "Executive bios (Seidman Becker, Barkin, Hsu, McLaughlin), Board & July 2026 sunset"],
        ["4. Products, Customers & Go-to-Market", "CLEAR+, EnVe/eGates, TSA PreCheck, CLEAR1 (Epic/CMS/VA), Amex & unit economics"],
        ["5. Industry Overview, Competition & TAM", "Aviation biometrics, Touchless ID vs. CLEAR, ID.me/Okta landscape & TAM/SAM/SOM"],
        ["6. Historical Financial Performance & Quality", "FY2022A–LTM 3Q26A P&L, eGates leverage, GAAP vs. Non-GAAP & FCF bridge"],
        ["7. Financial Projections & Scenario Analysis", "FY2026E–FY2030E operating drivers [ASSUMPTION] & Bear / Base / Bull scenarios"],
        ["8. Valuation Analysis (DCF, Comps & Target)", "Gross-cap WACC, Post-SBC DCF, 5×5 sensitivities, 9-peer comps & Football Field"],
        ["Appendix A: Extended Financial Statements", "Full consolidated Balance Sheet & Cash Flow Statement (FY2022A–FY2030E)"],
        ["Appendix B: Data Sources & References", "Primary SEC EDGAR filings, press releases & market feeds (clickable hyperlinks)"],
        ["Appendix C: Disclosures & Disclaimers", "Draft status notice, analyst review sign-off & methodology disclosures"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope & Analytical Highlights"], toc_rows, col_widths=[2.5, 4.5], font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & KEY RISK FACTORS", level=1)
    add_body_p(doc, "We initiate coverage of **CLEAR Secure, Inc. (NYSE: YOU)** with a **Hold** rating and a **12-month Target Price of $54.00** (implying -3.1% price return vs. the November 27, 2026 closing price of $55.71, or -2.0% total return including the $0.60/share regular annual dividend). CLEAR represents one of the highest-quality consumer subscription cash-generation engines in U.S. mid-cap technology — combining a 63-airport physical moat, 56.7% Deferred Revenue cash float, debt-free $633.0 million net cash balance sheet, and dramatic automated eGates margin expansion. Yet following an +82% share-price rally since February 2026, our disciplined Up-C economic valuation (incorporating all 135.51 million diluted shares, expensing Stock-Based Compensation strictly, and applying full 25.0% C-Corp taxation) reveals that shares already price in Base Case execution.")

    add_section_heading(doc, "Four Core Pillars of Our Investment View", level=2)
    add_bullet_p(doc, "**Pillar 1 — Automated eGates Structurally Bend Direct Labor Costs Lower:** Launched in August 2025 in partnership with TSA and scaled to 53 of 63 airports by November 4, 2026, automated biometric eGates enable ~5-second self-service verification without Ambassador escort. In 9M 2026A, Cost of Direct Salaries & Benefits actually declined -0.6% YoY ($145.4M vs. $146.2M) even as revenue surged +24.8% YoY, delivering +450 bps of labor leverage and lifting GAAP EBIT margin to 27.7%. We project GAAP EBIT margin expanding from 20.7% (FY2025A) to 27.9% (FY2026E) and 33.5% by FY2030E [ASSUMPTION].")
    add_bullet_p(doc, "**Pillar 2 — Multi-Year Amex Renewal De-Risks Distribution & Smooths Cash Flow:** After consecutive one-year extensions created heavy short interest in 2025, CLEAR executed a multi-year renewal with American Express in February 2026 covering Consumer, Corporate, and Business Platinum cards, and Amex raised its statement credit to match CLEAR+'s July 1, 2026 price hike to $219/year. Equally important, shifting from lump-sum annual Q3 settlements (~$315M cash outflow in Q3 2026) to quarterly settlements in Q1 2027 permanently eliminates quarterly FCF volatility.")
    add_bullet_p(doc, "**Pillar 3 — CLEAR1 Enterprise Platform Reaches Credible Commercial Inflection:** Monetizing 46.74 million pre-verified Total CLEAR Members (~18% of U.S. adults) via NIST IAL2/AAL2 reusable digital identity, CLEAR1 nearly tripled Q3 2026 bookings YoY, reached nearly 10% of U.S. health systems, launched EpicCare Link and EPCS inside Epic Toolbox (November 9, 2026), renewed CMS/Medicare.gov, and won a U.S. Department of Veterans Affairs (VA.gov) pilot in October 2026. While standalone CLEAR1 GAAP revenue remains undisclosed, breakout B2B adoption represents the primary Bull Case ($73.00) catalyst.")
    add_bullet_p(doc, "**Pillar 4 — Up-C Governance Modernization & Disciplined Valuation Ceiling:** On July 2, 2026, CLEAR's five-year dual-class sunset automatically eliminated all 20-vote Class B and Class D shares, establishing clean one-share-one-vote governance alongside $254.4M in remaining share repurchase authorization. However, at $55.71 (`16.3x` EV/FY27E GAAP EBITDA; `23.5x` FY27E Economic EPS), risk/reward is balanced (-37% Bear vs. +31% Bull) as TSA PreCheck Touchless ID expands free facial-biometric fast lanes to 65 U.S. airports in 2026–2027.")

    add_chart(doc, "chart_06_total_clear_members_reach.png",
              "Figure 2 - Total CLEAR Platform Reach: Paid CLEAR+ vs. Reusable Identity Network (FY2022A–FY2030E)",
              "CLEAR FY2023–FY2025 10-Ks, Q3 2026 Earnings Release, internal draft estimates [ASSUMPTION].")

    # Parse Task 1 markdown sections cleanly so Company 101 & Risks reuse Task 1 prose verbatim!
    t1_secs = parse_md_sections(RESEARCH_MD)

    add_section_heading(doc, "Disconfirming Evidence & Balanced Risk Assessment", level=2)
    render_md_block(doc, t1_secs.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # SECTIONS 2–5: COMPANY 101 (Verbatim Task 1 Prose + Inline Task 4 Charts)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & CORPORATE HISTORY (COMPANY 101)", level=1)
    render_md_block(doc, t1_secs.get("1. COMPANY OVERVIEW", []))
    add_section_heading(doc, "Company History & Strategic Evolution", level=2)
    render_md_block(doc, t1_secs.get("2. COMPANY HISTORY", []))

    add_section_heading(doc, "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", level=1)
    render_md_block(doc, t1_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_section_heading(doc, "4. PRODUCTS, CUSTOMERS & GO-TO-MARKET STRATEGY", level=1)
    render_md_block(
        doc,
        t1_secs.get("4. PRODUCTS & SERVICES", []),
        inline_charts={
            2: ("chart_07_airport_and_egates_rollout.png",
                "Figure 3 - CLEAR+ Airport Network & Biometric eGates Deployment Ramp (2024–2026E)",
                "CLEAR FY2025 10-K, Q4 2025 & Q3 2026 Earnings Releases, Nov 2026 management commentary."),
        },
    )
    add_section_heading(doc, "Customers, Distribution & Subscription Unit Economics", level=2)
    render_md_block(
        doc,
        t1_secs.get("5. CUSTOMERS & GO-TO-MARKET STRATEGY", []),
        inline_charts={
            1: ("chart_05_active_clear_plus_members.png",
                "Figure 4 - Active CLEAR+ Members & Implied Bookings per Member (FY2022A–FY2030E)",
                "CLEAR FY2023–FY2025 10-Ks, Q3 2026 PR, internal draft model [ASSUMPTION]."),
        },
    )
    add_chart(doc, "chart_08_pricing_power_and_retention.png",
              "Figure 5 - CLEAR+ Retail Pricing Progression vs. Annual Retention Resilience (FY2022A–FY2030E)",
              "CLEAR FY2023–FY2025 10-Ks, TheStreet (July 2026), internal draft model [ASSUMPTION].")

    add_section_heading(doc, "5. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)
    render_md_block(doc, t1_secs.get("6. INDUSTRY OVERVIEW", []))
    add_section_heading(doc, "Competitive Positioning & Moat Durability", level=2)
    render_md_block(doc, t1_secs.get("7. COMPETITIVE LANDSCAPE", []))
    add_section_heading(doc, "Total Addressable Market (TAM / SAM / SOM)", level=2)
    render_md_block(doc, t1_secs.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", []))

    # =========================================================================
    # SECTION 6 & 7: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "6. HISTORICAL FINANCIAL PERFORMANCE & EARNINGS QUALITY", level=1)
    add_body_p(doc, "CLEAR Secure has executed one of the steepest profitable-growth inflections in the U.S. consumer subscription universe. Between FY2022A and LTM 3Q26A, GAAP Revenue more than doubled from **$437.4M to $1,064.4M**, while GAAP Operating Income swung by **+$410.9M** — from a loss of ($129.1M) (-29.5% margin) in FY2022A to **+$281.8M (26.5% margin)** in LTM 3Q26A (FY2025 10-K filed 2026-02-25; Q3 2026 10-Q filed 2026-11-04). Quarterly revenue growth re-accelerated steadily from +16.7% YoY in Q4 2025A to +19.7% in Q1 2026A, +26.6% in Q2 2026A, and **+27.8% in Q3 2026A ($292.9M)**, supported by Q4 2026E guidance of $299M–$302M (+24.8% YoY at midpoint).")

    add_chart(doc, "chart_09_quarterly_revenue_bookings_momentum.png",
              "Figure 6 - Quarterly Revenue & Total Bookings Re-Acceleration (Q1 2025A–Q4 2026E)",
              "CLEAR Q1–Q3 2026 10-Qs, Q4 2025 & Q3 2026 Earnings Releases (Nov 4, 2026).")
    add_chart(doc, "chart_02_bookings_vs_revenue_bridge.png",
              "Figure 7 - Total Bookings vs. Recognized GAAP Revenue & YoY Growth (FY2022A–FY2030E)",
              "CLEAR FY2023–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

    # Full Consolidated Income Statement Table extracted directly from Excel (FY22A–FY30E ex-LTM or incl LTM — let's show 8 crisp cols: FY23A, FY24A, FY25A, LTM 3Q26A, FY26E, FY27E, FY28E, FY30E!)
    is_cols = [3, 4, 5, 6, 7, 8, 9, 11]
    is_hdrs = ["Consolidated Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY30E"]
    is_table_rows = [
        ["GAAP Revenue"] + [f_usd(ws_is.cell(6, c).value) for c in is_cols],
        ["  YoY Growth (%)"] + [f_pct(ws_is.cell(7, c).value) for c in is_cols],
        ["Cost of Revenue Share Fee"] + [f_usd(ws_is.cell(8, c).value) for c in is_cols],
        ["Cost of Direct Salaries & Benefits"] + [f_usd(ws_is.cell(9, c).value) for c in is_cols],
        ["Memo: Contribution Profit (ex-D&A)"] + [f_usd(ws_is.cell(30, c).value) for c in is_cols],
        ["  Contribution Margin (%)"] + [f_pct(ws_is.cell(31, c).value) for c in is_cols],
        ["Research & Development"] + [f_usd(ws_is.cell(10, c).value) for c in is_cols],
        ["Sales & Marketing"] + [f_usd(ws_is.cell(11, c).value) for c in is_cols],
        ["General & Administrative"] + [f_usd(ws_is.cell(12, c).value) for c in is_cols],
        ["Depreciation & Amortization"] + [f_usd(ws_is.cell(13, c).value) for c in is_cols],
        ["Operating Income (GAAP EBIT)"] + [f_usd(ws_is.cell(15, c).value) for c in is_cols],
        ["  GAAP EBIT Margin (%)"] + [f_pct(ws_is.cell(16, c).value) for c in is_cols],
        ["Interest Income, net"] + [f_usd(ws_is.cell(17, c).value) for c in is_cols],
        ["Income Before Taxes (EBT)"] + [f_usd(ws_is.cell(19, c).value) for c in is_cols],
        ["Income Tax Expense / (Benefit)"] + [f_usd(ws_is.cell(20, c).value) for c in is_cols],
        ["Consolidated Net Income (incl. NCI)"] + [f_usd(ws_is.cell(22, c).value) for c in is_cols],
        ["Net Income Attributable to Clear Secure"] + [f_usd(ws_is.cell(24, c).value) for c in is_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [f_usd(ws_is.cell(32, c).value) for c in is_cols],
        ["  Stock-Based Compensation (Memo)"] + [f_usd(ws_is.cell(34, c).value) for c in is_cols],
        ["Non-GAAP Adjusted EBITDA (Ex-SBC)"] + [f_usd(ws_is.cell(35, c).value) for c in is_cols],
        ["GAAP Diluted EPS (Class A, $)"] + [f_px(ws_is.cell(26, c).value) for c in is_cols],
        ["Economic If-Converted Diluted EPS ($)"] + [f_px(ws_is.cell(39, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_table_rows,
        col_widths=[2.20] + [0.60] * 8,
        highlight_rows={0, 10, 17, 19, 21},
        source_note="YOU_Financial_Model_2026-11-30.xlsx (Income Statement tab); FY23A–LTM3Q26A per SEC filings; FY26E–FY30E [ASSUMPTION].",
        font_size=7.4,
    )

    add_chart(doc, "chart_10_egates_direct_labor_leverage.png",
              "Figure 8 - eGates Structural Direct Labor Leverage vs. Airport Revenue Share (% of Revenue)",
              "CLEAR FY2023–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_composition_leverage.png",
              "Figure 9 - Corporate Operating Expense Ratio & Overhead Scaling (FY2022A–FY2030E)",
              "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_12_profitability_margins_progression.png",
              "Figure 10 - Multi-Tier Profitability Margin Progression: GAAP vs. Non-GAAP (FY2022A–FY2030E)",
              "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_gaap_vs_adjusted_ebitda_bridge.png",
              "Figure 11 - GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & SBC Expense Discipline (FY2023A–FY2030E)",
              "CLEAR FY2025 10-K, Q3 2026 PR, internal draft model [ASSUMPTION].")

    add_section_heading(doc, "7. PROJECTION ASSUMPTIONS, CASH FLOW QUALITY & SCENARIO ANALYSIS", level=1)
    add_body_p(doc, "Our 5-year Base Case forecast (`FY2026E–FY2030E`, all forward drivers tagged `[ASSUMPTION]`) anchors FY2026E tightly to 9M 2026A actuals plus Q4 2026 management guidance ($1,124.2M GAAP Revenue, +24.8% YoY; $1,248.8M Total Bookings; $498.0M Headline FCF vs. >=$490M guidance), before prudently moderating top-line growth as 2026's DHS/TSA surge and $219 price hike normalize (+16.0% FY27E -> +12.5% FY28E -> +10.0% FY29E -> +8.5% FY30E; **14.2% 5-year CAGR**). Key structural modeling assumptions include:")
    add_bullet_p(doc, "**Subscription Volume & ARPU Drivers [ASSUMPTION]:** Active CLEAR+ Members grow from 7.62M (FY25A) to 8.68M (FY26E, +14.0%) and 11.11M by FY30E (+4.5% terminal pace) across 63 -> 73 airports plus inbound international travelers, while measured ~3%–4% annual pricing/Concierge tiering and gradual CLEAR1 enterprise expansion lift implied bookings per average active member from $132 (FY25A) to $167 by FY30E.")
    add_bullet_p(doc, "**eGates Operating Leverage & Strict SBC Expensing [ASSUMPTION]:** Cost of Direct Salaries & Benefits compresses from 21.4% (FY25A) to 17.4% (FY26E) and 14.2% (FY30E) as automated eGates operate across the full airport network, while airport revenue share holds ~14.0%–14.5%. R&D (6.8% -> 6.0%), S&M (6.0% -> 5.6%), and G&A (24.9% -> 23.8%) scale modestly, retaining SBC (~4.0%–4.4% of revenue) strictly as a real GAAP operating expense.")
    add_bullet_p(doc, "**Deferred Revenue Float, CapEx & Headline vs. Economic FCF Bridge [ASSUMPTION]:** Ending Deferred Revenue maintains a 55.0%–57.0% revenue float ($640.8M FY26E -> $963.0M FY30E), generating recurring negative working capital inflows as bookings expand. CapEx peaks at 2.8% of revenue in FY26E ($31.5M, eGates deployment) and moderates to 2.2% ($38.5M) by FY30E. Crucially, Figure 14 highlights the ~$145M gap between FY26E Headline FCF ($498.0M) and strict Post-SBC, Full-Taxed DCF UFCF ($352.8M), driven by SBC ($49.5M), net interest income ($30.1M), and CFF-classified Alclear tax distributions & TRA payments.")

    add_chart(doc, "chart_03_revenue_and_deferred_float.png",
              "Figure 12 - Single-Segment Revenue Trajectory & Upfront Deferred Revenue Cash Float (FY2022A–FY2030E)",
              "CLEAR SEC Filings (Note 19 single reportable segment; ~100% U.S.); internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_14_economic_eps_and_share_count.png",
              "Figure 13 - Economic If-Converted Diluted EPS & Buyback-Driven Share Contraction (FY2023A–FY2030E)",
              "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_15_headline_vs_economic_fcf.png",
              "Figure 14 - Cash Flow Quality Bridge: Headline FCF vs. Post-SBC DCF UFCF (FY2023A–FY2030E)",
              "CLEAR SEC Filings, Q3 2026 Guidance, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_16_capex_and_fcf_conversion.png",
              "Figure 15 - CapEx Intensity & >100% Free Cash Flow Conversion (FY2023A–FY2030E)",
              "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_17_net_cash_fortress_capital_return.png",
              "Figure 16 - Debt-Free Net Cash Fortress & Capital Return Program (FY2023A–FY2030E)",
              "CLEAR SEC Filings, Q3 2026 10-Q Note 20, internal draft model [ASSUMPTION].")

    add_section_heading(doc, "Bear / Base / Bull Scenario Framework", level=2)
    add_body_p(doc, "Our single workbook-wide scenario toggle (`Scenarios!C4`, `1=Bear, 2=Base, 3=Bull`) stress-tests CLEAR across three internally balanced, zero-error 3-statement paths (Balance Sheet check = $0.00 across every year in all three cases). Our **Bear Case ($35.00 target, 25% weight)** assumes TSA PreCheck Touchless ID across 65 airports plus state regulatory pushback slows revenue CAGR to 8.6% and compresses FY30E GAAP EBIT margin to 25.1%. Our **Bull Case ($73.00 target, 25% weight)** assumes breakout CLEAR1 enterprise adoption across Epic/Healthcare (>25% of U.S. health systems), VA/CMS federal portals, and Workforce IAM drives an 18.1% revenue CAGR and 40.3% FY30E GAAP EBIT margin.")
    add_chart(doc, "chart_19_scenario_revenue_ebit_paths.png",
              "Figure 17 - Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories (FY2025A–FY2030E)",
              "YOU_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case 1/2/3 verified) [ASSUMPTION].")

    # =========================================================================
    # SECTION 8: VALUATION ANALYSIS (Direct Task 3 Prose + Excel Tables + Priority Charts)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "8. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    t3_secs = parse_md_sections(VALUATION_MD)

    render_md_block(doc, t3_secs.get("1. EXECUTIVE VALUATION SUMMARY", []))
    add_chart(doc, "chart_18_upc_share_and_ev_reconciliation.png",
              "Figure 18 - Up-C Total Diluted Economic Share Bridge & Enterprise Value Reconciliation",
              "Q3 2026 10-Q Cover Page (Oct 30, 2026) & Note 12/13; yfinance Nov 27, 2026 ($55.71).")

    add_section_heading(doc, "Discounted Cash Flow (DCF) Valuation & Sensitivities", level=2)
    render_md_block(doc, t3_secs.get("2. DISCOUNTED CASH FLOW (DCF) ANALYSIS", []))
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 - DCF 5×5 Live Sensitivity Heatmap: WACC vs. Perpetuity Terminal Growth Rate (g)",
              "YOU_Financial_Model_2026-11-30.xlsx (DCF!B66:G71, live SUMPRODUCT formulas; SBC strictly expensed).")

    add_section_heading(doc, "Comparable Company Benchmarking", level=2)
    render_md_block(doc, t3_secs.get("3. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)", []))
    add_chart(doc, "chart_22_comps_ev_ebitda_benchmark.png",
              "Figure 20 - Comparable Companies: EV / NTM GAAP EBITDA Benchmarking (Post-SBC)",
              "YOU_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance Nov 27, 2026.")
    add_chart(doc, "chart_23_comps_rule_of_40_scatter.png",
              "Figure 21 - Relative Valuation vs. Growth & Cash Quality: EV / NTM Revenue vs. Rule of 40",
              "YOU_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); CRWD outlier omitted for scale.")

    add_section_heading(doc, "Valuation Reconciliation, Football Field & Catalysts", level=2)
    render_md_block(doc, t3_secs.get("4. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE", []))
    add_chart(doc, "chart_20_scenario_valuation_outcomes.png",
              "Figure 22 - Bear / Base / Bull & Probability-Weighted Target Prices vs. Spot ($55.71)",
              "YOU_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); yfinance Nov 27, 2026.")
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 23 - CLEAR Secure (NYSE: YOU) Valuation Football Field Summary ($ / Share)",
              "YOU_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); yfinance Nov 27, 2026.")
    render_md_block(doc, t3_secs.get("5. CATALYSTS, RISKS TO TARGET & ACTIONABLE ENTRY LEVELS", []))

    # =========================================================================
    # APPENDIX A: EXTENDED CONSOLIDATED BALANCE SHEET & CASH FLOW STATEMENT
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED CONSOLIDATED BALANCE SHEET & CASH FLOW STATEMENT", level=1)

    bs_cols = [3, 4, 5, 6, 7, 8, 9, 11]
    bs_hdrs = ["Consolidated Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "3Q26A", "FY26E", "FY27E", "FY28E", "FY30E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [f_usd(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Marketable Securities"] + [f_usd(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Total Cash & Marketable Securities"] + [f_usd(ws_bs.cell(38, c).value) for c in bs_cols],
        ["Accounts Receivable & Prepaids"] + [f_usd(ws_bs.cell(8, c).value + ws_bs.cell(9, c).value + ws_bs.cell(10, c).value) for c in bs_cols],
        ["Total Current Assets"] + [f_usd(ws_bs.cell(11, c).value) for c in bs_cols],
        ["Property & Equipment, net"] + [f_usd(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Operating Lease ROU Assets"] + [f_usd(ws_bs.cell(13, c).value) for c in bs_cols],
        ["Goodwill & Intangibles, net"] + [f_usd(ws_bs.cell(14, c).value + ws_bs.cell(15, c).value) for c in bs_cols],
        ["Other Assets (incl. $315M Step-Up DTA)"] + [f_usd(ws_bs.cell(17, c).value) for c in bs_cols],
        ["Total Assets"] + [f_usd(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Accounts Payable"] + [f_usd(ws_bs.cell(20, c).value) for c in bs_cols],
        ["Deferred Revenue (Current Float)"] + [f_usd(ws_bs.cell(21, c).value) for c in bs_cols],
        ["Accrued Liabilities (Partner, ST TRA/Lease)"] + [f_usd(ws_bs.cell(22, c).value) for c in bs_cols],
        ["Total Current Liabilities"] + [f_usd(ws_bs.cell(23, c).value) for c in bs_cols],
        ["Long-Term Funded Debt ($50M Undrawn)"] + [f_usd(ws_bs.cell(24, c).value) for c in bs_cols],
        ["Other LT Liabilities (LT TRA, Leases, Partner)"] + [f_usd(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Total Liabilities"] + [f_usd(ws_bs.cell(26, c).value) for c in bs_cols],
        ["Stockholders' Equity — Clear Secure, Inc."] + [f_usd(ws_bs.cell(31, c).value) for c in bs_cols],
        ["Non-Controlling Interests (Alclear Units)"] + [f_usd(ws_bs.cell(32, c).value) for c in bs_cols],
        ["Total Stockholders' Equity"] + [f_usd(ws_bs.cell(33, c).value) for c in bs_cols],
        ["Balance Check (Assets - L&E = $0.00)"] + [f_usd(ws_bs.cell(35, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.20] + [0.60] * 8,
        highlight_rows={2, 9, 11, 16, 19, 20},
        source_note="YOU_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); FY23A–3Q26A per SEC filings; FY26E–FY30E [ASSUMPTION].",
        font_size=7.3,
    )

    cf_hdrs = ["Consolidated Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY30E"]
    cf_rows = [
        ["Consolidated Net Income"] + [f_usd(ws_cf.cell(6, c).value) for c in is_cols],
        ["Depreciation & Amortization"] + [f_usd(ws_cf.cell(7, c).value) for c in is_cols],
        ["Equity-Based Compensation (SBC)"] + [f_usd(ws_cf.cell(8, c).value) for c in is_cols],
        ["Deferred Taxes & Other Non-Cash"] + [f_usd(ws_cf.cell(9, c).value) for c in is_cols],
        ["Change in Deferred Revenue"] + [f_usd(ws_cf.cell(10, c).value) for c in is_cols],
        ["Other Operating Working Capital Changes"] + [f_usd(ws_cf.cell(11, c).value) for c in is_cols],
        ["Cash Flow from Operations (CFO)"] + [f_usd(ws_cf.cell(12, c).value) for c in is_cols],
        ["Capital Expenditures (PP&E)"] + [f_usd(ws_cf.cell(15, c).value) for c in is_cols],
        ["Net Marketable Securities & Other CFI"] + [f_usd(ws_cf.cell(16, c).value) for c in is_cols],
        ["Cash Flow from Investing (CFI)"] + [f_usd(ws_cf.cell(17, c).value) for c in is_cols],
        ["Class A Share Repurchases"] + [f_usd(ws_cf.cell(19, c).value) for c in is_cols],
        ["Regular & Special Dividends (Class A)"] + [f_usd(ws_cf.cell(20, c).value + ws_cf.cell(21, c).value) for c in is_cols],
        ["NCI Member & Tax Distributions"] + [f_usd(ws_cf.cell(22, c).value) for c in is_cols],
        ["Net-Settled Award Taxes & TRA Payments"] + [f_usd(ws_cf.cell(23, c).value + ws_cf.cell(24, c).value) for c in is_cols],
        ["Cash Flow from Financing (CFF)"] + [f_usd(ws_cf.cell(25, c).value) for c in is_cols],
        ["Headline Free Cash Flow (CFO - CapEx)"] + [f_usd(ws_cf.cell(32, c).value) for c in is_cols],
        ["Strict Post-SBC Economic FCF"] + [f_usd(ws_cf.cell(35, c).value) for c in is_cols],
        ["Ending Cash & Cash Equivalents"] + [f_usd(ws_cf.cell(28, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.20] + [0.60] * 8,
        highlight_rows={6, 15, 16, 17},
        source_note="YOU_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); FY23A–LTM3Q26A per SEC filings; FY26E–FY30E [ASSUMPTION].",
        font_size=7.3,
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    render_md_block(doc, t1_secs.get("10. DATA SOURCES & REFERENCES", []))

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed equity research analyst, supervisory analyst, or compliance officer.",
        "**Not Investment Advice / No Solicitation:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult qualified financial advisors prior to making investment decisions.",
        "**Data Sources, Assumptions & Accounting Integrity:** Historical financial statements (FY2022A–FY2025A and Q1–Q3 2026A) are extracted directly from CLEAR Secure, Inc.'s primary SEC EDGAR filings (CIK 0001856314) and verified programmatically against live SEC XBRL data. Market prices and Treasury yields are anchored to November 27, 2026 market closes via Yahoo Finance (`yfinance`). Forward projections (`FY2026E–FY2030E`), scenario weights, WACC parameters, and TAM estimates represent illustrative internal draft assumptions (`[ASSUMPTION]`) subject to analyst review. GAAP and Non-GAAP metrics are separated explicitly throughout, and Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**No-Fabrication & Disclosure Omissions:** Per CLEAR Secure's FY2025 Form 10-K and Q3 2026 Form 10-Q Note 19, CLEAR operates as a single reportable segment with immaterial non-U.S. revenues (~100% U.S.). Consequently, geographic revenue charts and standalone CLEAR1 GAAP segment revenue splits are omitted rather than estimated.",
    ]
    for d_txt in disc_items:
        add_body_p(doc, d_txt, font_size=8.8)

    signoff_rows = [
        ["Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date Stamp / Market Anchor:", "November 30, 2026 / November 27, 2026"],
        ["Distribution Status:", "DRAFT — INTERNAL ANALYST REVIEW ONLY (DO NOT DISTRIBUTE EXTERNALLY)"],
    ]
    add_styled_table(doc, ["Review & Sign-Off Field", "Status"], signoff_rows, col_widths=[2.4, 4.6], highlight_rows={3}, font_size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
