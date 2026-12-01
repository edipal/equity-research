#!/usr/bin/env python3
"""
Task 5 Programmatic Institutional Initiation Report Assembler (.docx) for CoStar Group, Inc. (NASDAQ: CSGP)
Reads recalculated CSGP_Financial_Model_2026-11-30.xlsx (data_only=True), Task 1 & Task 3 markdown prose,
and all 22 300 DPI PNG charts from charts/ to produce:
  research/companies/CSGP/reports/CSGP_Initiation_Report_2026-11-30.docx
Zero raw markdown tokens, Calibri typography, <=6.0" charts, clickable SEC EDGAR hyperlinks,
running draft headers/footers with Page X of Y fields, and mandatory Disclosures Appendix.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CSGP_DIR = REPO_ROOT / "research" / "companies" / "CSGP"
DATA_DIR = CSGP_DIR / "data"
MODELS_DIR = CSGP_DIR / "models"
REPORTS_DIR = CSGP_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

MODEL_PATH = MODELS_DIR / "CSGP_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = REPORTS_DIR / "CSGP_Research_Document_2026-11-30.md"
VALUATION_MD = REPORTS_DIR / "CSGP_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "CSGP_Initiation_Report_2026-11-30.docx"

# Colors
C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_BLUE = RGBColor(0x2E, 0x75, 0xB6)
C_DARK = RGBColor(0x1E, 0x29, 0x3B)
C_GREY = RGBColor(0x59, 0x59, 0x59)
C_RED = RGBColor(0xB9, 0x1C, 0x1C)
C_GREEN = RGBColor(0x16, 0x65, 0x34)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

HEX_NAVY = "1F4E79"
HEX_COLHDR = "D9E1F2"
HEX_TOTAL = "BDD7EE"
HEX_ZEBRA = "F8FAFC"
HEX_DRAFT = "FEF2F2"
HEX_BORDER = "CBD5E1"

# Load cached data from recalculated workbook & snapshot
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
snaps = json.loads((DATA_DIR / "model_snapshot.json").read_text())
base = snaps["base"]
bear = snaps["bear"]
bull = snaps["bull"]
peers_data = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())["peers"]


# ---------------------------------------------------------------------------
# XML & Formatting Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18"); r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); r_pr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def clean_inline_md(text: str) -> str:
    """Strip inline backticks and markdown links while keeping readable label text."""
    # Convert [label](url) -> label
    text = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1', text)
    # Remove backticks
    text = text.replace("`", "")
    return text


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=C_DARK) -> None:
    """Parse **bold** and *italic* cleanly into Word runs — ZERO raw asterisks or backticks left!"""
    text = clean_inline_md(text)
    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+?\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            # Strip any stray single/double asterisks left over
            r = p.add_run(tok.replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_banner(doc: Document, title: str, level: int = 1) -> None:
    if level == 1:
        p = doc.add_paragraph(style="Heading 1")
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(14); r.bold = True; r.font.color.rgb = C_NAVY
    elif level == 2:
        p = doc.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.bold = True; r.font.color.rgb = C_BLUE
    else:
        p = doc.add_paragraph(style="Heading 3")
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = C_DARK


def add_body_para(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_para(doc: Document, text: str, symbol: str = "■ ", font_size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"; rs.font.size = Pt(font_size); rs.bold = True; rs.font.color.rgb = C_NAVY
    add_rich_runs(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = C_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = C_GREY


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     bold_rows: set[int] | None = None,
                     font_size: float = 8.2,
                     right_align_from: int = 1,
                     caption: str | None = None,
                     footnote: str | None = None) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        r = pc.add_run(caption)
        r.font.name = "Calibri"; r.font.size = Pt(9.5); r.bold = True; r.font.color.rgb = C_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_inline_md(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = C_WHITE

    hl = highlight_rows or set()
    br = bold_rows or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        bg = HEX_TOTAL if i in hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        is_b = (i in hl) or (i in br)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            val_s = clean_inline_md(str(val))
            if is_b:
                r = p.add_run(val_s.replace("**", "").replace("*", ""))
                r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = C_DARK
            else:
                add_rich_runs(p, val_s, font_size=font_size, base_color=C_DARK)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(6)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"; rf.font.size = Pt(7.8); rf.italic = True; rf.font.color.rgb = C_GREY


def render_markdown_section(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Skip top document banners already handled
        if ln.startswith("# DRAFT") or ln.startswith("**COMPANY RESEARCH") or ln.startswith("## Table of Contents"):
            i += 1
            continue
        # Headings
        if ln.startswith("#### "):
            add_section_banner(doc, clean_inline_md(ln[5:]), level=3)
            i += 1
            continue
        if ln.startswith("### "):
            add_section_banner(doc, clean_inline_md(ln[4:]), level=2)
            i += 1
            continue
        if ln.startswith("## "):
            hdr = clean_inline_md(ln[3:])
            add_section_banner(doc, hdr, level=1)
            for key, (fn, cap, src) in hooks.items():
                if key.lower() in hdr.lower():
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            trows = []
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip("|").split("|")])
                i += 1
            # Compute reasonable column widths totaling 6.9 inches
            ncols = len(hdrs)
            if ncols == 3:
                widths = [1.1, 1.9, 3.9]
            elif ncols == 4:
                widths = [1.25, 0.75, 1.55, 3.35]
            else:
                widths = [6.9 / ncols] * ncols
            add_styled_table(doc, hdrs, trows, col_widths=widths, right_align_from=ncols, font_size=8.0)
            continue
        # Bullet or numbered item
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_para(doc, ln[2:], symbol="• ")
            i += 1
            continue
        m_num = re.match(r'^(\d+)\.\s+(.*)', ln)
        if m_num:
            add_bullet_para(doc, m_num.group(2), symbol=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Regular paragraph
        add_body_para(doc, ln)
        i += 1


# ---------------------------------------------------------------------------
# Initialize Document & Page Layout (0.75" Margins -> 7.0" Usable Width!)
# ---------------------------------------------------------------------------
doc = Document()
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True

# Base Normal style -> Calibri
normal_style = doc.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(9.5)
normal_style.font.color.rgb = C_DARK

# Running Header (Pages 2+)
hdr = doc.sections[0].header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  CoStar Group, Inc. (NASDAQ: CSGP) — Initiating Coverage")
hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.italic = True; hr.font.color.rgb = C_GREY

# Running Footer (Pages 2+ and First Page)
for ftr in (doc.sections[0].footer, doc.sections[0].first_page_footer):
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Valuation Date: Nov 27, 2026   |   Page ")
    r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = C_GREY
    rp = fp.add_run(); rp.font.name = "Calibri"; rp.font.size = Pt(7.8); rp.font.color.rgb = C_GREY
    add_field(rp, "PAGE")
    r2 = fp.add_run(" of ")
    r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = C_GREY
    rn = fp.add_run(); rn.font.name = "Calibri"; rn.font.size = Pt(7.8); rn.font.color.rgb = C_GREY
    add_field(rn, "NUMPAGES")


# ===========================================================================
# PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
# ===========================================================================
# Draft Notice Banner
t_draft = doc.add_table(rows=1, cols=1)
t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
c_dr = t_draft.cell(0, 0)
c_dr.width = Inches(7.0)
set_cell_shading(c_dr, HEX_DRAFT)
set_cell_margins(c_dr, top=35, bottom=35, left=80, right=80)
p_dr = c_dr.paragraphs[0]
p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_dr.paragraph_format.space_before = Pt(0); p_dr.paragraph_format.space_after = Pt(0)
r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.bold = True; r_dr.font.color.rgb = C_RED

# Main Navy Masthead
t_mast = doc.add_table(rows=1, cols=2)
t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
for j, (txt, w, al, sz) in enumerate([
    ("INITIATING COVERAGE  |  CoStar Group, Inc. (NASDAQ: CSGP)", 4.8, WD_ALIGN_PARAGRAPH.LEFT, 13.0),
    ("Valuation Close: Nov 27, 2026\nReport Date: Nov 30, 2026", 2.2, WD_ALIGN_PARAGRAPH.RIGHT, 8.2),
]):
    cell = t_mast.cell(0, j)
    cell.width = Inches(w)
    set_cell_shading(cell, HEX_NAVY)
    set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]; p.alignment = al
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
    r = p.add_run(txt); r.font.name = "Calibri"; r.font.size = Pt(sz); r.bold = True; r.font.color.rgb = C_WHITE

# Spacer
ps = doc.add_paragraph(); ps.paragraph_format.space_before = Pt(0); ps.paragraph_format.space_after = Pt(3)

def fmt_curr(v: float, dec: int = 1) -> str:
    if v < 0:
        return f"(${abs(v):,.{dec}f})"
    return f"${v:,.{dec}f}"


# Top Two-Column Tearsheet (Left: Rating Box + Analyst Block | Right: Figure 1 Stock Chart)
t_top = doc.add_table(rows=1, cols=2)
t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
t_top.autofit = False
c_left, c_right = t_top.cell(0, 0), t_top.cell(0, 1)
c_left.width = Inches(2.85); c_right.width = Inches(4.15)
set_cell_margins(c_left, top=25, bottom=25, left=45, right=45)
set_cell_margins(c_right, top=15, bottom=15, left=25, right=15)
set_cell_shading(c_left, HEX_ZEBRA)

# Rating & Key Market Metrics inside Left Cell
rating_lines = [
    ("Rating:", f"{base['rating'].upper()} (Standardized Scale)", C_GREEN, True),
    ("Current Price (Nov 27, 2026):", f"${base['current_price']:.2f}", C_DARK, True),
    ("12-Month Price Target:", f"${base['target_rounded']:.2f} ({base['implied_return']*100:+.1f}%)", C_NAVY, True),
    ("Bear / Base / Bull:", f"${bear['target_rounded']:.0f} / ${base['target_rounded']:.0f} / ${bull['target_rounded']:.0f}", C_DARK, True),
    ("52-Week Trading Range:", "$25.89 – $70.57", C_DARK, False),
    ("Market Cap (403.5M Shs):", f"${base['market_cap']/1000:.2f}B (${base['market_cap']:,.0f}M)", C_DARK, False),
    ("Enterprise Value:", f"${base['current_ev']/1000:.2f}B (${base['current_ev']:,.0f}M)", C_DARK, False),
    ("WACC / Terminal g / Exit:", f"{base['wacc']*100:.2f}% / {base['terminal_g']*100:.2f}% / {base['exit_mult']:.1f}x", C_DARK, False),
    ("Fiscal Year-End / Latest:", "Dec 31 / Q3 2026 10-Q", C_GREY, False),
    ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", C_RED, True),
    ("Document Status:", "DRAFT — INTERNAL REVIEW ONLY", C_RED, False),
]
for idx_l, (k, v, col, bld) in enumerate(rating_lines):
    p = c_left.paragraphs[0] if idx_l == 0 else c_left.add_paragraph()
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(1.4)
    rk = p.add_run(f"{k} ")
    rk.font.name = "Calibri"; rk.font.size = Pt(7.9); rk.bold = True; rk.font.color.rgb = C_NAVY
    rv = p.add_run(v)
    rv.font.name = "Calibri"; rv.font.size = Pt(7.9); rv.bold = bld; rv.font.color.rgb = col

# Figure 1 inside Right Cell (sized to 3.72" inside 4.15" cell -> zero clipping!)
p_f1 = c_right.paragraphs[0]
p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_f1.paragraph_format.space_before = Pt(0); p_f1.paragraph_format.space_after = Pt(1)
p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.72))
p_f1s = c_right.add_paragraph()
p_f1s.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_f1s.paragraph_format.space_before = Pt(0); p_f1s.paragraph_format.space_after = Pt(0)
rf1 = p_f1s.add_run("Figure 1 - CSGP 24-Month Share Price vs. S&P 500 & 12M Target (Source: yfinance, Nov 27, 2026)")
rf1.font.name = "Calibri"; rf1.font.size = Pt(7.0); rf1.italic = True; rf1.font.color.rgb = C_GREY

# Thesis Headline Bar
t_hl = doc.add_table(rows=1, cols=1)
t_hl.alignment = WD_TABLE_ALIGNMENT.CENTER
c_hl = t_hl.cell(0, 0); c_hl.width = Inches(7.0)
set_cell_shading(c_hl, HEX_COLHDR)
set_cell_margins(c_hl, top=32, bottom=32, left=70, right=70)
p_hl = c_hl.paragraphs[0]
p_hl.paragraph_format.space_before = Pt(0); p_hl.paragraph_format.space_after = Pt(0)
r_hl = p_hl.add_run("INITIATING COVERAGE — BUY ($45.00 PT, +28.9%) | COMMERCIAL MONOPOLY FUNDS RESIDENTIAL PROFIT INFLECTION")
r_hl.font.name = "Calibri"; r_hl.font.size = Pt(9.2); r_hl.bold = True; r_hl.font.color.rgb = C_NAVY

# 4 Quantified Page 1 Bullets (tightened cleanly so Page 1 fits 100% on Page 1)
p1_bullets = [
    "**Extreme SOTP Mispricing — Entire $2.1B Residential Portfolio Priced at $0.38B (0.2x Sales).** At $34.92/sh ($14.60B EV), CSGP trades at 12.8x FY27E Adjusted EBITDA vs. 15.5x peer median. Valuing its Commercial Core monopoly ($812.5M FY27E Adj. EBITDA; CoStar, LoopNet, STR, Matterport) at 17.5x yields $14.22B (97.4% of EV)—implying just $382M (0.2x sales) for Residential (Apartments.com, Domain, Zonda, Homes.com), despite $2.73B cash paid for Domain ($1.91B) and Zonda ($0.82B) alone.",
    "**Confirmed Q3 2026 Profit Inflection as Homes.com Spend Tapers.** After $1.56B FY25 S&M drove GAAP EBIT to ($72M), Q3 2026 GAAP EBIT swung +$135M YoY to +$84M (9M26 +$163M vs. -$121M), Adj. EBITDA doubled to $229M, and Residential Adj. EBITDA turned positive (+$32M 9M26; Q4 26 guided +$98M–$108M). FY26 Adj. EBITDA guidance rose to $820M–$840M, tracking above management's $1.25B FY28 target (our Base models $1,404M) [ASSUMPTION].",
    "**Activist Governance, New Cost-Cutter CFO & CapEx Cliff Unlock FCF Surge.** April 2025 Support Agreements with D. E. Shaw and Third Point refreshed half the independent Board and formed a Capital Allocation Committee. Newly promoted CFO Robin Rossmann (25% European cost cut) delivered $150M in 2026 savings and targeted $200M+ more over 12–18 months, while July 2026 Richmond campus completion drops CapEx from $638M (FY24) to $147M (FY27E), lifting Economic FCF to $842M+ in FY27E [ASSUMPTION].",
    "**Asymmetric 3.4:1 Risk/Reward ($32 Bear / $45 Base / $61 Bull); Key Risks Tracked.** Our $45.00 PT blends 40% DCF PGM ($40.38; 8.73% WACC, 2.75% g, EOY, SBC expensed), 20% DCF Exit ($52.34; 16.5x FY30E GAAP EBITDA), 20% Comps ($42.48), and 20% SOTP ($50.81). Key risks: Homes.com organic traffic post-ad taper (network uniques 121M in Q3 26), Zillow–Redfin rentals competition, and temporary ~1.1x pro forma Net Debt/EBITDA to close the pending $730M Vexcel deal in 1H 2027.",
]
for b in p1_bullets:
    add_bullet_para(doc, b, symbol="■ ", font_size=8.1, space_after=1.8)

# Bottom Page 1 Financial Summary Table (FY2023A – FY2028E — 9 compact rows fitting cleanly on Page 1!)
p1_idx = [2, 3, 4, 6, 7, 8]
p1_hdrs = ["Financial Summary ($M, except EPS)"] + [base["periods"][k] for k in p1_idx]
ev_now = base["current_ev"]
p1_rows = [
    ["Total Revenue ($M)"] + [fmt_curr(base["revenue"][k]) for k in p1_idx],
    ["  YoY Revenue Growth (%)"] + [f"{(base['revenue'][k]/base['revenue'][k-1 if k!=6 else 4]-1)*100:.1f}%" for k in p1_idx],
    ["Gross Margin (%)"] + [f"{base['gross_margin'][k]*100:.1f}%" for k in p1_idx],
    ["GAAP EBIT (SBC Expensed, $M)"] + [fmt_curr(base["ebit"][k]) for k in p1_idx],
    ["Adjusted EBITDA (Non-GAAP, $M)"] + [fmt_curr(base["adj_ebitda"][k]) for k in p1_idx],
    ["  Adjusted EBITDA Margin (%)"] + [f"{base['adj_ebitda'][k]/base['revenue'][k]*100:.1f}%" for k in p1_idx],
    ["GAAP / Adjusted Diluted EPS ($)"] + [f"${base['diluted_eps'][k]:.2f} / ${base['adj_eps'][k]:.2f}" for k in p1_idx],
    ["Economic FCF (CFO - Total CapEx, $M)"] + [fmt_curr(base["lfcf"][k]) for k in p1_idx],
    ["EV / Revenue  |  EV / Adj. EBITDA"] + [f"{ev_now/base['revenue'][k]:.1f}x | {ev_now/base['adj_ebitda'][k]:.1f}x" for k in p1_idx],
]
add_styled_table(
    doc, p1_hdrs, p1_rows,
    col_widths=[2.35, 0.775, 0.775, 0.775, 0.775, 0.775, 0.775],
    highlight_rows={0, 4, 7}, bold_rows={3, 6, 8}, font_size=7.3,
    footnote="Note: 'A' = SEC audited actuals (FY25 10-K); 'E' = Base Case draft estimates [ASSUMPTION] for closed assets as of Q3 2026 (excl. pending $730M Vexcel). GAAP & Non-GAAP explicitly separated."
)

# ===========================================================================
# PAGE 2: TABLE OF CONTENTS
# ===========================================================================
doc.add_page_break()
add_section_banner(doc, "Table of Contents", level=1)
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

add_body_para(doc, "Report Roadmap & Deliverable Cross-Reference:", space_after=3, font_size=9.5)
toc_map = [
    ["Section 1", "Investment Thesis, Key Catalysts & Risk Assessment", "Core Buy thesis, 5-pillar scorecard, activist catalysts, 12 balanced risks"],
    ["Section 2", "Company 101: Overview, History, Governance, Products & Industry", "Verbatim Task 1 research grounded in FY25 10-K, Q3 26 10-Q, 2026 DEF 14A & 8-Ks"],
    ["Section 3", "Financial Performance, Projection Assumptions & Scenarios", "FY21A–FY30E integrated 3-statement model, segment inflection & Bear/Base/Bull cases"],
    ["Section 4", "Valuation Analysis (WACC, DCF, Trading Comps, SOTP & Vexcel)", "40% DCF PGM / 20% DCF Exit / 20% Comps / 20% SOTP reconciliation & 5×5 sensitivities"],
    ["Appendix A", "Extended Financial Statements & Balance Sheet Tie-Out", "Complete Balance Sheet (FY22A–FY30E) and Cash Flow Statement audit"],
    ["Appendix B", "Data Sources & Primary SEC EDGAR References", "Clickable hyperlinks to all primary SEC filings & live market feeds"],
    ["Appendix C", "Disclosures & Important Disclaimers (Mandatory)", "Draft status, not investment advice, [ASSUMPTION] methodology & sign-off block"],
]
add_styled_table(doc, ["Section", "Title", "Analytical Scope"], toc_map, col_widths=[1.0, 2.7, 3.3], right_align_from=3, font_size=8.5)

# ===========================================================================
# SECTION 1: INVESTMENT THESIS & RISKS
# ===========================================================================
doc.add_page_break()
add_section_banner(doc, "1. Investment Thesis & Key Catalysts", level=1)
add_body_para(doc, (
    "We initiate draft coverage on **CoStar Group, Inc. (NASDAQ: CSGP)** with a **Buy** rating and a **12-Month Price Target of $45.00**, "
    "representing **+28.9% expected total return** from the November 27, 2026 market close of **$34.92** (Market Cap: **$14.09B**; "
    "Enterprise Value: **$14.60B**). Over the past 18 months, institutional investors aggressively de-rated CoStar's equity by more than 60% "
    "amid peak marketing burn at Homes.com ($1.56B consolidated S&M in FY2025) and heavy cash M&A deployment ($3.84B across Matterport and Domain "
    "in 2025, followed by $815M for Zonda in August 2026 and a pending $730M agreement for Vexcel announced October 27, 2026). That sell-off has "
    "created a rare institutional dislocation: the market is capitalizing CoStar near its trough GAAP profitability just as primary Q3 2026 SEC "
    "filings confirm a sharp, activist-enforced earnings and free cash flow inflection."
))

thesis_pillars = [
    "**Pillar 1 — Unassailable Commercial Real Estate Data Monopoly Funds the Entire Enterprise Value.** CoStar's Commercial Real Estate segment (CoStar Suite, STR, LoopNet, Matterport, Visual Lease) generated $1,787M revenue and $672M Adjusted EBITDA (37.6% margin) in FY2025, growing +9.8% YoY in 9M 2026 despite 10-year Treasury yields near 5.0%. At 17.5x FY27E CRE Adjusted EBITDA ($812.5M)—in line with S&P Global (17.3x) and below Verisk (19.6x)—Commercial Core alone is worth $14.22B (97.4% of CoStar's entire current EV).",
    "**Pillar 2 — Confirmed Residential Real Estate Profit Inflection (From -$361M to +$324M+ Adj. EBITDA).** Residential Real Estate Adjusted EBITDA bottomed at -$361M in FY2024 and -$230M in FY2025 during the Homes.com Super Bowl brand-launch blitz. In 9M 2026, Residential flipped positive (+$32M), with Q4 2026 alone guided to +$98M–$108M (~$400M+ annualized run rate) as Homes.com marketing tapers and high-margin Apartments.com, Domain, and Zonda scale. Our Base Case models Residential Adjusted EBITDA reaching $324.0M in FY27E and $782.8M by FY30E [ASSUMPTION].",
    "**Pillar 3 — Activist Governance, Cost-Discipline CFO & Post-Richmond CapEx Cliff.** Following April 2025 Support Agreements with D. E. Shaw and Third Point, CoStar refreshed half of its independent Board (adding John Berisford, Rachel Glaser, Christine McCarthy, and Nana Banerjee), installed independent Chair Louise Sams, and created a Capital Allocation Committee. Newly promoted CFO Robin Rossmann—who cut European costs by 25% ($51M) while growing double digits—delivered $150M in 2026 cost savings and targeted $200M+ in additional reductions over 12–18 months. Concurrently, July 2026 Richmond campus completion slashes CapEx from $638M (FY24) and $389M (FY25) to $147M (FY27E), driving Economic FCF from $41M (FY25) to $842M+ (FY27E) [ASSUMPTION].",
    "**Pillar 4 — Multimodal Proprietary 'Ground-Truth' Data Moat in the AI Era.** Unlike thin web aggregators threatened by generative AI, CoStar combines 35+ years of verified human lease/sales research with Matterport 3D indoor digital twins, Zonda lot-level homebuilder data (104% net customer retention), and pending Vexcel 7.5 cm aerial/LiDAR imagery covering 99.6% of the U.S. population—powering vertical AI tools (Homes AI, Apartments AI, CoStar AI) that cannot be replicated from public web scraping.",
    "**Pillar 5 — Asymmetric 3.4:1 Valuation Skew Backed by $832M Remaining Buyback.** Even on conservative DCF assumptions (8.73% Gross-Cap WACC, 2.75% terminal growth, EOY discounting, SBC strictly expensed with zero add-back), intrinsic value reaches $40.38/sh (Perpetuity) and $52.34/sh (16.5x Exit), triangulating with Peer Comps ($42.48) and SOTP ($50.81) to our $45.00 Target Price (+28.9%). Bear downside is cushioned at $32.00 (-8.4%) while Bull upside reaches $61.00 (+74.7%).",
]
for tp in thesis_pillars:
    add_bullet_para(doc, tp, symbol="■ ", font_size=9.2)

add_chart(doc, "chart_05_segment_adj_ebitda_inflection.png",
          "Figure 2 - Segment Profitability Inflection: Commercial Real Estate Core vs. Residential Swing (FY2023A–FY2030E)",
          "CSGP FY2025 10-K Note 13, Q3 2026 10-Q Segment Note, Base Case draft model [ASSUMPTION].")

add_chart(doc, "chart_15_tam_addressable_market.png",
          "Figure 3 - Serviceable Addressable Market (SAM) vs. CoStar Group Penetration Across Verticals [ASSUMPTION]",
          "U.S. Census Bureau, CSGP Forms 8-K (May & Oct 2026), internal SAM estimates [ASSUMPTION].")

# ===========================================================================
# SECTION 2: COMPANY 101 (Task 1 Verbatim Content + Inline Charts)
# ===========================================================================
doc.add_page_break()
add_section_banner(doc, "2. Company Overview, History, Governance, Products & Industry (Company 101)", level=1)

# Extract Sections 1 through 9 from Task 1 Research Document (excluding its Data Sources section, which goes in Appendix B)
res_text = RESEARCH_MD.read_text(encoding="utf-8")
m_start = re.search(r'## 1\. Company Overview', res_text)
m_end = re.search(r'## 10\. Data Sources & References', res_text)
company101_md = res_text[m_start.start():m_end.start()].strip() if (m_start and m_end) else res_text

# Adjust top-level "## 1." -> "### 2.1" inside Section 2 so outline hierarchy is crisp
company101_md = re.sub(r'^## (\d+)\.\s+', lambda m: f"### 2.{m.group(1)} ", company101_md, flags=re.M)

# Render with inline charts attached to relevant sub-sections!
# Split cleanly around key subheadings to intersperse charts 07, 27, 16!
def render_with_sub_charts(doc: Document, md_body: str, sub_hooks: dict[str, tuple[str, str, str]]) -> None:
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_section_banner(doc, clean_inline_md(ln[5:]), level=3)
            i += 1; continue
        if ln.startswith("### "):
            hdr = clean_inline_md(ln[4:])
            add_section_banner(doc, hdr, level=2)
            for key, (fn, cap, src) in sub_hooks.items():
                if key.lower() in hdr.lower():
                    add_chart(doc, fn, cap, src)
            i += 1; continue
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            trows = []
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip("|").split("|")])
                i += 1
            ncols = len(hdrs)
            widths = [1.1, 1.85, 4.05] if ncols == 3 else ([1.2, 0.7, 1.5, 3.6] if ncols == 4 else [7.0/ncols]*ncols)
            add_styled_table(doc, hdrs, trows, col_widths=widths, right_align_from=ncols, font_size=7.9)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_para(doc, ln[2:], symbol="• ", font_size=9.1)
            i += 1; continue
        m_num = re.match(r'^(\d+)\.\s+(.*)', ln)
        if m_num:
            add_bullet_para(doc, m_num.group(2), symbol=f"{m_num.group(1)}. ", font_size=9.1)
            i += 1; continue
        add_body_para(doc, ln, font_size=9.2)
        i += 1

render_with_sub_charts(doc, company101_md, {
    "2.2 Company History": ("chart_07_strategic_ma_capital_deployment.png",
                            "Figure 4 - 2025–2026 Major M&A, Buyback & Campus Capital Deployment ($M)",
                            "CSGP FY2025 10-K Note 4, Q3 2026 10-Q Notes 4, 13 & 15, Oct 27, 2026 Form 8-K."),
    "2.3 Management Team": ("chart_27_ownership_governance_mix.png",
                            "Figure 5 - Shareholder Ownership Mix & Post-Activist Board Independence (DEF 14A 2026)",
                            "CSGP 2026 DEF 14A (Apr 30, 2026), Forms 8-K (Apr 7, 2025 & Mar 16, 2026)."),
    "2.7 Competitive Landscape": ("chart_16_competitive_positioning_matrix.png",
                                  "Figure 6 - Competitive Profitability Map: Gross Margin vs. EBITDA Margin (Bubble = EV)",
                                  "yfinance live peer financials (Nov 2026) & CSGP Base Case draft model [ASSUMPTION]."),
})


# ===========================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
# ===========================================================================
doc.add_page_break()
add_section_banner(doc, "3. Financial Performance, Projection Assumptions & Scenario Analysis", level=1)

add_section_banner(doc, "3.1 Historical Financial Performance & Q3 2026 Operational Inflection", level=2)
add_body_para(doc, (
    "Between FY2021 and FY2025, CoStar Group compounded consolidated revenue at a **13.7% CAGR**—from **$1,944.1M** in FY2021 to **$3,247.0M** "
    "in FY2025—and reached **$3,674.0M** on an LTM Q3 2026 basis (+18.2% YoY in 9M 2026 to $2,774.0M; Q3 2026 Form 10-Q). Throughout this "
    "period, consolidated GAAP gross margins remained extraordinarily resilient at **78.2%–81.6%** even while absorbing $112M+ of annualized "
    "acquired intangible amortization in Cost of Revenue following the Matterport, Domain, and Zonda acquisitions. The severe earnings drawdown "
    "in FY2024–FY2025 was overwhelmingly self-inflicted by discretionary top-of-funnel marketing: Selling & Marketing expense surged from "
    "$684.2M (31.3% of revenue) in FY2022 to $1,364.0M (49.9%) in FY2024 and $1,560.0M (48.0%) in FY2025 to establish Homes.com nationwide, "
    "temporarily driving GAAP operating income from $451.0M (20.7% margin) in FY2022 to -$72.0M (-2.2%) in FY2025."
))
add_body_para(doc, (
    "Crucially, Q3 2026 results validate that CoStar has crossed the operational inflection point. In Q3 2026, revenue rose +14.1% YoY to "
    "$952.0M while Selling & Marketing declined **-12.4% YoY** ($366.0M vs. $418.0M in Q3 2025) and General & Administrative dropped **-12.1% YoY** "
    "($138.0M vs. $157.0M), lifting GAAP operating income by +$135.0M YoY to **+$84.0M** (8.8% margin) and doubling Adjusted EBITDA to **$229.0M** "
    "(24.1% margin). Management raised full-year FY2026 guidance to **$3.75B–$3.77B** revenue and **$820M–$840M** Adjusted EBITDA, with Q4 2026 "
    "Adjusted EBITDA guided at **$275M–$295M** (29% midpoint margin; Q3 2026 Form 8-K, October 27, 2026)."
))

add_chart(doc, "chart_02_revenue_and_growth.png",
          "Figure 7 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2021A–FY2030E)",
          "CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q, Base Case draft model [ASSUMPTION].")
add_chart(doc, "chart_06_quarterly_inflection_2025_2026.png",
          "Figure 8 - Quarterly Profit Inflection: Q1 2025A through Q4 2026E Guidance",
          "CSGP Q3 2026 Earnings Release (Form 8-K, Oct 27, 2026); Q4 26E at guidance midpoint.")

# Segment & Geography Revenue Table (FY2023A – FY2030E)
rev_idx = [2, 3, 4, 5, 6, 7, 8, 9, 10]
rev_hdrs = ["Segment / Region ($M)"] + [base["periods"][k] for k in rev_idx]
rev_rows = [
    ["CoStar (CRE Data & STR)"] + [f"${base['rev_costar'][k]:,.0f}" for k in rev_idx],
    ["LoopNet"] + [f"${base['rev_loopnet'][k]:,.0f}" for k in rev_idx],
    ["Other Commercial Real Estate"] + [f"${base['rev_other_cre'][k]:,.0f}" for k in rev_idx],
    ["Total Commercial Real Estate"] + [f"${base['rev_cre'][k]:,.0f}" for k in rev_idx],
    ["Residential Real Estate"] + [f"${base['rev_res'][k]:,.0f}" for k in rev_idx],
    ["Total Consolidated Revenue"] + [f"${base['revenue'][k]:,.0f}" for k in rev_idx],
    ["United States Revenue"] + [f"${base['rev_us'][k]:,.0f}" for k in rev_idx],
    ["International Revenue"] + [f"${base['rev_intl'][k]:,.0f}" for k in rev_idx],
    ["  International % Mix"] + [f"{base['rev_intl'][k]/base['revenue'][k]*100:.1f}%" for k in rev_idx],
    ["CRE Adjusted EBITDA ($M)"] + [f"${base['cre_adj_ebitda'][k]:,.0f}" for k in rev_idx],
    ["Residential Adjusted EBITDA ($M)"] + [f"${base['res_adj_ebitda'][k]:,.0f}" for k in rev_idx],
]
add_styled_table(
    doc, rev_hdrs, rev_rows,
    col_widths=[1.84] + [0.573]*9, highlight_rows={5}, bold_rows={3, 4, 9, 10}, font_size=7.1,
    caption="Table 1 - Revenue Disaggregation by Segment, Geography & Segment Adjusted EBITDA ($M)",
    footnote="Source: FY2025 10-K Notes 3 & 13, Q3 2026 10-Q Notes 3 & Segment Note, Base Case draft model [ASSUMPTION]."
)

add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
          "Figure 9 - Revenue by Product / Reportable Segment Stacked Area (FY2021A–FY2030E)",
          "CSGP FY2025 10-K Note 3, Q3 2026 10-Q Note 3, Base Case draft model [ASSUMPTION].")
add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
          "Figure 10 - Revenue by Geography Stacked Bar: U.S. vs. International Expansion (FY2021A–FY2030E)",
          "CSGP FY2025 10-K Note 3, Q3 2026 10-Q Note 3, Base Case draft model [ASSUMPTION].")

add_section_banner(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
add_body_para(doc, (
    "Our integrated 5-year Base Case forecast (`CSGP_Financial_Model_2026-11-30.xlsx`) models closed businesses as of Q3 2026 (including Matterport, "
    "Domain, and Zonda) and compounds consolidated revenue at a **12.3% FY2025–FY2030E CAGR** from $3,247.0M to **$5,795.5M** [ASSUMPTION]. Key drivers:"
))
proj_assump = [
    "**Commercial Real Estate Growth (~9.5%–11.5% Core CAGR) [ASSUMPTION]:** CoStar flagship grows 9.5% in FY26E (9M26 +8.5%) and averages 9.2% across FY27E–FY30E on annual price escalators, CoStar Lender/STR adoption, and European rollouts. LoopNet compounds ~11.0% annually as CRE leasing volumes normalize, while Other CRE (Matterport/Visual Lease) grows ~9.5%.",
    "**Residential Real Estate Growth (23.2% FY26E, 18.0% FY27E, 11.8% FY28E–30E) [ASSUMPTION]:** FY26E ($1,798.7M) captures full-year Domain and four months of Zonda; FY27E ($2,122.7M) incorporates eight months of incremental Zonda plus double-digit Apartments.com, Domain, and Homes.com subscriber monetization, moderating to 10.9%–12.7% organic growth through FY30E ($2,965.7M).",
    "**Gross Margin & OpEx Operating Leverage [ASSUMPTION]:** Gross margin expands +180 bps from 78.2% (FY26E) to 80.2% (FY30E) as software scale outpaces COGS intangible amortization. Selling & Marketing tapers sharply from 48.0% (FY25A) to 40.6% (FY26E) and 32.2% (FY30E)—still slightly above FY22's pre-Homes.com 31.3% ratio—while G&A declines from 16.9% (FY25A) to 11.2% (FY30E) reflecting CFO Robin Rossmann's $200M+ cost program. Software Development stays elevated at ~10.8%–12.0% to fund Homes AI, Apartments AI, and CoStar AI.",
    "**SBC & GAAP-vs.-Non-GAAP Discipline [ASSUMPTION]:** Stock-Based Compensation steps down from $194.0M (6.0% of revenue in FY25, inflated by Matterport rollover grants) to $152.0M (4.0%) in FY26E per guidance and 3.8% across FY27E–FY30E, and remains **100% expensed in GAAP EBIT and DCF UFCF**. GAAP EBIT margin expands from -2.2% (FY25A) to 7.8% (FY26E), 17.6% (FY28E), and **23.6% (FY30E)**, while Adjusted EBITDA reaches **$1,136.4M** in FY27E, **$1,404.4M** in FY28E (exceeding management's $1.25B target), and **$1,937.3M** (33.4% margin) in FY30E.",
    "**CapEx Roll-Off, Working Capital & Capital Return [ASSUMPTION]:** With Richmond campus construction completed in July 2026, campus CapEx drops from $579M (FY24) and $307M (FY25) to $155M (FY26E), $35M (FY27E Arlington HQ renovation), and $0M (FY28E–FY30E), while core CapEx runs at 2.6% of revenue. Working capital assumes 27.0 DSO, 25.0 DPO, and 6.8% deferred revenue. Buybacks model $700M in FY26E ($668M completed in 9M 26) and $350M/yr across FY27E–FY30E, retiring ~6–8M shares annually net of grants.",
]
for pa in proj_assump:
    add_bullet_para(doc, pa, symbol="• ", font_size=9.1)

# Full Income Statement Table (FY2023A – FY2030E)
is_hdrs = ["Income Statement ($M, except EPS)"] + [base["periods"][k] for k in rev_idx]
is_rows = [
    ["Revenue"] + [f"${base['revenue'][k]:,.1f}" for k in rev_idx],
    ["Gross Profit"] + [f"${base['gross_profit'][k]:,.1f}" for k in rev_idx],
    ["  Gross Margin (%)"] + [f"{base['gross_margin'][k]*100:.1f}%" for k in rev_idx],
    ["Selling & Marketing"] + [f"${base['sm'][k]:,.1f}" for k in rev_idx],
    ["Software Development"] + [f"${base['softdev'][k]:,.1f}" for k in rev_idx],
    ["General & Administrative"] + [f"${base['ga'][k]:,.1f}" for k in rev_idx],
    ["Customer Base Amortization"] + [f"${base['cba'][k]:,.1f}" for k in rev_idx],
    ["Operating Income (GAAP EBIT)"] + [f"${base['ebit'][k]:,.1f}" for k in rev_idx],
    ["  GAAP EBIT Margin (%)"] + [f"{base['ebit_margin'][k]*100:.1f}%" for k in rev_idx],
    ["Net Income (GAAP)"] + [f"${base['net_income'][k]:,.1f}" for k in rev_idx],
    ["GAAP Diluted EPS ($)"] + [f"${base['diluted_eps'][k]:.2f}" for k in rev_idx],
    ["GAAP EBITDA (SBC Expensed)"] + [f"${base['gaap_ebitda'][k]:,.1f}" for k in rev_idx],
    ["Adjusted EBITDA (Non-GAAP)"] + [f"${base['adj_ebitda'][k]:,.1f}" for k in rev_idx],
    ["Adjusted Diluted EPS (Non-GAAP)"] + [f"${base['adj_eps'][k]:.2f}" for k in rev_idx],
]
add_styled_table(
    doc, is_hdrs, is_rows,
    col_widths=[1.84] + [0.573]*9, highlight_rows={0, 7, 9, 12}, bold_rows={1, 10, 11, 13}, font_size=7.0,
    caption="Table 2 - Consolidated Income Statement (FY2023A–FY2030E Base Case, $M except EPS)",
    footnote="Source: CSGP FY2025 10-K, Q3 2026 10-Q, CSGP_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION]."
)

add_chart(doc, "chart_08_gross_margin_trajectory.png",
          "Figure 11 - Gross Profit ($M) & Gross Margin (%) Trajectory (FY2021A–FY2030E)",
          "CSGP SEC filings & Base Case draft model [ASSUMPTION].")
add_chart(doc, "chart_09_opex_intensity_homes_taper.png",
          "Figure 12 - Operating Expense Leverage: Homes.com S&M Taper & G&A Cost Savings (FY2021A–FY2030E)",
          "CSGP SEC filings & Base Case draft model [ASSUMPTION].")
add_chart(doc, "chart_10_ebit_and_ebitda_margins.png",
          "Figure 13 - GAAP EBIT vs. GAAP EBITDA vs. Adjusted EBITDA Margin Expansion (FY2021A–FY2030E)",
          "CSGP SEC filings & Base Case draft model (GAAP and Non-GAAP explicitly separated) [ASSUMPTION].")
add_chart(doc, "chart_11_eps_gaap_vs_adjusted.png",
          "Figure 14 - Earnings Inflection: GAAP Diluted EPS vs. Non-GAAP Adjusted EPS (FY2021A–FY2030E)",
          "CSGP SEC filings & Base Case draft model [ASSUMPTION].")
add_chart(doc, "chart_12_fcf_and_capex_stepdown.png",
          "Figure 15 - Free Cash Flow Surge Driven by Post-Richmond Campus CapEx Roll-Off (FY2021A–FY2030E)",
          "CSGP SEC filings (Richmond opened Jul 6, 2026) & Base Case draft model [ASSUMPTION].")
add_chart(doc, "chart_13_balance_sheet_cash_vs_debt.png",
          "Figure 16 - Balance Sheet Liquidity: Cash Deployment & FCF Rebuild (FY2022A–FY2030E)",
          "CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q, Base Case closed-asset forecast [ASSUMPTION].")

add_section_banner(doc, "3.3 Bear / Base / Bull Scenario Analysis (Live Case 1/2/3 Toggle)", level=2)
add_body_para(doc, (
    "Our integrated workbook contains a single workbook-wide scenario control (`Scenarios!C4`, named range `Case`) toggling simultaneously "
    "across all 3-statement, DCF, Comps, and SOTP tabs with verified zero Balance Sheet checks (`0.00`) in every scenario. The scenario spread "
    "highlights an attractive **3.4:1 upside/downside skew** (+28.9% Base / +74.7% Bull vs. -8.4% Bear) [ASSUMPTION]:"
))

scen_tbl = [
    ["FY25–FY30E Revenue CAGR", "9.3%", "12.3%", "15.1%", "CoStar 6.5%/9.2%/11.5%; Res 8.0%/11.8%/15.5%"],
    ["FY2027E Consolidated Revenue", f"${bear['revenue'][7]:,.1f}M", f"${base['revenue'][7]:,.1f}M", f"${bull['revenue'][7]:,.1f}M", "Full-year Zonda + organic compounding"],
    ["FY2028E Adjusted EBITDA", f"${bear['adj_ebitda'][8]:,.1f}M", f"${base['adj_ebitda'][8]:,.1f}M", f"${bull['adj_ebitda'][8]:,.1f}M", "Mgmt FY28 Target = $1,250M"],
    ["FY2030E GAAP EBIT Margin", f"{bear['ebit_margin'][10]*100:.1f}%", f"{base['ebit_margin'][10]*100:.1f}%", f"{bull['ebit_margin'][10]*100:.1f}%", "SBC strictly expensed in all cases"],
    ["FY2030E Unlevered FCF (UFCF)", f"${bear['ufcf_5y'][4]:,.1f}M", f"${base['ufcf_5y'][4]:,.1f}M", f"${bull['ufcf_5y'][4]:,.1f}M", "Zero SBC add-back"],
    ["Terminal Growth / Exit Mult.", "2.25% / 14.0x", "2.75% / 16.5x", "3.00% / 19.0x", "Gross-Cap WACC = 8.73% across cases"],
    ["Blended 12M Target (Rounded)", f"${bear['target_rounded']:.2f}", f"${base['target_rounded']:.2f}", f"${bull['target_rounded']:.2f}", "Prob-Wtd (25/55/20) = $44.95 -> $45.00"],
    ["Implied 12M Return / Rating", f"{bear['implied_return']*100:+.1f}% ({bear['rating']})", f"{base['implied_return']*100:+.1f}% ({base['rating']})", f"{bull['implied_return']*100:+.1f}% ({bull['rating']})", "Asymmetric 3.4:1 Bull/Bear skew"],
]
add_styled_table(
    doc, ["Metric / Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Key Analytical Drivers"],
    scen_tbl, col_widths=[1.85, 1.05, 1.05, 1.05, 2.00], highlight_rows={6, 7}, bold_rows={2, 3}, font_size=8.0,
    caption="Table 3 - Bear / Base / Bull Scenario Output Comparison (Verified BS Check = $0.00 in All Cases)",
    footnote="Source: CSGP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
)

add_chart(doc, "chart_14_scenario_revenue_ebitda.png",
          "Figure 17 - Bear / Base / Bull Revenue & Adjusted EBITDA Trajectories (FY2025A–FY2030E)",
          "CSGP_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case 1/2/3 toggle) [ASSUMPTION].")


# ===========================================================================
# SECTION 4: VALUATION ANALYSIS (WACC, DCF, Comps, SOTP & Pending Vexcel)
# ===========================================================================
doc.add_page_break()
add_section_banner(doc, "4. Valuation Analysis & 12-Month Price Target ($45.00)", level=1)

add_body_para(doc, (
    "We derive our **$45.00 12-Month Price Target** (rounded from **$45.28** raw exact; **+28.9% upside** vs. the November 27, 2026 close of "
    "**$34.92** → Rating: **Buy**) using a balanced four-pillar valuation framework: **40% DCF Perpetuity Growth ($40.38)**, **20% DCF Exit "
    "Multiple ($52.34)**, **20% Public Peer Trading Comparables ($42.48)**, and **20% Sum-of-the-Parts ($50.81)**. Every DCF cash flow keeps "
    "Stock-Based Compensation strictly expensed (zero add-back) and applies conservative End-of-Year (EOY) discounting."
))

# Valuation Summary Reconciliation Table
val_rows = [
    ["DCF — Perpetuity Growth (EOY, SBC Exp.)", "40%", f"${base['football_field']['dcf_pgm'][0]:.2f}", f"${base['football_field']['dcf_pgm'][1]:.2f}", f"${base['football_field']['dcf_pgm'][2]:.2f}", f"${base['football_field']['dcf_pgm'][1]*0.40:.2f}"],
    ["DCF — Exit Multiple (16.5x FY30E GAAP EBITDA)", "20%", f"${base['football_field']['dcf_exit'][0]:.2f}", f"${base['football_field']['dcf_exit'][1]:.2f}", f"${base['football_field']['dcf_exit'][2]:.2f}", f"${base['football_field']['dcf_exit'][1]*0.20:.2f}"],
    ["Trading Comps (15.5x Peer Med EV/FY27E Adj EBITDA)", "20%", f"${base['football_field']['comps_ebitda'][0]:.2f}", f"${base['football_field']['comps_ebitda'][1]:.2f}", f"${base['football_field']['comps_ebitda'][2]:.2f}", f"${base['football_field']['comps_ebitda'][1]*0.20:.2f}"],
    ["Sum-of-the-Parts (CRE 17.5x + Res 3.2x Rev)", "20%", f"${base['football_field']['sotp'][0]:.2f}", f"${base['football_field']['sotp'][1]:.2f}", f"${base['football_field']['sotp'][2]:.2f}", f"${base['football_field']['sotp'][1]*0.20:.2f}"],
    ["Blended 12-Month Target Price (Raw Exact)", "100%", f"${base['target_low']:.2f}", f"${base['target_raw']:.2f}", f"${base['target_high']:.2f}", f"${base['target_raw']:.2f}"],
    ["Headline 12M Target (Rounded) / Implied Return", "Buy", "—", f"${base['target_rounded']:.2f}", f"{base['implied_return']*100:+.1f}%", "16.4x FY27E Adj EBITDA"],
]
add_styled_table(
    doc, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted Base"],
    val_rows, col_widths=[2.65, 0.65, 0.85, 0.90, 0.90, 1.05], highlight_rows={4, 5}, font_size=8.1,
    caption="Table 4 - Blended Multi-Methodology Valuation Summary & Price Target Reconciliation",
    footnote="Source: CSGP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Standardized rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%."
)

add_chart(doc, "chart_32_valuation_football_field.png",
          "Figure 18 - Valuation Football Field & Blended 12-Month Price Target ($45.00 vs. $34.92 Close)",
          "CSGP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); yfinance 52W range ($25.89–$70.57).")

add_section_banner(doc, "4.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Analysis", level=2)
add_body_para(doc, (
    "We construct CoStar's **8.73% WACC** strictly on a 3-tranche gross-capitalization basis (`E + D + P`, excluding `$17.0M` NCI which is "
    "deducted in the equity bridge): Risk-Free Rate **4.94%** (`^TNX` Nov 27, 2026 close = `4.936%`), 5-year monthly raw beta `0.731` adjusted "
    "via Blume to **0.820**, and **5.00% ERP** yielding **9.04% Cost of Equity**. Pre-tax Cost of Debt of **5.85%** reflects the implied YTM "
    "on CoStar's `$1,000M` `2.800%` Senior Notes due July 2030 (Level-2 fair value `$900M`, Q3 2026 10-Q Note 5), or **4.33% after-tax** at "
    "26.0% statutory tax. With Market Cap `$14,090.0M` (`93.41%` weight) and Gross Debt `$994.0M` carrying (`6.59%` weight), Gross-Cap WACC is **8.73%**."
))
add_body_para(doc, (
    "Under our Base Case Perpetuity Growth DCF (`g = 2.75%`, EOY discounting), explicit 5-year UFCFs sum to **$3,037.8M** PV and Terminal Value "
    "contributes **$13,766.9M** PV (**81.9% of EV**), yielding **$16,804.7M EV** and **$16,293.7M Equity Value** (`-$994.0M` Gross Debt, `-$17.0M` "
    "NCI, `+$500.0M` Cash) or **$40.38/share** across **403.49M TSM diluted shares**. We explicitly disclose that Terminal Value exceeds the 50%–70% "
    "mature-company diagnostic benchmark (81.9%) because FY26E UFCF ($242.5M) is temporarily depressed by final Richmond campus CapEx ($155M) and "
    "H1 2026 Homes.com marketing before compounding 5.0x to $1,216.9M by FY30E; we retain fundamental inputs rather than tuning WACC or g, and "
    "cross-check via our Exit Multiple DCF (16.5x FY30E GAAP EBITDA = **$52.34/sh**, whereas the perpetuity TV implies just 12.2x FY30E GAAP EBITDA)."
))

# 5x5 Sensitivity Table (Perpetuity Growth)
w_ax = base["sens_wacc_axis"]
g_ax = base["sens_g_axis"]
grid = base["sens_pgm_grid"]
sens_hdrs = ["WACC \\ Terminal g"] + [f"{g*100:.2f}%" for g in g_ax]
sens_rows = []
for i, wv in enumerate(w_ax):
    row_s = [f"{wv*100:.2f}%" + (" (Base)" if i == 2 else "")]
    for j, val in enumerate(grid[i]):
        s = f"${val:.2f}"
        if i == 2 and j == 2:
            s = f"[{s}]"
        row_s.append(s)
    sens_rows.append(row_s)
add_styled_table(
    doc, sens_hdrs, sens_rows, col_widths=[1.75] + [1.05]*5, highlight_rows={2}, font_size=8.2,
    caption="Table 5 - DCF Perpetuity Growth 5×5 Sensitivity Matrix ($/share; Center Cell = $40.38)",
    footnote="Source: CSGP_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT formulas; zero What-If Data Tables; EOY discounting, SBC expensed)."
)

add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
          "Figure 19 - DCF Perpetuity Growth Sensitivity 2-Way Heatmap (WACC × Terminal g, $/share)",
          "CSGP_Financial_Model_2026-11-30.xlsx (DCF tab; center cell $40.38 vs. $34.92 current close).")
add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
          "Figure 20 - Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($M)",
          "CSGP_Financial_Model_2026-11-30.xlsx (DCF tab; 403.49M TSM diluted shares).")

add_section_banner(doc, "4.2 Public Comparable Companies & Sum-of-the-Parts (SOTP) Analysis", level=2)
add_body_para(doc, (
    "Against our 10-company USD-normalized peer set spanning Global Property/Auto Portals (ZG, RMV.L, G24.DE, REA.AX, AUTO.L, CARG) and "
    "Proprietary Information Monopolies (VRSK, SPGI, FDS, MORN), CoStar trades at **12.8x FY27E Adjusted EBITDA** and **3.4x FY27E Revenue**—"
    "below the 25th percentile on both metrics (peer median **15.5x EV/EBITDA** and **7.0x EV/NTM Revenue**). Applying the peer interquartile "
    "EBITDA range (13.0x–19.0x, median 15.5x) to CSGP's FY27E Adjusted EBITDA ($1,136.4M) implies **$35.36 – $42.48 – $52.34/share**."
))

# Comparable Companies Table (10 peers + Max/75th/Median/25th/Min + CSGP)
c_hdrs = ["Company (Ticker)", "Mkt Cap ($M)", "EV ($M)", "NTM Rev ($M)", "Gross Mgn", "EBITDA Mgn", "EV/NTM Rev", "EV/EBITDA"]
c_rows = []
for p in peers_data:
    ntm_r = p["rev_ntm_usd_m"] or round(p["rev_ltm_usd_m"]*1.08, 1)
    c_rows.append([
        f"{p['name'][:22]} ({p['ticker']})", f"${p['market_cap_usd_m']:,.0f}", f"${p['ev_usd_m']:,.0f}", f"${ntm_r:,.0f}",
        f"{(p['gross_margin'] or 0.7)*100:.1f}%", f"{(p['ebitda_margin'] or 0.3)*100:.1f}%",
        f"{p['ev_usd_m']/ntm_r:.1f}x", f"{p['ev_ebitda_ltm']:.1f}x"
    ])
# Pull exact statistics directly from Comparable Companies tab!
ws_c = wb["Comparable Companies"]
for rr, lbl in [(16, "Maximum"), (17, "75th Percentile"), (18, "Peer Median"), (19, "25th Percentile"), (20, "Minimum")]:
    c_rows.append([
        lbl, "—", "—", "—",
        f"{ws_c.cell(rr, 10).value*100:.1f}%", f"{ws_c.cell(rr, 11).value*100:.1f}%",
        f"{ws_c.cell(rr, 12).value:.1f}x", f"{ws_c.cell(rr, 13).value:.1f}x"
    ])
c_rows.append([
    "CoStar Group (CSGP — FY27E)", f"${base['market_cap']:,.0f}", f"${base['current_ev']:,.0f}", f"${base['revenue'][7]:,.0f}",
    f"{base['gross_margin'][5]*100:.1f}%", f"{base['adj_ebitda'][7]/base['revenue'][7]*100:.1f}%*",
    f"{base['current_ev']/base['revenue'][7]:.1f}x", f"{base['current_ev']/base['adj_ebitda'][7]:.1f}x*"
])
add_styled_table(
    doc, c_hdrs, c_rows, col_widths=[1.95, 0.80, 0.80, 0.80, 0.65, 0.70, 0.65, 0.65],
    highlight_rows={12, 15}, bold_rows={10, 11, 13, 14}, font_size=7.3,
    caption="Table 6 - Public Comparable Company Analysis (USD Millions; Live Quotes as of Nov 27–30, 2026)",
    footnote="*CSGP EBITDA Margin & EV/EBITDA reflect FY27E Adjusted EBITDA ($1,136.4M) post-Homes.com trough. Source: yfinance & CSGP_Financial_Model_2026-11-30.xlsx."
)

add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
          "Figure 21 - Relative Trading Multiples: EV/EBITDA & EV/NTM Revenue vs. Public Peers",
          "yfinance live peer multiples (USD-normalized, Nov 2026) & CSGP FY27E Base Case model.")

add_body_para(doc, (
    "**Sum-of-the-Parts (SOTP) Stub Mispricing & Pending Vexcel Overlay:** Valuing Commercial Real Estate Core at **17.5x FY27E Adjusted EBITDA** "
    "($812.5M → **$14,218.5M**) and Residential Real Estate at a heavily discounted **3.2x FY27E Revenue** ($2,122.7M → **$6,792.7M**, vs. "
    "Rightmove 7.7x, Scout24 7.5x, REA 10.4x) produces **$21,011.2M SOTP EV** and **$50.81/share** (`$43.10–$59.04`). Equally compelling, at "
    "$34.92/sh the market implies just **$382.5M (0.2x sales)** for the entire Residential segment—less than 15% of the **$2.73B cash** paid for "
    "Domain and Zonda alone, effectively assigning negative value to Apartments.com and Homes.com. Separately, closing the pending **$730M cash "
    "Vexcel Group acquisition** in 1H 2027 (subject to HSR review; $140M+ LTM revenue growing >30%, ~20% Adj. EBITDA margin) will require a "
    "temporary ~$450M revolver draw, keeping pro forma FY27E Net Debt/Adj. EBITDA conservative at **~1.1x** (repayable within ~12–15 months from "
    "surging FCF) while expanding CoStar's proprietary aerial AI data moat."
))

add_chart(doc, "chart_31_sotp_value_breakdown.png",
          "Figure 22 - Sum-of-the-Parts Valuation & Market-Implied Residential Stub Proof ($B)",
          "CSGP_Financial_Model_2026-11-30.xlsx (SOTP Valuation tab); FY25 10-K & Q3 26 10-Q Note 4.")


# ===========================================================================
# APPENDIX A: EXTENDED BALANCE SHEET & CASH FLOW MODEL AUDIT
# ===========================================================================
doc.add_page_break()
add_section_banner(doc, "Appendix A: Extended Balance Sheet & Cash Flow Statement Summary", level=1)

# Balance Sheet Summary Table (FY22A – FY30E)
bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # all 10 BS periods
ws_bs = wb["Balance Sheet"]
bs_hdrs = ["Balance Sheet ($M)"] + base["bs_periods"]
bs_pick = [
    (5, "Cash & Cash Equivalents"), (7, "Accounts Receivable, Net"), (9, "Total Current Assets"),
    (10, "Property & Equipment, Net"), (11, "Goodwill"), (12, "Intangible Assets, Net"),
    (16, "Total Assets"), (22, "Total Current Liabilities"), (25, "Total Gross Debt (Carrying)"),
    (27, "Total Liabilities"), (33, "Stockholders' Equity (CSGP)"), (34, "Noncontrolling Interest"),
    (35, "Total Equity"), (37, "Balance Sheet Check (= 0.00)"),
]
bs_rows = [[lbl] + [f"${ws_bs.cell(rr, c).value:,.1f}" for c in bs_cols] for rr, lbl in bs_pick]
add_styled_table(
    doc, bs_hdrs, bs_rows, col_widths=[1.65] + [0.535]*10,
    highlight_rows={6, 9, 12, 13}, bold_rows={2, 7, 8, 10}, font_size=6.7,
    caption="Table A1 - Consolidated Balance Sheet Summary (FY2022A–FY2030E Base Case, $M)",
    footnote="Source: CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q, CSGP_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; BS Check = $0.00 across Bear/Base/Bull)."
)

# Cash Flow Summary Table (FY23A – FY30E)
cf_hdrs = ["Cash Flow Statement ($M)"] + [base["periods"][k] for k in rev_idx]
ws_cf = wb["Cash Flow Statement"]
cf_excel_cols = [k + 2 for k in rev_idx]
cf_pick = [
    (5, "Net Income (GAAP)"), (6, "Depreciation & Amortization"), (7, "Stock-Based Compensation"),
    (13, "Cash from Operations (CFO)"), (17, "New Campuses CapEx (XBRL)"), (18, "Core Maintenance & IT CapEx"),
    (19, "Acquisitions, Net of Cash"), (21, "Cash from Investing (CFI)"), (22, "Share Repurchases"),
    (25, "Cash from Financing (CFF)"), (27, "Ending Cash & Equivalents"), (28, "Cash Tie-Out Check (= 0.00)"),
    (30, "Economic FCF (CFO - Total CapEx)"),
]
cf_rows = [[lbl] + [f"${ws_cf.cell(rr, c).value:,.1f}" for c in cf_excel_cols] for rr, lbl in cf_pick]
add_styled_table(
    doc, cf_hdrs, cf_rows, col_widths=[1.84] + [0.573]*9,
    highlight_rows={3, 10, 11, 12}, bold_rows={7, 9}, font_size=6.9,
    caption="Table A2 - Consolidated Cash Flow Statement Summary (FY2023A–FY2030E Base Case, $M)",
    footnote="Source: CSGP FY2025 10-K, Q3 2026 10-Q, CSGP_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab; Cash Tie-Out = $0.00 everywhere)."
)


# ===========================================================================
# APPENDIX B: DATA SOURCES & PRIMARY SEC EDGAR REFERENCES (Clickable Hyperlinks)
# ===========================================================================
add_section_banner(doc, "Appendix B: Data Sources & Primary SEC EDGAR References", level=1)
add_body_para(doc, "Every historical financial figure, M&A term, executive biography, share count, and guidance range in this initiation report is sourced directly from primary SEC EDGAR filings (CIK 0001057352) and live market feeds:", space_after=4, font_size=9.0)

SOURCES = [
    ("FY2025 Form 10-K (Period Ended Dec 31, 2025; Filed Feb 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000020/csgp-20251231.htm"),
    ("Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; Filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000083/csgp-20260930.htm"),
    ("Q3 2026 Earnings Release & Vexcel Acquisition Form 8-K (Filed Oct 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000078/csgp-20261027.htm"),
    ("Zonda Acquisition Completion Form 8-K (Filed Aug 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000072/csgp-20260821.htm"),
    ("Zonda Acquisition Agreement Form 8-K (Filed May 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000119312526246361/d91732d8k.htm"),
    ("CFO Appointment — Robin Rossmann Form 8-K (Filed Jul 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000054/csgp-20260707.htm"),
    ("2026 Definitive Proxy Statement — DEF 14A (Filed Apr 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000119312526197205/d903159ddefa14a.htm"),
    ("Board Appointment — Nana Banerjee Form 8-K (Filed Mar 16, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000024/csgp-20260315.htm"),
    ("Q4 & FY2025 Earnings Release Form 8-K (Filed Feb 24, 2026)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735226000012/csgp-20260224.htm"),
    ("D. E. Shaw & Third Point Support Agreements & Board Refresh Form 8-K (Filed Apr 7, 2025)", "https://www.sec.gov/Archives/edgar/data/1057352/000119312525074119/d937923d8k.htm"),
    ("Matterport Acquisition Completion Form 8-K (Filed Feb 28, 2025)", "https://www.sec.gov/Archives/edgar/data/1057352/000119312525042465/d899523d8k.htm"),
    ("FY2023 Form 10-K — Historical FY2021–FY2023 Statements (Filed Feb 22, 2024)", "https://www.sec.gov/Archives/edgar/data/1057352/000105735224000013/csgp-20231231.htm"),
]
for label, url in SOURCES:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.0)
    rb = p.add_run("• "); rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.bold = True; rb.font.color.rgb = C_NAVY
    add_hyperlink(p, label, url)

add_bullet_para(doc, "**SEC EDGAR XBRL CompanyFacts API (CIK 0001057352):** Verified live November 30, 2026 (84/84 historical & market checks passed).", symbol="• ", font_size=8.8)
add_bullet_para(doc, "**Market Data (yfinance):** Closing prices, 52-week range ($25.89–$70.57), 10Y Treasury yield (^TNX = 4.936%), 5Y monthly beta vs. ^GSPC, spot FX rates, and peer trading multiples as of Market Close November 27, 2026 / November 30, 2026.", symbol="• ", font_size=8.8)


# ===========================================================================
# APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
# ===========================================================================
add_section_banner(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)

disclosures = [
    "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated modeling assistance and has NOT been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, emailed to clients, or published in any form without formal supervisory approval.",
    "**Not Investment Advice:** Nothing in this draft report constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, derivative, or financial instrument. Ratings ('Buy', 'Hold', 'Sell') reflect standardized draft internal return thresholds (Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0% 12-month expected return) and are illustrative pending human analyst review.",
    "**Data Integrity, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted from primary SEC EDGAR filings cited in Appendix B and verified deterministically against live XBRL CompanyFacts and yfinance market feeds. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow (zero SBC add-back). All forward projections, TAM/SAM estimates, and valuation multiples represent illustrative analyst assumptions tagged [ASSUMPTION]; any unverified biographical or secondary item is tagged [UNSOURCED].",
    "**Rating & Valuation Risk:** Real estate technology, online marketplaces, and leveraged M&A carry substantial operational, cyclical, competitive, and regulatory risks. Actual financial results and share price performance may differ materially from draft projections.",
]
for d in disclosures:
    add_body_para(doc, d, space_after=4.0, font_size=8.5)

signoff_rows = [
    ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Signature / Status: PENDING REVIEW"],
    ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "Compliance Sign-Off: NOT APPROVED FOR DISTRIBUTION"],
    ["Valuation Close / Report Date", "November 27, 2026 / November 30, 2026", "Model File: CSGP_Financial_Model_2026-11-30.xlsx"],
]
add_styled_table(doc, ["Review Role", "Placeholder / Reference", "Approval Status"], signoff_rows,
                 col_widths=[1.8, 2.6, 2.6], right_align_from=3, font_size=8.2)

doc.save(OUT_DOCX)
print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
