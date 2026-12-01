#!/usr/bin/env python3
"""Programmatic Institutional Initiating Coverage Report Assembler for Becton, Dickinson & Co. (NYSE: BDX).

Assembles `research/companies/BDX/reports/BDX_Initiation_Report_2026-11-30.docx` from:
  - Task 1 prose (`BDX_Research_Document_2026-11-30.md`)
  - Task 2 & 3 audited model (`BDX_Financial_Model_2026-11-30.xlsx` & `audited_model_summary.json`)
  - Task 3 valuation analysis (`BDX_Valuation_Analysis_2026-11-30.md`)
  - Task 4 300 DPI PNG charts (`charts/chart_##_*.png`)

All images are capped <= 5.9 inches wide; zero raw markdown tokens remain; clickable SEC EDGAR
hyperlinks, Word XML TOC & PAGE/NUMPAGES fields, and mandatory Disclosures Appendix included.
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
COMP_DIR = REPO_ROOT / "research/companies/BDX"
DATA_DIR = COMP_DIR / "data"
MODEL_PATH = COMP_DIR / "models/BDX_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COMP_DIR / "reports/BDX_Research_Document_2026-11-30.md"
VALUATION_MD = COMP_DIR / "reports/BDX_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/BDX_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
HIGHLIGHT_HEX = "BDD7EE"
LIGHT_GRAY_HEX = "F2F2F2"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML & Styling Helpers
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
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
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


def clean_inline_md(text: str) -> str:
    """Strip backticks and stray markdown characters while preserving clean text."""
    return text.replace("`", "").strip()


def add_rich_paragraph(doc: Document, text: str, *, style: str | None = None, font_size: float = 9.5, space_after: float = 4.5, left_indent: float = 0.0, bold_prefix: str | None = None):
    """Add a paragraph parsing inline **bold** and *italic* markdown tokens cleanly into native Word runs."""
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)

    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.bold = True
        rp.font.name = "Calibri"
        rp.font.size = Pt(font_size)
        rp.font.color.rgb = NAVY_RGB

    cleaned = clean_inline_md(text)
    # Tokenize **bold** and *italic*
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", cleaned)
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
            r = p.add_run(tok.replace("**", "").replace("__", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB
    return p


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.space_before = Pt(11 if level == 1 else (8 if level == 2 else 5))
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_inline_md(text))
    r.font.name = "Calibri"
    r.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        # Bottom border under H1
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.2)
        r.font.color.rgb = DARK_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_aligns: list[str] | None = None,
    highlight_rows: set[int] | None = None,
    subhdr_rows: set[int] | None = None,
    font_size: float = 8.2,
    source_note: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    subhdr_rows = subhdr_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(clean_inline_md(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        row_obj._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_sh = i in subhdr_rows
        bg = HIGHLIGHT_HEX if is_hl else (SUBHDR_HEX if is_sh else (LIGHT_GRAY_HEX if i % 2 == 1 else None))
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if col_aligns and j < len(col_aligns):
                al = col_aligns[j]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if al == "L" else (WD_ALIGN_PARAGRAPH.CENTER if al == "C" else WD_ALIGN_PARAGRAPH.RIGHT)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            raw_v = clean_inline_md(str(val))
            is_bold = is_hl or is_sh or (raw_v.startswith("**") and raw_v.endswith("**"))
            clean_v = raw_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {clean_inline_md(source_note)}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.color.rgb = GRAY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(3)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    p_path = CHARTS_DIR / filename
    if not p_path.is_file():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_path), width=Inches(min(width_in, 5.95)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.8)
    rs.font.color.rgb = GRAY_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse top-level ## sections from Task 1 markdown cleanly."""
    sections: dict[str, list[str]] = {}
    curr = "_HEADER"
    sections[curr] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            curr = ln[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(ln)
    return sections


def render_md_block(doc: Document, lines: list[str]) -> None:
    """Convert markdown paragraphs, ### subheadings, bullet lists, and pipe tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading(doc, ln[4:].strip(), level=3)
            i += 1
            continue
        # Pipe table detection
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < n and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            # Optional italic source line immediately following table
            src_note = None
            if i < n and lines[i].strip().startswith("*Source:"):
                src_note = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            hl = {len(t_rows) - 1} if t_rows and ("Total" in t_rows[-1][0] or "Blended" in t_rows[-1][0]) else set()
            add_styled_table(doc, hdrs, t_rows, highlight_rows=hl, font_size=7.9, source_note=src_note)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                body = ln[2:].strip()
                prefix = "•  "
            else:
                m_num = re.match(r"^(\d+\.)\s+(.*)", ln)
                prefix = m_num.group(1) + " "
                body = m_num.group(2)
            add_rich_paragraph(doc, body, font_size=9.2, space_after=3.0, left_indent=0.22, bold_prefix=prefix)
            i += 1
            continue
        # Regular paragraph
        if ln.startswith("*Source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(clean_inline_md(ln.strip("*")))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.color.rgb = GRAY_RGB
            i += 1
            continue
        add_rich_paragraph(doc, ln, font_size=9.3, space_after=4.5)
        i += 1


def main() -> None:
    s = json.loads((DATA_DIR / "audited_model_summary.json").read_text())
    peers = json.loads((DATA_DIR / "peers_2026-11-27.json").read_text())
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    t1_sections = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    doc = Document()
    # Page setup: Letter, 0.7" margins (gives 7.1" usable width -> 5.85" charts never clip!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Becton, Dickinson & Co. (NYSE: BDX) — Initiating Coverage  |  2026-11-30")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.8)
        rh.font.color.rgb = GRAY_RGB

        # Running Footer with PAGE of NUMPAGES XML fields
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.8)
        rf1.font.color.rgb = GRAY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(7.8)
        rf2.font.color.rgb = GRAY_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = GRAY_RGB
        add_field(r_np, "NUMPAGES")

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Draft Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner_tbl.cell(0, 0)
    set_cell_shading(bcell, "FCE4D6")
    set_cell_margins(bcell, top=45, bottom=45, left=80, right=80)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(9.0)
    br.font.color.rgb = RED_RGB

    # Masthead Navy Box: INITIATING COVERAGE
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast_tbl.cell(0, 0), mast_tbl.cell(0, 1)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_right, top=80, bottom=80, left=60, right=100)
    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE\n")
    r1.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE); r1.font.name = "Calibri"
    r2 = pl.add_run("Becton, Dickinson and Company (NYSE: BDX)\n")
    r2.bold = True; r2.font.size = Pt(15); r2.font.color.rgb = WHITE_RGB; r2.font.name = "Calibri"
    r3 = pl.add_run("Pure-Play MedTech Post-Waters RMT: Durable FCF Inflection Balanced by Near-Term FY27 Transition")
    r3.italic = True; r3.font.size = Pt(9.2); r3.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5); r3.font.name = "Calibri"

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {s['rating'].upper()}\n")
    rr1.bold = True; rr1.font.size = Pt(14); rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66); rr1.font.name = "Calibri"
    rr2 = pr.add_run(f"12M Target Price: ${s['target_price_rounded']:.2f}\n")
    rr2.bold = True; rr2.font.size = Pt(11.5); rr2.font.color.rgb = WHITE_RGB; rr2.font.name = "Calibri"
    rr3 = pr.add_run(f"Current Price (11/27/26): ${s['current_price']:.2f} ({s['implied_return']*100:+.1f}%)\nTotal Return (incl. 1.93% Div): {s['total_return']*100:+.1f}%")
    rr3.font.size = Pt(8.8); rr3.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5); rr3.font.name = "Calibri"

    # Compact Key Market Data & Analyst Metadata Strip
    meta_rows = [
        ["Report Date / Market Close", "2026-11-30 / 2026-11-27", "Market Cap (Diluted TSM)", f"${s['market_cap']/1000:.1f}B (${s['market_cap']:,.0f}M)"],
        ["Analyst (Review Required)", "[ANALYST NAME — REVIEW REQUIRED]", "Enterprise Value (EV)", f"${s['current_ev']/1000:.1f}B (${s['current_ev']:,.0f}M)"],
        ["Sector / Fiscal Year-End", "Medical Technology / Sep 30", "Gross Debt / Net Debt", f"${s['gross_debt']:,.0f}M / ${s['net_debt']:,.0f}M"],
        ["52-Week Price Range", f"${s['week52_low']:.2f} – ${s['week52_high']:.2f}", "Dividend / Yield (54+ Yrs)", "$4.24 / 1.93% (Dividend King)"],
        ["Fully Diluted Shares (TSM)", f"{s['diluted_shares_tsm']:.2f}M (Basic: 271.10M)", "Bear / Base / Bull Target", f"${s['scenarios']['Bear']['blended_tp']:.2f} / ${s['scenarios']['Base']['blended_tp']:.2f} / ${s['scenarios']['Bull']['blended_tp']:.2f}"],
    ]
    add_styled_table(doc, ["Coverage Profile", "Details", "Market & Valuation Metrics", "Snapshot (2026-11-27)"], meta_rows, col_aligns=["L", "L", "L", "R"], font_size=8.0)

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        ("Pure-Play MedTech Transformation Completed ('New BD'): ",
         "On February 9, 2026, BD completed the tax-free Reverse Morris Trust spin-off and merger of its former Biosciences & Diagnostic Solutions division with Waters Corp. (NYSE: WAT), delivering 39.2% of combined Waters equity to BD shareholders and $4.0B gross ($3,916M net) cash proceeds deployed $2.0B to ASR buybacks and $2.0B to debt tender offers. New BD now operates 4 focused continuing MedTech segments generating $19,457M in FY2026A revenue (+4.9% rep / +3.9% FXN; Q4 +5.6% FXN) and $2,933M in Continuing FCF (+42.5% YoY)."),
        ("Durable Mix-Shift Growth Engines vs. FY2027 Transition Trough: ",
         "High-growth platforms — Interventional ($5,573M, +5.9% FXN, 42.2% OI margin), BioPharma Systems ($2,437M, +17.0% U.S. GLP-1 prefillable syringes), and Advanced Patient Monitoring ($1,215M, +12.4% FXN) — now represent 47.4% of New BD revenue. However, management's FY2027 guidance (Nov 5, 2026) calls for low single-digit revenue growth and $13.10–$13.30 Adjusted EPS (+3.1%–4.7%) amid China VoBP, residual tariffs, April 2026 El Paso FDA Warning Letter remediation (ChloraPrep), and $3.0B U.S. reshoring CapEx."),
        ("Deleveraging & Mechanical GAAP Earnings Inflection: ",
         "Gross debt dropped $2.84B in FY26A to $16,345M (2.81x Net Debt / Adj. EBITDA), tracking to 2.55x in FY27E and <1.0x by FY31E alongside $900M/yr buybacks and BD's 54-year Dividend King payout. Note 13 acquisition intangible amortization rolls down from $1,487M (FY26A) to $959M (FY31E), combining with BD Excellence lean productivity to lift GAAP EBIT margin from 11.6% to 21.4% and Adj. EBIT margin from 24.6% to 26.4%."),
        ("Initiate at Hold with $246.00 Target (+12.1% Upside / +14.1% Total Return): ",
         "Our blended 50% DCF Perpetuity Growth ($263.46; WACC 7.39%, g 2.50%) / 25% DCF Exit Multiple ($245.08; 13.5x FY31E GAAP EBITDA) / 25% Large-Cap MedTech Comps ($212.78 across 9 live peers) yields $246.19 ($246.00 rounded; PWV $242.84). After a +57.5% rally off 52-week lows ($139.29) to $219.36 (16.9x our $12.98 FY27E Adj. EPS vs. 15.4x peer median), risk-reward is balanced heading into the December 10, 2026 NYSE Investor Day."),
    ]
    for pref, body in p1_bullets:
        add_rich_paragraph(doc, body, font_size=8.6, space_after=3.0, left_indent=0.12, bold_prefix="■  " + pref)

    # Figure 1 Stock Chart on Page 1 (compact 4.9" width so Page 1 fits cleanly)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — BDX 24-Month Share Price Performance vs. S&P 500 (Through Nov 27, 2026)", "yfinance (2024-11-27 to 2026-11-27); Analyst Target Price [ASSUMPTION].", width_in=4.95)

    # Page 1 Financial Summary Table (FY2024A–FY2028E)
    ser = s["series"]
    p1_fin_rows = [
        ["Continuing Revenue ($M)"] + [f"${ser['revenue'][i]:,.0f}" for i in range(5)],
        ["  YoY Revenue Growth (%)"] + ["—"] + [f"{(ser['revenue'][i]/ser['revenue'][i-1]-1)*100:+.1f}%" for i in range(1, 5)],
        ["Adjusted Gross Margin (%)"] + [f"{ser['adj_gm'][i]*100:.1f}%" for i in range(5)],
        ["GAAP Operating Income ($M)"] + [f"${ser['gaap_ebit'][i]:,.0f}" for i in range(5)],
        ["Adjusted Operating Income ($M)*"] + [f"${ser['adj_ebit'][i]:,.0f}" for i in range(5)],
        ["Adjusted EBITDA ($M)*"] + [f"${ser['adj_ebitda'][i]:,.0f}" for i in range(5)],
        ["GAAP Cont. Diluted EPS ($)"] + [f"${ser['eps_cont'][i]:.2f}" for i in range(5)],
        ["Adjusted Diluted EPS ($)*"] + [f"${ser['adj_eps'][i]:.2f}" for i in range(5)],
        ["Continuing Free Cash Flow ($M)"] + [f"${ser['fcf'][i]:,.0f}" for i in range(5)],
        ["Net Debt / Adj. EBITDA (x)"] + [f"{ser['net_debt_ebitda'][i]:.2f}x" for i in range(5)],
    ]
    add_styled_table(
        doc,
        ["Financial Summary (New BD Cont. Ops)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"],
        p1_fin_rows,
        highlight_rows={0, 7, 8},
        font_size=7.8,
        source_note="BD FY2026 Form 10-K (FY24A–FY26A recast); BDX_Financial_Model_2026-11-30.xlsx [ASSUMPTION] (FY27E–FY28E). *SBC strictly expensed.",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("(Table of Contents updates automatically on LibreOffice PDF conversion / Microsoft Word field refresh.)")
    r_tn.italic = True; r_tn.font.size = Pt(8.2); r_tn.font.color.rgb = GRAY_RGB; r_tn.font.name = "Calibri"

    # Quick Report Navigation Summary Table on Page 2
    nav_rows = [
        ["Section 1", "Investment Thesis, Key Pillars & Risk Matrix", "Core Hold call ($246 PT), 4 falsifiable thesis pillars, 12-risk summary"],
        ["Section 2", "Company 101: New BD Pure-Play MedTech Deep Dive", "Overview, Waters RMT history, C-suite & Board, 4 segments, GTM, Industry, Comps & TAM"],
        ["Section 3", "Financial Analysis, Projection Assumptions & Scenarios", "FY24A–FY31E 3-statement build, Note 13 amort. roll-off, $3B reshoring CapEx, Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis, Comps & Dated Catalysts", "Gross-Cap WACC (7.39%), EOY DCF PG/EM, 5x5 sensitivities, 9 peers, Football Field, Catalysts"],
        ["Appendices", "Extended Schedules, Data Sources & Disclosures", "Appendix A (UFCF/EM Grid), Appendix B (SEC EDGAR Links), Appendix C (Draft Disclaimers)"],
    ]
    add_styled_table(doc, ["Section", "Title", "Key Analytical Scope"], nav_rows, col_aligns=["L", "L", "L"], font_size=8.4)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)

    add_heading(doc, "1.1 Core Investment Thesis — Hold ($246.00 Target Price)", level=2)
    add_rich_paragraph(
        doc,
        "We initiate coverage of Becton, Dickinson and Company (NYSE: BDX) with a Hold rating and a 12-month Price Target of $246.00 (+12.1% price appreciation; +14.1% total return including BD's $4.24 / 1.93% Dividend King payout). The February 9, 2026 Reverse Morris Trust (RMT) separation of Biosciences & Diagnostic Solutions into Waters Corporation (NYSE: WAT) accomplished a major structural upgrade: New BD is now a simpler, higher-cash-conversion pure-play MedTech franchise anchored by recurring hospital consumables, connected medication/patient monitoring platforms, GLP-1 prefillable syringes, and high-margin interventional procedures.",
    )
    add_rich_paragraph(
        doc,
        "Fundamentally, our DCF intrinsic valuation sees genuine long-term compounding value ($263.46 Perpetuity Growth at 7.39% WACC / 2.50% g; $245.08 Exit Multiple at 13.5x FY31E GAAP EBITDA) as legacy Bard/CareFusion intangible amortization rolls down ($1,487M to $959M per Note 13), one-time separation and restructuring charges taper, and Net Debt / Adjusted EBITDA falls from 2.81x (FY26A) to 2.55x (FY27E) and 0.87x (FY31E). However, following a +57.5% rally from its 52-week low ($139.29) to $219.36, BDX already trades in line with diversified MedTech peers (13.7x EV/Adj. EBITDA vs. 13.8x median; 16.9x our FY27E Adj. EPS vs. 15.4x median). With management guiding FY2027 to low single-digit revenue growth and $13.10–$13.30 Adjusted EPS while executing $3.0B in U.S. reshoring CapEx and remediating the April 2026 El Paso FDA Warning Letter, near-term risk-reward sits just below our +15.0% Buy threshold.",
    )

    thesis_rows = [
        ["1. Mix-Shift Growth Inflection", "APM (+12.4% FXN), Interventional (+5.9% FXN), and BioPharma GLP-1 (+17.0% U.S.) now comprise 47.4% of New BD, lifting base revenue CAGR to 4.3% (FY26–31E).", "Watch FY27 trough (+2.7%E) vs. China VoBP & oral GLP-1 risk"],
        ["2. BD Excellence & Amort. Roll-Off", "Adjusted GM expands +130 bps (54.9%→56.2%) while Note 13 intangible amort. drops $528M, lifting GAAP EBIT margin +977 bps (11.6%→21.4%).", "Tariffs & El Paso remediation pressure FY27E Adj. EBIT (24.3%)"],
        ["3. FCF Compounding & Deleveraging", "Continuing FCF rose +42.5% in FY26A to $2,933M and compounds to $4,776M by FY31E; Net Debt/Adj. EBITDA hits 2.55x in FY27E alongside $900M/yr buybacks.", "$3.0B U.S. reshoring CapEx lifts CapEx/Rev to 4.1%–4.5%"],
        ["4. Regulatory & Legal Normalization", "Alaris Consent Decree audits finished Jan 2026; Pyxis commitments complete; $1.4B legal accrual covers multi-year hernia settlements.", "April 2026 El Paso Warning Letter & Arizona port MDL bellwethers"],
    ]
    add_styled_table(doc, ["Investment Thesis Pillar", "Quantified Fundamental Driver", "Key Monitoring / Disconfirming Factor"], thesis_rows, col_aligns=["L", "L", "L"], font_size=8.2, source_note="BD FY2026 Form 10-K & Analyst Estimates [ASSUMPTION].")

    add_heading(doc, "1.2 Balanced Risk Assessment Overview (12 Identified Risks)", level=2)
    risk_sum_rows = [
        ["Company-Specific (High)", "FDA El Paso Warning Letter (ChloraPrep) & Alaris Consent Decree", "Withholding of Export Certificates, recalls, or up to $15M/yr Consent Decree penalties"],
        ["Company-Specific (High)", "Mass-Tort Litigation ($1.4B Reserve: Hernia, Ports, Georgia EtO)", "4,505 Arizona port MDL claims ($40M Sep 2026 verdict vs. Oct 29 defense win); 155 EtO suits"],
        ["Company-Specific (Med)", "Post-Waters RMT Stranded Overhead & $3B Reshoring Execution", "$2,483M unallocated corporate costs; plant qualification timelines (3–18+ mos)"],
        ["Industry / Market (High)", "China Volume-Based Procurement (VoBP) & Oral GLP-1 Threat", "Greater Asia +1.0% FY26A growth; medium-term oral incretin risk to injectable syringes"],
        ["Financial (Med)", "$16.3B Gross Debt, $2.9B FY27 Maturities & Tax Holidays ($387M)", "3.4% embedded coupon resetting to ~5.95% marginal USD; OECD Pillar Two ETR drift"],
        ["Macroeconomic (High)", "Tariff Volatility, Oil/Resin Inflation & 38% International FX", "Residual FY27 tariff drag despite Oct 2026 U.S. Section 232 pact; ~70 bp FY27 FX headwind"],
    ]
    add_styled_table(doc, ["Risk Category & Severity", "Primary Risk Factor", "Quantified Exposure / Filing Citation (FY2026 10-K)"], risk_sum_rows, col_aligns=["L", "L", "L"], font_size=8.1, source_note="BD FY2026 Form 10-K (Items 1A, 7 & Notes 6, 16, 17).")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "2. COMPANY 101: BUSINESS OVERVIEW, STRATEGY & INDUSTRY LANDSCAPE", level=1)

    company101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", [("chart_05_segment_growth_and_mix.png", "Figure 5 — New BD Segment Growth, Margin & Scale Matrix (FY2026A)", "BD FY2026 Form 10-K Note 8 & Item 7 MD&A.")]),
        ("2. COMPANY HISTORY & PORTFOLIO TRANSFORMATION", "2.2 Company History & Waters RMT Transformation", [("chart_06_company_milestones_timeline.png", "Figure 6 — BD Strategic Evolution: 129-Year Path to Pure-Play MedTech", "BD FY2026 Form 10-K & Q4 FY26 Form 8-K.")]),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", []),
        ("4. PRODUCTS & SERVICES", "2.4 Products & Services Across New BD's Four Segments", [
            ("chart_07_unit_revenue_breakdown.png", "Figure 7 — FY2026A Revenue & FXN Growth by Organizational Unit", "BD FY2026 Form 10-K Note 8 & MD&A."),
            ("chart_08_segment_operating_margins.png", "Figure 8 — Historical Segment Operating Margins (FY2024A–FY2026A)", "BD FY2026 Form 10-K Note 8."),
        ]),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers & Go-to-Market Strategy", []),
        ("6. INDUSTRY OVERVIEW", "2.6 Global MedTech Industry Overview", []),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Peer Benchmarking", [("chart_18_peer_margin_benchmarking.png", "Figure 18 — Large-Cap MedTech Margin Benchmarking: BDX vs. 9 Peers", "yfinance 2026-11-27 & BD FY2026 Form 10-K.")]),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Addressable Market Opportunity (TAM / SAM)", [("chart_15_tam_market_opportunity.png", "Figure 15 — New BD Addressable Market (~$90B Global SAM) vs. FY2026A Share", "BD FY2026 Form 10-K & Analyst Estimates [ASSUMPTION].")]),
        ("9. RISK ASSESSMENT", "2.9 Detailed Risk Factor Assessment", []),
    ]

    for md_key, heading_title, inline_charts in company101_map:
        add_heading(doc, heading_title, level=2)
        if md_key in t1_sections:
            render_md_block(doc, t1_sections[md_key])
        for fn, cap, src in inline_charts:
            add_chart(doc, fn, cap, src, width_in=5.8)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING", level=1)

    add_heading(doc, "3.1 Continuing Operations Perimeter & Revenue Forecast Architecture", level=2)
    add_rich_paragraph(
        doc,
        "Following the February 9, 2026 Waters RMT spin-off, all historical actuals (FY2024A–FY2026A) and 5-year forecasts (FY2027E–FY2031E) in our integrated workbook (BDX_Financial_Model_2026-11-30.xlsx) are modeled strictly on a New BD Continuing Operations basis to avoid double-counting the divested $3.3B Biosciences & Diagnostic Solutions perimeter. In FY2026A, continuing revenue grew +4.9% reported (+3.9% FXN; volume +3.6%, pricing +0.3%, FX +1.0%) to $19,457M, accelerating to +5.6% FXN in Q4 FY2026. For FY2027E, we anchor conservatively to management's November 5, 2026 low single-digit guidance (+2.7% reported to $19,982M [ASSUMPTION]) before modeling gradual top-line acceleration to 4.4%–4.9% across FY2028E–FY2031E (5-year CAGR of +4.3% to $23,987M) as BioPharma Systems (+6.3% 5Y CAGR on GLP-1/biologics), Advanced Patient Monitoring (+9.0% 5Y CAGR), and Interventional (+5.0% 5Y CAGR) increase their revenue share.",
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — New BD Continuing Operations Revenue & YoY Growth (FY2024A–FY2031E)", "BD FY2026 Form 10-K; Base Case Model [ASSUMPTION].")

    # Revenue by Segment Table extracted directly from Excel!
    ws_rev = wb["Revenue Model"]
    rev_tbl_rows = []
    for r_idx, lbl in [
        (10, "Medical Essentials (MDS + Specimen Mgmt)"),
        (18, "Connected Care (MMS/Alaris + APM)"),
        (22, "BioPharma Systems (GLP-1 / Biologics)"),
        (32, "Interventional (PI + Urology + Surgery)"),
        (37, "Total Continuing Operations Revenue"),
        (38, "  YoY Revenue Growth (%)"),
    ]:
        vals = []
        for col_l in ["B", "C", "D", "E", "F", "G", "H", "I"]:
            v = ws_rev[f"{col_l}{r_idx}"].value
            if r_idx == 38:
                vals.append("—" if v == "—" or v is None else f"{float(v)*100:+.1f}%")
            else:
                vals.append(f"${float(v):,.0f}")
        cagr_v = ws_rev[f"J{r_idx}"].value
        vals.append(f"{float(cagr_v)*100:+.1f}%" if isinstance(cagr_v, (int, float)) else "—")
        rev_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        ["Segment Revenue ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "5Y CAGR"],
        rev_tbl_rows,
        highlight_rows={4},
        font_size=7.4,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (Revenue Model tab). FY24A Total includes -$65M Italian payback accrual & rounding.",
    )
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by New BD Segment (Stacked Area, FY2024A–FY2031E)", "BDX_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION].")

    # Geographic Revenue Table + Chart 04
    geo_tbl_rows = []
    for r_idx, lbl in [(42, "United States (incl. Puerto Rico)"), (43, "Europe"), (44, "Greater Asia (incl. China)"), (45, "Other (LatAm, META, Canada)"), (46, "Total Revenue by Geography")]:
        vals = [f"${float(ws_rev[f'{c}{r_idx}'].value):,.0f}" for c in ["B", "C", "D", "E", "F", "G", "H", "I"]]
        vals.append(f"{float(ws_rev[f'J{r_idx}'].value)*100:+.1f}%")
        geo_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        ["Geographic Revenue ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "5Y CAGR"],
        geo_tbl_rows,
        highlight_rows={4},
        font_size=7.4,
        source_note="BD FY2026 Form 10-K Note 8 & BDX_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
    )
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Stacked Bar, FY2024A–FY2031E)", "BDX_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION].")

    add_heading(doc, "3.2 Margin Structure, GAAP vs. Non-GAAP Reconciliation & Note 13 Amortization Roll-Off", level=2)
    add_rich_paragraph(
        doc,
        "A critical analytical distinction for BDX investors is the wide spread between GAAP Operating Margin (11.6% in FY2026A) and Non-GAAP Adjusted Operating Margin (24.6% in FY2026A). Unlike many peers that report amortization in SG&A, BD records acquisition intangible amortization ($1,487M in FY2026A, or 7.6% of revenue) directly inside Cost of Products Sold (10-K Note 8b). Consequently, while GAAP Gross Margin was 47.4% in FY2026A, Adjusted Gross Margin excluding purchase accounting was 54.9%. Note 13 discloses an exact declining amortization schedule ($1,458M in FY27E stepping down to $959M in FY31E), creating a mechanical +365 bps tailwind to GAAP Gross Margin alongside +130 bps of operational BD Excellence lean margin expansion (54.9% to 56.2% Adjusted GM by FY31E [ASSUMPTION]).",
    )
    add_rich_paragraph(
        doc,
        "Crucially, we separate GAAP and Non-GAAP metrics strictly and treat Stock-Based Compensation ($252M in FY26A; 1.3% of revenue) as a real operating expense in BOTH GAAP EBIT, Adjusted EBIT, and DCF UFCF. For FY2027E, our Base Case models Adjusted Gross Margin dipping modestly to 54.8% (-10 bps) and Adjusted EBIT Margin dipping to 24.3% (-35 bps) to absorb residual tariffs, the absence of FY26's $66M IEEPA tariff refund, and El Paso Warning Letter remediation, yielding FY2027E Adjusted Diluted EPS of $12.98 (conservatively $0.12 below the $13.10–$13.30 guidance range due to our 17.5% Adjusted ETR vs. 16.5% FY26A). As restructuring tapers ($806M FY26A to $160M FY31E) and BD Excellence scales, Adjusted EPS compounds at +8.2% annually to $18.85 by FY2031E.",
    )
    add_chart(doc, "chart_10_gross_margin_trajectory.png", "Figure 10 — GAAP vs. Adjusted Gross Margin & Note 13 Intangible Amortization Roll-Off", "BD FY2026 Form 10-K Note 13; Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png", "Figure 11 — Profitability Inflection: GAAP EBIT vs. Adjusted EBIT & EBITDA Margins", "BDX_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION].")

    # Full Income Statement Table extracted directly from Excel!
    ws_is = wb["Income Statement"]
    is_spec = [
        (5, "Continuing Operations Revenue", "curr"),
        (7, "Cost of Products Sold (incl. Intang. Amort.)", "curr"),
        (8, "Gross Profit (GAAP)", "curr"),
        (9, "  GAAP Gross Margin (%)", "pct"),
        (10, "Selling & Administrative Expense (incl. SBC)", "curr"),
        (12, "Research & Development Expense (incl. SBC)", "curr"),
        (14, "Integration, Restructuring & Trans. Exp.", "curr"),
        (15, "Other Operating Expense, Net", "curr"),
        (17, "Operating Income / EBIT (GAAP)", "curr"),
        (18, "  GAAP EBIT Margin (%)", "pct"),
        (19, "Interest Expense", "curr"),
        (22, "Pre-Tax Income (Continuing Ops)", "curr"),
        (23, "Income Tax Provision", "curr"),
        (25, "Net Income — Continuing Operations (GAAP)", "curr"),
        (32, "Diluted EPS — Continuing Ops (GAAP, $)", "eps"),
        (46, "Memo: Adjusted Gross Margin (%)", "pct"),
        (47, "Memo: Adjusted EBIT ($M, SBC Expensed)", "curr"),
        (48, "Memo: Adjusted EBIT Margin (%)", "pct"),
        (49, "Memo: Adjusted EBITDA ($M, SBC Expensed)", "curr"),
        (53, "Memo: Adjusted Diluted EPS — Cont. Ops ($)", "eps"),
    ]
    is_rows = []
    for r_i, lbl, kind in is_spec:
        vals = []
        for c in ["B", "C", "D", "E", "F", "G", "H", "I"]:
            v = float(ws_is[f"{c}{r_i}"].value)
            if kind == "curr":
                vals.append(f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})")
            elif kind == "pct":
                vals.append(f"{v*100:.1f}%")
            else:
                vals.append(f"${v:.2f}")
        is_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        ["Income Statement ($M, except EPS)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
        is_rows,
        highlight_rows={0, 8, 13, 19},
        subhdr_rows={2, 16, 18},
        font_size=7.3,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (Income Statement tab). SBC expensed across GAAP & Non-GAAP EBIT/EBITDA.",
    )
    add_chart(doc, "chart_13_eps_and_dividend_king.png", "Figure 13 — GAAP vs. Adjusted Diluted EPS & Dividend King Payout Trajectory", "BDX_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_heading(doc, "3.3 Cash Flow Generation, $3B U.S. Reshoring CapEx, Working Capital & Deleveraging", level=2)
    add_rich_paragraph(
        doc,
        "Cash flow quality is the defining strength of New BD. In FY2026A, Continuing Operating Cash Flow jumped +30.0% to $3,605M and Continuing Free Cash Flow surged +42.5% to $2,933M (15.1% FCF margin). Under our Base Case, we explicitly budget BD's October 2026 U.S. Government reshoring partnership ($3.0B manufacturing expansion) by stepping CapEx up from $672M (3.5% of revenue in FY26A) to 4.1%–4.5% of revenue ($859M–$986M/yr across FY27E–FY31E, totaling $4,750M over 5 years [ASSUMPTION]). Even absorbing this elevated CapEx wave and ongoing multi-year litigation payments, Continuing FCF scales to $3,242M in FY27E and $4,776M (19.9% margin) by FY31E — funding $3.85B in cumulative net debt paydown, $4.50B in share repurchases ($900M/yr), and $6.1B in growing Dividend King payouts while keeping minimum cash comfortably above $645M.",
    )
    add_chart(doc, "chart_12_free_cash_flow_conversion.png", "Figure 12 — Continuing CFO, U.S. Reshoring CapEx & Free Cash Flow Conversion", "BDX_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].")

    # Cash Flow & Balance Sheet Highlights Table extracted from Excel
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    cfbs_spec = [
        (ws_cf, 16, "Continuing Cash from Operations (CFO)", "curr"),
        (ws_cf, 19, "Capital Expenditures (incl. $3B U.S. Reshoring)", "curr"),
        (ws_cf, 24, "Levered Free Cash Flow (CFO - CapEx)", "curr"),
        (ws_cf, 25, "  FCF Margin (% of Continuing Revenue)", "pct"),
        (ws_cf, 31, "Share Repurchases (ASR & Open Market)", "curr"),
        (ws_cf, 32, "Dividends Paid (54+ Yr Dividend King)", "curr"),
        (ws_bs, 6, "Ending Unrestricted Cash & Equivalents", "curr"),
        (ws_bs, 49, "Total Gross Debt (Current + Long-Term)", "curr"),
        (ws_bs, 50, "Net Debt (Gross Debt - Unrest. Cash & ST Inv.)", "curr"),
        (ws_bs, 52, "Net Debt / Adjusted EBITDA (Target ~2.5x)", "mult"),
        (ws_bs, 44, "Total Shareholders' Equity", "curr"),
        (ws_bs, 46, "Balance Sheet Balance Check (Must = $0.00)", "chk"),
    ]
    cfbs_rows = []
    for ws_src, r_i, lbl, kind in cfbs_spec:
        vals = []
        for c in ["B", "C", "D", "E", "F", "G", "H", "I"]:
            v = float(ws_src[f"{c}{r_i}"].value)
            if kind == "curr":
                vals.append(f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})")
            elif kind == "pct":
                vals.append(f"{v*100:.1f}%")
            elif kind == "mult":
                vals.append(f"{v:.2f}x")
            else:
                vals.append(f"${v:.2f}")
        cfbs_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        ["Cash Flow & Balance Sheet Highlights ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
        cfbs_rows,
        highlight_rows={2, 9, 11},
        subhdr_rows={0, 7},
        font_size=7.3,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Check = $0.00 across Bear/Base/Bull.",
    )
    add_chart(doc, "chart_25_working_capital_cycle.png", "Figure 25 — Working Capital Efficiency & Cash Conversion Cycle (FY2024A–FY2031E)", "BDX_Financial_Model_2026-11-30.xlsx (Balance Sheet tab) [ASSUMPTION].")
    add_chart(doc, "chart_26_deleveraging_and_debt_maturities.png", "Figure 26 — Post-RMT Deleveraging Trajectory & 5-Year Debt Maturity Wall (Note 16)", "BD FY2026 Form 10-K Note 16 & Base Case Model [ASSUMPTION].")

    add_heading(doc, "3.4 Bear / Base / Bull Scenario Framework (Single Case Selector)", level=2)
    add_rich_paragraph(
        doc,
        "Our workbook integrates a single workbook-wide scenario switch (Scenarios!Case = 1 Bear / 2 Base / 3 Bull) driving segment growth rates, Adjusted Gross Margin, OpEx leverage, restructuring cadence, CapEx intensity, working capital days, tax rate, and terminal valuation parameters simultaneously across all nine tabs. Every scenario maintains a strict $0.00 balance-sheet and cash tie-out check.",
    )
    sc_tbl_rows = [
        ["5-Year Continuing Revenue CAGR (FY26–31E)", f"{s['scenarios']['Bear']['rev_cagr']*100:.1f}%", f"{s['scenarios']['Base']['rev_cagr']*100:.1f}%", f"{s['scenarios']['Bull']['rev_cagr']*100:.1f}%"],
        ["FY2027E Continuing Revenue ($M)", f"${s['scenarios']['Bear']['fy27_rev']:,.0f}", f"${s['scenarios']['Base']['fy27_rev']:,.0f}", f"${s['scenarios']['Bull']['fy27_rev']:,.0f}"],
        ["FY2031E Continuing Revenue ($M)", f"${s['scenarios']['Bear']['fy31_rev']:,.0f}", f"${s['scenarios']['Base']['fy31_rev']:,.0f}", f"${s['scenarios']['Bull']['fy31_rev']:,.0f}"],
        ["FY2027E Adjusted Diluted EPS ($/sh)", f"${s['scenarios']['Bear']['fy27_adj_eps']:.2f}", f"${s['scenarios']['Base']['fy27_adj_eps']:.2f}", f"${s['scenarios']['Bull']['fy27_adj_eps']:.2f}"],
        ["FY2031E Adjusted Diluted EPS ($/sh)", f"${s['scenarios']['Bear']['fy31_adj_eps']:.2f}", f"${s['scenarios']['Base']['fy31_adj_eps']:.2f}", f"${s['scenarios']['Bull']['fy31_adj_eps']:.2f}"],
        ["FY2031E Adjusted EBIT Margin (%)", f"{s['scenarios']['Bear']['fy31_adj_ebit_m']*100:.1f}%", f"{s['scenarios']['Base']['fy31_adj_ebit_m']*100:.1f}%", f"{s['scenarios']['Bull']['fy31_adj_ebit_m']*100:.1f}%"],
        ["Terminal Growth (g) / Exit EBITDA Mult.", "2.00% / 11.5x", "2.50% / 13.5x", "3.00% / 15.0x"],
        ["Blended 12-Month Implied Value ($/sh)", f"${s['scenarios']['Bear']['blended_tp']:.2f}", f"${s['scenarios']['Base']['blended_tp']:.2f}", f"${s['scenarios']['Bull']['blended_tp']:.2f}"],
        ["Implied Return vs. $219.36 Current Price", f"{(s['scenarios']['Bear']['blended_tp']/s['current_price']-1)*100:+.1f}%", f"{(s['scenarios']['Base']['blended_tp']/s['current_price']-1)*100:+.1f}%", f"{(s['scenarios']['Bull']['blended_tp']/s['current_price']-1)*100:+.1f}%"],
    ]
    add_styled_table(
        doc,
        ["Scenario Metric (Case 1 / 2 / 3)", "Bear Case (25% Prob.)", "Base Case (55% Prob.)", "Bull Case (20% Prob.)"],
        sc_tbl_rows,
        highlight_rows={7, 8},
        font_size=8.1,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
    )
    add_chart(doc, "chart_14_scenario_revenue_ebitda.png", "Figure 14 — Bear / Base / Bull Scenario Operating Outcomes (FY2031E)", "BDX_Financial_Model_2026-11-30.xlsx (Scenarios tab) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS, COMPS & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "4. VALUATION ANALYSIS, PEER COMPS & CATALYSTS", level=1)

    add_heading(doc, "4.1 Gross-Capitalization WACC Build (7.39%) & Intrinsic DCF Valuation", level=2)
    add_rich_paragraph(
        doc,
        "We derive BDX's Cost of Capital strictly on Gross Capitalization (Market Cap $60,435M [78.71%] + Total Gross Debt $16,345M [21.29%] + Preferred $0M [0.00%] = $76,780M). Using the November 27, 2026 10-year U.S. Treasury yield (^TNX = 4.94%), a 5-year weekly Blume-adjusted beta of 0.64 (0.4564 raw regression vs. S&P 500 across n=261 weeks; closely matching the 9-peer MedTech median beta of 0.67), and a 5.00% institutional ERP yields a Cost of Equity of 8.12%. Applying a 5.95% pre-tax marginal Baa2/BBB cost of debt (Rf + 101 bps spread) and BD's 21.5% continuing effective tax rate produces a 4.67% after-tax cost of debt and a 7.39% WACC.",
    )
    add_rich_paragraph(
        doc,
        "Discounting our 5-year Base Case Unlevered Free Cash Flows ($3,591M in FY27E scaling to $4,864M in FY31E; SBC strictly expensed) using End-of-Year (t = 1..5) discounting generates $16,794M in explicit PV. Under our primary Perpetuity Growth methodology (g = 2.50%, 50% target weight), PV of Terminal Value equals $71,402M (81.0% of EV), producing an Enterprise Value of $88,195M, Equity Value of $72,583M (after deducting $15,612M Net Debt), and an implied share price of $263.46 (+20.1%) across 275.504M TSM diluted shares. Under our Exit Multiple cross-check (13.5x FY31E GAAP EBITDA of $7,018M, 25% target weight), PV of Terminal Value equals $66,338M (79.8% of EV), yielding an implied share price of $245.08 (+11.7%, implying a conservative 2.15% perpetuity growth rate). We explicitly disclose that Terminal Value exceeds the 50%–70% mature-company benchmark due to front-loaded $3.0B U.S. reshoring CapEx and durable, low-beta hospital cash flows, and intentionally refrain from tuning WACC or g.",
    )

    # DCF Sensitivity 5x5 Table extracted directly from Excel!
    w_ax = s["dcf_base"]["sens_wacc"]
    g_ax = s["dcf_base"]["sens_g"]
    pg_mat = s["dcf_base"]["sens_pg_mat"]
    sens_hdrs = ["WACC \\ Terminal g"] + [f"{g*100:.2f}%" for g in g_ax]
    sens_rows = []
    for i, wv in enumerate(w_ax):
        row_lbl = f"{wv*100:.2f}% (Base)" if i == 2 else f"{wv*100:.2f}%"
        sens_rows.append([row_lbl] + [f"${pg_mat[i][j]:.2f}" for j in range(5)])
    add_styled_table(
        doc,
        sens_hdrs,
        sens_rows,
        highlight_rows={2},
        font_size=8.2,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (DCF tab rows 65–70, live SUMPRODUCT formulas). Base center cell = $263.46.",
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth Rate)", "BDX_Financial_Model_2026-11-30.xlsx (DCF tab, live SUMPRODUCT formulas).")
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — Base Case DCF Enterprise-to-Equity Valuation Bridge Waterfall", "BDX_Financial_Model_2026-11-30.xlsx (DCF tab).")

    add_heading(doc, "4.2 Large-Cap MedTech Comparable Companies Analysis (9 Live Peers)", level=2)
    add_rich_paragraph(
        doc,
        "We benchmark New BD against nine live Large-Cap MedTech peers (MDT, ABT, SYK, BSX, BAX, ZBH, EW, GEHC, STE) using exact November 27, 2026 market closes (HOLX was verified delisted/taken private and excluded). The peer group trades at a median 13.81x EV/LTM EBITDA (25th–75th IQR: 12.74x–18.56x) and 15.38x Forward P/E (IQR: 14.48x–20.52x). Applying peer medians 50/50 to BDX's FY2027E Adjusted EBITDA ($5,635M -> $225.84/sh) and FY2027E Adjusted Diluted EPS ($12.98 -> $199.72/sh) produces a Comps Composite valuation of $212.78/share (-3.0% vs. current $219.36; IQR $195.98–$294.75).",
    )

    # Full Comparable Companies Table extracted from Excel (incl. Mandatory Max/75th/Median/25th/Min + BDX!)
    ws_cp = wb["Comparable Companies"]
    cp_rows = []
    for r_i in list(range(6, 15)) + [16, 17, 18, 19, 20, 22]:
        nm = str(ws_cp.cell(r_i, 1).value)
        tkr = str(ws_cp.cell(r_i, 2).value)
        px_v = ws_cp.cell(r_i, 3).value
        mc_v = ws_cp.cell(r_i, 4).value
        ev_v = ws_cp.cell(r_i, 7).value
        gm_v = ws_cp.cell(r_i, 9).value
        em_v = ws_cp.cell(r_i, 11).value
        evr_v = ws_cp.cell(r_i, 12).value
        eve_v = ws_cp.cell(r_i, 13).value
        fpe_v = ws_cp.cell(r_i, 15).value
        cp_rows.append([
            nm,
            tkr,
            f"${px_v:.2f}" if isinstance(px_v, (int, float)) else "—",
            f"${mc_v/1000:.1f}B" if isinstance(mc_v, (int, float)) else "—",
            f"${ev_v/1000:.1f}B" if isinstance(ev_v, (int, float)) else "—",
            f"{gm_v*100:.1f}%" if isinstance(gm_v, (int, float)) else "—",
            f"{em_v*100:.1f}%" if isinstance(em_v, (int, float)) else "—",
            f"{evr_v:.2f}x" if isinstance(evr_v, (int, float)) else "—",
            f"{eve_v:.2f}x" if isinstance(eve_v, (int, float)) else "—",
            f"{fpe_v:.1f}x" if isinstance(fpe_v, (int, float)) else "—",
        ])
    add_styled_table(
        doc,
        ["Company", "Ticker", "Price", "Mkt Cap", "EV", "Gross M", "EBITDA M", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
        cp_rows,
        col_aligns=["L", "C", "R", "R", "R", "R", "R", "R", "R", "R"],
        highlight_rows={11, 14},  # Median (row index 11) and BDX (row index 14)
        subhdr_rows={9, 10, 12, 13},
        font_size=7.4,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (Comparable Companies tab) & yfinance 2026-11-27 close. BDX uses Adjusted GM/EBITDA & FY27E Adj. EPS.",
    )
    add_chart(doc, "chart_30_comps_margin_vs_multiple_scatter.png", "Figure 30 — Large-Cap MedTech Peer Regression: EBITDA Margin vs. EV/EBITDA", "yfinance 2026-11-27 & BDX FY2026A Continuing Adjusted EBITDA.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 31 — Large-Cap MedTech Trading Multiples Comparison (EV/EBITDA & Fwd P/E)", "BDX_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")

    add_heading(doc, "4.3 Blended Valuation Reconciliation, Football Field & Dated Catalysts", level=2)
    val_sum_rows = [
        ["DCF — Perpetuity Growth (WACC 7.39%, g 2.50%)", "50.0%", "$222.45", "$263.46", "$319.28", "$131.73", "+20.1%"],
        ["DCF — Exit Multiple (13.5x FY31E GAAP EBITDA)", "25.0%", "$221.28", "$245.08", "$269.88", "$61.27", "+11.7%"],
        ["Large-Cap MedTech Trading Comps (9 Peers, 50/50)", "25.0%", "$195.98", "$212.78", "$294.75", "$53.19", "-3.0%"],
        ["Blended 12-Month Target Price (Unrounded)", "100.0%", "$215.54", "$246.19", "$300.80", "$246.19", "+12.2%"],
        ["Headline 12-Month Target Price (Rounded — Hold)", "—", "—", "$246.00", "—", "—", "+12.1%"],
        ["Memo: Probability-Weighted Expected Value (25/55/20)", "—", "$168.14", "$242.84", "$326.98", "$242.84", "+10.7%"],
    ]
    add_styled_table(
        doc,
        ["Valuation Methodology", "Weight", "Low", "Base / Mid", "High", "Weighted", "Upside"],
        val_sum_rows,
        highlight_rows={3, 4},
        subhdr_rows={5},
        font_size=8.0,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Standardized rating: Hold (-10% to +15%).",
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 32 — Valuation Football Field (Implied Share Price Range by Methodology)", "BDX_Financial_Model_2026-11-30.xlsx (Valuation Summary tab).")
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 33 — Bear / Base / Bull Blended Implied Prices & Probability-Weighted Value", "BDX_Financial_Model_2026-11-30.xlsx (Valuation Summary & Scenarios tabs).")

    add_heading(doc, "4.4 Upcoming Catalyst Calendar (Next 12 Months)", level=2)
    cat_rows = [
        ["2026-12-01", "Arizona Implantable Port MDL 4th Bellwether Trial", "Medium", "Verdict direction post-Oct 29 defense win"],
        ["2026-12-10", "BD 2026 Investor Day (NYSE)", "High (Primary)", "Multi-year New BD organic growth, margin, $3B CapEx & ROIC targets"],
        ["2027-02-02", "Arizona Implantable Port MDL 5th Bellwether Trial", "Medium", "Litigation reserve sufficiency signal"],
        ["2027-02-04 (est.)", "Q1 FY2027 Earnings Release", "High", "First clean post-RMT YoY comparator; GLP-1, APM & gross margin tariffs"],
        ["H1 CY2027", "FDA Re-Inspection of El Paso (ChloraPrep) & Sec. 232 Milestones", "High", "Lifting of Export Certificate hold & confirmed Section 232 tariff relief"],
        ["2027-06-06", "$1,724M 3.700% Senior Notes Maturity", "Medium", "Debt paydown progress toward ~2.55x Net Debt / Adj. EBITDA"],
    ]
    add_styled_table(doc, ["Date", "Catalyst / Milestone", "Impact", "Key Analytical Watch Items"], cat_rows, col_aligns=["L", "L", "C", "L"], font_size=8.1, source_note="BD FY2026 Form 10-K (Notes 6 & 16) and Q4 FY2026 Form 8-K (2026-11-05).")

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "APPENDIX A: EXTENDED DCF SCHEDULES", level=1)

    add_heading(doc, "A.1 Base Case 5-Year Unlevered Free Cash Flow (UFCF) Build", level=2)
    ws_dcf = wb["DCF"]
    ufcf_rows = []
    for r_i, lbl in [
        (31, "Continuing Operations Revenue"),
        (32, "GAAP Operating Income (EBIT — SBC Expensed)"),
        (33, "Less: Cash Taxes on EBIT (21.5% ETR)"),
        (34, "Net Operating Profit After Tax (NOPAT)"),
        (35, "Plus: Total D&A (incl. Note 13 Intangibles)"),
        (37, "Less: Capital Expenditures"),
        (38, "Less: Increase/(Decrease) in NWC"),
        (39, "Unlevered Free Cash Flow (UFCF)"),
        (42, "EOY Discount Factor (WACC = 7.39%)"),
        (43, "Present Value of Explicit UFCF"),
    ]:
        row_v = [lbl]
        for c in ["C", "D", "E", "F", "G"]:
            v = float(ws_dcf[f"{c}{r_i}"].value)
            if r_i == 42:
                row_v.append(f"{v:.3f}")
            else:
                row_v.append(f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})")
        sum_v = ws_dcf[f"H{r_i}"].value
        row_v.append(f"${float(sum_v):,.0f}" if isinstance(sum_v, (int, float)) and r_i in (39, 43) else "—")
        ufcf_rows.append(row_v)
    add_styled_table(doc, ["DCF UFCF Build ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum"], ufcf_rows, highlight_rows={7, 9}, subhdr_rows={3}, font_size=8.0, source_note="BDX_Financial_Model_2026-11-30.xlsx (DCF tab).")

    add_heading(doc, "A.2 Secondary 5×5 Sensitivity Matrix — WACC × Exit EV/EBITDA Multiple ($/share)", level=2)
    em_ax = s["dcf_base"]["sens_em_axis"]
    em_mat = s["dcf_base"]["sens_em_mat"]
    em_rows = []
    for i, wv in enumerate(w_ax):
        lbl = f"{wv*100:.2f}% (Base)" if i == 2 else f"{wv*100:.2f}%"
        em_rows.append([lbl] + [f"${em_mat[i][j]:.2f}" for j in range(5)])
    add_styled_table(
        doc,
        ["WACC \\ Exit Multiple"] + [f"{m:.1f}x" for m in em_ax],
        em_rows,
        highlight_rows={2},
        font_size=8.1,
        source_note="BDX_Financial_Model_2026-11-30.xlsx (DCF tab rows 74–79, live SUMPRODUCT formulas). Base center cell = $245.08.",
    )

    add_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    ref_links = [
        ("BD FY2026 Form 10-K (Period Ended Sep 30, 2026; filed Nov 24, 2026)", "https://www.sec.gov/Archives/edgar/data/10795/000001079526000039/bdx-20260930.htm"),
        ("BD Q4 & Full-Year FY2026 Earnings Release & FY2027 Guidance (Form 8-K Ex. 99.1; filed Nov 5, 2026)", "https://www.sec.gov/Archives/edgar/data/10795/000162828026070511/ex9919302026.htm"),
        ("BD Waters Corporation Reverse Morris Trust Closing Filing (Form 8-K; filed Feb 9, 2026)", "https://www.sec.gov/Archives/edgar/data/10795/000119312526042827/d104936d8k.htm"),
        ("BD 2026 Notice of Annual Meeting & Proxy Statement (Form DEF 14A; filed Dec 18, 2025)", "https://www.sec.gov/Archives/edgar/data/10795/000162828025057846/bdx-20251217.htm"),
        ("SEC EDGAR XBRL Company Facts API — Becton, Dickinson & Co. (CIK 0000010795; accessed Nov 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000010795.json"),
    ]
    for title_txt, url in ref_links:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Inches(0.18)
        r_b = p.add_run("•  ")
        r_b.bold = True; r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title_txt, url)
    add_rich_paragraph(
        doc,
        "Live Market & Peer Financial Data: Verified via yfinance as of Market Close November 27, 2026 for NYSE: BDX ($219.36), S&P 500 (^GSPC), 10-Year U.S. Treasury Yield (^TNX, 4.936%), and 9 live Large-Cap MedTech peers (MDT, ABT, SYK, BSX, BAX, ZBH, EW, GEHC, STE; HOLX verified delisted/taken private).",
        font_size=8.8,
        space_after=6.0,
    )

    add_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        ("Draft Status & Internal Review Only: ",
         "THIS DOCUMENT IS STAGED AS A DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has not been approved by a supervisory analyst or compliance officer for external distribution, publication, or client circulation."),
        ("No Investment Advice or Solicitation: ",
         "This research draft is prepared solely for informational and internal analytical review purposes. Nothing herein constitutes personalized investment advice, a recommendation, or an offer or solicitation to buy, sell, or hold any security, including shares or debt securities of Becton, Dickinson and Company (NYSE: BDX) or Waters Corporation (NYSE: WAT)."),
        ("Methodology, [ASSUMPTION] & [UNSOURCED] Transparency: ",
         "All historical financial statements (FY2024A–FY2026A) are sourced directly from audited SEC EDGAR filings on a Continuing Operations recast basis. Forward financial projections (FY2027E–FY2031E), TAM/SAM market sizing, WACC ERP/credit spread inputs, and Bear/Base/Bull scenario probabilities represent explicit analyst estimates tagged [ASSUMPTION]. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in both GAAP EBIT and DCF Unlevered Free Cash Flow."),
        ("Valuation Rating Scale: ",
         "Standardized 3-tier institutional rating scale based on 12-month expected price return: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%)."),
    ]
    for pref, body in disclaimers:
        add_rich_paragraph(doc, body, font_size=8.5, space_after=4.0, bold_prefix=pref)

    # Mandatory Analyst Review Sign-Off Box
    sign_rows = [
        ["Prepared / Lead Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Compliance / Distribution Status", "DRAFT — INTERNAL REVIEW ONLY (DO NOT DISTRIBUTE)"],
        ["Report Date / Valuation Date", "2026-11-30 / Market Close 2026-11-27"],
    ]
    add_styled_table(doc, ["Sign-Off Field", "Status"], sign_rows, col_aligns=["L", "L"], highlight_rows={2}, font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
