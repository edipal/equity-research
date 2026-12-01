#!/usr/bin/env python3
"""Assemble institutional ~35-45 page Initiating Coverage DOCX report for Dominion Energy (NYSE: D).

Reads directly from:
  - D_Financial_Model_2026-11-30.xlsx (recalculated cached values via data_only=True)
  - D_Research_Document_2026-11-30.md (Task 1 prose converted cleanly with zero raw markdown tokens)
  - D_Valuation_Analysis_2026-11-30.md & thesis.md (Task 3)
  - reports/charts/chart_*.png (23 verified 300 DPI PNGs <= 6.0" width)
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/D"
MODEL_PATH = COMP_DIR / "models/D_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COMP_DIR / "reports/D_Research_Document_2026-11-30.md"
VALUATION_MD = COMP_DIR / "reports/D_Valuation_Analysis_2026-11-30.md"
THESIS_MD = COMP_DIR / "thesis.md"
CHARTS_DIR = COMP_DIR / "reports/charts"
DOCX_OUT = COMP_DIR / "reports/D_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
SOFT_HEX = "EDF2F8"
TOTAL_HEX = "BDD7EE"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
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
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, u])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def strip_md_tokens(text: str) -> str:
    """Clean any residual markdown tokens (code ticks, LaTeX $, links) to pure readable text."""
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    text = text.replace("$$", "")
    return text.strip()


def add_rich_paragraph(doc: Document, text: str, size: float = 9.5, space_after: float = 4.5, bullet: bool = False) -> None:
    """Parse inline **bold** and *italic* cleanly into Word runs with ZERO raw markdown tokens left."""
    clean = strip_md_tokens(text)
    p = doc.add_paragraph(style="List Bullet" if bullet else None)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12

    # Split on **bold** first, then *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(size)
            r.font.color.rgb = DARK_RGB
        else:
            sub_tokens = re.split(r"(\*[^*]+\*)", tok)
            for st in sub_tokens:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(st.replace("**", "").replace("*", ""))
                r.font.name = "Calibri"
                r.font.size = Pt(size)
                r.font.color.rgb = DARK_RGB


def add_sec_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading(strip_md_tokens(text), level=level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(13.5 if level == 1 else (11.2 if level == 2 else 10.2))
        r.bold = True


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    source_note: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_tokens(str(h)).replace("**", "").replace("*", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_vals in enumerate(rows):
        row_cells = tbl.rows[i + 1].cells
        trPr = tbl.rows[i + 1]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        bg = TOTAL_HEX if is_hl else (SOFT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            raw_s = strip_md_tokens(str(val))
            is_bold = is_hl or (str(val).strip().startswith("**") and str(val).strip().endswith("**"))
            clean_s = raw_s.replace("**", "").replace("*", "")
            r = p.add_run(clean_s)
            r.bold = is_bold
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    path = CHARTS_DIR / filename
    if not path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.2)
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.8)
    rs.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into sections keyed by ## Heading."""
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


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render markdown prose, ### headings, bullets, and tables cleanly with zero raw tokens."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("$$"):
            i += 1
            continue
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("|"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hl = set()
                for r_idx, raw_r in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in raw_r.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(k in cells[0].lower() for k in ("total", "median", "blended", "dominion energy", "probability-weighted")):
                            hl.add(len(body))
                        body.append(cells)
                if body:
                    add_styled_table(doc, hdrs, body, highlight_rows=hl, font_size=7.8)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_rich_paragraph(doc, txt, size=9.2, space_after=3.0, bullet=True)
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and ln.lower().startswith("*source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(strip_md_tokens(ln).strip("*"))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Regular paragraph (merge consecutive plain lines)
        para_parts = [ln]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "---", "$$")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_parts.append(nxt)
            i += 1
        add_rich_paragraph(doc, " ".join(para_parts), size=9.3, space_after=4.5)


def fmt_m(v) -> str:
    if v is None:
        return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_p(v) -> str:
    return f"${v:,.2f}" if v is not None else "—"


def fmt_pct(v) -> str:
    return f"{v*100:.1f}%" if v is not None else "—"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_ddm = wb["DDM"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    ws_scen = wb["Scenarios"]

    res_sections = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    val_sections = parse_md_sections(VALUATION_MD.read_text(encoding="utf-8"))

    doc = Document()
    # Configure margins (0.65" left/right -> 7.2" usable width, dense institutional layout)
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Footer with DRAFT banner + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Dominion Energy, Inc. (NYSE: D)  |  Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.8)
        r1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.8)
        r2.font.color.rgb = GREY_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # Normal style defaults
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE COVER & EXECUTIVE TEAR SHEET
    # =========================================================================
    # Draft Alert Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = btbl.rows[0].cells[0]
    set_cell_bg(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = WHITE_RGB

    # Institutional Navy Masthead
    mtbl = doc.add_table(rows=1, cols=2)
    mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mtbl.rows[0].cells
    set_cell_bg(c_left, NAVY_HEX)
    set_cell_bg(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=60)
    set_cell_margins(c_right, top=70, bottom=70, left=60, right=100)
    c_left.width = Inches(4.8)
    c_right.width = Inches(2.4)

    p_l = c_left.paragraphs[0]
    p_l.paragraph_format.space_after = Pt(2)
    rl1 = p_l.add_run("INITIATING COVERAGE\n")
    rl1.bold = True
    rl1.font.size = Pt(9.5)
    rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = p_l.add_run("DOMINION ENERGY, INC. (NYSE: D)\n")
    rl2.bold = True
    rl2.font.size = Pt(16)
    rl2.font.color.rgb = WHITE_RGB
    rl3 = p_l.add_run("Powering Data Center Alley Amid a Pending $67B NextEra Merger — Initiate at Hold ($72 Target)")
    rl3.italic = True
    rl3.font.size = Pt(9.2)
    rl3.font.color.rgb = WHITE_RGB

    p_r = c_right.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_r.paragraph_format.space_after = Pt(0)
    rr1 = p_r.add_run("RATING: HOLD\n")
    rr1.bold = True
    rr1.font.size = Pt(14)
    rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = p_r.add_run("12M Target Price: $72.00\nCurrent Price (11/27/26): $67.94\nImplied Return: +5.98% (+9.91% Total)\nReport Date: November 30, 2026")
    rr2.font.size = Pt(8.6)
    rr2.font.color.rgb = WHITE_RGB

    # Compact Market & Valuation Snapshot Strip
    snap_rows = [
        ["Exchange / Ticker", "NYSE: D (CIK 0000715957)", "Market Cap / EV", "$59.9B / $120.0B", "Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["52-Week Range", "$55.85 – $72.99", "Dividend / Yield", "$2.67 / 3.93%", "Pending NEE Deal", "$69.54 (0.8138 NEE + $0.41 cash)"],
        ["FY26E / FY27E Op. EPS", "$3.60 / $3.73", "FY27E P/E / EV/EBITDA", "18.2x / 13.0x", "Credit Ratings", "Baa2 (Neg) / BBB+ / BBB+"],
    ]
    stbl = doc.add_table(rows=len(snap_rows), cols=6)
    stbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(stbl)
    sw = [1.22, 1.28, 1.15, 1.05, 1.05, 1.45]
    for i, rvals in enumerate(snap_rows):
        for j, v in enumerate(rvals):
            cell = stbl.rows[i].cells[j]
            cell.width = Inches(sw[j])
            set_cell_bg(cell, SUBHDR_HEX if j % 2 == 0 else "FFFFFF")
            set_cell_margins(cell, top=28, bottom=28, left=45, right=45)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(v)
            run.bold = (j % 2 == 0 or (i == 0 and j == 3))
            run.font.name = "Calibri"
            run.font.size = Pt(7.6)
            run.font.color.rgb = NAVY_RGB if j % 2 == 0 else DARK_RGB

    # Key Quantified Thesis Bullets (■)
    p_hl_hdr = doc.add_paragraph()
    p_hl_hdr.paragraph_format.space_before = Pt(5)
    p_hl_hdr.paragraph_format.space_after = Pt(2)
    r_h = p_hl_hdr.add_run("INVESTMENT HIGHLIGHTS")
    r_h.bold = True
    r_h.font.size = Pt(9.5)
    r_h.font.color.rgb = NAVY_RGB

    page1_bullets = [
        "■ Initiate at Hold with $72.00 12M Price Target (+5.98% price / +9.91% total return incl. 3.93% yield): Our 3-method regulated utility valuation blends 3-Stage DDM ($69.13 at Ke=7.89%, 35% wt), Normalized Enterprise DCF ($74.27 at WACC=6.08%, g=2.75%, 25% wt), and 10-peer Regulated Utility Comps ($72.15 at 18.8x FY27E P/E & 13.6x EV/EBITDA, 40% wt) to $71.63 unrounded fair value.",
        "■ Unmatched Northern Virginia AI Data Center Power Monopoly: High-Load (>=25 MW) revenue surged +64.8% YoY in 9M 2026 to $2,156M while DEV's contracted data center pipeline hit 54.9 GW (12.2 GW binding ESAs, 9.8 GW CLOAs, 32.8 GW ELOAs), underpinning a $65.7B 2026–2030 gross capital plan ($55.8B DEV) at a freshly raised 9.80% Virginia SCC ROE.",
        "■ Coastal Virginia Offshore Wind (CVOW, 2.6 GW) Substantially De-Risked: At 85% complete ($10.1B spent of $11.65B budget; 44/176 turbines installed; LCOE improved to $62/MWh vs. $149 cap), Stonepeak's 50% JV funds 48% of the remaining $1.5B spend through YE2027 COD.",
        "■ Pending NextEra Energy (NEE) Merger Caps Near-Term Upside Ahead of Jan 11, 2027 VA SCC Ruling: Approved by 98.7% of Dominion shareholders and cleared by the DOJ (Nov 23), the 0.8138 NEE + $0.41 cash deal implies $69.54/sh (+2.35% spread) with a $4.83B ($5.48/sh) NextEra regulatory reverse termination fee cushioning downside.",
    ]
    for btxt in page1_bullets:
        add_rich_paragraph(doc, btxt, size=8.4, space_after=2.5)

    # Compact Figure 1 on Page 1
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(2)
    p_f1.paragraph_format.space_after = Pt(2)
    p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.75))

    # Page 1 Compact Financial Summary Table (FY23A-FY28E)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Summary Financials ($M, ex-EPS)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["Operating Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP EBITDA"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_p(ws_is.cell(35, c).value) for c in p1_cols],
        ["Operating EPS (Non-GAAP, $/sh)"] + [fmt_p(ws_is.cell(36, c).value) for c in p1_cols],
        ["Common DPS ($/sh)"] + [fmt_p(ws_is.cell(37, c).value) for c in p1_cols],
        ["Gross Capital Expenditures"] + [fmt_m(abs(ws_cf.cell(13, c).value)) for c in p1_cols],
        ["Net PP&E (Rate Base Proxy)"] + [fmt_m(ws_bs.cell(17, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        highlight_rows={4},
        font_size=7.5,
        source_note="Dominion Energy FY2025 10-K, Q3 2026 10-Q, Form 8-K EX-99.1, and D_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_tnote = doc.add_paragraph()
    rn = p_tnote.add_run("(Right-click and select 'Update Field' in Microsoft Word, or view automatically populated TOC in rendered PDF.)")
    rn.italic = True
    rn.font.size = Pt(8.0)
    rn.font.color.rgb = GREY_RGB
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCORECARD & KEY RISKS
    # =========================================================================
    add_sec_heading(doc, "1. INVESTMENT THESIS, SCORECARD & CATALYST CALENDAR", level=1)
    thesis_secs = parse_md_sections(THESIS_MD.read_text(encoding="utf-8"))
    for k in ["Core Investment Thesis", "Key Thesis Pillars & Scorecard", "Key Disconfirming Evidence & Thesis Risks (Falsifiability Triggers)", "Catalyst Calendar"]:
        if k in thesis_secs:
            add_sec_heading(doc, k, level=2)
            render_md_lines(doc, thesis_secs[k])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "2. COMPANY OVERVIEW & STRATEGIC POSITIONING (COMPANY 101)", level=1)

    t1_chart_hooks = {
        "1. COMPANY OVERVIEW": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Operating Revenue by Continuing GAAP Segment (FY2023A–FY2030E)", "FY2025 10-K Note 26, Q3 2026 10-Q Note 20, and Model Projections [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Operating Revenue by U.S. Utility Jurisdiction (FY2023A–FY2030E)", "FY2025 10-K Note 26 & Model Projections [ASSUMPTION]."),
        ],
        "4. REGULATED OPERATIONS, GENERATION FLEET & PROJECTS": [
            ("chart_08_cvow_progress_and_cost_bands.png", "Figure 8 — Coastal Virginia Offshore Wind (CVOW, 2.6 GW): Cost-Sharing Bands & Q3 2026 Progress", "Q3 2026 Form 10-Q (MD&A p. 75), FY2025 10-K, and Q3 2026 Investor Presentation."),
        ],
        "5. CUSTOMERS, LOAD GROWTH & NORTHERN VIRGINIA DATA CENTER ECOSYSTEM": [
            ("chart_05_customer_class_highload_mix.png", "Figure 5 — Virginia High-Load (Data Center >=25 MW) Revenue Explosion", "FY2025 10-K Note 4, Q3 2026 10-Q Note 3, and Model Projections [ASSUMPTION]."),
            ("chart_06_data_center_pipeline_gw.png", "Figure 6 — Dominion Energy Virginia Contracted Data Center Pipeline (54.9 GW)", "Dominion Energy Q3 2026 Investor Presentation (Oct 30, 2026)."),
        ],
        "8. MARKET OPPORTUNITY & $65.7 BILLION CAPITAL PLAN": [
            ("chart_07_five_year_capex_plan.png", "Figure 7 — $65.7 Billion Consolidated 5-Year Gross Capital Expenditure Plan (2026–2030)", "Dominion Energy FY2025 Form 10-K (Item 7, filed 2026-02-23)."),
        ],
    }

    for sec_title, sec_lines in res_sections.items():
        if sec_title in ("PREAMBLE", "TABLE OF CONTENTS", "10. DATA SOURCES & PRIMARY FILINGS"):
            continue
        add_sec_heading(doc, sec_title, level=2)
        render_md_lines(doc, sec_lines)
        for ch_file, ch_cap, ch_src in t1_chart_hooks.get(sec_title, []):
            add_chart(doc, ch_file, ch_cap, ch_src, width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING", level=1)

    add_rich_paragraph(
        doc,
        "Following the 2024 completion of its $14.0 billion Enbridge Gas LDC divestitures and the October 2024 sale of a 50% noncontrolling equity stake in CVOW to Stonepeak Partners, Dominion Energy's continuing financial statements reflect a cleaner, higher-growth regulated electric utility profile. Consolidated operating revenue expanded +14.2% YoY in FY2025A to $16,506M and accelerated +21.8% YoY through 9M 2026 to $15,116M (lifting LTM Q3 2026 revenue to $19,209M), propelled by a +64.8% YoY surge in Virginia High-Load data center revenues ($2,156M in 9M 2026), Virginia's $566M January 2026 base rate increase, and constructive fuel/rider recovery. Across FY2026E–FY2030E, our Base Case projects consolidated revenue compounding at +6.4% CAGR from $19,703M to $25,273M [ASSUMPTION], GAAP EBITDA expanding from $7,402M (impacted by $873M of actual 9M 2026 non-cash RNG/CVOW impairments) to $12,662M (50.1% margin), and Non-GAAP Operating EPS growing from $3.60 in FY2026E (dead-center in the top half of management's $3.45–$3.69 guidance) to $4.49 in FY2030E (+5.7% 4-year CAGR, squarely inside management's 5%–7% long-term target).",
        size=9.3
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Operating Revenue ($B) & YoY Growth (FY2023A–FY2030E)", "FY2025 10-K, Q3 2026 10-Q, and D_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # Full Consolidated Income Statement Table (All 9 periods)
    add_sec_heading(doc, "3.1 Consolidated Income Statement (GAAP & Operating EPS Reconciliation)", level=2)
    is_hdrs = ["Income Statement ($M, ex-EPS)"] + [ws_is.cell(5, c).value for c in range(2, 11)]
    is_row_map = [
        (6, "Operating Revenue", fmt_m, True),
        (10, "Total Fuel & Purchased Energy", fmt_m, False),
        (11, "Utility Gross Margin", fmt_m, False),
        (12, "Other O&M (incl. SBC Expensed)", fmt_m, False),
        (13, "Depreciation & Amortization", fmt_m, False),
        (14, "Other Taxes", fmt_m, False),
        (15, "Impairment & Other Charges", fmt_m, False),
        (16, "Operating Income (GAAP EBIT)", fmt_m, True),
        (19, "GAAP EBITDA", fmt_m, False),
        (21, "Other Income (AFUDC/Pension/NDT)", fmt_m, False),
        (22, "Interest & Related Charges", fmt_m, False),
        (24, "Income Tax Expense", fmt_m, False),
        (29, "Less: Noncontrolling Interests (CVOW)", fmt_m, False),
        (30, "Net Income Attributable to Dominion", fmt_m, True),
        (31, "Less: Preferred Dividends (Series C)", fmt_m, False),
        (33, "Diluted Shares Outstanding (M)", lambda v: f"{v:,.1f}", False),
        (35, "GAAP Diluted EPS ($/sh)", fmt_p, True),
        (36, "Operating EPS (Non-GAAP, $/sh)", fmt_p, True),
        (37, "Common DPS ($/sh)", fmt_p, False),
        (38, "Payout Ratio (% Operating EPS)", fmt_pct, False),
    ]
    is_rows = []
    is_hl = set()
    for idx, (rnum, lbl, fn, is_b) in enumerate(is_row_map):
        if is_b:
            is_hl.add(idx)
        is_rows.append([lbl] + [fn(ws_is.cell(rnum, c).value) for c in range(2, 11)])
    add_styled_table(
        doc, is_hdrs, is_rows, highlight_rows=is_hl, font_size=7.0,
        source_note="D_Financial_Model_2026-11-30.xlsx (Income Statement tab); SBC ($44M–$58M/yr) strictly expensed in O&M and GAAP EBIT."
    )

    add_chart(doc, "chart_10_ebit_and_ebitda_margins.png", "Figure 10 — GAAP EBIT, EBITDA & Margin Expansion (FY2023A–FY2030E)", "D_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_and_dividend_payout.png", "Figure 11 — Operating EPS, GAAP EPS, Common DPS & Payout Ratio Normalization", "D_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION].")

    # Cash Flow, Capital Expenditures & Balance Sheet Credit Analysis
    add_sec_heading(doc, "3.2 Cash Flow Statement, $65.7B CapEx Funding & Credit Profile", level=2)
    add_rich_paragraph(
        doc,
        "Regulated utilities executing once-in-a-generation infrastructure supercycles intentionally run deep negative free cash flow during construction years because growth CapEx ($11.3B–$15.6B/yr across 2026–2030) vastly exceeds annual depreciation ($2.7B–$4.2B/yr). Under our Base Case, Operating Cash Flow expands steadily from $5,361M in FY2025A to $9,426M in FY2030E (+11.9% CAGR), partially self-funding the $65.7B gross capital plan while leaving -$4.1B to -$6.9B of annual Levered FCF deficits. Dominion bridges this gap through a balanced four-pillar funding stack: (1) Stonepeak's remaining 48%–50% CVOW equity contributions (~$1.07B over 2026–2030), (2) disciplined ATM/DRIP common equity issuance ($0.2B–$1.6B/yr, intentionally lighter in 2027–2028 per Q3 2026 management commentary), (3) Junior Subordinated Hybrid Notes (15% of net new debt, earning 50% rating-agency equity credit), and (4) senior utility operating-company/parent debt issuance. Notably, Moody's Negative outlook on Dominion's Baa2 rating underscores thin credit cushion (modeled FFO/Adjusted Debt ~12.5%–13.7% pre-nuclear-fuel amortization, ~13.2%–14.4% including nuclear fuel amortization) and highlights why NextEra Energy's stronger A-/Baa1 balance sheet represents a key strategic rationale for the proposed merger.",
        size=9.3
    )

    cf_hdrs = ["Cash Flow & Credit ($M)"] + [ws_cf.cell(5, c).value for c in range(2, 11)]
    cf_row_map = [
        (6, "Net Income Including NCI", fmt_m, False),
        (7, "Depreciation & Amortization", fmt_m, False),
        (8, "Stock-Based Compensation", fmt_m, False),
        (10, "Deferred Taxes & ITCs", fmt_m, False),
        (12, "Operating Cash Flow (CFO)", fmt_m, True),
        (13, "Capital Expenditures (Gross)", fmt_m, False),
        (16, "Levered Free Cash Flow (CFO - CapEx)", fmt_m, True),
        (18, "Net Debt Issuance / (Repayment)", fmt_m, False),
        (19, "Stonepeak CVOW NCI Net Cash", fmt_m, False),
        (20, "Common Stock Issuance (ATM/DRIP)", fmt_m, False),
        (21, "Common Dividend Payments", fmt_m, False),
        (27, "Ending Unrestricted Cash", fmt_m, True),
        (30, "Funds From Operations (FFO)", fmt_m, False),
        (32, "FFO / Adjusted Debt (%)", fmt_pct, True),
    ]
    cf_rows, cf_hl = [], set()
    for idx, (rnum, lbl, fn, is_b) in enumerate(cf_row_map):
        if is_b:
            cf_hl.add(idx)
        cf_rows.append([lbl] + [fn(ws_cf.cell(rnum, c).value) for c in range(2, 11)])
    add_styled_table(
        doc, cf_hdrs, cf_rows, highlight_rows=cf_hl, font_size=7.0,
        source_note="D_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); Ending Unrestricted Cash ties 0.00 to Balance Sheet."
    )

    add_chart(doc, "chart_12_cash_flow_and_capex_bridge.png", "Figure 12 — Operating Cash Flow, Gross CapEx & Free Cash Flow Profile", "D_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_09_rate_base_net_ppe_trajectory.png", "Figure 9 — Net Property, Plant & Equipment (Rate-Base Proxy) Trajectory", "D_Financial_Model_2026-11-30.xlsx (Balance Sheet tab) [ASSUMPTION].")
    add_chart(doc, "chart_13_credit_metrics_and_debt_profile.png", "Figure 13 — Gross Debt Structure, Hybrid Notes & FFO / Adjusted Debt", "D_Financial_Model_2026-11-30.xlsx (Balance Sheet & CF tabs) [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_schedule.png", "Figure 14 — Long-Term Debt Maturity Profile & Coupon Refinancing Cliff", "Dominion Energy FY2025 Form 10-K Debt Footnote & Nov 16, 2026 Form 8-K.")

    # Balance Sheet Summary Table
    add_sec_heading(doc, "3.3 Consolidated Balance Sheet Highlights (Balance Check = 0.00 Across All Scenarios)", level=2)
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in range(2, 11)]
    bs_row_map = [
        (6, "Cash & Cash Equivalents (Unrestricted)", fmt_m, False),
        (10, "Total Current Assets", fmt_m, False),
        (11, "Nuclear Decommissioning Trust (Restricted)", fmt_m, False),
        (17, "Net PP&E (Rate Base Proxy)", fmt_m, True),
        (19, "TOTAL ASSETS", fmt_m, True),
        (24, "Total Current Liabilities", fmt_m, False),
        (25, "Long-Term Debt & Sec. Bonds (Ex-Hybrids)", fmt_m, False),
        (26, "Junior Subordinated Hybrid Notes", fmt_m, False),
        (27, "Total Gross Debt (Memo)", fmt_m, True),
        (30, "TOTAL LIABILITIES", fmt_m, False),
        (31, "Preferred Stock (Series C 4.35%)", fmt_m, False),
        (35, "Dominion Shareholders' Equity", fmt_m, False),
        (36, "Noncontrolling Interests (Stonepeak CVOW)", fmt_m, False),
        (37, "TOTAL EQUITY", fmt_m, True),
        (39, "Balance Check (Assets - L&E)", lambda v: f"{v:,.2f}", True),
    ]
    bs_rows, bs_hl = [], set()
    for idx, (rnum, lbl, fn, is_b) in enumerate(bs_row_map):
        if is_b:
            bs_hl.add(idx)
        bs_rows.append([lbl] + [fn(ws_bs.cell(rnum, c).value) for c in range(2, 11)])
    add_styled_table(
        doc, bs_hdrs, bs_rows, highlight_rows=bs_hl, font_size=7.0,
        source_note="D_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); Balance Check verified 0.00 across Bear, Base, and Bull."
    )

    # Bear / Base / Bull Scenario Comparison Table
    add_sec_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis (Live CHOOSE Case Toggle)", level=2)
    sc_hdrs = ["Key Model Output (FY2030E / Valuation)", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Unit"]
    sc_rows = []
    for r in range(81, 90):
        lbl = ws_scen.cell(r, 1).value
        unit = ws_scen.cell(r, 6).value
        fn = fmt_p if unit == "$/sh" else fmt_m
        sc_rows.append([lbl, fn(ws_scen.cell(r, 2).value), fn(ws_scen.cell(r, 3).value), fn(ws_scen.cell(r, 4).value), unit])
    add_styled_table(
        doc, sc_hdrs, sc_rows, highlight_rows={3, 8}, font_size=8.0,
        source_note="D_Financial_Model_2026-11-30.xlsx (Scenarios tab; verified by toggling Case = 1, 2, 3 via LibreOffice recalc)."
    )
    add_chart(doc, "chart_15_scenario_eps_and_revenue.png", "Figure 15 — Bear / Base / Bull FY2030E Operating EPS & Implied Fair Value", "D_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 + VALUATION CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET ($72.00 — HOLD)", level=1)

    val_chart_hooks = {
        "2. CAPITAL STRUCTURE & 3-TRANCHE GROSS-CAP WACC BUILD": [
            ("chart_16_wacc_and_capital_structure.png", "Figure 16 — 3-Tranche Gross Capitalization & WACC (6.08%) / Ke (7.89%)", "D_Financial_Model_2026-11-30.xlsx (WACC tab); ^TNX=4.94% (2026-11-27)."),
        ],
        "3. METHODOLOGY 1: REGULATED UTILITY 3-STAGE DDM (`35%` WEIGHT — `$69.13/SH`)": [
            ("chart_17_ddm_dividend_pv_profile.png", "Figure 17 — 3-Stage DDM 10-Year Dividend Projection & Value Decomposition ($69.13/sh)", "D_Financial_Model_2026-11-30.xlsx (DDM tab) [ASSUMPTION]."),
            ("chart_18_ddm_sensitivity_heatmap.png", "Figure 18 — 3-Stage DDM 5×5 Sensitivity Heatmap (Ke vs. g_DDM)", "D_Financial_Model_2026-11-30.xlsx (DDM tab; Center = $69.13)."),
        ],
        "4. METHODOLOGY 2: NORMALIZED ENTERPRISE DCF (`25%` WEIGHT — `$74.27/SH`)": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 19 — Normalized DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g)", "D_Financial_Model_2026-11-30.xlsx (DCF tab; Center = $74.27)."),
            ("chart_29_dcf_ev_to_equity_waterfall.png", "Figure 20 — Normalized DCF Enterprise-to-Equity Value Bridge Waterfall ($B)", "D_Financial_Model_2026-11-30.xlsx (DCF tab)."),
        ],
        "5. METHODOLOGY 3: REGULATED UTILITY TRADING COMPS (`40%` WEIGHT — `$72.15/SH`)": [
            ("chart_30_comps_pe_vs_yield_scatter.png", "Figure 21 — Regulated Utility Peer Scatter: Forward P/E vs. Dividend Yield", "D_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance (2026-11-27)."),
            ("chart_31_comps_peer_multiples_bar.png", "Figure 22 — 10-Peer Regulated Electric Utility Multiples Comparison", "D_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance (2026-11-27)."),
        ],
        "6. FINANCIAL SUMMARY, SCENARIOS & CATALYSTS": [
            ("chart_32_valuation_football_field.png", "Figure 23 — Dominion Energy (NYSE: D) Valuation Football Field ($/Share)", "D_Financial_Model_2026-11-30.xlsx (Valuation Summary tab)."),
        ],
    }

    for sec_title, sec_lines in val_sections.items():
        if sec_title == "PREAMBLE":
            continue
        add_sec_heading(doc, sec_title, level=2)
        render_md_lines(doc, sec_lines)
        # Insert full 10-peer comps table in Section 5 of Valuation
        if sec_title.startswith("5. METHODOLOGY 3"):
            cp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap ($B)", "EV ($B)", "EBITDA Mgn", "Fwd P/E", "EV/EBITDA", "Div Yield", "Beta"]
            cp_rows = []
            for r in range(6, 16):
                cp_rows.append([
                    ws_comp.cell(r, 1).value,
                    ws_comp.cell(r, 2).value,
                    fmt_p(ws_comp.cell(r, 3).value),
                    f"${ws_comp.cell(r, 4).value/1000:,.1f}B",
                    f"${ws_comp.cell(r, 5).value/1000:,.1f}B",
                    fmt_pct(ws_comp.cell(r, 8).value),
                    f"{ws_comp.cell(r, 10).value:.1f}x",
                    f"{ws_comp.cell(r, 11).value:.1f}x",
                    fmt_pct(ws_comp.cell(r, 12).value),
                    f"{ws_comp.cell(r, 13).value:.2f}",
                ])
            # Add mandatory Max / 75th / Median / 25th / Min rows
            for r in range(17, 22):
                cp_rows.append([
                    ws_comp.cell(r, 1).value, "—", "—", "—", "—",
                    fmt_pct(ws_comp.cell(r, 8).value),
                    f"{ws_comp.cell(r, 10).value:.1f}x",
                    f"{ws_comp.cell(r, 11).value:.1f}x",
                    fmt_pct(ws_comp.cell(r, 12).value),
                    f"{ws_comp.cell(r, 13).value:.2f}",
                ])
            cp_rows.append([
                "Dominion Energy (Subject)", "D",
                fmt_p(ws_comp.cell(23, 3).value),
                f"${ws_comp.cell(23, 4).value/1000:,.1f}B",
                f"${ws_comp.cell(23, 5).value/1000:,.1f}B",
                fmt_pct(ws_comp.cell(23, 8).value),
                f"{ws_comp.cell(23, 10).value:.1f}x",
                f"{ws_val['C14'].value/ws_is['G19'].value:.1f}x*",
                fmt_pct(ws_comp.cell(23, 12).value),
                f"{ws_comp.cell(23, 13).value:.2f}",
            ])
            add_styled_table(
                doc, cp_hdrs, cp_rows, highlight_rows={12, 15}, font_size=7.2,
                source_note="D_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); live yfinance data (2026-11-27/30). *D EV/EBITDA shown on normalized FY27E EBITDA ($9,225M); LTM GAAP is 17.4x due to 9M26 RNG impairment."
            )
        for ch_file, ch_cap, ch_src in val_chart_hooks.get(sec_title, []):
            add_chart(doc, ch_file, ch_cap, ch_src, width_in=5.85)

    # =========================================================================
    # APPENDICES (A: SEGMENT & DCF SUMMARY, B: DATA SOURCES, C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX A: CONTINUING SEGMENT REVENUE & EXPLICIT UFCF SUMMARY", level=1)
    seg_hdrs = ["Continuing Segment ($M)"] + [ws_rev.cell(5, c).value for c in range(2, 11)]
    seg_rows = [
        ["Dominion Energy Virginia (DEV)"] + [fmt_m(ws_rev.cell(6, c).value) for c in range(2, 11)],
        ["Dominion Energy South Carolina (DESC)"] + [fmt_m(ws_rev.cell(7, c).value) for c in range(2, 11)],
        ["Contracted Energy (Millstone & Solar)"] + [fmt_m(ws_rev.cell(8, c).value) for c in range(2, 11)],
        ["Corporate & Other (External)"] + [fmt_m(ws_rev.cell(9, c).value) for c in range(2, 11)],
        ["Total Consolidated Operating Revenue"] + [fmt_m(ws_rev.cell(10, c).value) for c in range(2, 11)],
        ["Memo: VA High-Load (Data Centers)"] + [fmt_m(ws_rev.cell(23, c).value) for c in range(2, 11)],
    ]
    add_styled_table(doc, seg_hdrs, seg_rows, highlight_rows={4, 5}, font_size=7.0, source_note="D_Financial_Model_2026-11-30.xlsx (Revenue Model tab).")

    dcf_hdrs = ["Normalized Enterprise DCF ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Terminal Norm."]
    dcf_row_map = [
        (15, "GAAP Operating Income (EBIT — SBC Expensed)", False),
        (16, "Less: Cash Taxes on EBIT", False),
        (17, "NOPAT (EBIAT)", True),
        (18, "Plus: Depreciation & Amortization", False),
        (19, "Plus: Non-Cash Asset Impairments (FY26 Only)", False),
        (20, "Less: Net CapEx (Ex-Stonepeak / 1.20x D&A Term.)", False),
        (21, "Change in Net Working Capital", False),
        (22, "Unlevered Free Cash Flow (UFCF)", True),
        (25, "EOY Discount Factor (WACC = 6.08%)", False),
        (26, "Present Value of Explicit UFCF", True),
    ]
    dcf_rows, dcf_hl = [], set()
    for idx, (rnum, lbl, is_b) in enumerate(dcf_row_map):
        if is_b:
            dcf_hl.add(idx)
        vals = []
        for c in range(2, 8):
            v = ws_dcf.cell(rnum, c).value
            if rnum == 25:
                vals.append(f"{v:.4f}" if isinstance(v, (int, float)) else "—")
            else:
                vals.append(fmt_m(v) if isinstance(v, (int, float)) else "—")
        dcf_rows.append([lbl] + vals)
    add_styled_table(doc, dcf_hdrs, dcf_rows, highlight_rows=dcf_hl, font_size=7.4, source_note="D_Financial_Model_2026-11-30.xlsx (DCF tab); Strict EOY discounting, SBC strictly expensed.")

    # Appendix B: Data Sources & References (Clickable SEC & Market Hyperlinks)
    add_sec_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY SEC FILINGS", level=1)
    sources_list = [
        ("Dominion Energy, Inc. FY2025 Form 10-K (filed 2026-02-23)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526063120/d-20251231.htm"),
        ("Dominion Energy, Inc. Q3 2026 Form 10-Q (filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526440697/d-20260930.htm"),
        ("Dominion Energy, Inc. 2026 Definitive Proxy Statement DEF 14A (filed 2026-03-19)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526115180/d-20260319.htm"),
        ("Dominion Energy Form 8-K — Agreement & Plan of Merger with NextEra Energy (filed 2026-05-18)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526227930/d158175d8k.htm"),
        ("Dominion Energy Form 8-K — Special Meeting Shareholder Approval of NextEra Merger (filed 2026-09-03)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526381919/d323818d8k.htm"),
        ("Dominion Energy Form 8-K & EX-99.1 — Q3 2026 Earnings Release (filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526439883/d-ex99.htm"),
        ("Dominion Energy Form 8-K & EX-99.1 — FY2025 Q4 Earnings Release (filed 2026-02-23)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526062432/d-ex99.htm"),
        ("Dominion Energy Form 8-K — November 2026 Senior Notes Offering (filed 2026-11-16)", "https://www.sec.gov/Archives/edgar/data/715957/000119312526462496/d157968d8k.htm"),
        ("SEC EDGAR XBRL Company Facts API — CIK 0000715957 (accessed 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000715957.json"),
        ("Utility Dive — Dominion & NextEra Virginia SCC Final Merger Hearings & DOJ Clearance (2026-11-30)", "https://www.utilitydive.com/news/dominion-nextera-make-final-pitch-merger-virginia-scc/875885/"),
    ]
    for idx, (label, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.8)
        r_num.bold = True
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_sec_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        ("Internal Draft Status:", "This report is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has not been approved for external publication, client distribution, or solicitation to buy, sell, or hold any security."),
        ("Analyst Review & Sign-Off:", "Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | Supervisory Analyst Review: [SUPERVISORY REVIEW — PENDING] | Date: [DATE]. No fabricated analyst credentials, firm attributions, or contact details have been included."),
        ("Forward-Looking Assumptions & Estimates:", "All forward financial projections (FY2026E–FY2030E), discount rates (WACC = 6.08%, Ke = 7.89%), terminal growth rates (g = 2.75%, g_DDM = 4.00%), steady-state CapEx-to-D&A normalizations (1.20x), and scenario probabilities represent explicit analyst estimates tagged [ASSUMPTION] and are subject to substantial regulatory, construction, interest-rate, and merger-approval uncertainties."),
        ("GAAP vs. Non-GAAP Reconciliation Discipline:", "Dominion Energy reports Non-GAAP Operating Earnings alongside GAAP Net Income. Throughout this report and accompanying Excel model, GAAP metrics (including Stock-Based Compensation strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow) are explicitly separated from and reconciled to Non-GAAP Operating EPS (which excludes mark-to-market NDT/hedging gains, nonregulated RNG asset impairments, and merger-related transaction costs)."),
        ("Standardized Rating Definitions:", "Buy: >= +15.0% 12-month expected price return; Hold: -10.0% to +15.0% 12-month expected price return; Sell: <= -10.0% 12-month expected price return. Dominion Energy's +5.98% implied price return ($72.00 target vs. $67.94 close on November 27, 2026) maps unambiguously to a Hold rating."),
    ]
    for title_d, body_d in disclosures:
        add_rich_paragraph(doc, f"**{title_d}** {body_d}", size=8.6, space_after=4.0)

    DOCX_OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(DOCX_OUT)
    print(f"Successfully assembled DOCX report: {DOCX_OUT} ({DOCX_OUT.stat().st_size / 1024 / 1024:.2f} MB)")


if __name__ == "__main__":
    main()
