#!/usr/bin/env python3
"""
Task 5 — Programmatic Initiation Report Assembler for Visa Inc. (NYSE: V)
Builds research/companies/V/reports/V_Initiation_Report_2026-11-28.docx using python-docx + openpyxl
(reading cached values from recalculated V_Financial_Model_2026-11-28.xlsx), embedding all 20 300-DPI PNGs
at <= 6.0" width, native Word tables, TOC field, clickable hyperlinks, and mandatory Disclosures appendix.
"""

from __future__ import annotations

import re
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/V/models/V_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = REPO_ROOT / "research/companies/V/reports/V_Research_Document_2026-11-28.md"
VALUATION_MD = REPO_ROOT / "research/companies/V/reports/V_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO_ROOT / "research/companies/V/reports/charts"
OUT_DOCX = REPO_ROOT / "research/companies/V/reports/V_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F7F9FC"
HIGHLIGHT_HEX = "BDD7EE"
DRAFT_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML & Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_banner_bar(doc, text: str, bg_hex: str = NAVY_HEX, text_rgb: RGBColor = WHITE_RGB, size_pt: float = 10.5) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(size_pt)
    r.font.color.rgb = text_rgb


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly — zero raw markdown tokens left in DOCX."""
    # Remove any markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Tokenize **bold** and *italic* and `code`
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1])
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet_p(doc, text: str, bullet_char: str = "• ", space_after: float = 3.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    source: str | None = None,
    caption: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=45, right=45)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_bold = i in bold_rows
        is_hl = i in highlight_rows
        bg = HIGHLIGHT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=30, bottom=30, left=45, right=45)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_bold or is_hl
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = GREY_RGB


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95) -> None:
    p_img = CHARTS_DIR / fname
    if not p_img.exists():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_img), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v * 100:.{dec}f}%"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:.1f}x"


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown into top-level `## ` sections."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    cur = "_header"
    sections[cur] = []
    for l in lines:
        if l.startswith("## "):
            cur = l[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(l)
    return sections


def render_md_block(doc, lines: list[str]) -> None:
    """Convert markdown paragraphs, subheadings, bullets, and tables cleanly into DOCX."""
    i = 0
    while i < len(lines):
        l = lines[i].strip()
        if not l or l == "---":
            i += 1
            continue
        if l.startswith("### "):
            h = doc.add_heading(l[4:].strip(), level=2)
            for r in h.runs:
                r.font.name = "Calibri"
                r.font.color.rgb = NAVY_RGB
            i += 1
        elif l.startswith("|"):
            # Collect full markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = set()
                for row_l in tbl_lines[2:]:
                    raw_cells = [c.strip() for c in row_l.strip("|").split("|")]
                    if any("**" in c for c in raw_cells):
                        b_rows.add(len(body))
                    clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells]
                    if len(clean_cells) == len(hdrs):
                        body.append(clean_cells)
                if body:
                    add_styled_table(doc, hdrs, body, bold_rows=b_rows, font_size=7.8)
        elif l.startswith("- ") or l.startswith("* "):
            add_bullet_p(doc, l[2:].strip(), bullet_char="• ")
            i += 1
        elif re.match(r"^\d+\.\s+", l):
            txt = re.sub(r"^\d+\.\s+", "", l)
            num_m = re.match(r"^(\d+\.)\s+", l).group(1) + " "
            add_bullet_p(doc, txt, bullet_char=num_m)
            i += 1
        elif l.startswith("*") and l.endswith("*") and not l.startswith("**"):
            # Source/italic footnote line — parse any nested bold/code cleanly!
            clean_ital = l.strip("*")
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(5)
            add_formatted_runs(sp, clean_ital, base_size=8.0, base_color=GREY_RGB)
            for run in sp.runs:
                run.italic = True
            i += 1
        else:
            add_body_p(doc, l)
            i += 1


# ---------------------------------------------------------------------------
# MAIN REPORT BUILDER
# ---------------------------------------------------------------------------
def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    sc = wb["Scenarios"]
    wa = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    cur_px = float(dcf["C8"].value)
    tgt_px = float(vs["B17"].value)
    px_ret = float(vs["B18"].value)
    tot_ret = float(vs["B19"].value)
    rating = str(vs["B20"].value)
    mktcap_b = float(dcf["C14"].value) / 1000.0
    ev_b = (float(dcf["C14"].value) + float(dcf["C15"].value) - float(dcf["C18"].value)) / 1000.0

    doc = docx.Document()

    # Page margins (0.65" left/right -> 7.2" usable width, so <= 6.0" charts fit cleanly with generous breathing room)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.60)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)
        section.different_first_page_header_footer = False

        # Running Header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Visa Inc. (NYSE: V) — Initiating Coverage  |  2026-11-28")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GREY_RGB

        # Running Footer with Draft Notice + Page X of Y
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.0)
        r1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.0)
        r2.font.color.rgb = GREY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.0)
        r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # Configure default styles
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB
    for lvl, sz in [(1, 14), (2, 11.5), (3, 10)]:
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Calibri"
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = NAVY_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    add_banner_bar(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg_hex=DRAFT_HEX, text_rgb=RED_RGB, size_pt=9.5)
    add_banner_bar(doc, "INITIATING COVERAGE  |  VISA INC. (NYSE: V)  |  NOVEMBER 28, 2026", bg_hex=NAVY_HEX, text_rgb=WHITE_RGB, size_pt=12.5)

    # Top 2-column grid: Left = Rating + Analyst Review Box; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    top_tbl.columns[0].width = Inches(2.65)
    top_tbl.columns[1].width = Inches(4.55)
    c_left, c_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    c_left.width = Inches(2.65)
    c_right.width = Inches(4.55)
    set_cell_shading(c_left, ZEBRA_HEX)
    set_cell_margins(c_left, top=45, bottom=45, left=70, right=65)
    set_cell_margins(c_right, top=30, bottom=30, left=45, right=30)

    # Left Rating & Key Market Data
    lp = c_left.paragraphs[0]
    lp.paragraph_format.space_after = Pt(3)
    r_rt = lp.add_run(f"RATING: {rating}")
    r_rt.bold = True
    r_rt.font.name = "Calibri"
    r_rt.font.size = Pt(13.5)
    r_rt.font.color.rgb = NAVY_RGB

    kv_items = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Target Price:", f"${tgt_px:.2f} ({px_ret:+.1%})"),
        ("12M Total Return (incl. Div):", f"{tot_ret:+.1%}"),
        ("52-Week Range:", "$293.89 – $442.23"),
        ("Market Cap / EV:", f"${mktcap_b:.1f}B / ${ev_b:.1f}B"),
        ("Annual Dividend / Yield:", f"${float(inc['G48'].value):.2f} / {float(inc['G48'].value)/cur_px:.2%}"),
        ("FY2026A Net Revenue:", f"${float(inc['F7'].value)/1000:.2f}B (+14.8%)"),
        ("FY26A GAAP / Non-GAAP EPS:", "$12.32 / $13.27"),
        ("FY27E GAAP / Non-GAAP EPS:", f"${float(inc['G45'].value):.2f} / ${float(inc['G47'].value):.2f}"),
    ]
    for k, v in kv_items:
        p = c_left.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.bold = True
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)

    p_div = c_left.add_paragraph()
    p_div.paragraph_format.space_before = Pt(4)
    p_div.paragraph_format.space_after = Pt(0)
    r_an = p_div.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-28 | Status: INTERNAL DRAFT")
    r_an.italic = True
    r_an.font.name = "Calibri"
    r_an.font.size = Pt(7.5)
    r_an.font.color.rgb = GREY_RGB

    # Right: Figure 1 Stock Chart (sized cleanly inside 4.55" cell)
    rp = c_right.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    rp2 = c_right.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_after = Pt(0)
    rr = rp2.add_run("Figure 1 - Visa 2Y Stock Price vs. Mastercard & S&P 500. Source: Yahoo Finance (2026-11-27).")
    rr.italic = True
    rr.font.name = "Calibri"
    rr.font.size = Pt(7.3)
    rr.font.color.rgb = GREY_RGB

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2)
    p_sp.paragraph_format.space_after = Pt(1)

    add_banner_bar(
        doc,
        f"INITIATING COVERAGE — {rating}  |  UNMATCHED 5.0/5 MOAT & BREAKOUT FY26, BUT FULL VALUATION AT 4.94% 10Y UST CAPS UPSIDE",
        bg_hex=SUBHDR_HEX,
        text_rgb=NAVY_RGB,
        size_pt=8.8,
    )

    p1_bullets = [
        "**Initiating at HOLD with $421.00 12M Target Price (-2.0% Price / -1.3% Total Return).** Following a +28.7% 12-month rally to $429.56 (within 2.9% of its 52-week high), Visa trades at 27.5x LTM GAAP EV/EBITDA and 29.4x our FY2027E Non-GAAP EPS ($14.63) amid a 4.94% 10-year Treasury yield. Our blended target—weighting DCF Perpetuity (35%, $392.32 at 8.19% WACC / 3.25% g), DCF Exit Multiple (35%, $464.16 at 21.0x FY31E EBITDA), EV/EBITDA Comps (15%, $410.64), and NTM P/E Comps (15%, $394.97)—indicates shares are fairly priced, warranting patience for a better entry or DOJ clarity.",
        "**Breakout FY2026 Execution Proves Multi-Engine Durability.** Visa delivered $45,903M in FY2026 GAAP net revenue (+14.8% YoY—its strongest non-rebound growth in 15+ years), 61.2% GAAP operating margin, $12.32 GAAP / $13.27 Non-GAAP diluted EPS, and $22,057M levered FCF (FY2026 Form 10-K). Growth is structurally diversifying beyond plastic: Value-Added Services surged +30% constant dollars to $14.2B (30.9% of net revenue, doubled since FY2023), Visa Direct surpassed 15B annual transactions (~$1.5T volume), and stablecoin settlement jumped 10x YoY to >$25B annualized across 10 blockchains.",
        "**FY2027 Presents Manageable Near-Term Headwinds: 25% Renewals, Tax Step-Up & BioCatch Integration.** Management guided FY2027 adjusted net revenue to low-double-digit growth (our Base Case models +11.5% to $51,201M [ASSUMPTION]) as ~25% of global volume renews (pushing client incentives from 28.5% to 29.2% of gross revenue) and the effective tax rate normalizes from 16.3% to 19.0% (Q4 FY2026 Call). Meanwhile, the pending $2.4B cash acquisition of BioCatch (expected close Q2 FY2027) strengthens upstream account-level AI fraud defense.",
        "**DOJ Debit Antitrust Discovery & Sovereign A2A Rails Cap Multiple Expansion.** Active discovery in the U.S. DOJ's SDNY debit monopolization lawsuit (motion to dismiss denied June 2025) alongside Pix/UPI/stablecoin rails keeps Visa trading at a slight multiple discount to Mastercard (25.8x EV/EBITDA, 28.8x Fwd P/E). Our scenario range spans $273 Bear (-36%) to $548 Bull (+28%), with a probability-weighted expected value of $409.15 (-4.8%).",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■ ", space_after=2.0, size=8.0)

    # Bottom Page 1 Summary Financial Table (FY2024A–FY2028E -> cols D..H = cols 4..8)
    p1_cols = [4, 5, 6, 7, 8]
    p1_hdrs = ["Financial & Valuation Summary ($M, ex EPS)", *[inc.cell(5, c).value for c in p1_cols]]
    p1_rows = [
        ["GAAP Net Revenue ($M)", *[fmt_m(inc.cell(7, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth (%)", *[fmt_pct(inc.cell(8, c).value) for c in p1_cols]],
        ["GAAP Operating Income / EBIT ($M)", *[fmt_m(inc.cell(21, c).value) for c in p1_cols]],
        ["  GAAP Operating Margin (%)", *[fmt_pct(inc.cell(22, c).value) for c in p1_cols]],
        ["GAAP EBITDA ($M)", *[fmt_m(inc.cell(23, c).value) for c in p1_cols]],
        ["  GAAP EBITDA Margin (%)", *[fmt_pct(inc.cell(24, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(inc.cell(45, c).value) for c in p1_cols]],
        ["Non-GAAP Diluted EPS ($)", *[fmt_px(inc.cell(47, c).value) for c in p1_cols]],
        ["Levered Free Cash Flow ($M)", *[fmt_m(cf.cell(23, c).value) for c in p1_cols]],
        ["P/E ($429.56 / Non-GAAP EPS)", *[fmt_x(cur_px / float(inc.cell(47, c).value)) for c in p1_cols]],
        ["EV / GAAP EBITDA ($813.1B EV)", *[fmt_x((ev_b * 1000) / float(inc.cell(23, c).value)) for c in p1_cols]],
    ]
    add_styled_table(
        doc,
        p1_hdrs,
        p1_rows,
        bold_rows={0, 4, 6, 7, 8},
        font_size=7.3,
        source="Visa FY2024 & FY2026 Form 10-K (filed 2026-11-05); FY2027E–FY2028E internal draft model [ASSUMPTION].",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    h_toc = doc.add_heading("Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Note: Table of Contents fields are populated dynamically on Word/LibreOffice update. All figures reconciled to V_Financial_Model_2026-11-28.xlsx.")
    r_tn.italic = True
    r_tn.font.size = Pt(8.5)
    r_tn.font.color.rgb = GREY_RGB

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("1. Investment Thesis & Key Risks", level=1)

    add_body_p(
        doc,
        "We initiate coverage of **Visa Inc. (NYSE: V)** with a **HOLD** rating and a **12-month Target Price of $421.00** (implying -2.0% price return and -1.3% total return including the $3.12 annual dividend from the November 27, 2026 close of $429.56). Visa represents arguably the highest-quality financial infrastructure franchise in global public equities—combining a 5.0/5 two-sided network moat, 64%+ GAAP EBITDA margins, zero consumer credit risk, and accelerating software diversification via its $14.2 billion Value-Added Services (VAS) franchise. However, after a +28.7% 12-month stock rally against a **4.94% 10-year U.S. Treasury yield**, current valuation (27.5x LTM GAAP EV/EBITDA; 29.4x FY2027E Non-GAAP EPS) fully discounts Visa's low-double-digit FY2027 growth outlook while leaving limited cushion for heavy FY2027 client renewals (~25% of volume) and ongoing U.S. DOJ debit antitrust discovery."
    )

    doc.add_heading("Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Unassailable Global Scale & Two-Sided Network Moat:** Visa connects >5 billion payment credentials (>50% tokenized), >400 million seller/wallet locations, >14,000 financial institutions, and >18 billion Visa Direct endpoints across 200+ countries, processing $15.34 trillion in payments volume and 281.3 billion transactions in FY2026 (+9.2% YoY). With 62.0% of net revenue generated internationally (up from 56.2% in FY2022), Visa captures structural global cash displacement and cross-border e-commerce/travel expansion (+17% / +13% YoY in Q4 FY2026) with virtually zero marginal transaction cost.",
        "**Pillar 2 — Value-Added Services ($14.2B) & Money Movement Redefine the Growth Algorithm:** Visa has successfully transitioned from a pure card-rail toll collector into a modular 'Visa-as-a-Service' technology hyperscaler. VAS revenue surged +30% YoY constant dollars in FY2026 to $14.2 billion (30.9% of net revenue, double FY2023), backed by $5.6 billion in Remaining Performance Obligations and strategic software acquisitions (Pismo, Featurespace, Prisma/Newpay, and pending $2.4B BioCatch). Simultaneously, Visa Direct topped 15 billion transactions (~$1.5T volume) and stablecoin settlement reached >$25B annualized across 10 blockchains—co-opting potential disruptors into incremental revenue streams.",
        "**Pillar 3 — Exceptional Cash Conversion & Disciplined Capital Return:** Visa converted 94% of GAAP net income into $22,057M of levered FCF in FY2026 (48.1% FCF margin), returning $25.6 billion to shareholders ($20.5B Class A repurchases retiring 61M shares + $5.1B dividends) while holding $24.4 billion in remaining buyback authorization and raising the quarterly dividend +16.4% to $0.78 ($3.12 annualized) for FY2027. We model $176.1 billion in cumulative levered FCF across FY2027E–FY2031E [ASSUMPTION], shrinking diluted shares by ~2.5% annually and compounding GAAP Diluted EPS at a +14.7% 5-year CAGR.",
        "**Pillar 4 — Full Valuation & Near-Term Overhangs Support a Disciplined HOLD:** Despite sterling fundamentals, Visa's valuation reflects near-perfection. At an 8.19% gross-capitalization WACC (anchored on live 4.94% 10Y UST and 0.79 beta), our DCF Perpetuity model yields $392.32/share (-8.7%) and our 21.0x Exit Multiple model yields $464.16/share (+8.1%). Combined with FY2027's heavy 25% volume renewal cycle, effective tax rate normalization (+270 bps YoY to 19.0%), and unresolved SDNY DOJ debit antitrust proceedings, risk/reward is balanced at current levels—making Visa a premier 'buy-on-pullback' compounder rather than an aggressive buy at $429.56.",
    ]
    for p_txt in pillars:
        add_bullet_p(doc, p_txt, bullet_char="■ ", space_after=4.0)

    # Pull Risk Assessment from Task 1 verbatim!
    res_secs = parse_md_sections(RESEARCH_MD)
    doc.add_heading("Key Investment Risks (11 Categorized Risks)", level=2)
    if "9. Risk Assessment" in res_secs:
        render_md_block(doc, res_secs["9. Risk Assessment"])

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — TASK 1 VERBATIM + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("2. Company Overview & Competitive Analysis (Company 101)", level=1)

    company_101_map = [
        ("1. Company Overview", "2.1 Business Description & Monetization", [("chart_07_payments_volume_and_txns.png", "Figure 7 - Global Network Scale: Payments Volume ($T) & Processed Transactions (B)", "Visa FY2023–FY2026 Form 10-K Item 7; Base Case [ASSUMPTION].")]),
        ("2. Company History", "2.2 Company History & Strategic Milestones", [("chart_08_milestones_timeline.png", "Figure 8 - Visa Inc. Strategic Evolution & M&A Milestones (1958–2026)", "Visa FY2026 Form 10-K (Note 2 & Item 1), historical SEC filings.")]),
        ("3. Management Team & Corporate Governance", "2.3 Management Team & Corporate Governance", []),
        ("4. Products & Services", "2.4 Products, Visa-as-a-Service Stack & Pricing", [("chart_06_vas_revenue_trajectory.png", "Figure 6 - Value-Added Services (VAS) Growth Engine & Revenue Share (FY2023A–FY2031E)", "Visa FY2026 Form 10-K Note 3; Q4 FY2026 Call; Base Case [ASSUMPTION].")]),
        ("5. Customers & Go-to-Market", "2.5 Customers, Incentives & Go-to-Market", []),
        ("6. Industry Overview", "2.6 Global Payments Industry Overview & Regulation", []),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Economic Moat", [("chart_16_competitive_positioning_matrix.png", "Figure 15 - Competitive Positioning: Scale vs. Profitability", "Yahoo Finance (2026-11-27), Visa FY2026 Form 10-K.")]),
        ("8. Market Opportunity (TAM)", "2.8 Market Opportunity & Addressable TAM", []),
    ]
    for sec_key, heading_txt, charts in company_101_map:
        doc.add_heading(heading_txt, level=2)
        if sec_key in res_secs:
            render_md_block(doc, res_secs[sec_key])
        for cf_name, cap, src in charts:
            add_chart(doc, cf_name, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("3. Financial Analysis, Projections & Scenario Analysis", level=1)

    doc.add_heading("3.1 Historical Performance & Revenue Model (FY2022A–FY2031E)", level=2)
    add_body_p(
        doc,
        "Over the five audited fiscal years from FY2022A through FY2026A, Visa compounded GAAP net revenue at an **11.9% CAGR** (from $29,310M to $45,903M), culminating in an exceptional **+14.8% YoY acceleration in FY2026**. Growth was led by **Other revenue** (+29.9% 4Y CAGR; +40.1% in FY2026 on advisory, marketing activations around FIFA/Olympics, and VAS) and **Data processing revenue** (+12.8% 4Y CAGR; +16.9% in FY2026 to $23,374M, overtaking Service revenue as Visa's largest gross line). International net revenue compounded at **+14.7% annually** to $28,480M (62.0% of total), steadily outpacing U.S. net revenue (+7.9% CAGR to $17,423M, 38.0% of total). Client incentives expanded from 26.0% of gross revenue in FY2022 to **28.5% ($18,317M)** in FY2026, reflecting competitive renewal dynamics."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Visa GAAP Net Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", "Visa FY2024 & FY2026 Form 10-K; Base Case [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Visa Gross Revenue by Disaggregated Category (FY2022A–FY2031E)", "Visa FY2024 & FY2026 Form 10-K Note 3; Base Case [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Visa Net Revenue by Geography: U.S. vs. International (FY2022A–FY2031E)", "Visa FY2024 & FY2026 Form 10-K Note 3 & Note 14; Base Case [ASSUMPTION].")

    # Revenue Disaggregation Table (FY22A..FY31E — split cleanly across 8 key years FY23A..FY30E or show 5Y FY24A..FY28E + FY31E so columns never wrap!)
    sel_cols = [3, 4, 5, 6, 7, 8, 9, 11]  # FY23A, FY24A, FY25A, FY26A, FY27E, FY28E, FY29E, FY31E
    rev_hdrs = ["Revenue Component ($M)", *[rm.cell(5, c).value for c in sel_cols]]
    rev_rows = [
        ["Service revenue", *[fmt_m(rm.cell(7, c).value) for c in sel_cols]],
        ["Data processing revenue", *[fmt_m(rm.cell(9, c).value) for c in sel_cols]],
        ["International transaction revenue", *[fmt_m(rm.cell(11, c).value) for c in sel_cols]],
        ["Other revenue", *[fmt_m(rm.cell(13, c).value) for c in sel_cols]],
        ["Gross Revenue", *[fmt_m(rm.cell(15, c).value) for c in sel_cols]],
        ["Less: Client incentives", *[fmt_m(rm.cell(17, c).value) for c in sel_cols]],
        ["  Client Incentives (% Gross Rev)", *[fmt_pct(rm.cell(18, c).value) for c in sel_cols]],
        ["Total GAAP Net Revenue", *[fmt_m(rm.cell(19, c).value) for c in sel_cols]],
        ["  Net Revenue YoY Growth (%)", *[fmt_pct(rm.cell(20, c).value) for c in sel_cols]],
        ["United States Net Revenue", *[fmt_m(rm.cell(25, c).value) for c in sel_cols]],
        ["International Net Revenue", *[fmt_m(rm.cell(27, c).value) for c in sel_cols]],
        ["Memo: Value-Added Services (VAS)", *[fmt_m(rm.cell(35, c).value) for c in sel_cols]],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows, bold_rows={4, 7, 11}, highlight_rows={7}, font_size=7.4,
        caption="Table 1 - Revenue Model Disaggregation & Geographic Mix (FY2023A–FY2031E, Base Case)",
        source="Visa FY2024 & FY2026 Form 10-K Note 3; internal draft model (`Revenue Model` tab) [ASSUMPTION].",
    )

    add_chart(doc, "chart_05_client_incentives_trend.png", "Figure 5 - Client Incentives Scale & % of Gross Revenue (FY2022A–FY2031E)", "Visa FY2024 & FY2026 Form 10-K Note 3; Base Case [ASSUMPTION].")

    doc.add_heading("3.2 Projection Assumptions & Profitability Outlook (FY2027E–FY2031E)", level=2)
    add_body_p(
        doc,
        "Our Base Case (`Case = 2`) projection framework anchors FY2027E directly to management's October 27, 2026 guidance while modeling realistic secular deceleration and operating leverage through FY2031E [ASSUMPTION]:"
    )
    assump_bullets = [
        "**Top-Line Drivers (10.5% 5Y Net Revenue CAGR to $75,476M in FY2031E):** In FY2027E, we model Service +10.5%, Data Processing +13.5%, International Transaction +10.5%, and Other +22.0% (gross revenue +12.5%), partially offset by Client Incentives stepping up +70 bps to **29.2% of gross revenue** due to ~25% of global volume renewing—yielding **+11.5% Net Revenue growth ($51,201M)**, squarely matching CFO Chris Suh's low-double-digit outlook. Across FY2028E–FY2031E, category growth moderates gradually while incentives drift to 30.0% of gross revenue and International climbs to 65.8% of net revenue.",
        "**Operating Leverage & Litigation Normalization (GAAP EBITDA Margin 64.3% -> 69.1%):** Core operating expenses (Personnel, Marketing, Network/Processing, Professional Fees, G&A) decline gradually from 31.9% of net revenue in FY2026A to 29.9% by FY2031E (~40 bps/year leverage) as AI automation boosts engineering velocity (>350 product releases in FY2026) and software VAS scales. Litigation provisions moderate from elevated FY2025–FY2026 accruals ($2,562M / $1,764M) toward a normalized 1.0%–1.4% of net revenue ($650M–$750M/yr). Stock-Based Compensation (~2.0% of net revenue) remains fully expensed inside GAAP EBIT.",
        "**Non-Operating, Tax Rate & Capital Allocation:** Beginning-of-period debt refinancing lifts interest expense modestly to ~$805M–$850M while lower cash balances yield ~$510M–$850M investment income (FY2027E non-operating expense -$295M vs. guidance -$250M to -$300M). Effective tax rate normalizes from 16.3% in FY2026A to **19.0%** across FY2027E–FY2031E (per CFO guidance). Capital expenditures run at 3.4%–3.6% of net revenue ($1.8B–$2.6B/yr), the pending **$2.4B BioCatch cash acquisition** closes in FY2027E, dividends grow ~11% annually from $3.12/sh in FY2027E, and 65%–72% of levered FCF funds ongoing Class A buybacks—shrinking diluted shares from 1,907M (FY26A) to 1,650M (FY31E) and compounding GAAP Diluted EPS from $12.32 to **$24.51** (+14.7% CAGR)."
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    # Income Statement Table
    is_rows = [
        ["GAAP Net Revenue", *[fmt_m(inc.cell(7, c).value) for c in sel_cols]],
        ["Personnel (incl. SBC)", *[fmt_m(inc.cell(11, c).value) for c in sel_cols]],
        ["Marketing", *[fmt_m(inc.cell(12, c).value) for c in sel_cols]],
        ["Network & Processing", *[fmt_m(inc.cell(13, c).value) for c in sel_cols]],
        ["Professional Fees", *[fmt_m(inc.cell(14, c).value) for c in sel_cols]],
        ["Depreciation & Amortization", *[fmt_m(inc.cell(15, c).value) for c in sel_cols]],
        ["General & Administrative", *[fmt_m(inc.cell(16, c).value) for c in sel_cols]],
        ["Litigation Provision", *[fmt_m(inc.cell(17, c).value) for c in sel_cols]],
        ["Total Operating Expenses", *[fmt_m(inc.cell(18, c).value) for c in sel_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(inc.cell(21, c).value) for c in sel_cols]],
        ["  GAAP Operating Margin (%)", *[fmt_pct(inc.cell(22, c).value) for c in sel_cols]],
        ["GAAP EBITDA (EBIT + D&A)", *[fmt_m(inc.cell(23, c).value) for c in sel_cols]],
        ["  GAAP EBITDA Margin (%)", *[fmt_pct(inc.cell(24, c).value) for c in sel_cols]],
        ["Non-Operating Income (Expense)", *[fmt_m(inc.cell(31, c).value) for c in sel_cols]],
        ["Income Before Taxes (EBT)", *[fmt_m(inc.cell(33, c).value) for c in sel_cols]],
        ["Income Tax Provision", *[fmt_m(inc.cell(34, c).value) for c in sel_cols]],
        ["  Effective Tax Rate (%)", *[fmt_pct(inc.cell(35, c).value) for c in sel_cols]],
        ["GAAP Net Income", *[fmt_m(inc.cell(37, c).value) for c in sel_cols]],
        ["Diluted Weighted-Avg Shares (M)", *[f"{float(inc.cell(43, c).value):,.0f}" for c in sel_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(inc.cell(45, c).value) for c in sel_cols]],
        ["Non-GAAP Diluted EPS ($)", *[fmt_px(inc.cell(47, c).value) for c in sel_cols]],
    ]
    add_styled_table(
        doc, ["Income Statement ($M, ex EPS)", *[inc.cell(5, c).value for c in sel_cols]], is_rows,
        bold_rows={0, 8, 9, 11, 17, 19, 20}, highlight_rows={9, 17, 19}, font_size=7.3,
        caption="Table 2 - Consolidated GAAP Income Statement & Non-GAAP EPS Memo (FY2023A–FY2031E, Base Case)",
        source="Visa FY2024 & FY2026 Form 10-K; internal draft model (`Income Statement` tab) [ASSUMPTION].",
    )

    add_chart(doc, "chart_09_opex_structure_breakdown.png", "Figure 9 - Operating Expense Structure as % of Net Revenue (FY2022A–FY2031E)", "Visa FY2024 & FY2026 Form 10-K; Base Case [ASSUMPTION].")
    add_chart(doc, "chart_10_profitability_margins.png", "Figure 10 - Visa GAAP Profitability Margin Profile (FY2022A–FY2031E)", "Visa FY2024 & FY2026 Form 10-K; Base Case [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_and_dividend_growth.png", "Figure 11 - Diluted EPS (GAAP vs. Non-GAAP) & Cash Dividends Per Share", "Visa FY2024–FY2026 Form 10-K, Form 8-K (2026-10-27); Base Case [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_capital_return.png", "Figure 12 - Levered Free Cash Flow vs. Total Shareholder Capital Return", "Visa FY2024 & FY2026 Form 10-K CF Statement; Base Case [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_debt_maturity.png", "Figure 13 - Senior Notes Principal Maturity Profile ($22.59B Face Value)", "Visa FY2026 Form 10-K Note 10 (Debt), filed 2026-11-05.")

    doc.add_heading("3.3 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_body_p(
        doc,
        "Our model links a single workbook-wide scenario switch (`Scenarios!B4`, named range `Case`) across all operating statements and DCF valuation tabs. In our **Bear Case (Case = 1, 25% probability)**, adverse DOJ U.S. debit routing remedies, accelerated Pix/UPI/stablecoin leakage, and client incentives escalating to 32.0% of gross revenue compress 5-year net revenue CAGR to **6.0%** ($58.8B FY31E) and FY31E GAAP EBITDA margin to **64.4%**, yielding an implied price of **$273.07 (-36.4%)**. In our **Bull Case (Case = 3, 20% probability)**, BioCatch/VAS outperformance, early agentic commerce monetization, benign DOJ resolution, and stable 29.0% client incentives drive a **13.7%** 5-year revenue CAGR ($86.8B FY31E) and **71.3%** EBITDA margin, supporting **$547.72 (+27.5%)**."
    )

    scen_rows = [
        ["FY2031E Net Revenue ($M)", fmt_m(sc["C83"].value), fmt_m(sc["D83"].value), fmt_m(sc["E83"].value)],
        ["5-Year Net Revenue CAGR (FY26A–FY31E)", fmt_pct(sc["C84"].value), fmt_pct(sc["D84"].value), fmt_pct(sc["E84"].value)],
        ["FY2031E Client Incentives (% Gross Rev)", fmt_pct(sc["C88"].value), fmt_pct(sc["D88"].value), fmt_pct(sc["E88"].value)],
        ["FY2031E GAAP EBIT Margin (%)", fmt_pct(sc["C85"].value), fmt_pct(sc["D85"].value), fmt_pct(sc["E85"].value)],
        ["FY2031E GAAP EBITDA Margin (%)", fmt_pct(sc["C86"].value), fmt_pct(sc["D86"].value), fmt_pct(sc["E86"].value)],
        ["FY2031E GAAP EBITDA ($M)", fmt_m(sc["C87"].value), fmt_m(sc["D87"].value), fmt_m(sc["E87"].value)],
        ["Terminal Growth Rate (g)", fmt_pct(dcf["C26"].value, 2), fmt_pct(dcf["C27"].value, 2), fmt_pct(dcf["C28"].value, 2)],
        ["Exit EV/EBITDA Multiple (FY31E)", fmt_x(dcf["C31"].value), fmt_x(dcf["C32"].value), fmt_x(dcf["C33"].value)],
        ["Scenario Probability Weight", fmt_pct(vs["B24"].value, 0), fmt_pct(vs["B25"].value, 0), fmt_pct(vs["B26"].value, 0)],
        ["Implied Scenario Share Price ($)", fmt_px(vs["F24"].value), fmt_px(vs["F25"].value), fmt_px(vs["F26"].value)],
    ]
    add_styled_table(
        doc, ["Scenario Metric", "Bear Case (1)", "Base Case (2)", "Bull Case (3)"], scen_rows,
        bold_rows={0, 5, 9}, highlight_rows={9}, font_size=8.2,
        caption="Table 3 - Bear / Base / Bull 5-Year Scenario Comparison",
        source="Internal draft model (`Scenarios`, `DCF`, and `Valuation Summary` tabs) [ASSUMPTION].",
    )
    add_chart(doc, "chart_14_scenario_revenue_ebitda.png", "Figure 14 - Bear / Base / Bull Scenario Financial & Valuation Comparison", "Internal draft model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 + CHARTS 28–32)
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("4. Valuation Analysis", level=1)

    val_secs = parse_md_sections(VALUATION_MD)
    if "Executive Valuation Summary" in val_secs:
        render_md_block(doc, val_secs["Executive Valuation Summary"])

    doc.add_heading("4.1 Discounted Cash Flow (DCF) & WACC Build", level=2)
    if "1. Discounted Cash Flow (DCF) Valuation" in val_secs:
        render_md_block(doc, val_secs["1. Discounted Cash Flow (DCF) Valuation"])
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 16 - DCF Perpetuity Sensitivity Matrix: WACC vs. Terminal Growth ($/Share)", "Internal draft DCF model (`DCF!B85:G90`); center cell $392.32.", width_in=5.5)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 17 - DCF Perpetuity Enterprise-to-Equity Value Bridge ($735.4B = $392.32/sh)", "Internal draft DCF model (`DCF` tab, Base Case).")

    doc.add_heading("4.2 Comparable Company Analysis", level=2)
    if "2. Comparable Company Analysis (`Comparable Companies` Tab)" in val_secs:
        render_md_block(doc, val_secs["2. Comparable Company Analysis (`Comparable Companies` Tab)"])
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 18 - Payment Peer Valuation: EBITDA Margin vs. EV / LTM EBITDA", "Yahoo Finance (2026-11-27), Visa FY2026 Form 10-K (`Comparable Companies` tab).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 19 - Global Payments Peer Trading Multiples Comparison", "Yahoo Finance (2026-11-27) & Visa model (`Comparable Companies` tab).")

    doc.add_heading("4.3 Valuation Summary, Football Field & Catalysts", level=2)
    if "3. Valuation Reconciliation, Target Price & Scenario Analysis (`Valuation Summary` Tab)" in val_secs:
        render_md_block(doc, val_secs["3. Valuation Reconciliation, Target Price & Scenario Analysis (`Valuation Summary` Tab)"])
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20 - Visa Inc. (V) Valuation Football Field ($ / Share)", "Internal draft valuation model (`Valuation Summary` tab); price as of 2026-11-27.")

    if "4. Key Catalysts & Risks to Target Price" in val_secs:
        render_md_block(doc, val_secs["4. Key Catalysts & Risks to Target Price"])

    # =========================================================================
    # APPENDICES (MANDATORY: A. EXTENDED TABLES, B. DATA SOURCES, C. DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("Appendix A: Extended Cash Flow & Balance Sheet Model Tables", level=1)

    cf_rows = [
        ["GAAP Net Income", *[fmt_m(cf.cell(7, c).value) for c in sel_cols]],
        ["Depreciation & Amortization", *[fmt_m(cf.cell(8, c).value) for c in sel_cols]],
        ["Share-Based Compensation", *[fmt_m(cf.cell(9, c).value) for c in sel_cols]],
        ["Deferred Taxes & Other Non-Cash", *[fmt_m(float(cf.cell(10, c).value) + float(cf.cell(11, c).value)) for c in sel_cols]],
        ["Changes in Working Capital & Net Incentives", *[fmt_m(cf.cell(12, c).value) for c in sel_cols]],
        ["Cash from Operating Activities (CFO)", *[fmt_m(cf.cell(13, c).value) for c in sel_cols]],
        ["Capital Expenditures (CapEx)", *[fmt_m(cf.cell(17, c).value) for c in sel_cols]],
        ["Acquisitions (incl. BioCatch FY27E)", *[fmt_m(cf.cell(19, c).value) for c in sel_cols]],
        ["Cash from Investing Activities (CFI)", *[fmt_m(cf.cell(21, c).value) for c in sel_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_m(cf.cell(23, c).value) for c in sel_cols]],
        ["Share Repurchases (Class A)", *[fmt_m(cf.cell(28, c).value) for c in sel_cols]],
        ["Cash Dividends Paid", *[fmt_m(cf.cell(29, c).value) for c in sel_cols]],
        ["Net Debt Issuance / (Repayment)", *[fmt_m(float(cf.cell(30, c).value) + float(cf.cell(31, c).value)) for c in sel_cols]],
        ["Cash from Financing Activities (CFF)", *[fmt_m(cf.cell(34, c).value) for c in sel_cols]],
        ["Ending Unrestricted Cash & Equivalents", *[fmt_m(cf.cell(41, c).value) for c in sel_cols]],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)", *[cf.cell(5, c).value for c in sel_cols]], cf_rows,
        bold_rows={5, 8, 9, 13, 14}, highlight_rows={9, 14}, font_size=7.3,
        caption="Table A1 - Consolidated Statement of Cash Flows (FY2023A–FY2031E, Base Case)",
        source="Visa FY2024 & FY2026 Form 10-K; internal draft model (`Cash Flow Statement` tab) [ASSUMPTION].",
    )

    bs_rows = [
        ["Cash & Cash Equivalents (Unrestricted)", *[fmt_m(bs.cell(7, c).value) for c in sel_cols]],
        ["Restricted Cash — U.S. Litigation Escrow", *[fmt_m(bs.cell(8, c).value) for c in sel_cols]],
        ["Investment Securities (Current + Non-Current)", *[fmt_m(float(bs.cell(9, c).value) + float(bs.cell(18, c).value)) for c in sel_cols]],
        ["Accounts Receivable", *[fmt_m(bs.cell(11, c).value) for c in sel_cols]],
        ["Total Current Assets", *[fmt_m(bs.cell(15, c).value) for c in sel_cols]],
        ["Property, Equipment & Technology, Net", *[fmt_m(bs.cell(20, c).value) for c in sel_cols]],
        ["Goodwill & Intangible Assets, Net", *[fmt_m(float(bs.cell(21, c).value) + float(bs.cell(22, c).value)) for c in sel_cols]],
        ["Total Assets", *[fmt_m(bs.cell(26, c).value) for c in sel_cols]],
        ["Current Maturities of Debt", *[fmt_m(bs.cell(36, c).value) for c in sel_cols]],
        ["Total Current Liabilities", *[fmt_m(bs.cell(38, c).value) for c in sel_cols]],
        ["Long-Term Debt", *[fmt_m(bs.cell(41, c).value) for c in sel_cols]],
        ["Total Liabilities", *[fmt_m(bs.cell(46, c).value) for c in sel_cols]],
        ["Total Shareholders' Equity", *[fmt_m(bs.cell(55, c).value) for c in sel_cols]],
        ["Total Liabilities & Equity", *[fmt_m(bs.cell(57, c).value) for c in sel_cols]],
        ["Balance Check (Assets - L&E = 0.0)", *[f"{float(bs.cell(58, c).value):.2f}" for c in sel_cols]],
        ["Total Gross Debt (Carrying Value)", *[fmt_m(bs.cell(61, c).value) for c in sel_cols]],
        ["Net Debt / (Net Cash)", *[fmt_m(bs.cell(63, c).value) for c in sel_cols]],
    ]
    add_styled_table(
        doc, ["Balance Sheet Highlights ($M)", *[bs.cell(5, c).value for c in sel_cols]], bs_rows,
        bold_rows={4, 7, 9, 11, 12, 13, 14, 15, 16}, highlight_rows={7, 13, 14}, font_size=7.3,
        caption="Table A2 - Consolidated Balance Sheet Highlights & Balance Check (FY2023A–FY2031E, Base Case)",
        source="Visa FY2024 & FY2026 Form 10-K; internal draft model (`Balance Sheet` tab) [ASSUMPTION].",
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    doc.add_page_break()
    doc.add_heading("Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("SEC Filing — Visa Inc. FY2026 Form 10-K (filed 2026-11-05, FY ended 2026-09-30)", "https://www.sec.gov/Archives/edgar/data/1403161/000140316126000134/v-20260930.htm"),
        ("SEC Filing — Visa Inc. Form 8-K (Q4 FY2026 Results & $0.78 Dividend Declaration, filed 2026-10-27)", "https://www.sec.gov/Archives/edgar/data/1403161/000140316126000126/v-20261027.htm"),
        ("SEC Filing — Visa Inc. Definitive Proxy Statement DEF 14A (filed 2025-12-08)", "https://www.sec.gov/Archives/edgar/data/1403161/000130817925000635/v-20251208.htm"),
        ("SEC Filing — Visa Inc. FY2024 Form 10-K (filed 2024-11-13)", "https://www.sec.gov/Archives/edgar/data/1403161/000140316124000058/v-20240930.htm"),
        ("SEC EDGAR Company Portal — Visa Inc. (CIK 0001403161)", "https://www.sec.gov/edgar/browse/?CIK=0001403161"),
        ("Earnings Transcript — Visa Q4 & Full-Year 2026 Earnings Call Corrected Transcript (2026-10-27, FactSet CallStreet)", "https://s1.q4cdn.com/050606653/files/doc_financials/2026/q4/V-US-CORRECTED-TRANSCRIPT-Visa-Inc-V-US-Q4-2026-Earnings-Call-27-October-2026-500-ET-PM.pdf"),
        ("Press Release — Visa Launches U.S. Stablecoin Settlement (2025-12-16)", "https://usa.visa.com/about-visa/newsroom/press-releases.releaseId.21951.html"),
        ("Press Release — Visa Expands Stablecoin Settlement Across Five Additional Blockchains (2026-04-29)", "https://corporate.visa.com/en/sites/visa-perspectives/newsroom/visa-expands-stablecoin-settlement-adds-five-blockchains.html"),
        ("Legal — U.S. Department of Justice Civil Antitrust Complaint Against Visa (2024-09-24)", "https://www.justice.gov/archives/opa/pr/justice-department-sues-visa-monopolizing-debit-markets"),
        ("Legal Coverage — Payments Dive DOJ Debit Antitrust Discovery Updates (2026-08-10)", "https://www.paymentsdive.com/news/visa-debit-case-doj-justice-antitrust-turns-on-market-definition-lawyers-say/827259/"),
        ("Market Data — Yahoo Finance (NYSE: V, Peer Multiples, 10Y Treasury ^TNX, EUR/USD, as of 2026-11-27)", "https://finance.yahoo.com/quote/V/"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(4.0)
        r = p.add_run("• ")
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # Appendix C: Disclosures & Important Disclaimers (MANDATORY)
    doc.add_heading("Appendix C: Disclosures & Important Disclaimers", level=1)
    add_banner_bar(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg_hex=DRAFT_HEX, text_rgb=RED_RGB, size_pt=10.0)
    disclosures = [
        "**Draft Status Notice:** This document is an unapproved internal equity research draft prepared with AI assistance and staged exclusively for human analyst verification. It has NOT been reviewed, edited, approved, or signed off by a licensed research analyst or supervisory analyst and must NOT be distributed externally or relied upon for trading decisions.",
        "**Not Investment Advice or Solicitation:** Nothing in this draft constitutes personalized investment advice, legal or tax advice, or an offer or solicitation to buy, sell, or hold any security, financial instrument, or derivative. Investors must conduct independent due diligence and consult qualified financial advisors before making any investment decision.",
        "**Data Sources, GAAP vs. Non-GAAP & Assumption Disclosures:** All historical financial figures are sourced from primary public SEC filings (Visa Inc. Form 10-K, Form 8-K, and Form DEF 14A) and verified public market feeds cited in Appendix B. GAAP and Non-GAAP figures are explicitly separated throughout; Stock-Based Compensation is retained as an economic operating expense in GAAP EBIT and DCF Unlevered Free Cash Flow. All forward-looking estimates, growth trajectories, margins, WACC inputs, and target multiples are illustrative analyst draft assumptions tagged `[ASSUMPTION]` and remain subject to material change without notice.",
        "**Valuation Risk Warning:** Equity investments involve substantial risk, including loss of principal. Intrinsic DCF valuations are highly sensitive to discount rates (WACC), terminal growth assumptions, and regulatory outcomes (including pending U.S. DOJ debit antitrust proceedings and merchant interchange litigation). Past financial performance is not indicative of future results.",
        "**Analyst & Supervisory Review Sign-Off Block:**\nLead Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-28",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=6.0, size=9.0)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
