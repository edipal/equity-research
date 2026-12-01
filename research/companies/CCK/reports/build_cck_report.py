#!/usr/bin/env python3
"""
Crown Holdings, Inc. (NYSE: CCK) — Task 5 Institutional Initiation Report Assembler (.docx)
Integrates Task 1 prose, Task 2/3 LibreOffice-recalculated Excel tables (data_only=True),
all 25 Task 4 300-DPI PNG charts (<= 6.0" width), clickable hyperlinks, TOC field,
and mandatory Disclosures & Important Disclaimers appendix.
Zero raw markdown tokens (#, **, backticks) permitted in rendered text.
"""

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

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/CCK/models/CCK_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = REPO / "research/companies/CCK/reports/CCK_Research_Document_2026-11-30.md"
VALUATION_MD = REPO / "research/companies/CCK/reports/CCK_Valuation_Analysis_2026-11-30.md"
THESIS_MD = REPO / "research/companies/CCK/thesis.md"
CHARTS_DIR = REPO / "research/companies/CCK/reports/charts"
OUT_DOCX = REPO / "research/companies/CCK/reports/CCK_Initiation_Report_2026-11-30.docx"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LT_GREY_HEX = "F2F2F2"
BANNER_RED_HEX = "FCE4D6"


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str):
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


def add_rich_runs(p, text: str, font_size: float = 9.8, default_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly with zero raw markdown tokens left."""
    # Clean backticks first (keep clean text)
    clean = text.replace("`", "")
    # Split on **...** and *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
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
            # Strip any stray unmatched asterisks
            r = p.add_run(tok.replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None,
                     font_size: float = 8.2, bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None, right_align_from: int = 1):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 65, 65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_bld = i in bold_rows or is_hl
        bg = MED_BLUE_HEX if is_hl else (LT_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, 42, 42, 65, 65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "").strip()
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(caption)
    r_cap.font.name = "Calibri"
    r_cap.font.size = Pt(9.5)
    r_cap.font.bold = True
    r_cap.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    r_src = p_src.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(8.0)
    r_src.font.italic = True
    r_src.font.color.rgb = GREY_RGB


def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text: str):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text: str, space_after: float = 4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=9.5)
    return p


def add_bullet(doc, text: str, marker: str = "• "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    r_m = p.add_run(marker)
    r_m.font.name = "Calibri"
    r_m.font.size = Pt(9.5)
    r_m.font.bold = True
    r_m.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=9.5)
    return p


def render_markdown_section(doc, md_text: str, chart_hooks: dict[str, list[tuple]] | None = None):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word styles."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            title = ln[5:].strip()
            add_h3(doc, title)
            i += 1
        elif ln.startswith("### "):
            title = ln[4:].strip()
            add_h2(doc, title)
            i += 1
        elif ln.startswith("## "):
            title = ln[3:].strip()
            add_h1(doc, title)
            if title in chart_hooks:
                for ch in chart_hooks[title]:
                    add_chart(doc, *ch)
            i += 1
        elif ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|"):
            # Parse markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            bold_idx = set()
            hl_idx = set()
            for r_raw in tbl_lines[2:]:
                cols = [c.strip() for c in r_raw.strip("|").split("|")]
                if len(cols) < len(hdrs):
                    cols += [""] * (len(hdrs) - len(cols))
                cols = cols[:len(hdrs)]
                r_idx = len(body_rows)
                if any(k in cols[0] for k in ("Total", "Median", "Blended", "Crown Holdings", "Prob.-Weighted", "12-Month")):
                    bold_idx.add(r_idx)
                if any(k in cols[0] for k in ("Total Consolidated", "Crown Holdings (`CCK`)", "12-Month Price Target")):
                    hl_idx.add(r_idx)
                body_rows.append(cols)
            fs = 7.4 if len(hdrs) >= 8 else 8.0
            add_styled_table(doc, hdrs, body_rows, font_size=fs, bold_rows=bold_idx, highlight_rows=hl_idx)
        elif re.match(r"^[-*]\s+", ln):
            add_bullet(doc, re.sub(r"^[-*]\s+", "", ln))
            i += 1
        elif re.match(r"^\d+\.\s+", ln):
            m = re.match(r"^(\d+\.)\s+(.*)", ln)
            add_bullet(doc, m.group(2), marker=f"{m.group(1)} ")
            i += 1
        else:
            # Italic source footnote line
            if ln.startswith("*") and ln.endswith("*") and ("Source:" in ln or "Note:" in ln or "CCK Forward" in ln):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(5)
                r = p.add_run(ln.strip("*").replace("`", ""))
                r.font.name = "Calibri"
                r.font.size = Pt(8.0)
                r.font.italic = True
                r.font.color.rgb = GREY_RGB
            else:
                add_body(doc, ln)
            i += 1


def fmt_m(v):
    if v is None:
        return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v):
    if v is None:
        return "—"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None:
        return "—"
    return f"${v:.2f}" if v >= 0 else f"(${abs(v):.2f})"


def fmt_x(v):
    if v is None:
        return "—"
    return f"{v:.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure margins (0.75" left/right gives 7.0" usable width; charts capped <= 6.0" per spec)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("INITIATING COVERAGE  |  Crown Holdings, Inc. (NYSE: CCK)  |  BUY  |  12M Target: $151.00  |  DRAFT")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.0)
        rh.font.color.rgb = GREY_RGB

        # Running Footer (Pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.8)
        rf1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(7.8)
        rf2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        add_field(r_np, "NUMPAGES")

        # First page footer
        fftr = sec.first_page_footer.paragraphs[0]
        fftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rff = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | Page 1")
        rff.font.name = "Calibri"
        rff.font.size = Pt(7.8)
        rff.font.bold = True
        rff.font.color.rgb = RED_RGB

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER SHEET
    # =========================================================================
    # Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.cell(0, 0)
    set_cell_bg(c_dr, BANNER_RED_HEX)
    set_cell_margins(c_dr, 40, 40, 80, 80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0)
    p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"
    r_dr.font.size = Pt(8.5)
    r_dr.font.bold = True
    r_dr.font.color.rgb = RED_RGB

    # Main Title Header Banner (INITIATING COVERAGE)
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
    c_l.width, c_r.width = Inches(4.7), Inches(2.3)
    set_cell_bg(c_l, NAVY_HEX)
    set_cell_bg(c_r, NAVY_HEX)
    set_cell_margins(c_l, 80, 80, 110, 80)
    set_cell_margins(c_r, 80, 80, 80, 110)

    pl1 = c_l.paragraphs[0]
    pl1.paragraph_format.space_before = Pt(0)
    pl1.paragraph_format.space_after = Pt(2)
    rl1 = pl1.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH")
    rl1.font.name = "Calibri"
    rl1.font.size = Pt(9.0)
    rl1.font.bold = True
    rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)

    pl2 = c_l.add_paragraph()
    pl2.paragraph_format.space_before = Pt(0)
    pl2.paragraph_format.space_after = Pt(2)
    rl2 = pl2.add_run("Crown Holdings, Inc. (NYSE: CCK)")
    rl2.font.name = "Calibri"
    rl2.font.size = Pt(17.5)
    rl2.font.bold = True
    rl2.font.color.rgb = WHITE_RGB

    pl3 = c_l.add_paragraph()
    pl3.paragraph_format.space_before = Pt(0)
    pl3.paragraph_format.space_after = Pt(0)
    rl3 = pl3.add_run("Post-Expansion FCF Harvest, 2.5x Leverage Buyback Pivot & Unwarranted 2.6x Discount to Ball")
    rl3.font.name = "Calibri"
    rl3.font.size = Pt(9.2)
    rl3.font.italic = True
    rl3.font.color.rgb = WHITE_RGB

    pr1 = c_r.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr1.paragraph_format.space_before = Pt(0)
    pr1.paragraph_format.space_after = Pt(2)
    rr1 = pr1.add_run("RATING: BUY")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(14.5)
    rr1.font.bold = True
    rr1.font.color.rgb = RGBColor(0xA9, 0xDF, 0xBF)

    pr2 = c_r.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr2.paragraph_format.space_before = Pt(0)
    pr2.paragraph_format.space_after = Pt(2)
    rr2 = pr2.add_run("12M Target: $151.00 (+22.1%)")
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(10.5)
    rr2.font.bold = True
    rr2.font.color.rgb = WHITE_RGB

    pr3 = c_r.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr3.paragraph_format.space_before = Pt(0)
    pr3.paragraph_format.space_after = Pt(0)
    rr3 = pr3.add_run("Date: 2026-11-30\n[ANALYST NAME — REVIEW REQUIRED]")
    rr3.font.name = "Calibri"
    rr3.font.size = Pt(7.8)
    rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Valuation Strip Table (Page 1)
    strip_headers = ["Spot Price (11/30/26)", "12M Target / Return", "52W Intraday Range", "Market Cap / EV", "LTM / FY27E EV/EBITDA", "FY27E P/E / FCF Yield"]
    strip_vals = [["$123.64", "$151.00 (+22.1% / +23.3% TR)", "$91.31 – $126.36", "$13.43B / $19.18B", "9.1x / 8.8x", "13.0x / 6.9%"]]
    add_styled_table(doc, strip_headers, strip_vals, font_size=7.8, bold_rows={0}, right_align_from=0)

    # 4 Quantified Square-Bullet Key Takeaways on Page 1
    p_th_hdr = doc.add_paragraph()
    p_th_hdr.paragraph_format.space_before = Pt(2)
    p_th_hdr.paragraph_format.space_after = Pt(2)
    r_th = p_th_hdr.add_run("INVESTMENT SUMMARY — INITIATING WITH BUY RATING & $151.00 TARGET PRICE")
    r_th.font.name = "Calibri"
    r_th.font.size = Pt(9.8)
    r_th.font.bold = True
    r_th.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**CapEx Harvest Drives $5.83B Cumulative FY26E–FY30E Levered FCF:** Following its $2.45B FY21–FY23 beverage can expansion wave, Crown cut CapEx to $403M–$413M in FY24–FY25 and guides ~$550M in FY26E (Brazil, Greece, Spain, and >90%-contracted Unnao, India) before normalizing to $479M–$495M (~3.1%–3.25% of sales), generating $932M–$1,344M/yr in levered FCF [ASSUMPTION].",
        "**2.5x Leverage Pivot Fuels 5%–6% Annual Share Count Shrinkage:** With Q3 2026 Adjusted Net Leverage at 2.45x (2.5x reported), senior bank debt extended to March 2031 (SOFR+100 bps), and zero bond maturities until 2028, Crown repurchased $505M in FY25 and $598M in 9M 2026 (-6.3% YoY shares) and hiked its dividend +34.6% to $1.40/sh; we model $3.43B in FY26E–FY30E buybacks driving Adjusted EPS from $8.45 (FY26E) to $13.26 (FY30E).",
        "**Aluminum Pass-Through Hides Secular Margin & Volume Momentum:** Global beverage can shipments rose +5%/+5%/+6% across Q1–Q3 2026; Q3's $405M aluminum pass-through optically compressed percentage margins while Middle East inflation (-$17M) weighed on Q3 segment income. Late-2026 LME easing (-20% off peak) plus April 1, 2027 contractual PPI look-back resets set up +150 bps GAAP EBITDA margin expansion through FY30E (14.6% -> 16.1%).",
        "**Compelling 2.6x EV/EBITDA Discount to Ball Corp. (BALL):** CCK earns $2,110M LTM GAAP EBITDA (15.3% margin) vs. BALL's $2,096M (13.8% margin), yet trades at 9.1x vs. 11.7x LTM EV/EBITDA. Our $151.00 target blends 50% Perpetuity DCF ($169.19; $161.00 economic-NCI-adjusted; WACC 8.16%, g 2.25%), 30% FY27E EV/EBITDA Comps ($138.87 at 9.59x sub-group median), and 20% FY27E Forward P/E ($122.48 at 12.87x 9-peer median).",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.05
        rm = p.add_run("■ ")
        rm.font.name = "Calibri"
        rm.font.size = Pt(8.3)
        rm.font.color.rgb = NAVY_RGB
        add_rich_runs(p, b, font_size=8.3)

    # Figure 1 Stock Chart on Page 1 (sized cleanly so all 7 Financial Summary rows fit on Page 1!)
    p_fig1 = doc.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(1)
    p_fig1.paragraph_format.space_after = Pt(2)
    p_fig1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.55))

    # Page 1 Financial Summary Table (FY2023A–FY2028E extracted from Excel!)
    cols_p1 = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, ex-EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in cols_p1],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(12, c).value) for c in cols_p1],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(38, c).value) for c in cols_p1],
        ["GAAP EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(39, c).value) for c in cols_p1],
        ["Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in cols_p1],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(22, c).value) for c in cols_p1],
        ["Adjusted Net Leverage (x)"] + [fmt_x(ws_bs.cell(47, c).value) for c in cols_p1],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.05, 0.82, 0.82, 0.82, 0.83, 0.83, 0.83], font_size=7.6, bold_rows={0, 2, 4, 5}, highlight_rows={4})

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(10)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_tn = doc.add_paragraph()
    r_tn = p_tn.add_run("Note: Table of Contents updates automatically in Microsoft Word and upon LibreOffice PDF rendering. All forward financial estimates are analyst projections tagged [ASSUMPTION].")
    r_tn.font.name = "Calibri"
    r_tn.font.size = Pt(8.5)
    r_tn.font.italic = True
    r_tn.font.color.rgb = GREY_RGB

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & DISCONFIRMING EVIDENCE
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "SECTION 1: INVESTMENT THESIS & CATALYST FRAMEWORK")
    thesis_txt = THESIS_MD.read_text(encoding="utf-8")
    # Strip top header metadata block up to ## 1. HEADLINE
    t_body = thesis_txt[thesis_txt.find("## 1. HEADLINE"):]
    t_body = t_body[:t_body.rfind("\n---")]
    # Demote ## -> ### so they sit cleanly under Section 1
    t_body = re.sub(r"^## ", "### ", t_body, flags=re.MULTILINE)
    render_markdown_section(doc, t_body)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "SECTION 2: COMPANY 101 — BUSINESS, INDUSTRY & COMPETITIVE ANALYSIS")
    res_txt = RESEARCH_MD.read_text(encoding="utf-8")
    r_start = res_txt.find("## 1. COMPANY OVERVIEW")
    r_end = res_txt.find("## 10. DATA SOURCES")
    r_body = res_txt[r_start:r_end].strip()

    # Map inline charts into Company 101 sections
    c101_charts = {
        "4. PRODUCTS & SERVICES": [
            ("chart_05_product_mix_fy2025.png", "Figure 5 — FY2025 Net Sales by Major Product Line ($12,365M Total)", "Crown Holdings FY2025 Form 10-K (filed 2026-02-27), Note Z.", 5.8),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_16_competitive_margin_vs_multiple.png", "Figure 16 — Peer Benchmarking: LTM EBITDA Margin vs. LTM EV/EBITDA Multiple", "Yahoo Finance & CCK_Financial_Model_2026-11-30.xlsx (Comparable Companies, 2026-11-30).", 5.85),
        ],
        "8. MARKET OPPORTUNITY (TAM / SAM / SOM)": [
            ("chart_15_tam_sam_som_opportunity.png", "Figure 15 — Global Metal & Transit Packaging Market Opportunity (2026E)", "Analyst synthesis [ASSUMPTION] from CMI, Metal Packaging Europe, and public peer filings.", 5.8),
        ],
        "9. RISK ASSESSMENT": [
            ("chart_19_pension_asbestos_derisking.png", "Figure 19 — Legacy Balance Sheet De-Risking: Pension Buyouts & Asbestos Containment", "FY2023 & FY2025 Form 10-K (Note S) and Q3 2026 Form 10-Q (Note I).", 6.0),
        ],
    }
    render_markdown_section(doc, r_body, chart_hooks=c101_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL PERFORMANCE, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Performance & Aluminum Pass-Through Dynamics (FY2021A–LTM Q3 2026A)")
    add_body(doc,
        "Evaluating Crown Holdings' historical income statement requires separating **pass-through metal price volatility** from **underlying unit conversion economics**. Between FY2021 and FY2025, consolidated net sales rose from $11,394 million to $12,365 million (+2.1% nominal CAGR), masking a sharp aluminum-driven spike to $12,943 million in FY2022 followed by pass-through deflation in FY2023–FY2024 ($12,010 million and $11,801 million). Over the same five-year span, however, GAAP operating income expanded from $1,363 million (12.0% margin) to $1,553 million (12.6% margin) and Total Segment Income compounded from $1,500 million to $1,784 million (+18.9% cumulative; FY2023 & FY2025 Form 10-Ks). Through the first nine months of 2026, consolidated net sales surged +15.2% YoY to $10,638 million (lifting LTM Q3 2026 revenue to $13,765 million and LTM Adjusted EBITDA to $2,130 million), propelled by +5% to +6% global beverage can volume growth and $405 million of Q3 aluminum pass-throughs alone (Q3 2026 Form 10-Q; Q3 2026 Earnings Release)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales & YoY Growth (FY2021A–FY2030E)", "CCK FY2021–FY2025 10-Ks, Q3 2026 10-Q & CCK_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_h2(doc, "3.2 Segment Revenue, Geographic Footprint & Operating Profit Reconciliation")
    add_body(doc,
        "Crown manages its global operations across four reportable segments — **Americas Beverage** (45.4% of FY2025 sales), **European Beverage** (18.8%), **Asia Pacific** (8.9%), and **Transit Packaging / Signode** (16.4%) — plus **Other** (10.5%, comprising North America tinplate food/aerosol cans and beverage tooling/equipment). In our integrated financial model, all four segments plus Other reconcile with **0.00 variance** to consolidated Net Sales and, after Corporate & Unallocated costs (-$169M in FY2025), Intangibles Amortization (-$148M), and Restructuring (-$83M), reconcile with **0.00 variance** to GAAP Operating Income ($1,553M in FY2025; $1,645M LTM Q3 2026). Looking forward [ASSUMPTION], we forecast Base Case consolidated net sales rising +13.9% in FY2026E to $14,087 million (anchored to 9M 2026 actuals of $10,638M), moderating to +1.4% in FY2027E ($14,282M) as LME aluminum normalization offsets +3%–4% beverage can volume growth, and compounding at +3.2%–3.3% annually through FY2030E ($15,702M) as Brazil, Greece, Spain, and Northern India (Unnao) expansions ramp."
    )

    # Excel-Extracted Segment Revenue & Segment Income Table (FY23A–FY30E)
    cols_8 = [4, 5, 6, 8, 9, 10, 11, 12]
    hdr_8 = ["Segment Revenue & Income ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    seg_rows = [
        ["Americas Beverage Sales"] + [fmt_m(ws_rev.cell(6, c).value) for c in cols_8],
        ["European Beverage Sales"] + [fmt_m(ws_rev.cell(7, c).value) for c in cols_8],
        ["Asia Pacific Sales"] + [fmt_m(ws_rev.cell(8, c).value) for c in cols_8],
        ["Transit Packaging (Signode) Sales"] + [fmt_m(ws_rev.cell(9, c).value) for c in cols_8],
        ["Other (NA Tinplate & Tooling) Sales"] + [fmt_m(ws_rev.cell(10, c).value) for c in cols_8],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev.cell(11, c).value) for c in cols_8],
        ["Americas Beverage Segment Income"] + [fmt_m(ws_rev.cell(29, c).value) for c in cols_8],
        ["European Beverage Segment Income"] + [fmt_m(ws_rev.cell(30, c).value) for c in cols_8],
        ["Asia Pacific Segment Income"] + [fmt_m(ws_rev.cell(31, c).value) for c in cols_8],
        ["Transit Packaging Segment Income"] + [fmt_m(ws_rev.cell(32, c).value) for c in cols_8],
        ["Other Segment Income"] + [fmt_m(ws_rev.cell(33, c).value) for c in cols_8],
        ["Corporate & Unallocated (incl. SBC)"] + [fmt_m(ws_rev.cell(34, c).value) for c in cols_8],
        ["Total Segment Income"] + [fmt_m(ws_rev.cell(35, c).value) for c in cols_8],
        ["Less: Intangibles Amort. & Restr."] + [fmt_m((ws_rev.cell(36, c).value or 0) + (ws_rev.cell(37, c).value or 0)) for c in cols_8],
        ["Reconciled GAAP Operating Income"] + [fmt_m(ws_rev.cell(38, c).value) for c in cols_8],
    ]
    add_styled_table(doc, hdr_8, seg_rows, font_size=7.4, bold_rows={5, 12, 14}, highlight_rows={5, 14})

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Net Sales by Reportable Operating Segment (FY2021A–FY2030E)", "CCK FY2021–FY2025 10-K Note Z & CCK_Financial_Model_2026-11-30.xlsx (Revenue Model) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Net Sales by Geography (FY2021A–FY2030E; 61% Non-U.S.)", "CCK FY2021–FY2025 10-K Note Z & Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_06_segment_income_and_margins.png", "Figure 6 — Segment Profitability Mix & Operating Margin Evolution (FY2021A–FY2030E)", "CCK 10-K Note Z & CCK_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_h2(doc, "3.3 Profitability Margins, SBC Treatment & EPS Compounding")
    add_body(doc,
        "In strict accordance with institutional GAAP standards, we treat **Stock-Based Compensation ($48M in FY2025A; $48M–$53M across FY2026E–FY2030E)** as a real economic operating expense embedded within SG&A — never adding back SBC to GAAP EBIT, GAAP EBITDA, or DCF Unlevered Free Cash Flow. In FY2026E, high aluminum pass-through revenue and $17M of Q3 Middle East geopolitical cost friction create a temporary optical dip in GAAP EBITDA margin (14.6% vs. 16.2% in FY2025A). Beginning April 1, 2027, contractual PPI inflation escalators across North America and Europe recover non-metal cost inflation while normalizing LME prices shrink the revenue denominator, driving steady GAAP EBITDA margin expansion to **15.2% in FY2027E** and **16.1% by FY2030E** ($2,531M GAAP EBITDA; $2,046M GAAP EBIT) [ASSUMPTION]. Combined with 5%–6% annual share count reduction, **Adjusted Diluted EPS** compounds from **$8.45 in FY2026E** (squarely inside management's $8.35–$8.45 Q3 guidance) to **$9.52 in FY2027E** (+12.7% YoY) and **$13.26 by FY2030E** (+11.9% 4-year CAGR)."
    )

    # Full Projected Income Statement Summary Table (FY23A–FY30E)
    is_rows = [
        ["Net Sales"] + [fmt_m(ws_is.cell(6, c).value) for c in cols_8],
        ["Cost of Products Sold (ex-D&A)"] + [fmt_m(ws_is.cell(7, c).value) for c in cols_8],
        ["Gross Profit (ex-D&A)"] + [fmt_m(ws_is.cell(8, c).value) for c in cols_8],
        ["Depreciation & Amortization"] + [fmt_m(ws_is.cell(9, c).value) for c in cols_8],
        ["Selling & Admin. Expense (incl. SBC)"] + [fmt_m(ws_is.cell(10, c).value) for c in cols_8],
        ["Restructuring & Other, net"] + [fmt_m(ws_is.cell(11, c).value) for c in cols_8],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(12, c).value) for c in cols_8],
        ["Net Interest & Other Non-Op."] + [fmt_m((ws_is.cell(19, c).value or 0) - (ws_is.cell(12, c).value or 0)) for c in cols_8],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(19, c).value) for c in cols_8],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(20, c).value) for c in cols_8],
        ["Consolidated Net Income"] + [fmt_m(ws_is.cell(23, c).value) for c in cols_8],
        ["Less: Net Income to NCI (JVs)"] + [fmt_m(ws_is.cell(24, c).value) for c in cols_8],
        ["Net Income Attributable to CCK"] + [fmt_m(ws_is.cell(25, c).value) for c in cols_8],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(38, c).value) for c in cols_8],
        ["Adjusted EBITDA (Mgmt. Basis)"] + [fmt_m(ws_is.cell(40, c).value) for c in cols_8],
        ["Diluted Shares Outstanding (M)"] + [f"{ws_is.cell(28, c).value:.1f}" for c in cols_8],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(30, c).value) for c in cols_8],
        ["Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in cols_8],
    ]
    add_styled_table(doc, ["Income Statement ($M, ex-EPS)"] + hdr_8[1:], is_rows, font_size=7.2, bold_rows={0, 6, 12, 13, 16, 17}, highlight_rows={6, 13, 17})

    add_chart(doc, "chart_07_ebit_and_ebitda_margins.png", "Figure 7 — Profitability Margin Trajectory: EBIT, GAAP EBITDA & Adjusted EBITDA", "CCK 10-Ks, Q3 2026 ER & CCK_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_10_diluted_share_count_eps.png", "Figure 10 — Share Count Reduction & EPS Compounding (FY2021A–FY2030E)", "CCK 10-Ks & Income Statement Model [ASSUMPTION].")

    add_h2(doc, "3.4 Post-Expansion CapEx Inflection, Free Cash Flow & Balance Sheet Strength")
    add_body(doc,
        "The single most powerful driver of Crown's equity re-rating is its structural **capital intensity inflection**. After investing $2,448 million in FY2021–FY2023 CapEx to expand global beverage can capacity past 100 billion units, capital spending stepped down to $403 million in FY2024 and $413 million in FY2025, boosting levered FCF (CFO minus CapEx) from -$36 million in FY2022 to $789 million in FY2024 and $1,117 million in FY2025. For FY2026E, management guides ~$550 million in CapEx (funding high-ROIC lines in Brazil, Greece, Spain, and Northern India) and **at least $950 million in Adjusted FCF** (Q3 2026 Earnings Release). Our Base Case models FY2026E levered FCF of **$932 million** (plus ~$25M swap interest in investing = ~$957M Adjusted FCF), climbing to **$1,055 million in FY2027E** and **$1,344 million by FY2030E** ($5,825M cumulative 5-year FCF) [ASSUMPTION]. With Adjusted Net Leverage already at Crown's **2.5x** target, bank facilities extended to **March 2031** at SOFR/EURIBOR + 100 bps, and zero senior note maturities until 2028, Crown can simultaneously deploy **$3,425 million into FY2026E–FY2030E share buybacks**, grow its common dividend from $1.40 to $1.72/share, and organically reduce net leverage to **1.69x** by FY2030E."
    )

    cf_bs_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(16, c).value) for c in cols_8],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(18, c).value) for c in cols_8],
        ["Levered Free Cash Flow (CFO-CapEx)"] + [fmt_m(ws_cf.cell(22, c).value) for c in cols_8],
        ["Common Share Repurchases"] + [fmt_m(ws_cf.cell(25, c).value) for c in cols_8],
        ["Common Dividends Paid"] + [fmt_m(ws_cf.cell(26, c).value) for c in cols_8],
        ["Dividends Paid to NCI (JVs)"] + [fmt_m(ws_cf.cell(27, c).value) for c in cols_8],
        ["Ending Unrestricted Cash"] + [fmt_m(ws_bs.cell(6, c).value) for c in cols_8],
        ["Total Gross Debt (ex-Op. Leases)"] + [fmt_m(ws_bs.cell(44, c).value) for c in cols_8],
        ["Net Debt (Gross Debt - Cash)"] + [fmt_m(ws_bs.cell(45, c).value) for c in cols_8],
        ["Total Assets"] + [fmt_m(ws_bs.cell(17, c).value) for c in cols_8],
        ["Total Equity (incl. NCI)"] + [fmt_m(ws_bs.cell(39, c).value) for c in cols_8],
        ["Adjusted Net Leverage (x)"] + [fmt_x(ws_bs.cell(47, c).value) for c in cols_8],
        ["Balance Sheet Check (A - L - E)"] + [f"${ws_bs.cell(41, c).value:.2f}" for c in cols_8],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + hdr_8[1:], cf_bs_rows, font_size=7.3, bold_rows={0, 2, 7, 8, 11, 12}, highlight_rows={2, 11})

    add_chart(doc, "chart_08_capex_inflection_and_fcf.png", "Figure 8 — Post-Expansion CapEx Inflection Driving $1B+ Annual Free Cash Flow", "CCK FY2021–FY2025 10-Ks, Q3 2026 Guidance & Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_09_capital_allocation_buybacks.png", "Figure 9 — Capital Return Pivot: Share Buybacks, Dividends & NCI Distributions", "CCK FY2021–FY2025 10-Ks & Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_11_net_leverage_and_debt.png", "Figure 11 — Balance Sheet Deleveraging & Net Leverage Trajectory (FY2021A–FY2030E)", "CCK 10-Ks, Q3 2026 ER & Balance Sheet Model [ASSUMPTION].")
    add_chart(doc, "chart_12_debt_maturity_profile.png", "Figure 12 — Q3 2026 Debt Maturity Wall ($5,893M Principal; Zero Bond Maturities Until 2028)", "Crown Holdings Q3 2026 Form 10-Q (filed 2026-10-28), Note L.")
    add_chart(doc, "chart_13_working_capital_cycle.png", "Figure 13 — Working Capital Efficiency & Cash Conversion Cycle (DSO/DIO/DPO)", "CCK 10-Ks & Balance Sheet Model [ASSUMPTION].")
    add_chart(doc, "chart_14_scenarios_revenue_ebitda.png", "Figure 14 — Bear / Base / Bull Financial Trajectories (GAAP EBITDA & Levered FCF)", "CCK_Financial_Model_2026-11-30.xlsx (Scenarios Case 1/2/3 Audited Outputs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 SYNTHESIS + VALUATION CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "SECTION 4: VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    val_txt = VALUATION_MD.read_text(encoding="utf-8")
    v_start = val_txt.find("## 1. EXECUTIVE VALUATION SUMMARY")
    v_body = val_txt[v_start:val_txt.rfind("\n---")].strip()
    # Demote ## -> ### so they sit cleanly under Section 4
    v_body = re.sub(r"^### ", "#### ", v_body, flags=re.MULTILINE)
    v_body = re.sub(r"^## ", "### ", v_body, flags=re.MULTILINE)
    render_markdown_section(doc, v_body)

    # Embed all Valuation charts right after Valuation sections
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 24 — Crown Holdings (CCK) Valuation Football Field Summary ($151.00 12M Target)", "CCK_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) [ASSUMPTION].")
    add_chart(doc, "chart_30_dcf_value_bridge_waterfall.png", "Figure 23 — DCF Enterprise-to-Equity Value Waterfall (Base Case, $169.19/share)", "CCK_Financial_Model_2026-11-30.xlsx (DCF tab); 108.591M TSM diluted shares [ASSUMPTION].")
    add_chart(doc, "chart_20_nci_and_ev_bridge.png", "Figure 20 — Enterprise Value Bridge & Economic vs. Book NCI Sensitivity (-$8.19/sh)", "Q3 2026 Form 10-Q & DCF Tab [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — DCF Perpetuity 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g)", "CCK_Financial_Model_2026-11-30.xlsx (DCF!A64:F69); Center Base = $169.19 [ASSUMPTION].", 5.6)
    add_chart(doc, "chart_29_dcf_exit_sensitivity_heatmap.png", "Figure 22 — DCF Cross-Check 5x5 Sensitivity Heatmap (WACC vs. Exit EV/EBITDA, Strict EOY)", "CCK_Financial_Model_2026-11-30.xlsx (DCF!A73:F78); Center Base = $144.30 [ASSUMPTION].", 5.6)
    add_chart(doc, "chart_17_peer_ev_ebitda_comparison.png", "Figure 17 — Packaging Peer Group LTM EV / EBITDA Comparison (2026-11-30)", "Yahoo Finance & Comparable Companies tab (2026-11-30).")
    add_chart(doc, "chart_18_peer_forward_pe_comparison.png", "Figure 18 — Packaging Peer Group Forward P/E Comparison (2026-11-30)", "Yahoo Finance & Comparable Companies tab (2026-11-30).")
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 25 — Scenario Valuation & Risk/Reward Asymmetry (Bear / Base / Bull)", "CCK_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) [ASSUMPTION].")

    # =========================================================================
    # APPENDICES (A: EXTENDED HISTORICALS | B: CLICKABLE SOURCES | C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED HISTORICAL SUMMARY & GEOGRAPHIC BREAKDOWN")
    cols_h = [2, 3, 4, 5, 6, 7]
    hdr_h = ["Historical Financial & Geographic Summary ($M)", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3'26A"]
    ext_rows = [
        ["United States Net Sales"] + [fmt_m(ws_rev.cell(50, c).value) for c in cols_h],
        ["Brazil Net Sales"] + [fmt_m(ws_rev.cell(51, c).value) for c in cols_h],
        ["Mexico Net Sales"] + [fmt_m(ws_rev.cell(52, c).value) for c in cols_h],
        ["Canada Net Sales"] + [fmt_m(ws_rev.cell(53, c).value) for c in cols_h],
        ["United Kingdom Net Sales"] + [fmt_m(ws_rev.cell(54, c).value) for c in cols_h],
        ["Vietnam Net Sales"] + [fmt_m(ws_rev.cell(55, c).value) for c in cols_h],
        ["Other International (incl. Spain) Net Sales"] + [fmt_m(ws_rev.cell(56, c).value) for c in cols_h],
        ["Total Net Sales by Geography"] + [fmt_m(ws_rev.cell(57, c).value) for c in cols_h],
        ["International Revenue Share (%)"] + [fmt_pct(ws_rev.cell(59, c).value) for c in cols_h],
        ["GAAP Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(16, c).value) for c in cols_h],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(18, c).value) for c in cols_h],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(22, c).value) for c in cols_h],
        ["Total Assets (Period End)"] + [fmt_m(ws_bs.cell(17, c).value) for c in cols_h],
        ["Total Gross Debt (Period End)"] + [fmt_m(ws_bs.cell(44, c).value) for c in cols_h],
        ["Crown Shareholders' Equity"] + [fmt_m(ws_bs.cell(37, c).value) for c in cols_h],
        ["Noncontrolling Interests (GAAP Book)"] + [fmt_m(ws_bs.cell(38, c).value) for c in cols_h],
    ]
    add_styled_table(doc, hdr_h, ext_rows, font_size=7.6, bold_rows={7, 9, 11, 12, 13}, highlight_rows={7, 11})

    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources = [
        ("Crown Holdings, Inc. FY2025 Form 10-K (Filed February 27, 2026) — SEC EDGAR CIK 0001219601", "https://www.sec.gov/Archives/edgar/data/1219601/000162828026012904/cck-20251231.htm"),
        ("Crown Holdings, Inc. FY2024 Form 10-K (Filed March 3, 2025) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1219601/000121960125000009/cck-20241231.htm"),
        ("Crown Holdings, Inc. FY2023 Form 10-K (Filed February 27, 2024) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1219601/000121960124000009/cck-20231231.htm"),
        ("Crown Holdings, Inc. Q3 2026 Form 10-Q (Filed October 28, 2026) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1219601/000162828026067841/cck-20260930.htm"),
        ("Crown Holdings, Inc. Q3 2026 Earnings Release (Form 8-K, Exhibit 99; Filed October 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1219601/000162828026066281/ex99sep2026.htm"),
        ("Crown Holdings, Inc. 2026 Proxy Statement (Form DEF 14A; Filed March 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1219601/000203985226000055/crowndef14a.htm"),
        ("Crown Holdings Form 8-K — Election of Wayne T. Smith to Board of Directors (Filed October 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1219601/000162828026067277/pressrelease-smith.htm"),
        ("Crown Holdings Form 8-K — General Counsel Retirement Notice (Filed September 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1219601/000119312526383800/d181528d8k.htm"),
        ("Crown Holdings Executive Leadership Transition Release (June 16, 2025)", "https://www.crowncork.com/news/crown-holdings-announces-executive-leadership-transition"),
        ("Crown Holdings Q3 2026 Earnings Call Summary & Commentary (October 20, 2026)", "https://uk.investing.com/news/stock-market-news/earnings-call-transcript-crown-holdings-tops-q3-2026-estimates-shares-fall-93CH-4920380"),
        ("Crown Breaks Ground on First Beverage Can Facility in Unnao, India (October 7, 2026)", "https://www.lightmetalage.com/news/industry-news/applications-design/crown-breaks-ground-on-its-first-beverage-can-manufacturing-facility-in-india/"),
        ("Sealed Air Completes Take-Private Acquisition by CD&R ($10.3B EV / $42.15/sh; April 9, 2026)", "https://www.cdr.com/news/sealed-air-announces-completion-of-acquisition-by-cd-and-r"),
        ("Yahoo Finance Market & Peer Data (CCK, BALL, AMBP, AMCR, SLGN, GPK, SON, PKG, IP, SW, ^GSPC, ^TNX; Accessed 2026-11-30)", "https://finance.yahoo.com/quote/CCK"),
    ]
    for idx, (label, url) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.20)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.8)
        r_num.font.bold = True
        add_hyperlink(p, label, url)

    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(doc,
        "**DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY:** This document is staged strictly as an internal draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for institutional equity research review. It has not received final supervisory approval and must not be published, distributed externally, or relied upon by third parties without human analyst verification and sign-off."
    )
    add_body(doc,
        "**NOT INVESTMENT ADVICE OR SOLICITATION:** This draft research report is provided solely for informational and analytical purposes and does not constitute personalized investment advice, a recommendation, or an offer or solicitation to buy, sell, or hold any security, including shares or debt obligations of Crown Holdings, Inc. (`NYSE: CCK`). Past financial performance is not indicative of future results. Investing in public equities involves material risk, including the possible loss of principal."
    )
    add_body(doc,
        "**METHODOLOGY, ASSUMPTIONS & NON-GAAP RECONCILIATION:** All historical financials are extracted from primary SEC EDGAR filings (`Form 10-K`, `Form 10-Q`, `Form 8-K`, `Form DEF 14A`) and audited via deterministic verification (`scripts/verify_coverage.py`). All forward financial projections, WACC inputs, terminal growth rates, exit multiples, TAM/SAM figures, and scenario probabilities represent explicit analyst estimates tagged `[ASSUMPTION]`. GAAP and Non-GAAP metrics (such as GAAP EBITDA vs. Adjusted EBITDA and GAAP Diluted EPS vs. Adjusted Diluted EPS) are explicitly separated and reconciled; Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow."
    )
    add_body(doc,
        "**RATING SCALE DEFINITION:** Buy (`>= +15.0%` expected 12-month price return); Hold (`-10.0%` to `+15.0%` expected 12-month price return); Sell (`<= -10.0%` expected 12-month price return)."
    )

    signoff = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date / Market Anchor", "2026-11-30 (NYSE Close: $123.64/share)"],
        ["Model Workbook", "research/companies/CCK/models/CCK_Financial_Model_2026-11-30.xlsx"],
    ]
    add_styled_table(doc, ["Review Governance Field", "Status / Attribution"], signoff, font_size=8.5, bold_rows={0, 1}, right_align_from=2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional initiation report at {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
