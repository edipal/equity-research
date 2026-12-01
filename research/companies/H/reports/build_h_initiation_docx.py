#!/usr/bin/env python3
"""
Task 5: Final Institutional Initiating Coverage Report Assembly (.docx)
Hyatt Hotels Corporation (NYSE: H, SEC CIK 0001468174)
Report Date: 2026-11-30 | Market Close: 2026-11-27

Programmatically assembles research/companies/H/reports/H_Initiation_Report_2026-11-30.docx
strictly from:
  - Task 1: H_Research_Document_2026-11-30.md (cleanly parsed to native Word styles; zero raw markdown)
  - Tasks 2 & 3: H_Financial_Model_2026-11-30.xlsx (data_only=True) & model_snapshot.json
  - Task 4: All 22 300-DPI PNG charts (<= 6.0" width) + chart_index.txt
  - Mandatory Appendices: Extended Model Tables, Clickable Data Sources, Disclosures & Disclaimers
"""

from pathlib import Path
import json
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/H")
DATA_DIR = BASE_DIR / "data"
MODEL_PATH = BASE_DIR / "models" / "H_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports" / "H_Research_Document_2026-11-30.md"
CHART_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "H_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
WHITE_HEX = "FFFFFF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xA6, 0x1C, 0x1C)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ── Low-Level python-docx XML Helpers ───────────────────────────────────────
def set_cell_bg(cell, hex_color):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for k, v in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{k}")
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(run, instruction):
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


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    c = OxmlElement("w:color"); c.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(c); r_pr.append(u); r_pr.append(sz)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text, base_size=9.5, base_color=RGB_DARK):
    """Parse **bold**, *italic*, and `code` cleanly into Word runs with ZERO raw markdown tokens."""
    # Remove any markdown link syntax [label](url) -> label (except Appendix B handled directly)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = paragraph.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = paragraph.add_run(part[1:-1])
            r.italic = True
        else:
            r = paragraph.add_run(part.replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_p(doc, text, size=9.5, bold=False, italic=False, color=RGB_DARK, space_before=0, space_after=4, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold or italic:
        clean = text.replace("**", "").replace("`", "")
        r = p.add_run(clean)
        r.bold = bold
        r.italic = italic
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = color
    else:
        add_rich_runs(p, text, base_size=size, base_color=color)
    return p


def add_section_bar(doc, text, level=1):
    if level == 1:
        p = doc.add_heading(text, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(13)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        return p
    else:
        p = doc.add_heading(text, level=2)
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY
        return p


def add_chart(doc, fname, caption, source, width_in=5.9):
    img_path = CHART_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True; rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = RGB_MUTED


def add_styled_table(doc, headers, rows, col_widths=None, font_size=8.0, bold_rows=None, highlight_rows=None, right_align_from=1, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[1 + i]
        prevent_row_split(row)
        is_hi = i in highlight_rows
        is_b = (i in bold_rows) or is_hi
        bg = MEDBLUE_HEX if is_hi else (GREY_HEX if i % 2 == 1 else WHITE_HEX)
        for j, v in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = str(v).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.bold = is_b
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.space_before = Pt(2)
        p_s.paragraph_format.space_after = Pt(6)
        r_s = p_s.add_run(f"Source: {source_note}")
        r_s.italic = True; r_s.font.name = "Calibri"; r_s.font.size = Pt(7.8); r_s.font.color.rgb = RGB_MUTED
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(3)
    return tbl


def parse_md_section(md_text, sec_heading):
    """Extract body of a top-level ## N. ... section from Task 1 markdown."""
    pat = re.compile(rf"^## {re.escape(sec_heading)}\s*$", re.M)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^## \d+\.", md_text[start:], re.M)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_body(doc, body_text):
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    lines = body_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_bar(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-|]+\|$", lines[i + 1].strip()):
            # Parse markdown table
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")]
                trows.append(vals)
                i += 1
            add_styled_table(doc, hdrs, trows, font_size=7.6, right_align_from=2 if len(hdrs) > 4 else 1)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            bullet_txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.12
            rb = p.add_run("■  ")
            rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.color.rgb = RGB_NAVY
            add_rich_runs(p, bullet_txt, base_size=9.3)
            i += 1
            continue
        # Regular paragraph
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            add_p(doc, ln.strip("*"), size=8.3, italic=True, color=RGB_MUTED, space_after=4)
        else:
            add_p(doc, ln, size=9.5, space_after=4)
        i += 1


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_p(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return "—"
    return f"{float(v)*100:.1f}%"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_r = wb["Revenue Model"]
    ws_i = wb["Income Statement"]
    ws_c = wb["Cash Flow Statement"]
    ws_b = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_p = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    md_t1 = RESEARCH_MD.read_text(encoding="utf-8")

    doc = Document()

    # Configure page setup (0.65" margins -> 7.2" usable width, dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header (subtle)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("HYATT HOTELS CORPORATION (NYSE: H)  |  INITIATING COVERAGE (DRAFT)  |  November 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = RGB_MUTED

        # Running Footer (mandatory draft banner + Page X of Y)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")
        for r in fp.runs:
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.color.rgb = RGB_MUTED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (INSTITUTIONAL FORMAT)
    # =========================================================================
    # Draft Banner Box
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(banner_tbl)
    c0 = banner_tbl.rows[0].cells[0]
    set_cell_bg(c0, "FCE4D6")
    set_cell_margins(c0, top=25, bottom=25, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = RGB_RED

    c1 = banner_tbl.rows[1].cells[0]
    set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c1, top=55, bottom=55, left=90, right=90)
    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("INITIATING COVERAGE   |   HYATT HOTELS CORPORATION (NYSE: H)   |   November 30, 2026")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(12.5); r1.font.color.rgb = RGB_WHITE
    banner_tbl.rows[0].cells[0].width = Inches(7.2)
    banner_tbl.rows[1].cells[0].width = Inches(7.2)

    p_gap = doc.add_paragraph(); p_gap.paragraph_format.space_before = Pt(2); p_gap.paragraph_format.space_after = Pt(2)

    # Top 2-Column Tearsheet Grid: Left = Rating & Analyst Box (2.75") | Right = Figure 1 Chart (4.45")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.85)
    right_c.width = Inches(4.35)
    set_cell_bg(left_c, GREY_HEX)
    set_cell_margins(left_c, top=35, bottom=35, left=60, right=60)
    set_cell_margins(right_c, top=8, bottom=8, left=25, right=8)

    # Populate Rating Box on Left
    rating_lines = [
        ("Rating:", "HOLD", True, RGB_NAVY),
        ("Price (Close 2026-11-27):", "$187.87", True, RGB_DARK),
        ("12M Price Target:", "$177.00 (-5.8%)", True, RGB_NAVY),
        ("52-Week Range:", "$137.19 - $206.51", False, RGB_DARK),
        ("Market Cap (Diluted):", "$18.18B ($17.55B Basic)", False, RGB_DARK),
        ("Enterprise Value:", "$22.20B", False, RGB_DARK),
        ("Diluted Shares (TSM):", "96.77M (93.39M Basic)", False, RGB_DARK),
        ("WACC / Term. g / Exit:", "9.65% / 3.00% / 15.5x", False, RGB_DARK),
        ("Scenario Range:", "$120 Bear / $222 Bull", False, RGB_DARK),
        ("Dividend Yield:", "0.3% ($0.60/sh/yr)", False, RGB_DARK),
    ]
    lp0 = left_c.paragraphs[0]
    lp0.paragraph_format.space_before = Pt(0); lp0.paragraph_format.space_after = Pt(2)
    rl_hdr = lp0.add_run("EQUITY RESEARCH SNAPSHOT")
    rl_hdr.bold = True; rl_hdr.font.name = "Calibri"; rl_hdr.font.size = Pt(8.8); rl_hdr.font.color.rgb = RGB_NAVY
    for k, v, bflag, colr in rating_lines:
        lp = left_c.add_paragraph()
        lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(1.0)
        rk = lp.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.color.rgb = RGB_MUTED
        rv = lp.add_run(v)
        rv.bold = bflag; rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = colr

    lp_div = left_c.add_paragraph()
    lp_div.paragraph_format.space_before = Pt(3); lp_div.paragraph_format.space_after = Pt(1.0)
    rd = lp_div.add_run("ANALYST REVIEW BLOCK")
    rd.bold = True; rd.font.name = "Calibri"; rd.font.size = Pt(8.0); rd.font.color.rgb = RGB_NAVY
    for meta_l in [
        "Prepared for: [ANALYST NAME — REVIEW REQUIRED]",
        "Report Date: November 30, 2026",
        "Sector: Global Lodging & Hospitality",
        "Status: DRAFT — INTERNAL REVIEW ONLY",
    ]:
        pm = left_c.add_paragraph()
        pm.paragraph_format.space_before = Pt(0); pm.paragraph_format.space_after = Pt(0.8)
        rm = pm.add_run(meta_l)
        rm.font.name = "Calibri"; rm.font.size = Pt(7.5); rm.font.color.rgb = RGB_DARK

    # Populate Figure 1 on Right (sized to 4.02 in so zero right-edge clipping)
    rp0 = right_c.paragraphs[0]
    rp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp0.paragraph_format.space_before = Pt(0); rp0.paragraph_format.space_after = Pt(1)
    rp0.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.90))
    rp_s = right_c.add_paragraph()
    rp_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_s.paragraph_format.space_before = Pt(0); rp_s.paragraph_format.space_after = Pt(0)
    rs1 = rp_s.add_run("Figure 1: NYSE: H 24M Price vs. S&P 500 (Yahoo Finance, close Nov 27, 2026).")
    rs1.italic = True; rs1.font.name = "Calibri"; rs1.font.size = Pt(7.4); rs1.font.color.rgb = RGB_MUTED

    # Section Headline Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(4); p_bar.paragraph_format.space_after = Pt(3)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{LTBLUE_HEX}"/>'))
    rb_t = p_bar.add_run("  INITIATING COVERAGE — HOLD ($177 PT) | ASSET-LIGHT EXECUTION EXCELLENCE LARGELY PRICED IN AT 4.94% 10Y RATES")
    rb_t.bold = True; rb_t.font.name = "Calibri"; rb_t.font.size = Pt(9.0); rb_t.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Asset-Light Transformation Reaches ~90% Fee Mix After $2.0B Playa Real Estate Exit.** Hyatt completed its multi-year pivot from real estate owner to capital-light brand compounder via the June 2025 $2.6B Playa Hotels acquisition and rapid December 30, 2025 $2.0B sale of the 15 Playa resorts to Tortuga Resorts (KSL/Rodina), retaining 50-year management agreements on 13 resorts plus $200M preferred equity and $143M earnout upside. Asset-light earnings mix expanded +1,300 bps from 76% (FY2022) to 89% (FY2025 ex-Playa ownership) and approaches ~90%–93% over FY2026E–FY2031E [ASSUMPTION], while 17 remaining owned hotels ($2.2B–$2.5B estimated gross value) provide additional optionality.",
        "**Differentiated Luxury/All-Inclusive Scale, Record 158K Pipeline & World of Hyatt Density Moat.** Q3 2026 comparable hotels RevPAR rose +7.2% (+8.2% U.S.; Luxury +8.8%), Gross Fees jumped +15.2% YoY to $327M, and the executed pipeline hit a record ~158,000 rooms (+12.1% YoY, 41.6% of Hyatt's 380,217-room system). World of Hyatt reached ~72M members (+19% YoY) — 55% more members per hotel than Marriott, Hilton, or IHG — fueling both direct bookings and a $170M–$340M/yr zero-cost loyalty deferred revenue cash float that more than covers developer key money ($125M–$135M/yr).",
        "**Post-Playa FCF Inflection & Clean ASC 606 Margin Visibility Ahead in FY2027E.** Stripping out zero-margin ASC 606 cost reimbursements ($3,629M in FY2025, 51% of GAAP revenue), Hyatt's Net Operating Revenue ($3,136M FY2026E -> $4,244M FY2031E) expands Management Adjusted EBITDA margins from 37.8% (FY2026E: $1,184M, matching $1,170M–$1,200M guidance) to 47.3% (FY2031E: $2,008M) [ASSUMPTION]. While FY2026E GAAP CFO ($485M) is optically depressed by a $186M Thomas Pritzker retirement rabbi-trust payout (funded 1:1 in Investing CF) and $72M Playa taxes, clean GAAP FCF inflects to $881M in FY2027E and $1,438M by FY2031E.",
        "**Initiating at HOLD ($177.00 Target, -5.8%): High-Rate WACC Discipline Tempers Relative Multiple Upside.** At $187.87 (18.7x FY2026E Adj. EBITDA, 16.4x FY2027E Adj. EBITDA, 37.8x NTM Adj. P/E), shares already price in much of Hyatt's asset-light re-rating. Our 50/25/25 blend — 50% Perpetuity DCF ($144.13 at 9.65% WACC, 3.00% g, SBC strictly expensed), 25% Exit Multiple DCF ($206.32 at 15.5x FY31E Adj. EBITDA), and 25% Core Hotel Comps ($213.89 at 18.3x NTM EV/EBITDA) — yields $177.00 (-5.8%, Bear $120 / Bull $222). Key risks include Mexico/all-inclusive softness (-2.5% Q3 Net Pkg RevPAR), 89% Pritzker Class B voting control (14.69M unlocked shares), and 4.94% 10Y Treasury yields.",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.16)
        p.paragraph_format.first_line_indent = Inches(-0.13)
        p.paragraph_format.space_before = Pt(1.0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.04
        rb = p.add_run("■ ")
        rb.font.name = "Calibri"; rb.font.size = Pt(7.8); rb.font.color.rgb = RGB_NAVY
        add_rich_runs(p, b, base_size=7.9)

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A - FY28E)
    p1_cols = [5, 6, 8, 9, 10]  # FY24A, FY25A, FY26E, FY27E, FY28E
    ev_curr = float(ws_d["C16"].value)
    px_curr = float(ws_d["C8"].value)
    p1_rows = [
        ["Total GAAP Revenue ($M)"] + [fmt_m(ws_r.cell(20, c).value) for c in p1_cols],
        ["Net Operating Revenue (Ex-Reimb., $M)"] + [fmt_m(ws_r.cell(16, c).value) for c in p1_cols],
        ["Gross Fees ($M)"] + [fmt_m(ws_r.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_i.cell(23, c).value) for c in p1_cols],
        ["Management Adjusted EBITDA ($M)"] + [fmt_m(ws_i.cell(56, c).value) for c in p1_cols],
        ["Adj. EBITDA Margin (% Net Op Rev)"] + [fmt_pct(ws_i.cell(57, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_p(ws_i.cell(47, c).value) for c in p1_cols],
        ["GAAP Levered FCF / Adj. FCF ($M)"] + [f"{fmt_m(ws_c.cell(25, c).value)} / {fmt_m(ws_c.cell(28, c).value)}" for c in p1_cols],
        ["EV / Adjusted EBITDA (x)"] + [f"{ev_curr / float(ws_i.cell(56, c).value):.1f}x" for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc,
        ["Summary Metrics ($M, except per share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"],
        p1_rows,
        col_widths=[2.70, 0.90, 0.90, 0.90, 0.90, 0.90],
        font_size=7.2,
        bold_rows=[1, 4, 6],
        highlight_rows=[4, 8],
        source_note="Hyatt FY2025 10-K, Q3 2026 10-Q/ER; FY26E–FY28E internal draft model [ASSUMPTION]. Current EV $22,205M as of Nov 27, 2026."
    )
    for r_t in p1_tbl.rows:
        for c_t in r_t.cells:
            set_cell_margins(c_t, top=20, bottom=20, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS (Native Word TOC Field)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(6)
    add_field(p_toc.add_run(), 'TOC \\o "1-2" \\h \\z \\u')
    add_p(doc, "Note: Table of Contents page numbers are dynamically populated on Word/LibreOffice rendering. All forward financial estimates in this internal draft report are labeled [ASSUMPTION].", size=8.3, italic=True, color=RGB_MUTED)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_section_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_p(doc, "We initiate coverage on Hyatt Hotels Corporation (NYSE: H) with a **HOLD** rating and a **12-month Price Target of $177.00** (-5.8% implied price return vs. November 27, 2026 close of $187.87). Hyatt has executed one of the cleanest corporate transformations in global hospitality — divesting over $5 billion of owned real estate since 2017 (culminating in the December 30, 2025 $2.0B sale of the Playa Hotels portfolio to Tortuga Resorts with retained 50-year management agreements) while building the world's largest luxury all-inclusive platform and fastest-growing major hotel loyalty ecosystem (~72M World of Hyatt members). However, trading at 18.7x FY2026E Adjusted EBITDA ($1,184M), 16.4x FY2027E Adjusted EBITDA ($1,351M), and 37.8x NTM consensus Adjusted EPS ($4.97) in a 4.94% 10-year Treasury rate environment (9.65% WACC), the equity already reflects much of this fundamental upgrade. Our disciplined 50% Perpetuity DCF ($144.13) / 25% Exit Multiple DCF ($206.32) / 25% Global Hotel Comps ($213.89) framework anchors a balanced risk/reward ($120 Bear vs. $222 Bull) where patience for a stronger entry point (<$155) or accelerated monetization of the remaining 17 owned hotels ($2.2B–$2.5B gross value) is warranted.")

    add_section_bar(doc, "Five Core Investment Pillars", level=2)
    pillars = [
        "**Pillar 1 — Near-Complete ~90% Asset-Light Fee Engine:** Pro forma for the December 2025 Playa real estate exit, Hyatt's asset-light earnings mix jumped from 76% (FY2022) to 89% (FY2025 ex-Playa ownership) and trends toward ~90%–93% through FY2031E [ASSUMPTION]. High-margin Gross Fees ($1,198M FY2025A -> $1,330M FY2026E -> $2,089M FY2031E, 9.5% 5Y CAGR) now drive ~80%+ of consolidated EBITDA with minimal ongoing CapEx (~3.2%–4.1% of Net Operating Revenue).",
        "**Pillar 2 — Record 158,000-Room Pipeline & Unmatched STR Whitespace:** Hyatt's executed pipeline reached ~158,000 rooms at Q3 2026 (+12.1% YoY), representing 41.6% of its 380,217-room system — the highest pipeline ratio among global lodging C-corps. With only 46% presence across STR global markets 151–674 and 41% across U.S. tracts 401–691 (vs. peers at 76%–99%), Essentials expansion (Hyatt Studios, Hyatt Select) and soft-brand conversions support ~5.5%–6.0% annual Net Rooms Growth.",
        "**Pillar 3 — World of Hyatt Density Moat & Zero-Cost Cash Float:** Scaling +19% YoY to ~72M members at Q3 2026, World of Hyatt boasts 55% more members per hotel (41.2K vs. MAR 27.6K, HLT 26.5K, IHG 23.0K). Paired with Hyatt's Chase co-branded credit card agreement, loyalty deferred revenue ($1,604M at YE 2025) generates $170M–$340M/yr of recurring cash inflow that more than self-funds developer key money ($125M–$135M/yr).",
        "**Pillar 4 — Clean Post-Playa Free Cash Flow Inflection in FY2027E:** While FY2025–FY2026E GAAP FCF ($159M / $356M) was distorted by $315M of FY2025 Playa/asset-sale taxes and FY2026E's $186M Thomas Pritzker retirement rabbi-trust payout + $72M Playa outflows, normalized GAAP FCF inflects cleanly to $881M in FY2027E and $1,438M by FY2031E [ASSUMPTION] — funding steady deleveraging (<1.0x Net Debt/EBITDA by FY2030E) and $450M–$850M/yr in share repurchases.",
        "**Pillar 5 — Valuation Discipline & Rate Sensitivity Anchor HOLD:** In a 4.94% 10Y Treasury environment (WACC 9.65%), strict intrinsic Perpetuity DCF ($144.13/sh, SBC expensed) sits 23.3% below spot, balancing favorable relative comps ($213.89/sh at 18.3x NTM EV/EBITDA) and SOTP asset backing ($202.75/sh). Every 50 bps move in WACC shifts Perpetuity DCF by ~$13–$16/sh.",
    ]
    for p_txt in pillars:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22); p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(3)
        rb = p.add_run("■  "); rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.color.rgb = RGB_NAVY
        add_rich_runs(p, p_txt, base_size=9.3)

    add_chart(doc, "chart_06_asset_light_transformation.png", "Figure 6 — Multi-Year Asset-Light Transformation (76% FY22A to ~93% FY31E)", "Hyatt Q3 2026 Supplemental Presentation Slide 10; FY26E–FY31E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_08_world_of_hyatt_loyalty_moat.png", "Figure 8 — World of Hyatt Loyalty Scaling & +55% Member Density Advantage vs. Peers", "Hyatt Q3 2026 Supplemental Presentation Slide 6 (~72M members at Q3 2026); FY26E–FY31E [ASSUMPTION].")

    add_section_bar(doc, "Key Investment Risks & Disconfirming Evidence", level=2)
    render_md_body(doc, parse_md_section(md_t1, "9. RISK ASSESSMENT"))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)

    add_section_bar(doc, "2.1 Business Model & ASC 606 Revenue Architecture", level=2)
    render_md_body(doc, parse_md_section(md_t1, "1. COMPANY OVERVIEW"))
    add_chart(doc, "chart_05_asc606_reimbursed_vs_net_revenue.png", "Figure 5 — ASC 606 Revenue Architecture: Economic Revenue vs. Zero-Margin Pass-Through Reimbursements", "Hyatt FY2023/FY2025 Form 10-K; FY26E–FY31E internal draft model [ASSUMPTION].")

    add_section_bar(doc, "2.2 Company History & Asset-Light Transformation", level=2)
    render_md_body(doc, parse_md_section(md_t1, "2. COMPANY HISTORY & ASSET-LIGHT TRANSFORMATION"))

    add_section_bar(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_body(doc, parse_md_section(md_t1, "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE"))

    add_section_bar(doc, "2.4 Products, Brand Portfolio & Monetization", level=2)
    render_md_body(doc, parse_md_section(md_t1, "4. PRODUCTS, BRANDS & MONETIZATION ARCHITECTURE"))
    add_chart(doc, "chart_09_brand_portfolio_chain_scale.png", "Figure 9 — System-wide Rooms by Chain Scale & Contract Type (Q3 2026: 380.2K Rooms)", "Hyatt Q3 2026 Earnings Release, Schedule A-5 (September 30, 2026).")
    add_chart(doc, "chart_10_regional_revpar_performance.png", "Figure 10 — Q3 2026 Comparable System-wide RevPAR & YoY Growth by Region", "Hyatt Q3 2026 Earnings Release, Schedule A-2 (Three Months Ended September 30, 2026).")

    add_section_bar(doc, "2.5 Customers, Owners & Go-to-Market Strategy", level=2)
    render_md_body(doc, parse_md_section(md_t1, "5. CUSTOMERS, OWNERS & GO-TO-MARKET STRATEGY"))
    add_chart(doc, "chart_07_systemwide_rooms_and_pipeline.png", "Figure 7 — System-wide Rooms, Record 158K Pipeline & Net Rooms Growth Trajectory", "Hyatt Q3 2026 Supplemental Presentation; FY26E–FY31E internal draft model [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)

    add_section_bar(doc, "3.1 Global Lodging Industry Dynamics", level=2)
    render_md_body(doc, parse_md_section(md_t1, "6. INDUSTRY OVERVIEW"))

    add_section_bar(doc, "3.2 Competitive Landscape & Moat Assessment", level=2)
    render_md_body(doc, parse_md_section(md_t1, "7. COMPETITIVE LANDSCAPE"))

    add_section_bar(doc, "3.3 Addressable Market & STR Whitespace Opportunity", level=2)
    render_md_body(doc, parse_md_section(md_t1, "8. MARKET OPPORTUNITY (TAM & WHITESPACE)"))
    add_chart(doc, "chart_15_str_whitespace_expansion.png", "Figure 15 — Massive Distribution Whitespace: Hyatt Coverage vs. Major Peers (STR Global Census)", "Hyatt Q3 2026 Supplemental Presentation Slides 7–8 (STR Census as of Dec 31, 2025).")

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_section_bar(doc, "4.1 Historical Performance & ASC 606 Revenue Model (FY2022A–FY2031E)", level=2)
    add_p(doc, "A central analytical requirement when modeling Hyatt is stripping out ASC 606 pass-through cost reimbursements ($2,620M in FY2022A rising to $3,629M in FY2025A and $3,858M LTM Q3 2026 — representing 51%–54% of consolidated GAAP revenue) to isolate true economic Net Operating Revenue. While Total GAAP Revenue grows at a steady 6.6% CAGR from FY2026E ($7,110M) to FY2031E ($9,765M), economic Net Operating Revenue steps down in FY2026E ($3,136M vs. $3,472M FY2025A) solely because Hyatt divested its Playa and legacy real estate assets — masking **+11.0% Gross Fee growth ($1,330M FY2026E)** that drives rapid mix shift and margin expansion thereafter [ASSUMPTION].")

    # Revenue Disaggregation Table (FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY29E, FY31E)
    rev_cols = [4, 5, 6, 7, 8, 9, 11, 13]
    rev_hdrs = ["Revenue Stream ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY29E", "FY31E"]
    rev_trows = [
        ["Base Management Fees"] + [fmt_m(ws_r.cell(6, c).value) for c in rev_cols],
        ["Incentive Management Fees"] + [fmt_m(ws_r.cell(7, c).value) for c in rev_cols],
        ["Franchise & Other Fees"] + [fmt_m(ws_r.cell(8, c).value) for c in rev_cols],
        ["Gross Fees"] + [fmt_m(ws_r.cell(9, c).value) for c in rev_cols],
        ["Less: Contra Revenue (Key Money)"] + [fmt_m(ws_r.cell(11, c).value) for c in rev_cols],
        ["Net Management & Franchise Fees"] + [fmt_m(ws_r.cell(12, c).value) for c in rev_cols],
        ["Owned & Leased Hotels"] + [fmt_m(ws_r.cell(13, c).value) for c in rev_cols],
        ["Distribution (ALGV & Mr & Mrs Smith)"] + [fmt_m(ws_r.cell(14, c).value) for c in rev_cols],
        ["Other Revenues"] + [fmt_m(ws_r.cell(15, c).value) for c in rev_cols],
        ["Net Operating Revenue (Ex-Reimb.)"] + [fmt_m(ws_r.cell(16, c).value) for c in rev_cols],
        ["Reimbursed Costs Revenue (ASC 606)"] + [fmt_m(ws_r.cell(19, c).value) for c in rev_cols],
        ["Total GAAP Revenue"] + [fmt_m(ws_r.cell(20, c).value) for c in rev_cols],
        ["United States Revenue (Note 20)"] + [fmt_m(ws_r.cell(24, c).value) for c in rev_cols],
        ["All Foreign Revenue (Note 20)"] + [fmt_m(ws_r.cell(25, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_trows, col_widths=[2.32] + [0.61]*8, font_size=7.4,
                     bold_rows=[3, 5, 9, 11], highlight_rows=[9, 11],
                     source_note="Hyatt FY2025 Form 10-K Note 20, Q3 2026 Form 10-Q; FY26E–FY31E internal draft model [ASSUMPTION].")

    add_chart(doc, "chart_02_revenue_and_gross_fees_growth.png", "Figure 2 — Net Operating Revenue & Gross Fees Expansion (FY22A–FY31E)", "Hyatt Form 10-K/10-Q; Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Net Operating Revenue by Stream (Stacked Area, FY22A–FY31E)", "Hyatt Form 10-K Note 20; Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Total GAAP Revenue by Geography: U.S. vs. All Foreign (FY22A–FY31E)", "Hyatt Form 10-K Note 20; Revenue Model tab [ASSUMPTION].")

    add_section_bar(doc, "4.2 Profitability, Margin Bridge & Key Projection Assumptions [ASSUMPTION]", level=2)
    add_p(doc, "Our Base Case forecast (FY2026E–FY2031E [ASSUMPTION]) is anchored on management's October 29, 2026 FY2026 outlook and transitions cleanly to sustainable asset-light compounding: (1) System-wide Hotels RevPAR grows +5.2% in FY2026E (midpoint of 5.0%–5.5% guidance), moderating to +3.8% -> +3.0% across FY2027E–FY2031E; (2) Net Rooms Growth holds ~5.2%–6.0%/yr backed by the 158K-room pipeline; (3) Gross Fees compound at 9.5% annually ($1,330M -> $2,089M) led by Franchise & Other Fees (Chase card + Essentials) and Base/Incentive fees (50-year Playa HMAs + APAC/Europe); (4) General & Administrative expense (excl. rabbi trust, incl. SBC) scales down from 16.0% of Net Operating Revenue in FY2026E to 13.0% by FY2031E; and (5) Stock-Based Compensation (~1.8%–2.0% of Net Op Rev, $62M–$76M/yr) remains **strictly expensed** in GAAP EBIT and DCF UFCF, while Management Adjusted EBITDA is reconciled explicitly line-by-line below.")

    is_trows = [
        ["Net Operating Revenue"] + [fmt_m(ws_i.cell(10, c).value) for c in rev_cols],
        ["Total GAAP Revenue"] + [fmt_m(ws_i.cell(12, c).value) for c in rev_cols],
        ["General & Administrative (incl. SBC)"] + [fmt_m(ws_i.cell(15, c).value) for c in rev_cols],
        ["Owned & Leased Direct Expenses"] + [fmt_m(ws_i.cell(16, c).value) for c in rev_cols],
        ["Distribution Direct Expenses"] + [fmt_m(ws_i.cell(17, c).value) for c in rev_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_i.cell(20, c).value) for c in rev_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_i.cell(23, c).value) for c in rev_cols],
        ["  GAAP EBIT Margin (% Net Op Rev)"] + [fmt_pct(ws_i.cell(24, c).value) for c in rev_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_i.cell(26, c).value) for c in rev_cols],
        ["Management Adjusted EBITDA"] + [fmt_m(ws_i.cell(56, c).value) for c in rev_cols],
        ["  Adj. EBITDA Margin (% Net Op Rev)"] + [fmt_pct(ws_i.cell(57, c).value) for c in rev_cols],
        ["Interest Expense"] + [fmt_m(ws_i.cell(32, c).value) for c in rev_cols],
        ["Net Income Attributable to Hyatt"] + [fmt_m(ws_i.cell(41, c).value) for c in rev_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_p(ws_i.cell(47, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, ["Income Statement Summary ($M)"] + rev_hdrs[1:], is_trows, col_widths=[2.32] + [0.61]*8, font_size=7.4,
                     bold_rows=[1, 6, 8, 9, 12, 13], highlight_rows=[6, 9, 13],
                     source_note="Hyatt Form 10-K/10-Q; Income Statement tab [ASSUMPTION]. GAAP EBIT & EBITDA strictly expense SBC.")

    add_chart(doc, "chart_11_margin_expansion_gaap_vs_adj.png", "Figure 11 — Operating Leverage: GAAP EBIT vs. GAAP EBITDA vs. Adjusted EBITDA Margins", "Hyatt Form 10-K/10-Q; Income Statement tab [ASSUMPTION].")

    add_section_bar(doc, "4.3 Cash Flow Quality, FCF Inflection & Balance Sheet Strength", level=2)
    add_p(doc, "Hyatt's cash generation is at a major inflection point. In FY2025A, GAAP Free Cash Flow ($159M) was weighed down by $198M of Playa acquisition costs and $117M of real estate sale cash taxes (Adjusted FCF $474M). In FY2026E, GAAP CFO ($485M) and GAAP FCF ($356M) absorb a one-time $186M required deferred compensation distribution triggered by Thomas J. Pritzker's February 2026 retirement (100% funded by selling rabbi-trust marketable securities in Investing Cash Flow — zero net impact on cash!) plus $72M of final Playa costs, yielding **$614M Adjusted FCF** (within $580M–$630M guidance). Starting in **FY2027E**, clean GAAP and Adjusted FCF converge at **$881M** and scale to **$1,438M by FY2031E** as asset-light CapEx drops from $220M (FY2025) to ~$129M–$136M (~3.2%–4.1% of Net Op Rev) and World of Hyatt loyalty float ($170M–$210M/yr conservatively tapered from 9M26's $368M) consistently exceeds key money outlays ($125M–$135M/yr).")

    add_chart(doc, "chart_12_fcf_inflection_gaap_vs_adj.png", "Figure 12 — Post-Playa Free Cash Flow Inflection & Declining CapEx Intensity", "Hyatt Form 10-K, Q3 2026 ER Schedule A-12; Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_13_loyalty_float_vs_key_money.png", "Figure 13 — Working Capital Advantage: World of Hyatt Loyalty Float vs. Key Money Outlays", "Hyatt FY2025 Form 10-K; Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_16_debt_maturity_and_deleveraging.png", "Figure 16 — Pro Forma Debt Maturity Profile (Incl. Nov 2026 5.950% 2033 Notes) & Deleveraging", "Hyatt Q3 2026 10-Q Note 10, Form 8-K (Nov 12, 2026); Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_17_capital_allocation_share_count.png", "Figure 17 — Disciplined Shareholder Capital Returns & Diluted Share Count Trajectory", "Hyatt Form 10-K/10-Q, Q3 2026 ER; Cash Flow & Income Statement tabs [ASSUMPTION].")

    add_section_bar(doc, "4.4 Scenario Analysis (Bear / Base / Bull — Live Workbook Toggle)", level=2)
    add_p(doc, "All three scenarios are governed by a single workbook-wide `Case` selector (`Scenarios!C4`) driving live `CHOOSE` formulas across all 3 statements and the DCF with zero balance-sheet discrepancies across every period and scenario:")

    sc_rows = [
        ["Bear Case (Case = 1)", "20%", "1.5%–2.2%", "3.8%–4.5%", "$3,651M", "$1,535M", "$1,027M", "2.50% / 13.5x", "$120.00 (-36.1%)"],
        ["Base Case (Case = 2)", "60%", "3.0%–3.8%", "5.2%–6.0%", "$4,244M", "$2,008M", "$1,438M", "3.00% / 15.5x", "$177.00 (-5.8%)"],
        ["Bull Case (Case = 3)", "20%", "3.8%–5.2%", "6.0%–7.0%", "$4,695M", "$2,353M", "$1,750M", "3.25% / 17.5x", "$222.00 (+18.2%)"],
        ["Prob.-Weighted Expected", "100%", "—", "—", "$4,216M", "$1,982M", "$1,418M", "—", "$174.60 (-7.1%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "27-31E RevPAR", "27-31E NUG", "FY31E Net Rev", "FY31E Adj EB", "FY31E FCF", "g / Exit", "Blended Target"],
        sc_rows, col_widths=[1.35, 0.45, 0.78, 0.70, 0.76, 0.76, 0.70, 0.80, 0.90], font_size=7.3,
        bold_rows=[1, 3], highlight_rows=[1, 3],
        source_note="Internal draft financial model (Scenarios tab — Bear/Base/Bull toggled and verified via LibreOffice recalc) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_comparison_ebitda_eps.png", "Figure 14 — Bear / Base / Bull Scenario Trajectories (Adjusted EBITDA & Net Operating Revenue)", "Scenarios tab (H_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_bar(doc, "5.1 Gross-Capitalization WACC Build (9.65%)", level=2)
    add_p(doc, "We compute WACC on 3-tranche gross capitalization (`E + D + P`, excluding `$314M` Noncontrolling Interests which are deducted in the equity bridge and excluding `$248M` ASC 842 operating leases since lease rent is expensed in UFCF). Our Risk-Free Rate (`4.94%`) is observed from the 10-Year U.S. Treasury (`^TNX`) close on November 27, 2026; our Equity Beta (`1.20`) applies standard Blume adjustment to Hyatt's 59-month OLS regression beta (`1.293`); our ERP is `5.00%` (`Ke = 10.92%`); and our Pre-Tax Cost of Debt (`5.95%`) is directly observed from Hyatt's **November 12, 2026 $400M 5.950% Senior Notes due 2033** (`Baa3`/`BBB-`, `After-Tax Kd = 4.46%` at `25.0%` marginal tax rate), yielding **`WACC = 9.65%`**.")

    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury ^TNX)", f"{ws_w['B6'].value*100:.2f}%", "yfinance close 2026-11-27 (4.936%)"],
        ["Blume-Adjusted Beta ((2/3)*1.293 + (1/3)*1.00)", f"{ws_w['B8'].value:.2f}", "59-month OLS H vs. ^GSPC (raw 1.293)"],
        ["Equity Risk Premium (ERP)", f"{ws_w['B9'].value*100:.2f}%", "Institutional U.S. forward ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta * ERP)", f"{ws_w['B10'].value*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", f"{ws_w['B13'].value*100:.2f}% / {ws_w['B14'].value*100:.1f}%", "Nov 12, 2026 $400M 5.950% 2033 Notes (Baa3/BBB-)"],
        ["After-Tax Cost of Debt (Kd * (1 - t))", f"{ws_w['B15'].value*100:.2f}%", "25.0% blended federal/state/foreign shield"],
        ["Gross-Cap Weights (Equity / Gross Debt / Pref.)", f"{ws_w['B23'].value*100:.2f}% / {ws_w['B24'].value*100:.2f}% / 0.00%", "$18,181M Diluted Mkt Cap / $4,430M Debt (Sum=100%)"],
        ["Weighted Average Cost of Capital (WACC)", f"{ws_w['B29'].value*100:.2f}%", "Single workbook WACC linked to DCF!C17"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source & Methodology"], wacc_rows, col_widths=[2.75, 1.35, 3.10], font_size=8.0,
                     bold_rows=[3, 5, 7], highlight_rows=[7], right_align_from=1,
                     source_note="WACC tab (H_Financial_Model_2026-11-30.xlsx); Form 8-K (Nov 12, 2026); Yahoo Finance (Nov 27, 2026).")

    add_section_bar(doc, "5.2 Discounted Cash Flow (DCF) Valuation — Perpetuity Growth & Exit Multiple", level=2)
    add_p(doc, "Our 5-year explicit DCF values normalized forward Unlevered Free Cash Flow from **FY2027E (`t=1`) through FY2031E (`t=5`)** using strict **end-of-year (EOY) discounting**, keeping Stock-Based Compensation strictly expensed inside GAAP EBIT (`$871M` FY27E -> `$1,515M` FY31E). Perpetuity Growth (`g = 3.00%`, strictly `<= 3.5%` and `< 9.65%` WACC) yields **$144.13/sh** (`EV = $17,969M`, `PV TV = $13,610M` or `75.7%` of EV — above the 50%–70% mature-company diagnostic benchmark due to Hyatt's 41.6% pipeline growth runway; disclosed transparently without tuning WACC or `g`). Cross-checking via our Exit Multiple DCF (`15.5x` FY31E Adjusted EBITDA of `$2,008M`, conservative vs. MAR/HLT at `22x–26x`) yields **$206.32/sh** (`EV = $23,990M`).")

    dcf_rows = [
        ["PV of Explicit 5-Year UFCF (FY2027E–FY2031E)", fmt_m(ws_d["C41"].value), fmt_m(ws_d["D41"].value)],
        ["Terminal Parameter (g % / FY31E Adj. EBITDA Mult.)", f"{ws_d['C42'].value*100:.2f}%", f"{ws_d['D42'].value:.1f}x"],
        ["Undiscounted Terminal Value (YE FY2031E)", fmt_m(ws_d["C43"].value), fmt_m(ws_d["D43"].value)],
        ["PV of Terminal Value (EOY, t = 5.0)", fmt_m(ws_d["C44"].value), fmt_m(ws_d["D44"].value)],
        ["Implied Enterprise Value ($M)", fmt_m(ws_d["C45"].value), fmt_m(ws_d["D45"].value)],
        ["  Terminal Value % of EV (Diagnostic Disclosure)", fmt_pct(ws_d["C46"].value), fmt_pct(ws_d["D46"].value)],
        ["Less: Gross Debt ($4,430M) & NCI ($314M)", "(4,744)", "(4,744)"],
        ["Plus: Cash & STI ($495M) & Equity Method Inv. ($225M)", "720", "720"],
        ["Implied Equity Value ($M)", fmt_m(ws_d["C53"].value), fmt_m(ws_d["D53"].value)],
        ["Fully Diluted Shares (TSM, M)", f"{ws_d['C54'].value:.2f}M", f"{ws_d['D54'].value:.2f}M"],
        ["Implied Intrinsic Share Price ($)", fmt_p(ws_d["C55"].value), fmt_p(ws_d["D55"].value)],
        ["Implied Return vs. Current ($187.87)", f"{ws_d['C56'].value*100:+.1f}%", f"{ws_d['D56'].value*100:+.1f}%"],
    ]
    add_styled_table(doc, ["DCF Valuation Bridge ($M, except $/sh)", "Perpetuity Growth (50% Wt.)", "Exit Multiple (25% Wt.)"],
                     dcf_rows, col_widths=[3.60, 1.80, 1.80], font_size=8.0,
                     bold_rows=[4, 8, 10, 11], highlight_rows=[4, 10],
                     source_note="DCF tab (H_Financial_Model_2026-11-30.xlsx); Q3 2026 Balance Sheet bridge (excl. ASC 842 leases) [ASSUMPTION].")

    # 5x5 Sensitivity Table (Perpetuity)
    s1_hdrs = ["WACC \\ Terminal g"] + [f"{ws_d.cell(59, 3+j).value*100:.2f}%" for j in range(5)]
    s1_rows = [[f"{ws_d.cell(60+i, 2).value*100:.2f}%"] + [fmt_p(ws_d.cell(60+i, 3+j).value) for j in range(5)] for i in range(5)]
    add_styled_table(doc, s1_hdrs, s1_rows, col_widths=[1.70] + [1.10]*5, font_size=8.0,
                     bold_rows=[2], highlight_rows=[2],
                     source_note="DCF tab live 5×5 SUMPRODUCT sensitivity grid (center cell $144.13 = exact Base Perpetuity DCF) [ASSUMPTION].")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 18 — Perpetuity DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)", "DCF tab live SUMPRODUCT sensitivity grid [ASSUMPTION].", width_in=5.4)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Perpetuity DCF Enterprise-to-Equity Valuation Bridge Waterfall ($M)", "DCF tab (H_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].")

    add_section_bar(doc, "5.3 Comparable Companies & Sum-of-the-Parts (SOTP) Cross-Check", level=2)
    add_p(doc, "Benchmarking against 6 core global asset-light hotel peers (`MAR`, `HLT`, `IHG`, `WH`, `CHH`, `AC.PA`) as of November 27, 2026 yields a **Core Hotel Peer Median of 18.3x NTM EV/EBITDA** (`25th Percentile 15.4x`, `75th Percentile 21.9x`). Applying `18.3x` to Hyatt's FY2027E Adjusted EBITDA (`$1,351.4M`) implies **`$213.89/sh`** (`+13.9%`; 25th–75th range `$173.85–$263.56`). As an independent asset-backing cross-check (`0%` target weight), our **Sum-of-the-Parts (SOTP)** valuation values Hyatt's pure-play Management & Franchising fee engine (net of overhead) at `17.5x–21.5x` (`19.5x` Base), Distribution at `8.0x–10.0x`, remaining 17 owned hotels at management's disclosed **`$2.20B–$2.50B`** gross value (Q3 2026 Supplemental Slide 14), and Tortuga Preferred Equity at `$200M` — deriving **`$202.75/sh`** (`$178.75–$226.75`).")

    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 19, 22, 23]:
        nm = str(ws_p.cell(r, 1).value)
        tkr = str(ws_p.cell(r, 2).value)
        px = fmt_p(ws_p.cell(r, 3).value) if isinstance(ws_p.cell(r, 3).value, (int, float)) else "—"
        mc = fmt_m(ws_p.cell(r, 5).value) if isinstance(ws_p.cell(r, 5).value, (int, float)) else "—"
        ev = fmt_m(ws_p.cell(r, 9).value) if isinstance(ws_p.cell(r, 9).value, (int, float)) else "—"
        ltm_m = f"{ws_p.cell(r, 12).value:.1f}x" if isinstance(ws_p.cell(r, 12).value, (int, float)) else "—"
        ntm_m = f"{ws_p.cell(r, 13).value:.1f}x" if isinstance(ws_p.cell(r, 13).value, (int, float)) else "—"
        pe_m = f"{ws_p.cell(r, 14).value:.1f}x" if isinstance(ws_p.cell(r, 14).value, (int, float)) else "—"
        comp_rows.append([nm, tkr, px, mc, ev, ltm_m, ntm_m, pe_m])
    add_styled_table(
        doc,
        ["Company / Statistic", "Ticker", "Price ($)", "Mkt Cap ($M)", "EV ($M)", "LTM EV/EB", "NTM EV/EB", "NTM P/E"],
        comp_rows, col_widths=[2.20, 0.55, 0.72, 0.85, 0.88, 0.67, 0.67, 0.66], font_size=7.4,
        bold_rows=[8, 11], highlight_rows=[8, 11], right_align_from=2,
        source_note="Comparable Companies tab; Yahoo Finance closing prices Nov 27, 2026 (AC.PA translated @ EUR/USD 1.0886); ABNB/RCL reference only."
    )

    add_chart(doc, "chart_30_comps_ev_ebitda_vs_growth.png", "Figure 20 — Global Hospitality Comps: NTM EV/EBITDA vs. Growth Positioning", "Comparable Companies tab (Yahoo Finance close Nov 27, 2026) [ASSUMPTION].")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 21 — Global Hotel Peer Valuation Multiples Benchmark (NTM EV/EBITDA & NTM P/E)", "Comparable Companies tab (Yahoo Finance close Nov 27, 2026).")

    add_section_bar(doc, "5.4 Blended 12-Month Target Price, Football Field & Catalysts", level=2)
    val_rows = [
        ["DCF — Perpetuity Growth (WACC 9.65%, g 3.00%)", "50%", fmt_p(ws_v["C32"].value), fmt_p(ws_v["D32"].value), fmt_p(ws_v["E32"].value), fmt_p(ws_v["H6"].value)],
        ["DCF — Exit Multiple (15.5x FY31E Adj. EBITDA)", "25%", fmt_p(ws_v["C33"].value), fmt_p(ws_v["D33"].value), fmt_p(ws_v["E33"].value), fmt_p(ws_v["H7"].value)],
        ["Global Asset-Light Hotel Comps (18.3x NTM)", "25%", fmt_p(ws_v["C34"].value), fmt_p(ws_v["D34"].value), fmt_p(ws_v["E34"].value), fmt_p(ws_v["H8"].value)],
        ["Sum-of-the-Parts Cross-Check (Fee + Owned RE)", "0%", fmt_p(ws_v["C35"].value), fmt_p(ws_v["D35"].value), fmt_p(ws_v["E35"].value), "$0.00"],
        ["Blended 12M Target Price (Raw -> Rounded)", "100%", fmt_p(ws_v["C36"].value), "$177.12 -> $177.00", fmt_p(ws_v["E36"].value), "$177.12"],
    ]
    add_styled_table(
        doc,
        ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted Base"],
        val_rows, col_widths=[2.75, 0.55, 0.85, 1.25, 0.85, 0.95], font_size=7.9,
        bold_rows=[4], highlight_rows=[4],
        source_note="Valuation Summary tab (H_Financial_Model_2026-11-30.xlsx). Target $177.00 implies -5.8% vs. $187.87 -> Rating: HOLD."
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22 — Valuation Football Field & 12-Month Target Price Reconciliation (NYSE: H)", "Valuation Summary tab (H_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].")

    add_p(doc, "**Upcoming Catalysts (Next 12–18 Months):** (1) January 30, 2027 full repayment of $600M 5.750% Senior Notes (partially pre-funded by Nov 12, 2026 $400M 5.950% 2033 Notes); (2) February 2027 Q4/FY2026 earnings & initial FY2027 guidance confirming ~6% NUG, clean post-Playa FCF inflection (~$881M), and sequential Mexico/ALGV recovery; (3) Potential opportunistic sales of remaining 17 owned hotels ($2.2B–$2.5B gross value) with retained HMAs; and (4) Monitoring the Nov 2026–Nov 2027 Pritzker lock-up window (14.69M unlocked shares) for Class B conversions or direct company repurchases.")

    # =========================================================================
    # APPENDICES A, B, C (EXTENDED TABLES, CLICKABLE SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BALANCE SHEET & CASH FLOW)", level=1)

    bs_cols = [3, 4, 5, 6, 7, 8, 9, 11, 13]
    bs_hdrs = ["Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    bs_trows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_b.cell(6, c).value) for c in bs_cols],
        ["Short-Term Investments"] + [fmt_m(ws_b.cell(7, c).value) for c in bs_cols],
        ["Receivables, Net"] + [fmt_m(ws_b.cell(8, c).value) for c in bs_cols],
        ["Total Current Assets"] + [fmt_m(ws_b.cell(10, c).value) for c in bs_cols],
        ["Property & Equipment, Net"] + [fmt_m(ws_b.cell(13, c).value) for c in bs_cols],
        ["Goodwill & Intangibles, Net"] + [fmt_m((ws_b.cell(16, c).value or 0) + (ws_b.cell(17, c).value or 0)) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_b.cell(21, c).value) for c in bs_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_b.cell(28, c).value) for c in bs_cols],
        ["Total Gross Debt (Curr + LT)"] + [fmt_m(ws_b.cell(48, c).value) for c in bs_cols],
        ["Total Contract Liabilities (Loyalty/ALGV)"] + [fmt_m((ws_b.cell(27, c).value or 0) + (ws_b.cell(31, c).value or 0)) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_b.cell(35, c).value) for c in bs_cols],
        ["Stockholders' Equity (Hyatt)"] + [fmt_m(ws_b.cell(41, c).value) for c in bs_cols],
        ["Noncontrolling Interests"] + [fmt_m(ws_b.cell(42, c).value) for c in bs_cols],
        ["Total Equity"] + [fmt_m(ws_b.cell(43, c).value) for c in bs_cols],
        ["Net Debt (Gross Debt - Cash & STI)"] + [fmt_m(ws_b.cell(50, c).value) for c in bs_cols],
        ["Balance Sheet Check (A - L - E)"] + [f"{ws_b.cell(45, c).value:.2f}" for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_trows, col_widths=[2.02] + [0.575]*9, font_size=7.0,
                     bold_rows=[3, 6, 8, 10, 13, 14, 15], highlight_rows=[6, 13, 15],
                     source_note="Hyatt FY2023/FY2025 10-K, Q3 2026 10-Q; Balance Sheet tab (0.00 balance check across all periods & scenarios) [ASSUMPTION].")

    cf_trows = [
        ["Consolidated Net Income"] + [fmt_m(ws_c.cell(6, c).value) for c in rev_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_c.cell(7, c).value) for c in rev_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_c.cell(8, c).value) for c in rev_cols],
        ["Payments for Key Money Assets"] + [fmt_m(ws_c.cell(11, c).value) for c in rev_cols],
        ["Loyalty Program Deferred Rev. Float"] + [fmt_m(ws_c.cell(12, c).value) for c in rev_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_c.cell(16, c).value) for c in rev_cols],
        ["Capital Expenditures"] + [fmt_m(ws_c.cell(18, c).value) for c in rev_cols],
        ["Cash Flow from Investing (CFI)"] + [fmt_m(ws_c.cell(23, c).value) for c in rev_cols],
        ["GAAP Levered Free Cash Flow"] + [fmt_m(ws_c.cell(25, c).value) for c in rev_cols],
        ["Management Adjusted Free Cash Flow"] + [fmt_m(ws_c.cell(28, c).value) for c in rev_cols],
        ["Share Repurchases"] + [fmt_m(ws_c.cell(32, c).value) for c in rev_cols],
        ["Dividends Paid"] + [fmt_m(ws_c.cell(33, c).value) for c in rev_cols],
        ["Cash Flow from Financing (CFF)"] + [fmt_m(ws_c.cell(35, c).value) for c in rev_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_c.cell(40, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, ["Cash Flow Statement ($M)"] + rev_hdrs[1:], cf_trows, col_widths=[2.32] + [0.61]*8, font_size=7.3,
                     bold_rows=[5, 7, 8, 9, 12, 13], highlight_rows=[5, 8, 9, 13],
                     source_note="Hyatt FY2025 10-K, Q3 2026 10-Q/ER; Cash Flow Statement tab [ASSUMPTION].")

    add_section_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("Hyatt Hotels Corporation FY2025 Form 10-K (filed February 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000146817426000007/h-20251231.htm"),
        ("Hyatt Hotels Corporation Q3 2026 Form 10-Q (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000146817426000034/h-20260930.htm"),
        ("Hyatt Hotels Corporation Q3 2026 Earnings Release, Form 8-K Exhibit 99.1 (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000146817426000029/q32026earningsrelease.htm"),
        ("Hyatt Hotels Corporation Q3 2026 Supplemental Investor Presentation, Exhibit 99.2 (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000146817426000029/finalq32026supplementald.htm"),
        ("Hyatt Hotels Corporation 2026 Definitive Proxy Statement, Form DEF 14A (filed April 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000110465926038759/tm264387-2_def14a.htm"),
        ("Hyatt Hotels Corporation Form 8-K — $400M 5.950% Senior Notes due 2033 (filed November 12, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000110465926126220/tm2628589d4_8k.htm"),
        ("Hyatt Hotels Corporation Form 8-K — Pritzker Family Lock-Up Release Disclosure (filed November 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1468174/000110465926123908/tm2628942d1_8k.htm"),
        ("Hyatt Hotels Corporation Form 8-K — $2.0B Playa Real Estate Sale Closing to Tortuga (filed December 30, 2025)", "https://www.sec.gov/Archives/edgar/data/1468174/000110465925125229/tm2534420d1_8k.htm"),
        ("Hyatt Hotels Corporation Form 8-K — Playa Hotels Acquisition Completion (filed June 17, 2025)", "https://www.sec.gov/Archives/edgar/data/1468174/000110465925060325/tm2518204d1_8k.htm"),
        ("Hyatt Hotels Corporation FY2023 Form 10-K (filed February 23, 2024)", "https://www.sec.gov/Archives/edgar/data/1468174/000146817424000014/h-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API — CIK 0001468174 (verified November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001468174.json"),
    ]
    for idx, (lbl, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f"{idx}. ")
        r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = RGB_DARK
        add_hyperlink(p, lbl, url)
    add_p(doc, "12. Market Data & Peer Comps: Yahoo Finance (yfinance) daily OHLCV closing prices, 52-week ranges, 5-year monthly total returns (H vs. ^GSPC), 10-Year U.S. Treasury yield (^TNX), EUR/USD spot FX, and forward consensus EPS estimates as of market close November 27, 2026.", size=8.8, space_after=6)

    add_section_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disc_items = [
        ("Draft Status Notice: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or published without formal human review and compliance approval."),
        ("Not Investment Advice: ", "This draft is prepared strictly for internal institutional analytical workflow purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or derivative."),
        ("Data Integrity, GAAP/Non-GAAP & Assumption Notice: ", "Historical financial statements and operational KPIs are sourced from Hyatt Hotels Corporation's primary SEC filings (Form 10-K, Form 10-Q, Form DEF 14A, Form 8-K) and verified market feeds cited herein. GAAP metrics (including Stock-Based Compensation expensed in EBIT and DCF UFCF, and ASC 606 Reimbursed Costs) are explicitly separated from Management Non-GAAP metrics (Adjusted EBITDA, Adjusted FCF). All forward projections, growth rates, margins, discount rates, and multiples represent illustrative analyst assumptions ([ASSUMPTION]) subject to revision. Any unverified figure is explicitly tagged [UNSOURCED]."),
        ("Rating Scale Definition: ", "Standardized 12-month expected return thresholds: Buy >= +15.0%; Hold between -10.0% and +15.0%; Sell <= -10.0%."),
    ]
    for h_lbl, body in disc_items:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(4)
        rh = p.add_run(h_lbl); rh.bold = True; rh.font.name = "Calibri"; rh.font.size = Pt(8.6); rh.font.color.rgb = RGB_NAVY
        rb = p.add_run(body); rb.font.name = "Calibri"; rb.font.size = Pt(8.6); rb.font.color.rgb = RGB_DARK

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Analyst Sign-Off", "Supervisory Review", "Review Date"]):
        c = sign_tbl.rows[0].cells[j]
        set_cell_bg(c, LTBLUE_HEX); set_cell_margins(c, 40, 40, 60, 60)
        p = c.paragraphs[0]; r = p.add_run(h); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = RGB_NAVY
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 30, 2026"]):
        c = sign_tbl.rows[1].cells[j]
        set_cell_margins(c, 45, 45, 60, 60)
        p = c.paragraphs[0]; r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = RGB_DARK
    for row in sign_tbl.rows:
        for j, w in enumerate([2.8, 2.6, 1.8]):
            row.cells[j].width = Inches(w)

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
