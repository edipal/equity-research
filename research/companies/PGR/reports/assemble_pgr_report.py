#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report Assembler (.docx)
Company: The Progressive Corporation (NYSE: PGR)
As-of Date: 2026-11-28
Reads cached values strictly from LibreOffice-recalculated PGR_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 research prose verbatim, embeds all 19 300-DPI PNG charts (<= 6.0" width),
includes clickable hyperlinks, Word TOC field, page numbers, and mandatory Disclosures appendix.
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("research/companies/PGR")
MODEL_PATH = ROOT / "models/PGR_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = ROOT / "reports/PGR_Research_Document_2026-11-28.md"
VALUATION_MD = ROOT / "reports/PGR_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/PGR_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ACCENT_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
BORDER_HEX = "BFBFBF"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)

# Load recalculated model (data_only=True)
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


# -------------------------------------------------------------------------
# XML & Formatting Helpers
# -------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color=BORDER_HEX):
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

def add_field(run, field_instruction):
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

def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_section_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        run.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p

def add_rich_paragraph(doc, text, space_after=5, font_size=9.5, left_indent=0.0):
    """Parse **bold** and *italic* inline markdown cleanly with zero raw tokens left behind."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    # Strip backticks cleanly
    clean = text.replace("`", "")
    # Split on **bold** first, then *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB
        else:
            sub_toks = re.split(r"(\*[^*]+\*)", tok)
            for st in sub_toks:
                if not st: continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(st)
                r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB
    return p

def add_chart(doc, filename, caption, source, width=5.85):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(7)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.color.rgb = MUTED_RGB

def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, accent_rows=None, source_note=None, font_size=8.3, right_align_from=1):
    bold_rows = set(bold_rows or [])
    accent_rows = set(accent_rows or [])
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
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths: cell.width = Inches(col_widths[j])

    # Data rows
    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_bold = i in bold_rows or i in accent_rows
        bg = ACCENT_HEX if i in accent_rows else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_bold; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB
            if col_widths: cell.width = Inches(col_widths[j])

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(7)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.color.rgb = MUTED_RGB
    return tbl

def fmt_m(v): return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
def fmt_d(v): return f"${v:,.2f}"
def fmt_p(v): return f"{v*100:.1f}%"
def fmt_x(v): return f"{v:.1f}x"
def fmt_x2(v): return f"{v:.2f}x"

def parse_md_sections(md_path):
    """Parse Task 1 markdown into a dict keyed by top-level ## N. SECTION TITLE."""
    txt = md_path.read_text(encoding="utf-8")
    sections = {}
    parts = re.split(r"\n(?=## \d+\.)", txt)
    for part in parts:
        m = re.match(r"## (\d+)\.\s+(.+?)\n(.*)", part, re.S)
        if m:
            sections[int(m.group(1))] = (m.group(2).strip(), m.group(3).strip())
    return sections

def render_md_body(doc, md_text):
    """Convert markdown paragraphs, ### / #### headings, bullets, and tables to native Word elements."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Markdown table
        if line.startswith("|") and i + 1 < len(lines) and lines[i+1].strip().startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = []
            for tl in tbl_lines:
                cells = [c.strip().replace("**", "").replace("*", "") for c in tl.strip("|").split("|")]
                if all(re.match(r"^:?-{2,}:?$", c) for c in cells):
                    continue
                parsed.append(cells)
            if len(parsed) >= 2:
                hdr = parsed[0]
                body = parsed[1:]
                # Clean bold total rows
                b_rows = [idx for idx, r in enumerate(body) if any(k in r[0].lower() for k in ("total", "companywide", "progressive"))]
                add_styled_table(doc, hdr, body, bold_rows=b_rows, font_size=7.8, right_align_from=1)
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1; continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1; continue
        if line.startswith("*   ") or line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            bullet_txt = re.sub(r"^(\*\s+|-\s+|\d+\.\s+)", "", line)
            p = add_rich_paragraph(doc, "• " + bullet_txt, space_after=3.5, font_size=9.2, left_indent=0.18)
            p.paragraph_format.first_line_indent = Inches(-0.12)
            i += 1; continue
        if line.startswith("*Sources:") or line.startswith("*Source:"):
            p = add_rich_paragraph(doc, line, space_after=6, font_size=8.0)
            for r in p.runs: r.font.color.rgb = MUTED_RGB
            i += 1; continue
        # Regular paragraph
        add_rich_paragraph(doc, line, space_after=5, font_size=9.5)
        i += 1


def build_report():
    doc = Document()

    # Page Setup: Letter, 0.7" margins -> 7.1" usable width (charts capped at <= 6.0"!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.70)
        section.right_margin = Inches(0.70)
        section.different_first_page_header_footer = False

        # Running Header
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("THE PROGRESSIVE CORPORATION (NYSE: PGR) | INITIATING COVERAGE — HOLD ($240.00 PT) | DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = MUTED_RGB

        # Running Footer with Draft Notice + Page X of Y
        ftr = section.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = MUTED_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = MUTED_RGB
        r_num = ftr.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

    # Set default Normal font to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # Pull key verified metrics from Excel
    cur_px = float(ws_dcf["C7"].value)
    pt_px = float(ws_val["C15"].value)
    upside = float(ws_val["C16"].value)
    div_yld = float(ws_val["C17"].value)
    tot_ret = float(ws_val["C18"].value)
    rating = str(ws_val["C19"].value)
    mcap_b = float(ws_dcf["C14"].value) / 1000.0
    ev_b = float(ws_dcf["C20"].value) / 1000.0
    wacc_val = float(ws_wacc["C30"].value)
    ke_val = float(ws_wacc["C9"].value)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Warning Banner
    banner = doc.add_table(rows=2, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_draft = banner.rows[0].cells[0]
    set_cell_shading(c_draft, "C00000")
    set_cell_margins(c_draft, top=35, bottom=35, left=80, right=80)
    p0 = c_draft.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c_hdr = banner.rows[1].cells[0]
    set_cell_shading(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=70, bottom=70, left=100, right=100)
    p1 = c_hdr.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(2)
    r1 = p1.add_run("INITIATING COVERAGE  |  THE PROGRESSIVE CORPORATION (NYSE: PGR)")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(14); r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1b = c_hdr.add_paragraph()
    p1b.paragraph_format.space_before = Pt(0); p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Financials — Property & Casualty Insurance   |   November 28, 2026   |   Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.8); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(3); sp.paragraph_format.space_after = Pt(3)

    # Top Split Grid: Left Rating Box (2.55") + Right Figure 1 Stock Chart (4.55")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.55); right_c.width = Inches(4.55)
    set_cell_shading(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

    def add_kv(cell, k, v, bold_v=False, color_v=DARK_RGB, first=False):
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        rk = p.add_run(f"{k}: "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.5); rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v); rv.bold = bold_v; rv.font.name = "Calibri"; rv.font.size = Pt(8.5); rv.font.color.rgb = color_v

    add_kv(left_c, "Rating", f"{rating} (Standardized Scale)", bold_v=True, color_v=NAVY_RGB, first=True)
    add_kv(left_c, "Price (Nov 27, 2026)", f"${cur_px:.2f}", bold_v=True)
    add_kv(left_c, "12M Target Price", f"${pt_px:.2f} ({upside*100:+.1f}%)", bold_v=True, color_v=GREEN_RGB)
    add_kv(left_c, "Est. NTM Div. / Tot. Ret.", f"{div_yld*100:.1f}% / {tot_ret*100:+.1f}%")
    add_kv(left_c, "52-Week Range", "$189.20 – $241.02")
    add_kv(left_c, "Market Cap / EV", f"${mcap_b:.1f}B / ${ev_b:.1f}B")
    add_kv(left_c, "Diluted Shares (Oct'26)", "580.0M (577.7M End)")
    add_kv(left_c, "BVPS (Q3'26 / Oct'26)", "$59.56 / $61.90")
    add_kv(left_c, "Bear / Base / Bull", "$161 / $240 / $311")
    add_kv(left_c, "Watchlist Entry Zone", "$210.00 – $220.00")
    add_kv(left_c, "Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]")

    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(1)
    rr = rp.add_run("Figure 1 - Progressive (PGR) 24-Month Stock Price Performance vs. S&P 500")
    rr.bold = True; rr.font.name = "Calibri"; rr.font.size = Pt(8.2); rr.font.color.rgb = NAVY_RGB
    rp2 = right_c.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_before = Pt(0); rp2.paragraph_format.space_after = Pt(1)
    rp2.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.70))
    rp3 = right_c.add_paragraph()
    rp3.paragraph_format.space_before = Pt(0); rp3.paragraph_format.space_after = Pt(0)
    r3 = rp3.add_run("Source: Yahoo Finance close Nov 27, 2026; internal draft target ($240.00).")
    r3.italic = True; r3.font.name = "Calibri"; r3.font.size = Pt(7.2); r3.font.color.rgb = MUTED_RGB

    # Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hbar.rows[0].cells[0]
    set_cell_shading(hc, SUBHDR_HEX)
    set_cell_margins(hc, top=28, bottom=28, left=70, right=70)
    hp = hc.paragraphs[0]; hp.paragraph_format.space_before = Pt(0); hp.paragraph_format.space_after = Pt(0)
    hr_b = hp.add_run("INITIATING COVERAGE — HOLD ($240.00 PT) | WIDE-MOAT #1 AUTO COMPOUNDER FULLY PRICED AT MARGIN PEAK")
    hr_b.bold = True; hr_b.font.name = "Calibri"; hr_b.font.size = Pt(9.0); hr_b.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at HOLD with $240.00 Target Price (+0.4% Price / +4.3% Total Return).** We initiate coverage on The Progressive Corporation (NYSE: PGR), America's premier data-driven P&C underwriter (40.53M policies in force as of Oct 2026; $83.2B FY25 NPW), with a disciplined HOLD rating. At $239.14 (within 0.8% of its $241.02 52-week high), PGR trades at 14.6x normalized FY27E Core Operating EPS ($16.41) and 4.02x Q3 2026 book value ($59.56; 3.86x Oct BVPS of $61.90) — leaving minimal margin of safety as industry auto competition intensifies.",
        "**Unmatched #1 Personal & Commercial Auto Moat, Powered by Snapshot Telematics.** Progressive gained 210 bps of U.S. private passenger auto market share in 2025 to 18.60% (NAIC) — reaching #1 TTM share in 2026 (S&P Global) — while holding #1 U.S. Commercial Auto share ($10.6B NPW). With >100B Snapshot telematics miles, 50% direct new-business UBI adoption, six-month repricing agility, and 40,000+ independent agencies alongside its Direct engine, PGR consistently outperforms peers by 400–600 bps on combined ratio.",
        "**Cyclical Margin Normalization Offsets Rising $100B+ Investment Float Income.** Following peak underwriting margins (87.4% FY25A CR; 87.9% 10M26A CR), competitors are once again 'trading margin for growth' via rate cuts and higher ad spend (Q3'26 call). Our Base Case models GAAP combined ratio normalizing from 88.3% (FY26E) to 91.2% (FY27E) and 92.2% (FY29E–FY30E) [ASSUMPTION], causing Core EPS to step down from $18.61 (FY26E) to $16.41 (FY27E) before compounding to $18.86 (FY30E), cushioned by net investment income climbing from $3.55B (FY25A) to $4.89B (FY30E).",
        "**Triangulated Valuation Converges Tightly Around $240; Accumulate on Pullbacks to $210–$220.** Our blended $240.00 target weights Excess-Capital Distributable FCF DCF (40%: $231.06 at 8.11% WACC, 2.50% g), Forward P/E (30%: $246.16 at 15.0x FY27E Core EPS), and Justified P/B vs. ROE (30%: $245.19 at 3.95x FY27E BVPS for 25.6% normalized ROE). Key risks: auto price war (Bear $161) vs. sustained sub-90% CR (Bull $311)."
    ]
    for b in p1_bullets:
        p = add_rich_paragraph(doc, "■ " + b, space_after=2.5, font_size=8.0)
        p.paragraph_format.line_spacing = 1.04

    # Page 1 Financial & Valuation Summary Table (FY24A - FY28E — compact 10-row institutional tearsheet)
    p1_cols = ["E", "F", "H", "I", "J"]
    p1_hdr = ["Financial & Valuation Summary ($M, ex-per share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Premiums Written (NPW)"] + [fmt_m(ws_rev[f"{c}12"].value) for c in p1_cols],
        ["Net Premiums Earned (NPE) / Growth %"] + [f"{fmt_m(ws_rev[f'{c}22'].value)} ({fmt_p(ws_rev[f'{c}23'].value)})" for c in p1_cols],
        ["GAAP Combined Ratio (%) [Ceiling <= 96.0%]"] + [fmt_p(ws_is[f"{c}46"].value) for c in p1_cols],
        ["Net Investment Income ($M)"] + [fmt_m(ws_is[f"{c}37"].value) for c in p1_cols],
        ["Core Operating Net Income ($M)"] + [fmt_m(ws_is[f"{c}39"].value) for c in p1_cols],
        ["Core Operating Diluted EPS ($) / GAAP EPS"] + [f"{fmt_d(ws_is[f'{c}40'].value)} / {fmt_d(ws_is[f'{c}33'].value)}" for c in p1_cols],
        ["Book Value per Share (BVPS, $) / Core ROE"] + [f"{fmt_d(ws_bs[f'{c}42'].value)} ({fmt_p(ws_is[f'{c}49'].value)})" for c in p1_cols],
        ["Core P/E (x) / Price-to-Book (x) at $239.14"] + [f"{fmt_x(cur_px / ws_is[f'{c}40'].value)} / {fmt_x2(cur_px / ws_bs[f'{c}42'].value)}" for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(doc, p1_hdr, p1_rows, col_widths=[2.45, 0.93, 0.93, 0.93, 0.93, 0.93],
                     bold_rows=[2, 5, 6, 7], accent_rows=[5], font_size=7.4,
                     source_note="Progressive FY2025 Form 10-K/Ex.13, Q3 2026 10-Q, Oct 2026 8-K, and internal draft model [ASSUMPTION] for FY26E–FY28E. Core Operating metrics exclude realized/unrealized security marks.")
    for row_obj in tbl_p1.rows:
        for cell in row_obj.cells:
            set_cell_margins(cell, top=24, bottom=24, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    toc_summary_rows = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating Box, Stock Chart, Key Takeaways & Summary Table"],
        ["Section 1", "Investment Thesis & Key Risks — Core Thesis, 4 Supporting Pillars & Market Share"],
        ["Section 2", "Company Overview & Industry Fundamentals (Company 101) — Overview, History, Management, Products, GTM, Industry, Competition, TAM & 12 Categorized Risks"],
        ["Section 3", "Financial Analysis, Projection Assumptions & Scenarios — Historicals (FY22A–Oct'26A), 5Y Base Forecast (FY26E–FY30E) & Bear/Base/Bull Scenarios"],
        ["Section 4", "Valuation Analysis & 12-Month Price Target — WACC (8.11%), Excess-Capital DCF ($231), 5x5 Sensitivity, P&C Comps, Justified P/B-ROE, Football Field & Catalysts"],
        ["Appendix A", "Extended Balance Sheet & Cash Flow Model Tables (FY22A–FY30E, Balance Check = $0.00)"],
        ["Appendix B", "Data Sources & References (Primary SEC Filings, IR, Industry & Market Data Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Draft Status, Not Investment Advice & Analyst Sign-Off)"],
    ]
    add_styled_table(doc, ["Section", "Report Contents & Analytical Coverage"], toc_summary_rows,
                     col_widths=[1.15, 5.95], bold_rows=[], font_size=8.6, right_align_from=2,
                     source_note="Dynamic Word TOC field above updates automatically in Microsoft Word; summary guide provided for immediate PDF navigation.")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)

    add_section_heading(doc, "1.1 Core Investment Thesis — Elite Moat, Disciplined Valuation Hold", level=2)
    add_rich_paragraph(doc, "We initiate coverage on **The Progressive Corporation (NYSE: PGR)** with a **HOLD** rating and a **12-month price target of $240.00**, representing **+0.4% price upside** (+4.3% total return including an estimated 3.9% dividend yield) from the November 27, 2026 closing price of **$239.14**. Over nearly nine decades, Progressive has constructed arguably the widest competitive moat in U.S. personal lines property & casualty insurance — uniting granular actuarial pricing, over 100 billion miles of proprietary **Snapshot®** telematics data, six-month auto policy repricing agility, a dual-channel Direct (57%) and Independent Agency (43%) distribution engine, and an unshakeable cultural mandate to underwrite at or below a **96.0% combined ratio**.")
    add_rich_paragraph(doc, "Our **HOLD** stance is strictly a function of **valuation discipline near peak cycle margins**, not franchise quality. Between FY2022 and FY2025, Progressive capitalized brilliantly on post-pandemic claims inflation — pricing ahead of rivals, expanding policies in force by +39.6% (+11.3M policies) to 38.62M (and **40.53M** by October 31, 2026), overtaking State Farm for the #1 trailing-12-month U.S. private auto market share rank in 2026, and harvesting extraordinary **87.4% (FY2025A)** and **87.9% (10M 2026A)** GAAP combined ratios alongside **35%+ ROE**. However, with peers (GEICO, State Farm, Allstate) now restored to underwriting profitability and actively cutting rates and ramping ad spend in late 2026, Progressive's combined ratio is entering a healthy normalization phase toward **91.2%–92.2%** in FY2027E–FY2030E [ASSUMPTION]. At **14.6x FY2027E Core Operating EPS ($16.41)** and **4.02x Q3 2026 book value**, shares already embed sustained ~25%+ ROE. We recommend accumulating shares on pullbacks into the **$210–$220** entry zone (~13x FY27E Core EPS).")

    thesis_pillars = [
        "**Pillar 1 — Structural #1 Auto Leadership & Telematics Flywheel:** With 18.60% U.S. private auto market share in 2025 (NAIC, +210 bps YoY) and #1 Commercial Auto scale ($10.6B FY25 NPW), Progressive operates at a 400–600 bps combined ratio advantage vs. legacy peers. Its newest personal auto segmentation model reached 85% of nationwide NPW (ex-CA) by Q3 2026, while ~50% of direct new business selects Snapshot UBI (which both discounts safe drivers and surcharges the riskiest ~20% at renewal).",
        "**Pillar 2 — $100B+ Investment Float Engine Cushions Underwriting Normalization:** Invested assets reached **$100.17B** as of October 31, 2026 (95.2% liquid fixed-income/short-term, 3.6-year duration, AA- average quality). Because book yield stepped up from 2.3% (FY22) to 4.2% YTD (4.4% in Oct 2026), Net Investment Income scales from **$3.55B (FY25A)** to **$4.89B (FY30E)** [ASSUMPTION], rising from 26% to 36% of core pre-tax profits and anchoring ~25.6% average Core Operating ROE through FY2030E.",
        "**Pillar 3 — De-Risked Property & Commercial Lines (BOP) Optionality:** Aggressive coastal pruning and rate adequacy slashed Personal Property's combined ratio from 98.3% (FY24A) to **75.1% (FY25A)** and **74.7% (10M26A)**, reinforcing household bundling ('Robinsons') without jeopardizing capital. In Commercial Lines (87.0% FY25A CR), cross-selling Business Owners Policies (BOP) to 1.26M commercial auto clients provides a multi-billion-dollar greenfield adjacency.",
        "**Pillar 4 — Shareholder-Aligned Capital Return:** Operating at conservative 19.0% debt-to-total-capital (declining to 17.3% in FY27E after retiring $1.0B of maturing notes) and ~2.9x NPW/surplus, Progressive dynamically deploys excess capital into annual variable dividends ($13.50/sh for FY25; ~$8.93/sh est. FY26E variable + $0.40 regular = $9.33/sh) and opportunistic buybacks ($1.94B YTD through October 2026)."
    ]
    for tp in thesis_pillars:
        add_rich_paragraph(doc, "• " + tp, space_after=4, font_size=9.2, left_indent=0.16)

    add_chart(doc, "chart_13_us_auto_market_share.png",
              "Figure 2 - U.S. Private Passenger Auto Market Share (NAIC 2025; PGR Reached #1 TTM in 2026)",
              "NAIC 2025 Market Share Report; S&P Global Market Intelligence (May 2026); ranks 5–7 estimated [ASSUMPTION].")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & INDUSTRY FUNDAMENTALS (COMPANY 101)", level=1)

    t1_secs = parse_md_sections(RESEARCH_MD)
    # Map Task 1 sections 1..9 cleanly into Company 101 & Risks with inline charts!
    sec_order = [
        (1, "2.1 Company Overview", None),
        (2, "2.2 Company History & Strategic Evolution", None),
        (3, "2.3 Management Team & Corporate Governance", None),
        (4, "2.4 Products, Pricing & Telematics Technology", ("chart_06_channel_profitability_comparison.png", "Figure 3 - Underwriting Combined Ratio by Segment & Channel (FY23A–10M26A)", "Progressive FY2025 Form 10-K/Ex.13 and October 2026 Monthly Form 8-K (filed Nov 18, 2026).")),
        (5, "2.5 Customers & Dual-Channel Go-to-Market Strategy", ("chart_05_pif_growth_by_line.png", "Figure 4 - Policies in Force (PIF) Scale & Composition (FY22A–FY30E)", "Progressive FY2024–FY2025 10-K/Ex.13, Oct 2026 8-K (40.53M actual PIF), and draft model [ASSUMPTION].")),
        (6, "2.6 Industry Overview & Underwriting Cycle", None),
        (7, "2.7 Competitive Landscape & Moat Assessment", None),
        (8, "2.8 Market Opportunity (TAM)", None),
        (9, "2.9 Comprehensive Risk Assessment", None),
    ]
    for sec_num, heading_title, inline_chart in sec_order:
        if sec_num in t1_secs:
            add_section_heading(doc, heading_title, level=2)
            render_md_body(doc, t1_secs[sec_num][1])
            if inline_chart:
                add_chart(doc, inline_chart[0], inline_chart[1], inline_chart[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance (FY2022A–Q3/Oct 2026A)", level=2)
    add_rich_paragraph(doc, "Progressive's financial trajectory from FY2022 through October 2026 showcases extraordinary earnings compounding and operating resilience across an entire P&C underwriting cycle. Net premiums written expanded at a **17.7% 3-year CAGR** from **$51.08B (FY2022A)** to **$83.17B (FY2025A)**, while net premiums earned rose from **$49.24B** to **$81.66B** (+18.4% CAGR). Through the first ten months of 2026 (ended October 31, 2026; Form 8-K filed November 18, 2026), NPW reached **$74.10B** (+4.9% YoY) and NPE reached **$71.58B** (+5.8% YoY), tracking squarely toward our **$87.48B** FY2026E NPW and **$86.17B** FY2026E NPE Base Case forecasts.")
    add_rich_paragraph(doc, "Crucially, investors must separate **GAAP Net Income** (which includes mark-to-market unrealized/realized gains and losses on Progressive's $4.8B equity portfolio under ASU 2016-01) from **Core Operating Net Income**. In FY2022, a -$1.91B realized/holding loss on securities and a $225M Property goodwill impairment depressed GAAP Diluted EPS to $1.18 (4.4% ROE), obscuring $2.37B ($4.03/sh) of resilient Core Operating Net Income achieved at a 95.8% combined ratio. As earned rate increases overtook moderating severity in FY2024–FY2025, GAAP combined ratio improved 835 bps from 95.8% (FY2022) to **87.4% (FY2025A)** — even after absorbing a one-time **$1.224B** (1.5-point) Florida statutory excess-profit policyholder credit — propelling Core Operating Diluted EPS to **$18.25** (GAAP EPS $19.23) and Core Operating ROE to **38.4%**.")

    add_chart(doc, "chart_02_npw_and_npe_growth.png",
              "Figure 5 - Net Premiums Written (NPW), Earned (NPE) & YoY Growth (FY22A–FY30E)",
              "Progressive FY2024–FY2025 Form 10-K/Ex.13, Q3 2026 10-Q, Oct 2026 8-K, and internal draft model [ASSUMPTION].")

    add_chart(doc, "chart_03_segment_premiums_stacked_area.png",
              "Figure 6 - Net Premiums Written by Segment & Distribution Channel (FY22A–FY30E)",
              "Progressive Revenue Model tab (FY22A–FY25A actuals from 10-K/Ex.13; FY26E–FY30E Base Case [ASSUMPTION]).")

    # Full Historical + Projected Income Statement Extract Table
    is_cols = ["C", "D", "E", "F", "H", "I", "J", "K", "L"]
    is_hdr = ["Income Statement ($M, ex-EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["Net Premiums Written (NPW)"] + [fmt_m(ws_rev[f"{c}12"].value) for c in is_cols],
        ["Net Premiums Earned (NPE)"] + [fmt_m(ws_is[f"{c}6"].value) for c in is_cols],
        ["Net Investment Income"] + [fmt_m(ws_is[f"{c}37"].value) for c in is_cols],
        ["Realized/Holding Security Gains"] + [fmt_m(ws_is[f"{c}8"].value) for c in is_cols],
        ["Fees & Service Revenues"] + [fmt_m(ws_is[f"{c}9"].value + ws_is[f"{c}10"].value) for c in is_cols],
        ["Total GAAP Revenues"] + [fmt_m(ws_is[f"{c}11"].value) for c in is_cols],
        ["Losses & LAE Incurred"] + [fmt_m(ws_is[f"{c}14"].value) for c in is_cols],
        ["Policy Acq. & Other UW Exp.*"] + [fmt_m(ws_is[f"{c}15"].value + ws_is[f"{c}16"].value + ws_is[f"{c}17"].value) for c in is_cols],
        ["Pre-Tax Underwriting Profit"] + [fmt_m(ws_is[f"{c}36"].value) for c in is_cols],
        ["Interest Expense"] + [fmt_m(ws_is[f"{c}20"].value) for c in is_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is[f"{c}28"].value) for c in is_cols],
        ["Core Operating Net Income"] + [fmt_m(ws_is[f"{c}39"].value) for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_d(ws_is[f"{c}33"].value) for c in is_cols],
        ["Core Operating Diluted EPS ($)"] + [fmt_d(ws_is[f"{c}40"].value) for c in is_cols],
        ["Loss & LAE Ratio (% NPE)"] + [fmt_p(ws_is[f"{c}44"].value) for c in is_cols],
        ["UW Expense Ratio (Net, % NPE)"] + [fmt_p(ws_is[f"{c}45"].value) for c in is_cols],
        ["GAAP Combined Ratio (%)"] + [fmt_p(ws_is[f"{c}46"].value) for c in is_cols],
        ["Core Operating ROE (%)"] + [fmt_p(ws_is[f"{c}49"].value) for c in is_cols],
    ]
    add_styled_table(doc, is_hdr, is_rows, col_widths=[1.88]+[0.58]*9,
                     bold_rows=[5, 8, 10, 11, 13, 16, 17], accent_rows=[13, 16], font_size=7.1,
                     source_note="Progressive FY2024–FY2025 10-K/Ex.13, Q3 2026 10-Q, and draft Financial Model (Income Statement tab) [ASSUMPTION]. *FY25A includes $1,224M FL policyholder credit.")

    add_section_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_rich_paragraph(doc, "Our 5-year Base Case projections anchor FY2026E tightly to Progressive's actual 10M 2026 monthly Form 8-K run-rate (filed November 18, 2026) and model a disciplined, cycle-aware normalization from FY2027E through FY2030E:")
    proj_bullets = [
        "**Premium Growth & Channel Mix (`Revenue Model`):** Total NPW grows **+5.2%** in FY2026E ($87.48B, anchored to 10M26 actual +4.9%), then compounds at **+6.2%–6.6%** annually across FY2027E–FY2030E to reach **$112.3B** (+6.2% 5Y CAGR). Direct Vehicles leads growth (+7.0%–8.0% annually), Agency Vehicles grows +4.5%–5.0% as bundled retention holds, Commercial Lines accelerates to +6.5%–7.0% on BOP/fleet adoption, and Property resumes selective +4.0%–5.0% growth in lower-CAT states. Progressive operates 100% domestically across 50 U.S. states and D.C. (no international geographic segment).",
        "**Underwriting Margins & Combined Ratio (`Income Statement`):** We project the GAAP Loss & LAE Ratio normalizing from **66.1% (FY25A)** and **67.9% (FY26E)** (vs. 67.5% calendar / 69.8% accident-year in 10M26A) to **70.6% (FY27E)**, **71.2% (FY28E)**, and **71.4% (FY29E–FY30E)** as competitors cut rates and prior-year reserve releases moderate. Policy Acquisition Costs remain steady at **7.35%–7.40%** of NPE, and Other Underwriting Expenses hold near **14.45%–14.80%** (reflecting sustained brand advertising), yielding a Net Underwriting Expense Ratio of **20.4%–20.8%** and a normalized **GAAP Combined Ratio of 91.2% (FY27E) -> 92.2% (FY29E–FY30E)** — 380 bps below Progressive's 96.0% ceiling.",
        "**Investment Portfolio & Float Yield (`Balance Sheet` & `Revenue Model`):** Total investments compound organically from **$97.37B (FY25A)** and **$102.16B (FY26E)** (Oct 31, 2026 actual: $100.17B) to **$127.90B (FY30E)** as surplus operating cash flow ($13.4B–$15.2B/yr) is swept into AA- fixed maturities. Pretax book yield averages **4.18%–4.25%** in FY26E–FY27E (Oct'26 actual: 4.4%) before edging down conservatively to **4.10%** by FY30E, driving Net Investment Income from **$3.55B (FY25A)** to **$4.89B (FY30E)**.",
        "**Capital Allocation, Debt & Balance Sheet Integrity (`Cash Flow` & `Balance Sheet`):** Effective tax rate is modeled at **21.0%**. Stock-based compensation (~0.16% of NPE) is treated strictly as a real economic expense. We model progressive retirement of **$1.0B** of Senior Notes maturing in January/March 2027 (lowering Debt from $8.38B to $7.38B and Debt-to-Total-Capital to 14.3% by FY30E), open-market share repurchases scaling from **$2.0B (FY26E)** to **$2.8B (FY30E)**, and total dividends declared (regular + annual variable) calibrated at **45%–50%** of Core Operating Net Income — keeping statutory NPW/Surplus cleanly below **3.0x** (`2.75x–2.95x`) and Balance Sheet check at **$0.00** every period."
    ]
    for pb in proj_bullets:
        add_rich_paragraph(doc, "• " + pb, space_after=4, font_size=9.2, left_indent=0.16)

    add_chart(doc, "chart_04_combined_ratio_trends.png",
              "Figure 7 - GAAP Combined Ratio Decomposition vs. 96.0% Target Ceiling (FY22A–FY30E)",
              "Progressive FY2024–FY2025 10-K/Ex.13, Oct 2026 8-K, and internal draft model (Income Statement tab) [ASSUMPTION].")

    add_chart(doc, "chart_07_investment_portfolio_and_yield.png",
              "Figure 8 - Investment Portfolio Scale ($100B+ AA-) & Net Investment Income (FY22A–FY30E)",
              "Progressive Balance Sheet & Income Statement tabs (Oct 31, 2026 actual portfolio $100.2B, 3.6yr duration, AA- avg quality).")

    add_chart(doc, "chart_08_earnings_engine_mix.png",
              "Figure 9 - Dual-Engine Pre-Tax Core Profit: Underwriting vs. Investment Float Income",
              "Progressive Income Statement tab [ASSUMPTION]; labels inside teal bars indicate Net Investment Income % share of total pre-tax operating profit.")

    add_chart(doc, "chart_09_core_eps_and_gaap_eps.png",
              "Figure 10 - GAAP Diluted EPS vs. Core Operating Diluted EPS Trajectory (FY22A–FY30E)",
              "Progressive Income Statement tab [ASSUMPTION]; Core EPS removes non-operating realized/unrealized security marks.")

    add_chart(doc, "chart_10_roe_and_bvps_compounding.png",
              "Figure 11 - Book Value per Share Compounding & Core Operating ROE (FY22A–FY30E)",
              "Progressive Balance Sheet & Income Statement tabs [ASSUMPTION]; year-end BVPS reflects Dec annual variable dividend accruals.")

    add_chart(doc, "chart_11_capital_return_and_surplus.png",
              "Figure 12 - Capital Return Mix (Dividends + Buybacks) & Statutory Surplus Discipline",
              "Progressive Cash Flow & Balance Sheet tabs (FY25 Note 14 declared $8.15B total dividends; FY26E–FY30E [ASSUMPTION]).")

    # Section 3.3: Bear / Base / Bull Scenario Analysis
    add_section_heading(doc, "3.3 Scenario Analysis (Bear / Base / Bull — Single Case Selector)", level=2)
    add_rich_paragraph(doc, "Our workbook features a single workbook-wide `Case` selector (`Scenarios!C4`: 1 = Bear, 2 = Base, 3 = Bull) that dynamically drives all 3-statement projections, statutory capital retention, balance sheet roll-forwards (verified `$0.00` balance check across all three cases), and intrinsic valuation:")

    scen_tbl_hdr = ["Scenario Parameter / Output", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    scen_tbl_rows = [
        ["Assigned Scenario Probability [ASSUMPTION]", "20%", "55%", "25%"],
        ["FY25A–FY30E NPW CAGR", "+3.2%", "+6.2%", "+8.5%"],
        ["FY2027E–FY2030E Avg GAAP Combined Ratio", "94.7% (95.3% term.)", "91.9% (92.2% term.)", "89.7% (90.0% term.)"],
        ["FY2030E Pretax Investment Book Yield", "3.50%", "4.10%", "4.35%"],
        ["FY2027E Core Operating Diluted EPS ($)", "$12.48", "$16.41", "$19.73"],
        ["FY2030E Core Operating Diluted EPS ($)", "$11.30", "$18.86", "$24.99"],
        ["FY2027E–FY2030E Avg Core Operating ROE", "17.1%", "25.6%", "32.3%"],
        ["Terminal Growth Rate (g) / Exit Multiple", "2.00% / 13.0x", "2.50% / 15.0x", "3.00% / 17.0x"],
        ["Excess-Capital DCF Implied Price ($)", "$143.42", "$231.06", "$319.61"],
        ["Forward P/E / Justified P/B Implied ($)", "$187.13 / $156.95", "$246.16 / $245.19", "$295.88 / $315.07"],
        ["Blended Scenario Target Price ($)", "$160.59 (~$161)", "$239.83 (~$240)", "$311.13 (~$311)"],
        ["Implied Return vs. Current ($239.14)", "-32.8%", "+0.3% (+0.4% rnd)", "+30.1%"],
    ]
    add_styled_table(doc, scen_tbl_hdr, scen_tbl_rows, col_widths=[2.95, 1.38, 1.38, 1.39],
                     bold_rows=[2, 4, 6, 10, 11], accent_rows=[10], font_size=8.2,
                     source_note="Progressive Financial Model (Scenarios & Valuation Summary tabs — verified live Case 1/2/3 toggle outputs) [ASSUMPTION].")

    add_chart(doc, "chart_14_scenario_eps_and_cr.png",
              "Figure 13 - Bear / Base / Bull Scenario Trajectories: Combined Ratio & Core Operating EPS",
              "Progressive Financial Model (Scenarios tab — verified live Case 1/2/3 toggle outputs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "4.1 P&C Valuation Framework & WACC Build", level=2)
    add_rich_paragraph(doc, "Because policyholder reserves ($46.79B loss/LAE reserves + $27.87B unearned premiums at Q3 2026) represent operational float funded by Progressive's $99.20B ($100.17B Oct 2026) investment portfolio rather than financial debt, industrial EV/EBITDA multiples are inappropriate for P&C insurers. We triangulate intrinsic and relative value across three insurance-appropriate pillars: **(1) Excess-Capital Distributable FCF DCF (40% weight)**, **(2) Forward P/E on normalized FY2027E Core Operating EPS (30% weight)**, and **(3) Justified P/B vs. ROE via Gordon Growth on FY2027E BVPS (30% weight)**.")

    wacc_hdr = ["WACC Component (Gross Capitalization E + D + P)", "Value", "Source / Institutional Methodology"]
    wacc_rows = [
        ["Risk-Free Rate (10-Year U.S. Treasury Yield)", f"{ws_wacc['C6'].value*100:.2f}%", "Yahoo Finance ^TNX close Nov 27, 2026 (4.936%)"],
        ["Adjusted Equity Beta (P&C Institutional Beta)", f"{ws_wacc['C7'].value:.2f}", "Raw 5Y 0.204 (distorted); Blume-adj 0.47; 0.65 conservative P&C beta [ASSUMPTION]"],
        ["Equity Risk Premium (Mature U.S. Market)", f"{ws_wacc['C8'].value*100:.2f}%", "Damodaran / Kroll long-term U.S. ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta x ERP)", f"{ke_val*100:.2f}%", "Anchors both WACC and Justified P/B-ROE valuation"],
        ["Pre-Tax / After-Tax Cost of Corporate Debt", f"{ws_wacc['C12'].value*100:.2f}% / {ws_wacc['C14'].value*100:.2f}%", "PGR Mar 2026 10Y Senior Notes due 2036 (5.15% coupon, Form 8-K); 21% tax rate"],
        ["Equity Weight / Corporate Debt Weight / Pref Weight", f"{ws_wacc['C22'].value*100:.2f}% / {ws_wacc['C23'].value*100:.2f}% / 0.00%", "Market Cap $138,701M (E) + Gross Debt $8,389M (D) + Pref $0M (P) = $147,090M"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_val*100:.2f}%", "Primary DCF discount rate (WACC!C30 -> DCF!C21); 100.00% weight check"],
    ]
    add_styled_table(doc, wacc_hdr, wacc_rows, col_widths=[2.75, 1.15, 3.20], bold_rows=[3, 6], accent_rows=[6], font_size=8.1,
                     source_note="Progressive Financial Model (WACC tab); Yahoo Finance (Nov 27, 2026); Mar 2026 Form 8-K.")

    add_section_heading(doc, "4.2 Excess-Capital Distributable FCF DCF & 5×5 Sensitivity", level=2)
    add_rich_paragraph(doc, "Our DCF models **Unlevered Distributable Free Cash Flow** — equal to Core Unlevered NOPAT plus Depreciation, less Net CapEx, less **Required Statutory Surplus Retention** (Delta NPW / 2.90x target NPW-to-surplus ratio) — while treating Stock-Based Compensation strictly as a real economic expense. Explicit 5-year cash flows ($9.63B FY26E -> $8.39B FY30E) are discounted using the **mid-year convention** (t = 0.5 to 4.5), generating **$34,211M** in PV of explicit FCFs. Perpetuity Terminal Value (g = 2.50%) equals **$153,434M** undiscounted and **$108,034M** discounted at mid-year t = 4.5, yielding an Implied Total Capital Value (EV) of **$142,245M**.")
    add_rich_paragraph(doc, "**Terminal Value Concentration Disclosure:** Terminal value represents **75.9%** of implied EV, modestly above the 50%–70% mature-company diagnostic benchmark. Rather than artificially tuning WACC or terminal growth, we retain fundamental inputs and cross-check via our **Exit Multiple DCF** (15.0x FY2030E Core Operating Net Income of $10,395M, discounted strictly at **end-of-year t = 5.0**), which implies **$236.45/share** — within **2.3%** of our Perpetuity DCF (**$231.06/share**). Deducting $8,389M corporate gross debt and adding $156M unencumbered corporate cash (policyholder float investments are NOT added as excess cash) yields **$134,012M** Implied Equity Value, or **$231.06/share** across 580.0M diluted shares.")

    add_chart(doc, "chart_12_distributable_fcf_bridge.png",
              "Figure 14 - Core NOPAT, Statutory Growth Capital Retention & Distributable FCF (FY26E–FY30E)",
              "Progressive Financial Model (DCF & Cash Flow tabs) [ASSUMPTION].")

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 15 - Excess-Capital DCF Enterprise-to-Equity Valuation Bridge (Base Case: $231.06/sh)",
              "Progressive Financial Model (DCF tab): WACC 8.11%, g = 2.50%, 580.0M diluted shares.")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 - 5×5 Live-Formula DCF Sensitivity Matrix: WACC vs. Terminal Growth ($/share)",
              "Progressive Financial Model (DCF tab, live SUMPRODUCT 5x5 grid; center cell $231.06 matches Base DCF exactly).", width=5.65)

    add_section_heading(doc, "4.3 Comparable Companies & Justified P/B vs. ROE", level=2)
    add_rich_paragraph(doc, "We benchmark Progressive against **7 pure-play U.S. P&C insurance peers** (`ALL`, `CB`, `TRV`, `HIG`, `CINF`, `WRB`, `ACGL`) using November 27, 2026 closing prices (Berkshire Hathaway is excluded as a diversified conglomerate, though GEICO is assessed competitively in Section 2.7):")

    comp_hdr = ["Company (Ticker)", "Price ($)", "MCap ($B)", "Trail P/E", "Fwd P/E", "P / B", "LTM ROE", "Comb. Ratio"]
    comp_rows = []
    for r in [6,7,8,9,10,11,12,14,15,16,17,18,21]:
        comp_rows.append([
            str(ws_comp[f"B{r}"].value),
            fmt_d(ws_comp[f"C{r}"].value),
            f"${ws_comp[f'D{r}'].value/1000:.1f}B",
            fmt_x(ws_comp[f"H{r}"].value),
            fmt_x(ws_comp[f"I{r}"].value),
            fmt_x2(ws_comp[f"J{r}"].value),
            fmt_p(ws_comp[f"K{r}"].value),
            fmt_p(ws_comp[f"L{r}"].value),
        ])
    add_styled_table(doc, comp_hdr, comp_rows, col_widths=[2.15, 0.72, 0.75, 0.68, 0.68, 0.68, 0.70, 0.74],
                     bold_rows=[7, 8, 9, 10, 11, 12], accent_rows=[9, 12], font_size=7.7,
                     source_note="Yahoo Finance closing data (Nov 27, 2026); peer combined ratios from AM Best / Q3 2026 company reports; PGR from Financial Model (Comparable Companies tab).")

    add_rich_paragraph(doc, "• **Forward P/E Valuation ($212.18 – $246.16 – $278.99):** Applying a Base multiple of **15.0x** (~75th percentile peer multiple of 14.7x; +16% quality premium vs. 12.9x peer median) to FY2027E normalized Core Operating EPS ($16.41) yields **$246.16/share** (Low: 12.93x peer median = $212.18; High: 17.0x = $278.99).")
    add_rich_paragraph(doc, "• **Justified P/B vs. ROE Valuation ($191.72 – $245.19 – $285.48):** Unadjusted peer median P/B (2.02x) understates Progressive because peers earn a median 19.3% ROE vs. Progressive's **25.6%** average FY27E–FY30E Core ROE. Via the Gordon Growth formula — Justified P/B = `(25.6% - 2.50%) / (8.35% - 2.50%) = 3.95x` — applied to FY2027E ending BVPS ($62.03) yields **$245.19/share**.")

    add_chart(doc, "chart_30_peer_pb_vs_roe_scatter.png",
              "Figure 17 - P&C Insurance Peer Valuation Benchmarking: Price/Book vs. ROE & Forward P/E",
              "Yahoo Finance (Nov 27, 2026) and Progressive Financial Model (Comparable Companies tab).")

    add_chart(doc, "chart_33_historical_valuation_multiples.png",
              "Figure 18 - Progressive Historical & Implied Forward P/E and Price/Book Multiples (FY21A–FY27E)",
              "Progressive FY2025 Ex.13 Table 90 (FY21–FY25 year-end multiples; FY22A on Core Op. EPS $4.03) & Valuation Summary tab.")

    add_section_heading(doc, "4.4 Valuation Summary, Football Field & Catalysts", level=2)
    val_hdr = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted ($)"]
    val_rows = []
    for r in [6,7,8,9,10,11]:
        val_rows.append([
            str(ws_val[f"B{r}"].value),
            fmt_d(ws_val[f"C{r}"].value),
            fmt_d(ws_val[f"D{r}"].value),
            fmt_d(ws_val[f"E{r}"].value),
            fmt_p(ws_val[f"F{r}"].value),
            fmt_d(ws_val[f"G{r}"].value),
        ])
    add_styled_table(doc, val_hdr, val_rows, col_widths=[3.10, 0.80, 0.80, 0.80, 0.72, 0.88],
                     bold_rows=[0, 1, 2, 5], accent_rows=[5], font_size=8.1,
                     source_note="Progressive Financial Model (Valuation Summary tab). Rounded 12M Target Price = $240.00 (+0.4% price upside / +4.3% total return -> HOLD).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 - Valuation Football Field: Triangulated 12-Month Target Price ($240.00 | HOLD)",
              "Progressive Financial Model (Valuation Summary tab); white diamonds mark Base midpoint for each methodology.")

    add_rich_paragraph(doc, "**Key Dated Catalysts (Next 12 Months):** (1) **December 16, 2026 (BMO):** November 2026 monthly Form 8-K (expected +2–3pt NPW calendar rebound from October) and mid-December annual variable dividend declaration; (2) **Late January 2027:** Full-year 2026 results and completion of Personal Lines leadership handover (Pat Callahan retiring; Lori Niederst / Jim Curtis assuming full stewardship); (3) **Q1 2027:** Retirement of $1.0B in maturing Senior Notes (Jan/Mar 2027), lowering debt-to-total-capital toward ~17.3%; and (4) **June 1, 2027:** Annual catastrophe reinsurance occurrence XOL tower renewal.")

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED BALANCE SHEET & CASH FLOW MODEL TABLES", level=1)

    bs_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
    bs_hdr = ["Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = [
        ["Fixed Maturities (AFS)"] + [fmt_m(ws_bs[f"{c}6"].value) for c in bs_cols],
        ["Short-Term & Equities"] + [fmt_m(ws_bs[f"{c}7"].value + ws_bs[f"{c}8"].value + ws_bs[f"{c}9"].value) for c in bs_cols],
        ["Total Investments"] + [fmt_m(ws_bs[f"{c}10"].value) for c in bs_cols],
        ["Cash & Restricted Cash"] + [fmt_m(ws_bs[f"{c}11"].value) for c in bs_cols],
        ["Premiums Receivable, Net"] + [fmt_m(ws_bs[f"{c}13"].value) for c in bs_cols],
        ["Reinsurance Rec. & DAC"] + [fmt_m(ws_bs[f"{c}14"].value + ws_bs[f"{c}15"].value + ws_bs[f"{c}16"].value) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs[f"{c}19"].value) for c in bs_cols],
        ["Unearned Premiums"] + [fmt_m(ws_bs[f"{c}22"].value) for c in bs_cols],
        ["Loss & LAE Reserves"] + [fmt_m(ws_bs[f"{c}23"].value) for c in bs_cols],
        ["Dividends Payable"] + [fmt_m(ws_bs[f"{c}24"].value) for c in bs_cols],
        ["Corporate Debt"] + [fmt_m(ws_bs[f"{c}25"].value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs[f"{c}27"].value) for c in bs_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs[f"{c}34"].value) for c in bs_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs[f'{c}37'].value:.2f}" for c in bs_cols],
        ["Book Value / Share ($)"] + [fmt_d(ws_bs[f"{c}42"].value) for c in bs_cols],
        ["Debt / Total Capital (%)"] + [fmt_p(ws_bs[f"{c}44"].value) for c in bs_cols],
        ["NPW / Stat. Surplus (x)"] + [fmt_x2(ws_bs[f"{c}46"].value) for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, col_widths=[1.60]+[0.55]*10,
                     bold_rows=[2, 6, 11, 12, 13, 14], accent_rows=[6, 12, 14], font_size=6.7,
                     source_note="Progressive FY2024–FY2025 10-K/Ex.13, Q3 2026 10-Q, and draft Balance Sheet tab [ASSUMPTION]. Balance Check = 0.00 every period.")

    cf_hdr = ["Cash Flow ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf[f"{c}6"].value) for c in bs_cols],
        ["Depreciation & SBC"] + [fmt_m(ws_cf[f"{c}7"].value + ws_cf[f"{c}8"].value) for c in bs_cols],
        ["Float & WC Changes, Net"] + [fmt_m(sum(ws_cf[f"{c}{r}"].value for r in [9,10,11,12,13,14,15])) for c in bs_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf[f"{c}16"].value) for c in bs_cols],
        ["Net Investment Portfolio Flow"] + [fmt_m(ws_cf[f"{c}22"].value) for c in bs_cols],
        ["Net Capital Expenditures"] + [fmt_m(ws_cf[f"{c}23"].value) for c in bs_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf[f"{c}24"].value) for c in bs_cols],
        ["Common Dividends Paid"] + [fmt_m(ws_cf[f"{c}27"].value) for c in bs_cols],
        ["Common Share Repurchases"] + [fmt_m(ws_cf[f"{c}30"].value) for c in bs_cols],
        ["Net Debt Iss./(Repay.)"] + [fmt_m(ws_cf[f"{c}31"].value) for c in bs_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf[f"{c}32"].value) for c in bs_cols],
        ["Ending Cash & Restr. Cash"] + [fmt_m(ws_cf[f"{c}39"].value) for c in bs_cols],
        ["Req. Stat. Capital Retention"] + [fmt_m(ws_cf[f"{c}42"].value) for c in bs_cols],
        ["Distributable Excess Cap. FCF"] + [fmt_m(ws_cf[f"{c}43"].value) for c in bs_cols],
    ]
    add_styled_table(doc, cf_hdr, cf_rows, col_widths=[1.60]+[0.55]*10,
                     bold_rows=[3, 6, 10, 11, 13], accent_rows=[3, 13], font_size=6.7,
                     source_note="Progressive FY2024–FY2025 10-K/Ex.13, Q3 2026 10-Q, and draft Cash Flow Statement tab [ASSUMPTION].")

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("Primary SEC Filings — FY2025 Form 10-K & Exhibit 13 Annual Report (Filed March 2, 2026)", "https://www.sec.gov/Archives/edgar/data/80661/000008066126000086/pgr-20251231.htm"),
        ("Primary SEC Filings — FY2024 Form 10-K & Exhibit 13 Annual Report (Filed March 3, 2025)", "https://www.sec.gov/Archives/edgar/data/80661/000008066125000007/pgr-20241231.htm"),
        ("Primary SEC Filings — Q3 2026 Form 10-Q, Period Ended Sep 30, 2026 (Filed November 2, 2026)", "https://www.sec.gov/Archives/edgar/data/80661/000008066126000379/pgr-20260930.htm"),
        ("Primary SEC Filings — October 2026 Monthly Results Form 8-K, Exhibit 99 (Filed November 18, 2026)", "https://www.sec.gov/Archives/edgar/data/80661/000008066126000384/pgr-20261118.htm"),
        ("Primary SEC Filings — 2026 Definitive Proxy Statement DEF 14A (Filed March 23, 2026)", "https://www.sec.gov/Archives/edgar/data/80661/000008066126000099/pgr-20260318.htm"),
        ("Primary SEC Filings — 2026 Senior Notes Offering Form 8-K ($1.5B, Filed March 26, 2026)", "https://www.sec.gov/Archives/edgar/data/80661/000119312526125238/d47915d8k.htm"),
        ("Primary SEC Filings — SEC EDGAR XBRL Company Facts API (CIK 0000080661, Retrieved Nov 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000080661.json"),
        ("Company Investor Relations — Progressive Executive Leadership & Corporate History (Accessed Nov 28, 2026)", "https://www.progressive.com/about/leadership/"),
        ("Company Newsroom — Progressive Fast Facts & Snapshot Telematics Disclosures (Accessed Nov 28, 2026)", "https://progressive.mediaroom.com/facts-resources/"),
        ("Industry Data — S&P Global Market Intelligence: Progressive No. 1 U.S. Private Auto Insurer TTM (May 28, 2026)", "https://www.spglobal.com/market-intelligence/en/news-insights/research/2026/05/progressive-now-no-1-us-private-auto-insurer-for-full-12-months-estimates-show"),
        ("Industry Data — NAIC 2025 Property/Casualty Market Share Reports (Published 2026)", "https://content.naic.org/sites/default/files/publication-msr-pb-property-casualty.pdf"),
        ("Credit & Regulatory — Fitch Ratings: Florida Auto & Homeowners Insurance Reforms (November 17, 2025)", "https://www.fitchratings.com/research/insurance/fitch-ratings-florida-auto-homeowners-insurance-improvements-supportive-of-credit-17-11-2025"),
        ("Market Data — Yahoo Finance (NYSE: PGR, P&C Peers & ^TNX 10Y Treasury, Close Nov 27, 2026)", "https://finance.yahoo.com/quote/PGR/"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.15)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.8)
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_box = doc.add_table(rows=1, cols=1)
    disc_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = disc_box.rows[0].cells[0]
    set_cell_shading(dc, ZEBRA_HEX)
    set_cell_margins(dc, top=80, bottom=80, left=100, right=100)
    set_table_borders(disc_box, color=NAVY_HEX)

    disclaimers = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance as of November 28, 2026, and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon for trading decisions without independent human review."),
        ("NOT INVESTMENT ADVICE: ", "This draft report is provided strictly for internal informational and analytical review purposes and does not constitute personalized investment advice, a solicitation, a recommendation, or an offer to buy, sell, or hold any security or financial instrument. Past performance is not indicative of future results."),
        ("DATA PROVENANCE & ASSUMPTIONS DISCLOSURE: ", "All historical financial metrics are extracted from primary public SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified public market data feeds cited in Appendix B. All forward financial projections, scenario parameters, WACC/beta estimates, and target valuation multiples represent illustrative analyst estimates tagged [ASSUMPTION] and are subject to substantial forecasting uncertainty, underwriting cycle volatility, catastrophe losses, regulatory changes, and macroeconomic shifts. GAAP and Non-GAAP Core Operating metrics (which exclude realized/unrealized security gains and losses) are separated and reconciled throughout."),
        ("STANDARDIZED RATING DEFINITION: ", "Ratings follow an internal 12-month expected price return scale: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), and SELL (<= -10.0%). Expected dividend yield is reported alongside price appreciation for total-return context."),
        ("ANALYST REVIEW & SIGN-OFF BLOCK: ", "Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]   |   Supervisory Analyst Review: [SUPERVISORY REVIEW — PENDING]   |   Draft Date: November 28, 2026   |   Sign-Off Date: [DATE]")
    ]
    for idx, (hdr_t, body_t) in enumerate(disclaimers):
        p = dc.paragraphs[0] if idx == 0 else dc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.12
        r1 = p.add_run(hdr_t); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = NAVY_RGB
        r2 = p.add_run(body_t); r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")

if __name__ == "__main__":
    build_report()
