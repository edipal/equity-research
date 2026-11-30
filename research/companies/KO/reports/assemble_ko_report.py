#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report Assembler (DOCX)
The Coca-Cola Company (NYSE: KO) — As of November 28, 2026

Reads:
  - KO_Financial_Model_2026-11-28.xlsx (cached LibreOffice values, data_only=True)
  - KO_Research_Document_2026-11-28.md (Company 101 prose verbatim)
  - KO_Valuation_Analysis_2026-11-28.md (Valuation narrative)
  - 18 verified 300 DPI PNG charts in reports/charts/
Writes:
  - research/companies/KO/reports/KO_Initiation_Report_2026-11-28.docx
"""

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

MODEL_PATH = Path("research/companies/KO/models/KO_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/KO/reports/KO_Research_Document_2026-11-28.md")
VALUATION_MD = Path("research/companies/KO/reports/KO_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/KO/reports/charts")
OUT_DOCX = Path("research/companies/KO/reports/KO_Initiation_Report_2026-11-28.docx")

HEX_NAVY = "1F4E79"
HEX_SUBHDR = "D9E1F2"
HEX_ALT = "F5F7FA"
HEX_HIGHLIGHT = "BDD7EE"
HEX_CRIMSON = "C00000"
HEX_DRAFT_BG = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_CRIMSON = RGBColor(0xC0, 0x00, 0x00)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# =============================================================================
# XML & DOCX STYLING HELPERS
# =============================================================================
def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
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


def add_hyperlink(paragraph, text, url):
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
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rPr.append(color)
    rPr.append(underline)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_banner_bar(doc, text, bg_hex=HEX_NAVY, text_rgb=RGB_WHITE, font_size=11):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_bg(cell, bg_hex)
    set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(font_size)
    r.font.color.rgb = text_rgb
    return tbl


def add_section_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = RGB_NAVY if level <= 2 else RGB_DARK
    h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True
    return h


def add_rich_paragraph(doc, text, space_after=4.5, font_size=9.5, left_indent=0.0):
    """Parse **bold** and *italic* inline markdown cleanly into native Word runs (zero raw markdown)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_DARK
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_DARK
    return p


def add_bullet(doc, text, bullet_char="•", font_size=9.5):
    p = add_rich_paragraph(doc, f"{bullet_char} {text}", space_after=3.5, font_size=font_size, left_indent=0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, highlight_rows=None, right_align_from=1, font_size=8.2, title=None, source=None):
    highlight_rows = highlight_rows or set()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.bold = True
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for ci, htext in enumerate(headers):
        cell = hdr_row.cells[ci]
        if col_widths:
            cell.width = Inches(col_widths[ci])
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htext))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    for ri, rdata in enumerate(rows):
        row_obj = tbl.rows[ri + 1]
        is_hi = ri in highlight_rows
        bg = HEX_HIGHLIGHT if is_hi else (HEX_ALT if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(rdata):
            cell = row_obj.cells[ci]
            if col_widths:
                cell.width = Inches(col_widths[ci])
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.bold = is_hi or (ci == 0 and str(val).startswith("**"))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = RGB_MUTED
    return tbl


def add_chart(doc, filename, caption, source, width_in=5.95):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.color.rgb = RGB_MUTED


def render_md_section_verbatim(doc, md_text, heading_level_offset=1, chart_injections=None):
    """Convert clean markdown prose, subheadings, bullets, and tables from Task 1 into native DOCX."""
    chart_injections = chart_injections or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            for rl in tbl_lines[2:]:
                cells = [c.strip() for c in rl.strip("|").split("|")]
                data_rows.append(cells)
            n = len(hdrs)
            w_first = 1.8 if n >= 6 else 2.2
            w_rest = (6.9 - w_first) / max(1, n - 1)
            add_styled_table(doc, hdrs, data_rows, col_widths=[w_first] + [w_rest]*(n-1), font_size=7.8)
            continue

        if ln.startswith("#### "):
            add_section_heading(doc, ln[5:].strip(), level=min(4, 2 + heading_level_offset))
        elif ln.startswith("### "):
            title = ln[4:].strip()
            add_section_heading(doc, title, level=min(3, 1 + heading_level_offset))
        elif ln.startswith("## "):
            title = ln[3:].strip()
            add_section_heading(doc, title, level=min(2, heading_level_offset))
            if title in chart_injections:
                for ch in chart_injections[title]:
                    add_chart(doc, *ch)
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip())
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), bullet_char=ln.split(".")[0] + ".")
        else:
            add_rich_paragraph(doc, ln)
        i += 1


def fmt_m(v):
    if v is None:
        return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v, dec=1):
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"{v*100:.{dec}f}%"


def fmt_px(v):
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"${v:,.2f}"


def fmt_x(v):
    if v is None or not isinstance(v, (int, float)):
        return "—"
    return f"{v:.1f}x"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    wacc = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    doc = Document()

    # Page setup: Letter with crisp 0.55" top/bottom and 0.70" left/right margins (7.1" usable width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.50)
        sec.bottom_margin = Inches(0.50)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE: The Coca-Cola Company (NYSE: KO)  |  SELL  |  12M Target: $80.00  |  DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = RGB_MUTED

        # Running Footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8)
        fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8)
        fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")

        # First-page Footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        f1r = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        f1r.bold = True
        f1r.font.name = "Calibri"
        f1r.font.size = Pt(7.8)
        f1r.font.color.rgb = RGB_CRIMSON

    # Base Normal style
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    add_banner_bar(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg_hex=HEX_CRIMSON, text_rgb=RGB_WHITE, font_size=9.0)
    add_banner_bar(doc, "INITIATING COVERAGE  |  THE COCA-COLA COMPANY (NYSE: KO)  |  NOVEMBER 28, 2026", bg_hex=HEX_NAVY, text_rgb=RGB_WHITE, font_size=11.5)

    # Top 2-column grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c, right_c = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    left_c.width = Inches(2.85)
    right_c.width = Inches(4.10)
    set_cell_margins(left_c, top=30, bottom=25, left=20, right=45)
    set_cell_margins(right_c, top=30, bottom=25, left=45, right=15)

    # Left Rating Box (nested mini-table)
    rbox = left_c.add_table(rows=11, cols=2)
    rbox.autofit = False
    set_table_borders(rbox, border_color="D9E1F2")
    curr_px = vs["D15"].value
    tgt_px = vs["D16"].value
    px_ret = vs["D17"].value
    div_y = vs["D18"].value
    tsr = vs["D19"].value
    rating = vs["D20"].value
    mcap_b = dcf["C14"].value / 1000.0
    mkt_ev_b = cc["E20"].value
    rating_items = [
        ("Rating", f"{rating.upper()}"),
        ("Price (Nov 27, 2026)", fmt_px(curr_px)),
        ("12M Price Target", f"{fmt_px(tgt_px)} ({px_ret*100:+.1f}%)"),
        ("Dividend Yield ($2.12)", f"{div_y*100:.2f}%"),
        ("12M Implied TSR", f"{tsr*100:+.1f}%"),
        ("52-Week Range", "$67.27 – $100.56"),
        ("Market Cap (TSM)", f"${mcap_b:.1f}B"),
        ("Enterprise Value", f"${mkt_ev_b:.1f}B"),
        ("Reviewer", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Report Date", "November 28, 2026"),
        ("Status", "DRAFT — INTERNAL ONLY"),
    ]
    for idx, (k, v) in enumerate(rating_items):
        row = rbox.rows[idx]
        c0, c1 = row.cells[0], row.cells[1]
        c0.width, c1.width = Inches(1.22), Inches(1.50)
        bg = HEX_CRIMSON if idx == 0 else (HEX_HIGHLIGHT if idx in (2, 4) else (HEX_ALT if idx % 2 == 1 else "FFFFFF"))
        set_cell_bg(c0, bg)
        set_cell_bg(c1, bg)
        set_cell_margins(c0, top=18, bottom=18, left=40, right=20)
        set_cell_margins(c1, top=18, bottom=18, left=20, right=40)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.paragraph_format.space_before = p0.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.space_before = p1.paragraph_format.space_after = Pt(0)
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r0 = p0.add_run(k)
        r1 = p1.add_run(v)
        for rr in (r0, r1):
            rr.font.name = "Calibri"
            rr.font.size = Pt(7.6 if idx < 8 else 6.8)
            rr.bold = idx in (0, 2, 4)
            rr.font.color.rgb = RGB_WHITE if idx == 0 else RGB_DARK

    # Right cell: Figure 1 Stock Chart (sized 3.68" inside 4.10" cell -> zero clipping!)
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_before = Pt(0)
    rp0.paragraph_format.space_after = Pt(2)
    rpr = rp0.add_run("Figure 1 — KO 24-Month Share Price vs. S&P 500 & PepsiCo")
    rpr.bold = True
    rpr.font.name = "Calibri"
    rpr.font.size = Pt(8.2)
    rpr.font.color.rgb = RGB_NAVY
    rp1 = right_c.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_before = Pt(0)
    rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.68))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_before = Pt(0)
    rp2.paragraph_format.space_after = Pt(0)
    rpr2 = rp2.add_run("Source: NYSE / Yahoo Finance daily closes through Nov 27, 2026; internal draft target.")
    rpr2.italic = True
    rpr2.font.name = "Calibri"
    rpr2.font.size = Pt(7.0)
    rpr2.font.color.rgb = RGB_MUTED

    # Headline Bar
    add_banner_bar(doc, "INITIATING COVERAGE — SELL | PREMIER 5.0/5 FRANCHISE, BUT +34% DEFENSIVE RALLY OUTRUNS INTRINSIC VALUE", bg_hex=HEX_SUBHDR, text_rgb=RGB_NAVY, font_size=9.0)

    # 4 Quantified Page 1 Bullets (tight 8.0pt to keep entire tearsheet on Page 1!)
    p1_bullets = [
        "**Initiating with SELL & $80.00 12M Target (-15.7% TSR) on Valuation Discipline, Not Franchise Quality.** Coca-Cola remains a premier 5.0/5 wide-moat global beverage franchisor delivering strong execution (Q3 2026 organic revenue +7%, unit case volume +5%, FY2026 guidance raised to >=11% comparable EPS growth and >=$13.0B FCF). However, a +33.6% 12-month defensive rotation rally (vs. S&P 500 +7.1%) pushed KO to $97.40 (28.0x FY2027E P/E, 25.6x adj. EV/EBITDA, and a 2.18% yield—276 bps below the 4.94% 10Y Treasury), exceeding even our Bull Case blended valuation ($93.00).",
        "**CCBA Africa Close (Nov 27, 2026) Completes Asset-Light Transformation, Driving +220 bps Margin Step-Up.** Yesterday's sale of 75% of CCBA to Coca-Cola HBC ($3.4B equity value; KO retains 25%) removes ~$4.1B of low-margin bottling revenue in FY2027E (-3.8% reported rev vs. +5.3% underlying organic [ASSUMPTION]), lifting gross margin from 62.6% (FY26E) to 64.8% (FY27E) and 66.0% (FY30E) while expanding GAAP operating margin toward 36.9% and lifting normalized FCF toward $17.0B by FY2030E.",
        "**Valuation Bridge Explicitly Credits $38.0B Equity-Method Hidden Value & -$4.4B IRS Expected Liability.** Per FY2025 10-K Note 6, KO's seven publicly traded equity-method stakes (Monster 21%, CCEP 18%, FEMSA 28%, CCHBC 22%) carry $34.3B quoted fair value vs. $14.0B book value; we credit $38.0B risk-adjusted equity-method value in our bridge alongside a -$4.4B probability-weighted adjustment for the pending Eleventh Circuit IRS transfer-pricing ruling ($6.6B deposit vs. $15.4B incremental exposure; oral arguments held June 25, 2026).",
        "**Multi-Methodology Valuation Converges at $80.00; Await Pullback to Entry Zone.** Blending Perpetuity DCF ($72.98, 35% wt; WACC 7.52%, g 2.75%), Exit Multiple DCF ($85.94, 25% wt; 20.0x FY30E EBITDA), NTM EV/EBITDA Comps ($82.84, 20% wt; 19.5x quality-adjusted), and NTM P/E Comps ($81.48, 20% wt; 23.4x) yields $79.89 (rounded to $80.00). Key upside risks to our Sell rating: a sharp fall in 10Y yields toward <=4.0% or a sweeping 11th Circuit tax victory triggering a $6.6B refund."
    ]
    for b in p1_bullets:
        bp = add_bullet(doc, b, bullet_char="■", font_size=7.9)
        bp.paragraph_format.space_after = Pt(2.2)
        bp.paragraph_format.line_spacing = 1.06

    # Page 1 Bottom Financial Summary Table (FY23A–FY28E, compact cell padding so all 10 rows fit cleanly on Page 1!)
    p1_cols = ["C", "D", "E", "G", "H", "I"]
    p1_hdrs = ["Key Financials & Multiples ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E*", "FY2028E"]
    p1_rows = [
        ["Net Operating Revenues ($M)"] + [fmt_m(inc[f"{c}6"].value) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + ["+6.4%"] + [fmt_pct(inc[f"{c}7"].value) for c in p1_cols[1:]],
        ["Gross Margin (%)"] + [fmt_pct(inc[f"{c}10"].value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(inc[f"{c}14"].value) for c in p1_cols],
        ["GAAP Operating Margin (%)"] + [fmt_pct(inc[f"{c}15"].value) for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [fmt_m(inc[f"{c}17"].value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(inc[f"{c}33"].value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(cf[f"{c}29"].value) for c in p1_cols],
        ["P/E at $97.40 (x)"] + [fmt_x(curr_px / inc[f"{c}33"].value) for c in p1_cols],
        ["EV / EBITDA at $97.40 (x)"] + [fmt_x((curr_px * dcf["C62"].value - dcf["C60"].value) / inc[f"{c}17"].value) for c in p1_cols],
    ]
    t_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.15, 0.79, 0.79, 0.79, 0.79, 0.79, 0.79],
        highlight_rows={0, 6, 7}, font_size=7.3,
        source="KO FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]. *FY27E reflects Nov 27, 2026 CCBA deconsolidation (-8% A&D rev). EV uses full bridge (+$6.4B)."
    )
    for row_obj in t_p1.rows:
        for cell in row_obj.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    add_field(toc_p.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
    add_rich_paragraph(doc, "*Note: Table of Contents fields update automatically upon opening in Microsoft Word or LibreOffice PDF conversion. Section guide below:*", font_size=8.5, space_after=6)
    toc_guide = [
        ("1. Investment Thesis & Risk Summary", "Core thesis pillars, key debates (CCBA refranchising, fairlife, IRS appeal, valuation stretch), and 12 balanced risks across 4 categories."),
        ("2. Company 101 — Business, History, Management & Industry", "Complete operational overview, 140-year evolution, executive bios (Henrique Braun, James Quincey, John Murphy, David Elkins), product portfolio, global bottler network, industry structure, competitive landscape, and TAM."),
        ("3. Financial Analysis, Projections & Scenario Modeling", "FY2023A–LTM Q3'26 historical review, FY2026E–FY2030E operating model assumptions [ASSUMPTION], full Income Statement, Segment/Geography/Concentrate splits, Cash Flow normalization, Balance Sheet, and Bear/Base/Bull scenarios."),
        ("4. Valuation Analysis & 12-Month Price Target", "Gross-debt WACC (7.52%), 5-year mid-year DCF (Perpetuity & Exit Multiple), Equity-Method Investments & IRS bridge, 5×5 live sensitivity analysis, 7-peer Comparable Companies benchmark, Valuation Football Field, catalysts & rating risks."),
        ("5. Appendices — Extended Tables, Data Sources & Disclosures", "Appendix A (Extended Balance Sheet & Debt Maturities), Appendix B (Dated SEC EDGAR & IR Hyperlinks), Appendix C (Mandatory Draft Disclosures & Disclaimers)."),
    ]
    add_styled_table(doc, ["Report Section", "Key Analytical Contents"], toc_guide, col_widths=[2.4, 4.5], font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY DEBATES
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Key Debates", level=1)
    add_rich_paragraph(doc,
        "We initiate internal draft coverage of **The Coca-Cola Company (NYSE: KO)** with a **SELL** rating and a **12-month blended Price Target of $80.00**, representing **-17.9% price downside** and **-15.7% total shareholder return** (inclusive of KO's $2.12/sh annualized dividend, 2.18% yield) from the November 27, 2026 NYSE closing price of **$97.40**. Our stance reflects rigorous valuation discipline applied to an undisputed **5.0/5 wide-moat global consumer franchise**: while Coca-Cola's post-refranchising business quality has never been stronger, the stock's +33.6% 12-month defensive surge has pushed its valuation to **28.0x FY2027E GAAP P/E** and **25.6x adjusted LTM EV/EBITDA**, leaving negative risk-adjusted expected returns in a 4.94% 10-Year Treasury rate environment.")

    thesis_pillars = [
        "**Pillar 1 — Post-CCBA Refranchising Inflection Drives Structural Margin Expansion:** The November 27, 2026 closing of the 75% CCBA Africa sale to Coca-Cola HBC ($3.4B equity value; KO retains 25%) culminates a decade-long asset-light transformation that reduced Bottling Investments from 52% of revenue in FY2015 to 11.9% in FY2025 and ~3.6% pro forma by FY2027E [ASSUMPTION]. Although CCBA deconsolidation triggers a headline -3.8% reported revenue dip in FY2027E (~-8% A&D headwind against +5.3% underlying organic growth), consolidated gross margin jumps +220 bps from 62.6% (FY26E) to 64.8% (FY27E) and reaches 66.0% by FY2030E, propelling GAAP operating margin to 36.9% and lowering CapEx intensity to 3.2%–3.5% of revenue.",
        "**Pillar 2 — All-Weather Brand Execution & Normalized $13B–$17B Free Cash Flow:** Q3 2026 performance validated KO's Revenue Growth Management (RGM) playbook, with global unit case volume accelerating +5% YoY (led by Coca-Cola Zero Sugar +16%, Diet Coke +6%, LatAm +6%, APAC +6%, EMEA +5%), organic revenue up +7%, and FY2026 guidance raised to >=5% organic revenue, >=11% comparable EPS, and >=$13.0B FCF. With both the $6.0B IRS deposit (2024) and $6.1B fairlife earnout (Q1 2025) behind it, LTM Q3 2026 FCF rebounded to $14,282M (28.0% FCF margin), funding KO's 64th consecutive annual dividend increase and renewed buybacks.",
        "**Pillar 3 — Hidden Equity-Method Value (+$20.3B Unrealized) Partially Offsets IRS Litigation Overhang:** KO's Balance Sheet carries $20.7B of equity-method investments, but FY2025 10-K Note 6 reveals that its seven publicly traded stakes alone (Monster 21%, CCEP 18%, FEMSA 28%, CCHBC 22%, CCBJH, CCI, Andina) hold a **$34.3B quoted fair value** (+$20.3B unrealized gain). Crediting $38.0B of risk-adjusted equity-method value adds +$8.79/sh to our equity bridge—more than offsetting our -$4.4B (-$1.02/sh) probability-weighted deduction for the pending Eleventh Circuit IRS transfer-pricing appeal ($6.6B deposit paid vs. $15.4B incremental 2010–9M26 liability).",
        "**Pillar 4 — Stretched Multiples & 4.94% Risk-Free Rate Create Asymmetric Downside Skew at $97.40:** Even after fully crediting $38.0B of equity-method stakes, applying a 20.0x exit EV/EBITDA multiple, and awarding KO a 12% EV/EBITDA premium above the 75th percentile of global peers, our blended 12M target lands at **$80.00** (Bear $66.00 / Base $80.00 / Bull $93.00). At $97.40, investors are paying above our Bull Case blended fair value for a 4%–5% organic revenue compounder yielding 276 bps less than risk-free 10-Year Treasuries. We view **$80.00 or lower** (~23x NTM P/E, ~2.65% yield) as the disciplined long-term entry point."
    ]
    for p in thesis_pillars:
        add_bullet(doc, p, bullet_char="■")

    add_chart(doc, "chart_14_scenario_comparison.png",
              "Figure 10 — Bear / Base / Bull Scenario Operating Scale & Implied Target Prices",
              "Internal KO Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION]; NYSE close Nov 27, 2026.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview & Industry Landscape (Company 101)", level=1)

    # Parse Task 1 markdown sections 1..9 cleanly (skipping top header, TOC, and Section 10 Data Sources which goes into Appendix B)
    raw_t1 = RESEARCH_MD.read_text(encoding="utf-8")
    m_start = re.search(r"^## 1\. COMPANY OVERVIEW", raw_t1, re.M)
    m_end = re.search(r"^## 10\. DATA SOURCES", raw_t1, re.M)
    t1_body = raw_t1[m_start.start():m_end.start()].strip() if (m_start and m_end) else raw_t1

    # Inject relevant charts right after major Company 101 section headers
    c101_charts = {
        "1. COMPANY OVERVIEW": [
            ("chart_05_concentrate_vs_finished_mix.png",
             "Figure 5 — Structural Mix Shift: Concentrate vs. Finished Product Operations (FY2023A–FY2030E)",
             "KO FY2025 10-K Note 3 & internal Base Case draft model reflecting Nov 27, 2026 CCBA close [ASSUMPTION]."),
            ("chart_06_segment_operating_margins.png",
             "Figure 6 — Segment GAAP Operating Margin Comparison (FY2025A vs. 9M 2026A)",
             "KO FY2025 10-K Note 20 & Q3 2026 10-Q Note 18."),
        ],
        "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE": [
            ("chart_27_ownership_structure.png",
             "Figure 14 — Principal Shareowners & Institutional Ownership Structure (2026 DEF 14A)",
             "KO 2026 Definitive Proxy Statement (Form DEF 14A, filed March 16, 2026)."),
        ],
        "5. CUSTOMERS & GO-TO-MARKET": [
            ("chart_15_equity_method_investments_value.png",
             "Figure 11 — Publicly Traded Equity-Method Stakes: +$20.3B Unrealized Hidden Value",
             "KO FY2025 Form 10-K Note 6 (quoted market fair values as of Dec 31, 2025)."),
        ],
        "9. RISK ASSESSMENT": [
            ("chart_16_irs_tax_dispute_scenarios.png",
             "Figure 12 — IRS Transfer Pricing Appeal (11th Cir.): Binary Cash & Equity Value Impact",
             "KO Q3 2026 Form 10-Q Note 11; internal scenario estimates [ASSUMPTION]."),
            ("chart_26_debt_maturity_profile.png",
             "Figure 13 — Long-Term Debt Maturity Profile (FY2026–FY2031+)",
             "KO FY2025 Form 10-K Note 11 (weighted-average effective rate 3.3% vs. ~5.65% marginal refinancing)."),
        ],
    }
    render_md_section_verbatim(doc, t1_body, heading_level_offset=2, chart_injections=c101_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_section_heading(doc, "3.1 Historical Performance (FY2023A–LTM Q3 2026) & Key Inflections", level=2)
    add_rich_paragraph(doc,
        "Between FY2023A and LTM Q3 2026, Coca-Cola expanded consolidated net operating revenues from **$45,754M** to **$51,054M** (+11.6% cumulative) despite substantial structural divestitures in the Philippines, India, Bangladesh, and Nigeria. More importantly, GAAP Gross Margin expanded **+280 bps** from **59.5%** (FY2023A) to **62.3%** (LTM Q3 2026; 63.0% in 9M 2026), reflecting disciplined RGM price/mix execution, zero-sugar scale, and ongoing bottling refranchising. GAAP Operating Income was temporarily masked in FY2024 ($9,992M, 21.2% margin) by $4,163M of other operating charges (primarily fairlife contingent consideration remeasurement) and in FY2025 ($13,762M, 28.7% margin; 31.2% Comparable Non-GAAP) by $1,261M of charges (primarily the $1,274M CCBA Africa held-for-sale write-down). Strip out those one-time charges, and 9M 2026 GAAP Operating Margin surged to **34.4%** (Comparable Non-GAAP **34.3%**), driving LTM GAAP Diluted EPS to **$3.39** (+37% vs. FY2023A's $2.47). Free Cash Flow simultaneously snapped back from $4,741M (FY2024A, depressed by the $6.0B IRS deposit) and $5,296M (FY2025A, depressed by the $6.1B fairlife earnout) to **$14,282M in LTM Q3 2026** (28.0% FCF margin).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Net Operating Revenues & YoY Growth (FY2021A–FY2030E)",
              "KO FY2025 10-K, SEC XBRL (FY21–FY25A), Q3 2026 10-Q, internal Base Case draft model [ASSUMPTION].")

    add_section_heading(doc, "3.2 Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_rich_paragraph(doc,
        "Our 5-year Base Case financial model (`KO_Financial_Model_2026-11-28.xlsx`) builds consolidated revenue bottom-up across KO's five ASC 280 operating segments and incorporates three pivotal 2026–2027 modeling inflections:")
    proj_assumptions = [
        "**FY2026E Anchoring to 9M Actuals & Raised Guidance:** With 9M 2026 revenue already at $39,232M (+8.6% YoY), we model FY2026E revenue at **$51,151M** (+6.7% YoY), incorporating Q4 2026's six fewer shipping days and ~4% A&D headwind following the Nov 27 CCBA close. We project FY2026E GAAP EBIT of **$16,726M** (32.7% margin), GAAP Diluted EPS of **$3.35**, and Levered FCF of **$12,696M** ($14,896M CFO less $2,199M CapEx—slightly conservative vs. management's >=$13.0B FCF floor).",
        "**FY2027E Structural CCBA Reset:** Deconsolidating CCBA Africa trims Bottling Investments revenue by -71% (from $6,155M in FY26E to $1,785M in FY27E), creating a headline **-3.8% consolidated revenue dip to $49,216M** despite **+5.3% underlying organic growth** across North America (+4.8%), EMEA (+5.2%), Latin America (+7.5%), and Asia Pacific (+5.5%). Mechanically, removing low-margin African bottling lifts consolidated Gross Margin **+220 bps to 64.8%**, GAAP EBIT Margin **+210 bps to 34.8%**, and reduces CapEx intensity from 4.3% to 3.5% of revenue.",
        "**FY2028E–FY2030E Asset-Light Compounding:** Post-CCBA, consolidated revenue compounds at **+5.1% annually** (reaching **$57,143M** in FY2030E), supported by ~2.5%–3.0% emerging-market volume growth (India, Africa via CCHBC, LatAm) and ~2.0%–2.5% RGM price/mix. Gross Margin expands steadily to **66.0%**, SG&A leverages -90 bps (29.8% → 28.9% via AI marketing and platform services), GAAP EBIT Margin reaches **36.9%** ($21,086M EBIT), and GAAP Diluted EPS compounds to **$4.37** with **$16,985M** in annual Levered FCF (91% conversion of Net Income).",
        "**Capital Allocation, Debt & Working Capital:** We model KO's Dividend King payout growing **+4.5% annually** ($2.12/sh FY26E → $2.53/sh FY30E, ~$9.1B–$10.7B/yr), net share repurchases expanding from $1.2B (FY26E) to $3.0B (FY30E), and steady gross debt paydowns (-$3.2B FY26E, -$1.5B/yr FY27E–FY30E) as effective interest rates edge up from 3.6% to 4.2% on refinancing. Working capital days remain tightly managed (DSO 23.0d, DIO 80–82d, DPO 288d)."
    ]
    for pa in proj_assumptions:
        add_bullet(doc, pa)

    # Full Income Statement Table (FY23A–FY30E, 8 annual columns)
    is_cols = ["C", "D", "E", "G", "H", "I", "J", "K"]
    is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["**Net Operating Revenues**"] + [fmt_m(inc[f"{c}6"].value) for c in is_cols],
        ["YoY Growth (%)"] + ["+6.4%"] + [fmt_pct(inc[f"{c}7"].value) for c in is_cols[1:]],
        ["Cost of Goods Sold"] + [fmt_m(inc[f"{c}8"].value) for c in is_cols],
        ["**Gross Profit**"] + [fmt_m(inc[f"{c}9"].value) for c in is_cols],
        ["Gross Margin (%)"] + [fmt_pct(inc[f"{c}10"].value) for c in is_cols],
        ["SG&A Expenses"] + [fmt_m(inc[f"{c}11"].value) for c in is_cols],
        ["Other Operating Charges"] + [fmt_m(inc[f"{c}13"].value) for c in is_cols],
        ["**Operating Income (GAAP EBIT)**"] + [fmt_m(inc[f"{c}14"].value) for c in is_cols],
        ["GAAP Operating Margin (%)"] + [fmt_pct(inc[f"{c}15"].value) for c in is_cols],
        ["Memo: GAAP EBITDA"] + [fmt_m(inc[f"{c}17"].value) for c in is_cols],
        ["Interest Expense (Net of Inc.)"] + [fmt_m(inc[f"{c}21"].value - inc[f"{c}20"].value) for c in is_cols],
        ["Equity Income — Net"] + [fmt_m(inc[f"{c}22"].value) for c in is_cols],
        ["Income Before Taxes (EBT)"] + [fmt_m(inc[f"{c}24"].value) for c in is_cols],
        ["Income Taxes"] + [fmt_m(inc[f"{c}25"].value) for c in is_cols],
        ["Effective Tax Rate (%)"] + [fmt_pct(inc[f"{c}26"].value) for c in is_cols],
        ["**Net Income to KO Shareowners**"] + [fmt_m(inc[f"{c}29"].value) for c in is_cols],
        ["Diluted Shares (M)"] + [f"{inc[f'{c}32'].value:,.0f}" for c in is_cols],
        ["**GAAP Diluted EPS ($)**"] + [fmt_px(inc[f"{c}33"].value) for c in is_cols],
        ["Dividends Per Share ($)"] + [fmt_px(inc[f"{c}35"].value) for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.86] + [0.63]*8, highlight_rows={0, 3, 7, 15, 17}, font_size=7.3,
        title="Table 1 — Consolidated Income Statement (US GAAP, Base Case, FY2023A–FY2030E)",
        source="KO FY2025 10-K, Q3 2026 10-Q, KO_Financial_Model_2026-11-28.xlsx (Income Statement tab) [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Third-Party Net Revenue by Operating Segment (FY2023A–FY2030E)",
              "KO FY2025 10-K Note 20, Q3 2026 10-Q Note 18, internal Base Case model [ASSUMPTION].")

    # Segment & Geography Revenue Table
    seg_rows = [
        ["North America"] + [fmt_m(rm[f"{c}6"].value) for c in is_cols],
        ["EMEA (incl. Costa/innocent)"] + [fmt_m(rm[f"{c}7"].value) for c in is_cols],
        ["Latin America"] + [fmt_m(rm[f"{c}8"].value) for c in is_cols],
        ["Asia Pacific"] + [fmt_m(rm[f"{c}9"].value) for c in is_cols],
        ["Bottling Investments"] + [fmt_m(rm[f"{c}10"].value) for c in is_cols],
        ["Corporate / Other"] + [fmt_m(rm[f"{c}11"].value) for c in is_cols],
        ["**Total Consolidated Revenue**"] + [fmt_m(rm[f"{c}12"].value) for c in is_cols],
        ["United States (% of Total)"] + [fmt_pct(rm[f"{c}35"].value) for c in is_cols],
        ["International (% of Total)"] + [fmt_pct(rm[f"{c}36"].value) for c in is_cols],
        ["Concentrate Ops (% of Total)"] + [fmt_pct(rm[f"{c}44"].value) for c in is_cols],
    ]
    add_styled_table(
        doc, ["Segment & Mix Breakdown ($M)"] + is_hdrs[1:], seg_rows,
        col_widths=[1.86] + [0.63]*8, highlight_rows={6}, font_size=7.3,
        title="Table 2 — Revenue by Operating Segment, Geography & Concentrate Mix (FY2023A–FY2030E)",
        source="KO FY2025 10-K Notes 3 & 20, KO_Financial_Model_2026-11-28.xlsx (Revenue Model tab) [ASSUMPTION]."
    )

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Net Operating Revenues by Geography: United States vs. International",
              "KO FY2025 10-K Note 3 & internal Base Case draft model [ASSUMPTION].")

    add_chart(doc, "chart_10_gross_and_operating_margins.png",
              "Figure 7 — Profitability Expansion: Gross, EBITDA & GAAP EBIT Margins (FY2021A–FY2030E)",
              "KO FY2025 10-K, SEC XBRL, internal Base Case model [ASSUMPTION].")

    add_chart(doc, "chart_11_eps_and_dividend_aristocrat.png",
              "Figure 8 — GAAP Diluted EPS & 64-Year Dividend King Payout Trajectory (FY2021A–FY2030E)",
              "KO FY2025 10-K, Feb 2026 Board Dividend Increase ($2.12/sh), internal Base Case model [ASSUMPTION].")

    # Cash Flow Summary Table
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_m(cf[f"{c}6"].value) for c in is_cols],
        ["Depreciation & Amortization"] + [fmt_m(cf[f"{c}7"].value) for c in is_cols],
        ["Stock-Based Compensation"] + [fmt_m(cf[f"{c}8"].value) for c in is_cols],
        ["Working Capital & Other Operating"] + [fmt_m(cf[f"{c}9"].value + cf[f"{c}10"].value + cf[f"{c}11"].value + cf[f"{c}12"].value) for c in is_cols],
        ["**Cash from Operations (CFO)**"] + [fmt_m(cf[f"{c}13"].value) for c in is_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(cf[f"{c}15"].value) for c in is_cols],
        ["**Levered Free Cash Flow (FCF)**"] + [fmt_m(cf[f"{c}29"].value) for c in is_cols],
        ["FCF Margin (% of Revenue)"] + [fmt_pct(cf[f"{c}30"].value) for c in is_cols],
        ["Dividends Paid"] + [fmt_m(cf[f"{c}23"].value) for c in is_cols],
        ["Share Repurchases (Treasury)"] + [fmt_m(cf[f"{c}22"].value) for c in is_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(cf[f"{c}35"].value) for c in is_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + is_hdrs[1:], cf_rows,
        col_widths=[1.86] + [0.63]*8, highlight_rows={4, 6}, font_size=7.3,
        title="Table 3 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2023A–FY2030E)",
        source="KO FY2025 10-K, Q3 2026 10-Q, KO_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab) [ASSUMPTION]."
    )

    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png",
              "Figure 9 — Operating Cash Flow, CapEx & Free Cash Flow Normalization (FY2021A–FY2030E)",
              "KO FY2025 10-K, Q3 2026 10-Q (LTM FCF $14.3B), internal Base Case model [ASSUMPTION].")

    add_section_heading(doc, "3.3 Scenario Analysis (Bear / Base / Bull)", level=2)
    scen_rows = [
        ["Bear Case (Case = 1)", "25%", "+1.4% (+3.1% org.)", "64.4%", "34.7%", "$3.55", "$13,562", "$55.83", "$66.08", "**$66.00**"],
        ["**Base Case (Case = 2)**", "**50%**", "**+3.6% (+5.1% org.)**", "**66.0%**", "**36.9%**", "**$4.37**", "**$16,985**", "**$72.98**", "**$85.94**", "**$80.00**"],
        ["Bull Case (Case = 3)", "25%", "+5.0% (+6.5% org.)", "67.0%", "39.0%", "$5.02", "$19,679", "$91.03", "$106.23", "**$93.00**"],
        ["**Prob.-Weighted EV**", "**100%**", "—", "—", "—", "—", "—", "**$73.21**", "**$86.05**", "**$80.00**"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "FY25-30E Rev CAGR", "FY30E GM", "FY30E EBIT%", "FY30E EPS", "FY30E FCF", "Perp. DCF", "Exit DCF", "Blended Tgt"],
        scen_rows, col_widths=[1.22, 0.45, 1.15, 0.56, 0.62, 0.56, 0.62, 0.56, 0.58, 0.58],
        highlight_rows={1, 3}, font_size=7.2,
        title="Table 4 — Bear / Base / Bull Financial & Valuation Scenario Matrix [ASSUMPTION]",
        source="KO_Financial_Model_2026-11-28.xlsx (Scenarios, DCF & Valuation Summary tabs toggled across Cases 1–3)."
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    # Render Task 3 Valuation markdown narrative cleanly + inject valuation tables and charts!
    add_section_heading(doc, "4.1 WACC & Discounted Cash Flow (DCF) Valuation", level=2)
    add_rich_paragraph(doc,
        "We derive a **7.52% WACC** strictly on a **Gross Capitalization (`E + D + P`)** basis (`WACC` tab): Risk-Free Rate **4.94%** (10-Year US Treasury Yield as of November 27, 2026), Blume-adjusted Levered Beta **0.55** (vs. 0.27 raw 5Y monthly beta reflecting AI-era defensive decoupling `[ASSUMPTION]`), and Equity Risk Premium **5.25%** → **Cost of Equity (`Ke`) = 7.83%**. Pairing a **5.65%** marginal pre-tax A+ borrowing cost (21.0% marginal tax rate → **4.46%** after-tax `Kd`) across **91.00%** equity weight ($420,831M TSM market cap) and **9.00%** gross debt weight ($41,619M Q3 2026 gross debt; $0 preferred; NCI excluded from WACC and deducted in equity bridge) yields **WACC = 7.52%**.")

    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, Nov 27, 2026)", fmt_pct(wacc["C6"].value, 2), "U.S. Treasury / Yahoo Finance (^TNX = 4.936%)"],
        ["Levered Equity Beta (Blume-Adjusted 5Y Monthly)", f"{wacc['C7'].value:.2f}", "Raw 0.27 -> Blume 0.51; rounded conservatively to 0.55 [ASSUMPTION]"],
        ["Equity Risk Premium (US Implied ERP)", fmt_pct(wacc["C8"].value, 2), "Institutional US ERP (5.0%–6.0% range) [ASSUMPTION]"],
        ["**Cost of Equity (Ke = Rf + Beta × ERP)**", f"**{fmt_pct(wacc['C9'].value, 2)}**", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd — A+/A1 Marginal)", fmt_pct(wacc["C13"].value, 2), "10Y UST (4.94%) + ~71 bps A+ spread [ASSUMPTION]"],
        ["After-Tax Cost of Debt (21.0% Marginal Tax)", fmt_pct(wacc["C15"].value, 2), "Kd × (1 - 21.0%)"],
        ["Gross Capitalization Weights (Equity / Debt / Pref.)", f"{fmt_pct(wacc['C24'].value, 1)} / {fmt_pct(wacc['C25'].value, 1)} / 0.0%", "$420,831M Equity / $41,619M Gross Debt (Sum = 100.0%)"],
        ["**Weighted Average Cost of Capital (WACC)**", f"**{fmt_pct(wacc['C30'].value, 2)}**", "Single source of truth linked to DCF!C21"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     col_widths=[2.45, 1.15, 3.30], highlight_rows={3, 7}, font_size=7.9,
                     title="Table 5 — Gross-Capitalization WACC Build (As of November 28, 2026)",
                     source="KO_Financial_Model_2026-11-28.xlsx (WACC tab); Q3 2026 10-Q; U.S. Treasury.")

    # UFCF & Bridge Table
    dcf_cols = ["C", "D", "E", "F", "G"]
    ufcf_rows = [
        ["Net Operating Revenues"] + [fmt_m(dcf[f"{c}27"].value) for c in dcf_cols],
        ["Operating Income (GAAP EBIT — SBC Expensed)"] + [fmt_m(dcf[f"{c}29"].value) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT"] + [fmt_m(-dcf[f"{c}31"].value) for c in dcf_cols],
        ["**NOPAT**"] + [fmt_m(dcf[f"{c}32"].value) for c in dcf_cols],
        ["Plus: Depreciation & Amortization"] + [fmt_m(dcf[f"{c}33"].value) for c in dcf_cols],
        ["Less: Capital Expenditures"] + [fmt_m(-dcf[f"{c}35"].value) for c in dcf_cols],
        ["Less: Change in Net Working Capital (ΔNWC)"] + [fmt_m(-dcf[f"{c}36"].value) for c in dcf_cols],
        ["**Unlevered Free Cash Flow (UFCF)**"] + [fmt_m(dcf[f"{c}37"].value) for c in dcf_cols],
        ["Mid-Year Discount Period (t - 0.5)"] + [f"{dcf[f'{c}39'].value:.1f}" for c in dcf_cols],
        ["Mid-Year Discount Factor (7.52% WACC)"] + [f"{dcf[f'{c}40'].value:.4f}" for c in dcf_cols],
        ["**Present Value of UFCF ($M)**"] + [fmt_m(dcf[f"{c}41"].value) for c in dcf_cols],
    ]
    add_styled_table(doc, ["UFCF Build ($M) [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"],
                     ufcf_rows, col_widths=[2.65] + [0.85]*5, highlight_rows={3, 7, 10}, font_size=7.9,
                     title="Table 6 — 5-Year Unlevered Free Cash Flow Schedule (Base Case, Mid-Year Convention)",
                     source="KO_Financial_Model_2026-11-28.xlsx (DCF tab, linked live to 3-Statement model).")

    add_rich_paragraph(doc,
        "Discounting explicit UFCFs at mid-year (`0.5..4.5`) yields **$57,968M** in explicit PV. Under the **Perpetuity Growth Method (`g = 2.75%`)**, undiscounted TV of $347,797M discounted consistently at mid-year (`N - 0.5 = 4.5`) yields **$250,942M** (81.2% of Implied EV—above the 50%–70% mature-company benchmark due to KO's low 7.52% WACC and wide-moat perpetual franchise; retained without assumption tuning and cross-checked directly below), for an **Implied EV of $308,910M** (implying 16.4x end-of-year FY2030E EBITDA). Adding our **+$6,415M net equity bridge** (-$41,619M gross debt, -$2,161M NCI, +$16,595M cash/short-term investments/marketable securities, **+$38,000M risk-adjusted fair value of equity-method investments**, and **-$4,400M probability-weighted IRS tax litigation net adjustment**) yields **$315,325M Equity Value**, or **$72.98/share** across 4,320.6M TSM diluted shares. Under the **Exit Multiple Method (`20.0x` FY2030E EBITDA `$22,057M`, strictly discounted end-of-year at `N = 5.0`)**, Implied EV reaches **$364,895M**, yielding **$85.94/share**.")

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 16 — DCF Enterprise-to-Equity Value Bridge Waterfall ($B, Base Case)",
              "KO_Financial_Model_2026-11-28.xlsx (DCF tab); Q3 2026 BS items, $38.0B equity-method FV & -$4.4B IRS adj. [ASSUMPTION].")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 15 — DCF 5×5 Sensitivity Heatmap: Implied Share Price ($/sh, WACC vs. Terminal Growth)",
              "KO_Financial_Model_2026-11-28.xlsx (DCF!B80:G85 live SUMPRODUCT formulas); Center = $72.98 [ASSUMPTION].", width_in=5.5)

    add_section_heading(doc, "4.2 Comparable Companies Analysis", level=2)
    add_rich_paragraph(doc,
        "We compare KO against seven liquid USD-reporting/NYSE-NASDAQ global beverage and mega-cap consumer staples peers (`Comparable Companies` tab, market data as of November 27, 2026). While KO's unmatched 62.3% gross margin (+1,270 bps vs. peer median) and >32%–36% post-CCBA operating margin clearly warrant a structural valuation premium over peer medians (16.3x EV/EBITDA, 20.2x NTM P/E), current shares at **28.0x FY2027E P/E** and **27.4x GAAP LTM EV/EBITDA** trade +39% to +68% above peer medians—and 4.7x P/E above $401B staples bellwether Procter & Gamble (23.3x NTM P/E). Awarding KO a generous **12% premium over peer 75th-percentile EV/EBITDA (19.5x)** and **5% premium over 75th-percentile NTM P/E (23.4x)** implies **$82.84/sh** and **$81.48/sh**, respectively.")

    comp_hdrs = ["Company (Ticker)", "Price", "MCap($B)", "EV($B)", "Rev($B)", "GM%", "OM%", "EV/Rev", "EV/EBITDA", "NTM P/E", "DivY%"]
    comp_rows = []
    for r in list(range(6, 13)) + list(range(14, 19)) + [20]:
        nm = cc.cell(r, 2).value
        if r == 20:
            nm = "**The Coca-Cola Co. (KO)**"
        elif r == 16:
            nm = "**Peer Median**"
        comp_rows.append([
            nm,
            fmt_px(cc.cell(r, 3).value) if isinstance(cc.cell(r, 3).value, (int, float)) else "—",
            f"${cc.cell(r, 4).value:.1f}",
            f"${cc.cell(r, 5).value:.1f}",
            f"${cc.cell(r, 6).value:.1f}",
            fmt_pct(cc.cell(r, 8).value),
            fmt_pct(cc.cell(r, 9).value),
            fmt_x(cc.cell(r, 10).value),
            fmt_x(cc.cell(r, 11).value),
            fmt_x(cc.cell(r, 12).value),
            fmt_pct(cc.cell(r, 13).value, 2),
        ])
    add_styled_table(doc, comp_hdrs, comp_rows,
                     col_widths=[1.70, 0.54, 0.56, 0.54, 0.50, 0.48, 0.48, 0.50, 0.60, 0.52, 0.48],
                     highlight_rows={9, 12}, font_size=7.0,
                     title="Table 7 — Comparable Companies Operating & Valuation Multiples (As of Nov 27, 2026)",
                     source="Yahoo Finance / NYSE / NASDAQ as of Nov 27, 2026; KO_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")

    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 17 — Comparable Companies Benchmarking: Margin Quality vs. Trading Multiples",
              "Yahoo Finance market data as of Nov 27, 2026 & KO Comparable Companies model tab.")

    add_section_heading(doc, "4.3 Valuation Reconciliation, Football Field, Catalysts & Risks to Rating", level=2)
    vs_rows = []
    for r in range(6, 12):
        lbl = vs.cell(r, 2).value
        if r == 11:
            lbl = "**Blended 12M Fair Value (Target $80.00)**"
        vs_rows.append([
            lbl,
            fmt_px(vs.cell(r, 3).value),
            fmt_px(vs.cell(r, 4).value),
            fmt_px(vs.cell(r, 5).value),
            fmt_pct(vs.cell(r, 6).value, 0),
            fmt_px(vs.cell(r, 7).value),
            vs.cell(r, 8).value or "",
        ])
    add_styled_table(doc, ["Methodology", "Low", "Base", "High", "Weight", "Weighted", "Basis / Rationale"],
                     vs_rows, col_widths=[1.65, 0.58, 0.58, 0.58, 0.52, 0.62, 2.37],
                     highlight_rows={5}, font_size=7.4,
                     title="Table 8 — Multi-Methodology Valuation Summary & 12-Month Target Price ($80.00)",
                     source="KO_Financial_Model_2026-11-28.xlsx (Valuation Summary tab). Standardized rating: Buy >=+15%, Hold -10% to +15%, Sell <=-10%.")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 18 — Valuation Football Field: Multi-Methodology Fair Value Range ($/share)",
              "KO_Financial_Model_2026-11-28.xlsx (Valuation Summary tab); NYSE close $97.40 on Nov 27, 2026.")

    add_rich_paragraph(doc, "**Upcoming 12-Month Catalysts:** (1) **Late 2026 / H1 2027 — Eleventh Circuit IRS Ruling (`No. 24-13470`)** following June 25, 2026 oral arguments ($22B gross swing event); (2) **February 2027 — Q4 2026 Earnings, Formal FY2027 Post-CCBA Guidance & 65th Annual Dividend Increase**; (3) **April 2, 2027 — External CFO Handover to David V. Elkins** (from Bristol Myers Squibb); (4) **2027 — Potential India Bottler (HCCH) IPO** (~$1B+ Mumbai listing).")
    add_rich_paragraph(doc, "**Key Upside Risks to Our SELL Rating:** (1) A sharp drop in 10-Year US Treasury yields from 4.94% toward <=3.75%–4.00% (reducing WACC by ~100 bps and lifting Perpetuity DCF to $92–$98/sh); (2) A sweeping Eleventh Circuit reversal triggering a $6.6B cash refund (+$2.55/sh swing vs. Base Case) and eliminating the +3.5% tax-rate tail risk; (3) Faster-than-modeled emerging-market volume acceleration and AI-enabled SG&A leverage toward our Bull Case ($93–$106/sh).")

    # =========================================================================
    # APPENDICES (MANDATORY: EXTENDED MODEL TABLES, DATA SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Consolidated Balance Sheet & Leverage Summary", level=1)
    bs_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K"]
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = [
        ["Cash & Equivalents"] + [fmt_m(bs[f"{c}6"].value) for c in bs_cols],
        ["ST Inv. & Mkt. Securities"] + [fmt_m(bs[f"{c}7"].value + bs[f"{c}8"].value) for c in bs_cols],
        ["AR, Inventory & Prepaids"] + [fmt_m(bs[f"{c}9"].value + bs[f"{c}10"].value + bs[f"{c}11"].value) for c in bs_cols],
        ["Assets Held for Sale (CCBA)"] + [fmt_m(bs[f"{c}12"].value) for c in bs_cols],
        ["**Total Current Assets**"] + [fmt_m(bs[f"{c}13"].value) for c in bs_cols],
        ["Equity Method Investments"] + [fmt_m(bs[f"{c}14"].value) for c in bs_cols],
        ["Net PP&E"] + [fmt_m(bs[f"{c}16"].value) for c in bs_cols],
        ["Trademarks & Goodwill"] + [fmt_m(bs[f"{c}17"].value + bs[f"{c}18"].value) for c in bs_cols],
        ["Other Noncurrent (incl. IRS Dep.)"] + [fmt_m(bs[f"{c}15"].value + bs[f"{c}19"].value) for c in bs_cols],
        ["**TOTAL ASSETS**"] + [fmt_m(bs[f"{c}21"].value) for c in bs_cols],
        ["Total Current Liabilities"] + [fmt_m(bs[f"{c}29"].value) for c in bs_cols],
        ["Long-Term Debt"] + [fmt_m(bs[f"{c}30"].value) for c in bs_cols],
        ["Other Noncurr. & Deferred Tax"] + [fmt_m(bs[f"{c}31"].value + bs[f"{c}32"].value) for c in bs_cols],
        ["**Total Liabilities**"] + [fmt_m(bs[f"{c}33"].value) for c in bs_cols],
        ["KO Shareowners' Equity"] + [fmt_m(bs[f"{c}39"].value) for c in bs_cols],
        ["Noncontrolling Interests (NCI)"] + [fmt_m(bs[f"{c}40"].value) for c in bs_cols],
        ["**Total Equity**"] + [fmt_m(bs[f"{c}41"].value) for c in bs_cols],
        ["**Balance Check (A - L - E)**"] + [f"${bs[f'{c}43'].value:,.2f}" for c in bs_cols],
        ["Total Gross Debt"] + [fmt_m(bs[f"{c}49"].value) for c in bs_cols],
        ["Net Debt / GAAP EBITDA"] + [fmt_x(bs[f"{c}52"].value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[1.68] + [0.58]*9, highlight_rows={4, 9, 13, 16, 17}, font_size=6.8,
        title="Table A1 — Consolidated Balance Sheet & Leverage Summary (FY2023A–FY2030E)",
        source="KO FY2025 10-K, FY2024 10-K, Q3 2026 10-Q, KO_Financial_Model_2026-11-28.xlsx (Balance Sheet tab; Balance Check = $0.00 all periods)."
    )

    add_section_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    sources_list = [
        ("SEC Form 10-K (FY2025 Annual Report, filed Feb 20, 2026)", "https://www.sec.gov/Archives/edgar/data/21344/000162828026010047/ko-20251231.htm"),
        ("SEC Form 10-Q (Q3 2026 Quarterly Report ended Oct 2, 2026, filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/21344/000162828026067844/ko-20261002.htm"),
        ("SEC Form 8-K Exhibit 99.1 (Q3 2026 Earnings Release & Raised Guidance, filed Oct 27, 2026)", "https://www.sec.gov/Archives/edgar/data/21344/000162828026067403/a2026q3earningsreleaseex-9.htm"),
        ("SEC Form DEF 14A (2026 Definitive Proxy Statement, filed Mar 16, 2026)", "https://www.sec.gov/Archives/edgar/data/21344/000110465926028215/ko-20260429xdef14a.htm"),
        ("SEC Form 8-K Item 5.02 (Appointment of Incoming CFO David V. Elkins, filed Nov 23, 2026)", "https://www.sec.gov/Archives/edgar/data/21344/000155278126000567/e26458_ko-8k.htm"),
        ("SEC Form 10-K (FY2024 Annual Report, filed Feb 20, 2025)", "https://www.sec.gov/Archives/edgar/data/21344/000002134425000011/ko-20241231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000021344, accessed Nov 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000021344.json"),
        ("Press Release: Closing of 75% CCBA Africa Sale to Coca-Cola HBC AG (Nov 27, 2026)", "https://investors.coca-colacompany.com/news-events/press-releases/detail/1179/the-coca-cola-company-and-gutsche-family-investments-close-on-sale-of-controlling-interest-in-coca-cola-beverages-africa-to-coca-cola-hbc-ag"),
        ("Press Release: Q4 & Full Year 2025 Results (Feb 10, 2026)", "https://investors.coca-colacompany.com/news-events/press-releases/detail/1151/coca-cola-reports-fourth-quarter-and-full-year-2025-results"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.18)
        r = p.add_run("• ")
        r.font.name = "Calibri"
        r.font.size = Pt(9)
        add_hyperlink(p, label, url)
    add_rich_paragraph(doc, "• Market pricing, peer multiples, 5-year historical stock series, and 10-Year US Treasury Yield (^TNX = 4.936%): Yahoo Finance / NYSE / U.S. Treasury / Macrotrends as of November 27, 2026. Institutional consensus feeds (FactSet / Bloomberg / S&P Capital IQ) noted as subscription required where referenced.", font_size=9, left_indent=0.05)

    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    add_banner_bar(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg_hex=HEX_DRAFT_BG, text_rgb=RGB_CRIMSON, font_size=9.5)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon to execute securities transactions.",
        "**Not Investment Advice:** This draft is provided solely for informational and internal analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument.",
        "**Data Sources, GAAP vs. Non-GAAP & Assumption Notice:** Historical financial figures are sourced directly from primary SEC EDGAR filings (FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q, Form 8-K, and Form DEF 14A) and verified market feeds as of November 27, 2026. US GAAP and management Comparable (Non-GAAP) metrics are explicitly labeled and separated throughout. All forward projections, scenario parameters, risk-adjusted equity-method valuations, and probability-weighted IRS litigation estimates represent illustrative analyst assumptions ([ASSUMPTION]) subject to independent human verification. Any unavailable or unverified data point is explicitly tagged [UNSOURCED].",
        "**Rating Definitions (Standardized 12-Month Expected Total Return):** Buy: >= +15.0% expected 12-month total return; Hold: -10.0% to +15.0%; Sell: <= -10.0%."
    ]
    for d in disclosures:
        add_rich_paragraph(doc, d, font_size=8.5, space_after=4)

    signoff_rows = [
        ["Lead Research Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Staging Date", "November 28, 2026"],
        ["Companion Audited Model", "research/companies/KO/models/KO_Financial_Model_2026-11-28.xlsx (9 tabs; recalc_xlsx PASS; validate_dcf PASS)"],
    ]
    add_styled_table(doc, ["Internal Review Gate", "Status / Attribution"], signoff_rows, col_widths=[2.2, 4.7], font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
