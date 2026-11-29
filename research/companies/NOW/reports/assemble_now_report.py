#!/usr/bin/env python3
"""
ServiceNow, Inc. (NYSE: NOW) — Task 5 Institutional Initiation Report DOCX Assembler
Produces: research/companies/NOW/reports/NOW_Initiation_Report_2026-11-28.docx

Reads:
  - Cached formula values from NOW_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Company 101 prose from NOW_Research_Document_2026-11-28.md
  - Valuation narrative from NOW_Valuation_Analysis_2026-11-28.md
  - 22 publication-grade 300 DPI PNG charts from research/companies/NOW/reports/charts/

Compliance:
  - Prominent DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) banner & footer
  - Page 1 INITIATING COVERAGE tearsheet (HOLD, $92.80 current, $106.00 12M Target, +14.2%)
  - [ANALYST NAME — REVIEW REQUIRED] placeholder (zero fabricated identities)
  - Charts capped <= 6.0" width, native Word TOC & Page X of Y fields, clickable hyperlinks
  - Mandatory Appendices A (Extended Model Tables), B (Data Sources), C (Disclosures & Disclaimers)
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

BASE = Path("research/companies/NOW")
MODEL_PATH = BASE / "models/NOW_Financial_Model_2026-11-28.xlsx"
RES_MD = BASE / "reports/NOW_Research_Document_2026-11-28.md"
VAL_MD = BASE / "reports/NOW_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/NOW_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
TOT_HEX = "BDD7EE"
WARN_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x37, 0x66, 0x23)


def set_cell_shading(cell, hex_color):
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
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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


def add_rich_runs(p, text, font_size=9.5, default_color=DARK_RGB):
    """Convert inline **bold** and *italic* tokens cleanly into native Word runs (zero raw markdown)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** segments first
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        else:
            subparts = re.split(r"(\*[^*]+?\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = default_color
                else:
                    r = p.add_run(sp)
                    r.font.name = "Calibri"
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = default_color


def add_section_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.2)
        r.font.color.rgb = DARK_RGB
    return p


def add_body_p(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text, symbol="•", font_size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    r_sym = p.add_run(f"{symbol} ")
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(font_size)
    r_sym.font.bold = True
    r_sym.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.2, caption=None, source=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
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
        set_cell_margins(cell, 55, 55, 65, 65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = TOT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, 42, 42, 65, 65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB
    return tbl


def add_chart(doc, fname, caption, source, width_in=5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing required chart: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def parse_md_section(md_text, sec_num):
    """Extract section content between '## {sec_num}. ' and next '## '."""
    pat = rf"## {sec_num}\.\s+[^\n]+\n(.*?)(?=\n## \d+\.|\n---\n\*DISCLAIMER|\Z)"
    m = re.search(pat, md_text, re.S)
    return m.group(1).strip() if m else ""


def render_md_block(doc, md_block):
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly into native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Markdown table
        if line.strip().startswith("|") and i + 1 < len(lines) and "|---" in lines[i + 1]:
            hdrs = [c.strip() for c in line.strip().strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            bold_r = [idx for idx, r in enumerate(trows) if any("**" in c for c in r)]
            add_styled_table(doc, hdrs, trows, bold_rows=bold_r, font_size=8.0)
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
        elif line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
        elif re.match(r"^\s*[-*]\s+", line):
            txt = re.sub(r"^\s*[-*]\s+", "", line)
            add_bullet_p(doc, txt, symbol="•")
        elif re.match(r"^\s*\d+\.\s+", line):
            txt = line.strip()
            add_bullet_p(doc, txt, symbol="▪")
        elif line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.italic = True
            r.font.color.rgb = GREY_RGB
        else:
            add_body_p(doc, line.strip())
        i += 1


def fmt_m(v):
    if v is None or v == "":
        return "-"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v):
    if v is None or v == "":
        return "-"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None or v == "":
        return "-"
    return f"${v:.2f}"


def fmt_x(v):
    if v is None or v == "":
        return "-"
    if isinstance(v, str):
        return v
    return f"{v:.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_md = RES_MD.read_text(encoding="utf-8")

    # Key live numbers pulled from Excel
    cur_p = ws_wacc["B18"].value          # 92.80
    tgt_p = ws_val["B16"].value           # 106.00
    upside = ws_val["B17"].value          # +14.2%
    rating = ws_val["B18"].value          # HOLD
    mcap_b = ws_wacc["B20"].value / 1000  # 97.4B diluted
    ev_b = ws_comp["E20"].value           # 96.0B
    wacc_v = ws_wacc["B28"].value         # 9.70%
    g_v = ws_dcf["B6"].value              # 3.00%
    perp_p = ws_dcf["B41"].value          # 90.95
    mult_p = ws_dcf["C41"].value          # 128.41
    bear_p = ws_val["E24"].value          # 82.00
    base_p = ws_val["E25"].value          # 105.79
    bull_p = ws_val["E26"].value          # 131.63
    exp_p = ws_val["F27"].value           # 106.30

    doc = Document()
    # Margins: 0.75" left/right (gives 7.0" usable width; charts <= 6.0" fit cleanly with breathing room!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | ServiceNow, Inc. (NYSE: NOW) | Initiating Coverage (2026-11-28)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.italic = True
        hr.font.color.rgb = GREY_RGB

        # Running footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8); fr1.font.color.rgb = GREY_RGB
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8); fr2.font.color.rgb = GREY_RGB
        add_field(fp.add_run(), "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | ServiceNow, Inc. (NYSE: NOW) | Page 1")
        fr_f1.font.name = "Calibri"; fr_f1.font.size = Pt(7.8); fr_f1.font.bold = True; fr_f1.font.color.rgb = RED_RGB

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Compliance Banner
    btbl = doc.add_table(rows=2, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = btbl.rows[0].cells[0]
    set_cell_shading(c0, WARN_HEX)
    set_cell_margins(c0, 35, 35, 80, 80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = RED_RGB

    c1 = btbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, 60, 60, 100, 100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   SERVICENOW, INC. (NYSE: NOW)   |   NOVEMBER 28, 2026")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(12.5); r1a.font.bold = True; r1a.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in btbl.rows:
        row.cells[0].width = Inches(7.0)

    # Top 2-column Tearsheet Grid: Left = Rating & Analyst Review Box | Right = Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_after = Pt(3)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.55)
    right_c.width = Inches(4.45)
    set_cell_shading(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, 65, 65, 80, 80)
    set_cell_margins(right_c, 30, 30, 60, 20)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(3)
    rl_r = lp.add_run(f"Rating: {rating}")
    rl_r.font.name = "Calibri"; rl_r.font.size = Pt(13); rl_r.font.bold = True; rl_r.font.color.rgb = NAVY_RGB

    box_lines = [
        ("Price (2026-11-27):", f"${cur_p:.2f} (split-adj.)"),
        ("12M Target Price:", f"${tgt_p:.2f} ({upside*100:+.1f}%)"),
        ("Bear / Bull Targets:", f"${bear_p:.0f} / ${bull_p:.0f}"),
        ("52-Week Range:", "$81.24 – $175.00"),
        ("Market Cap (Dil.):", f"${mcap_b:.1f}B (Basic $96.3B)"),
        ("Enterprise Value:", f"${ev_b:.1f}B (Q3 26A Bridge)"),
        ("WACC / Terminal g:", f"{wacc_v*100:.2f}% / {g_v*100:.2f}%"),
        ("Fiscal Year End:", "December 31 (US GAAP)"),
        ("Stock Split:", "5-for-1 (Dec 17, 2025)"),
    ]
    for k, v in box_lines:
        bp = left_c.add_paragraph()
        bp.paragraph_format.space_before = Pt(0)
        bp.paragraph_format.space_after = Pt(1.8)
        rk = bp.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.bold = True; rk.font.color.rgb = DARK_RGB
        rv = bp.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = DARK_RGB

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(5)
    ap.paragraph_format.space_after = Pt(1)
    ar1 = ap.add_run("Analyst Review Block\n")
    ar1.font.name = "Calibri"; ar1.font.size = Pt(8.0); ar1.font.bold = True; ar1.font.color.rgb = NAVY_RGB
    ar2 = ap.add_run("[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-28 | Status: DRAFT\nScale: Buy >=+15% | Hold -10%/+15% | Sell <=-10%")
    ar2.font.name = "Calibri"; ar2.font.size = Pt(7.5); ar2.font.italic = True; ar2.font.color.rgb = GREY_RGB

    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_after = Pt(1)
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))

    # Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hbar.rows[0].cells[0]
    hc.width = Inches(7.0)
    set_cell_shading(hc, SUB_HEX)
    set_cell_margins(hc, 32, 32, 70, 70)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(0)
    hr1 = hp1.add_run("INITIATING COVERAGE — HOLD ($106 PT, +14.2%) | PREMIER AI CONTROL TOWER FRANCHISE MEETS M&A DIGESTION & SBC REALITY")
    hr1.font.name = "Calibri"; hr1.font.size = Pt(9.0); hr1.font.bold = True; hr1.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiate at HOLD with $106.00 Target Price (+14.2% upside) following 47% drawdown.** Shares have fallen from a $175.00 52-week high to $92.80 (split-adjusted post Dec 2025 5:1 split), compressing valuation to 5.0x FY27E EV/Revenue and 19.7x FY27E Non-GAAP P/E. While relative multiples point to $108–$110/share, our rigorous SBC-expensed Perpetuity DCF at today's 4.94% 10-Year Treasury yield (9.70% WACC, 3.00% g) yields $90.95/share (-2.0%), placing our blended target ($106.00) just below our +15.0% Buy hurdle.",
        "**Elite enterprise durability and accelerating AI monetization ($1.7B FY26 AI ACV target).** ServiceNow delivered Q3 2026 subscription revenue of $3,988M (+21.0% YoY, +20.5% CC), $29.7B total RPO (+22% YoY), 98% gross ACV renewal rate (7+ consecutive years), and 680 customers >$5M ACV (+23% YoY). Management raised its year-end 2026 AI ACV target twice (from $1.0B to $1.7B) as agentic AI usage surged >13x YoY and hybrid non-seat pricing reached ~50% of net new ACV [ASSUMPTION].",
        "**Transformational $12.5B+ M&A wave reshapes strategy—and the balance sheet.** Acquisitions of Armis ($7.64B cash, Apr 2026), Moveworks ($2.41B, Dec 2025), Veza ($1.24B cash, Mar 2026), and Logik.io ($506M) expand TAM to ~$360B [ASSUMPTION] across Autonomous Security and CRM, but pushed goodwill to $10.01B, swung the balance sheet to $7.52B gross debt ($2.09B CP + $5.44B senior notes vs. $6.96B cash/mkt sec), and cut FY26E GAAP EBIT margin to 10.1% (vs. 31.5% Non-GAAP).",
        "**Key near-term hurdles keep us patient pending Q4 2026 cRPO proof.** Q4 cRPO guidance stepped down to 18.5% CC (vs. 21.0% in Q3), Non-GAAP subscription gross margin fell 300 bps YoY to 80% on third-party AI cloud costs, and one U.S. federal channel partner represents 12% of revenue (20% of AR). A Q4 cRPO beat >=19.5% CC with FY27E growth >=18% and stable gross margins would trigger an upgrade to Buy.",
    ]
    for b in p1_bullets:
        bp_item = add_bullet_p(doc, b, symbol="■", font_size=7.9)
        bp_item.paragraph_format.space_after = Pt(2.0)
        bp_item.paragraph_format.line_spacing = 1.05

    # Page 1 Financial & Valuation Summary Table (FY24A - FY28E)
    p1_cols = [4, 5, 7, 8, 9]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Key Financials & Valuation ($M, except $/sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    ev_curr_m = ws_comp["E20"].value * 1000
    p1_rows = [
        ["Total Revenues ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(8, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(13, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["  GAAP EBIT % / Non-GAAP Op. Margin %"] + [f"{ws_is.cell(21,c).value*100:.1f}% / {ws_is.cell(47,c).value*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Dil. EPS ($) / Non-GAAP EPS ($)"] + [f"${ws_is.cell(35,c).value:.2f} / ${ws_is.cell(49,c).value:.2f}" for c in p1_cols],
        ["Mgmt FCF ($M) / Econ. FCF Ex-SBC ($M)"] + [f"${ws_cf.cell(41,c).value:,.0f} / ${ws_cf.cell(43,c).value:,.0f}" for c in p1_cols],
        ["EV / Revenue (x) @ $92.80"] + [f"{ev_curr_m/ws_is.cell(7,c).value:.1f}x" for c in p1_cols],
        ["EV / GAAP EBITDA (x) / Non-GAAP P/E (x)"] + [f"{ev_curr_m/ws_is.cell(41,c).value:.1f}x / {cur_p/ws_is.cell(49,c).value:.1f}x" for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.45, 0.91, 0.91, 0.91, 0.91, 0.91],
        bold_rows=[0, 3, 6], highlight_rows=[9], font_size=7.2,
        source="ServiceNow FY2025 Form 10-K (2026-01-29), Q3 2026 Form 10-Q (2026-10-28), draft Base Case model [ASSUMPTION]. Split-adjusted (5:1)."
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, 24, 24, 50, 50)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rn = p_toc_note.add_run("Dynamic Table of Contents (auto-updated upon Word/LibreOffice rendering):")
    rn.font.name = "Calibri"; rn.font.size = Pt(8.5); rn.font.italic = True; rn.font.color.rgb = GREY_RGB
    p_toc = doc.add_paragraph()
    add_field(p_toc.add_run(), 'TOC \\o "1-3" \\h \\z \\u')

    toc_outline = [
        ["Section", "Scope & Key Analytical Deliverables"],
        ["Page 1 — Initiating Coverage Tearsheet", "HOLD Rating ($106 PT, +14.2%), 24M Stock Chart, Thesis Summary, FY24A–FY28E Financials"],
        ["1. Investment Thesis & Key Risks", "4 Core Thesis Pillars, Bull vs. Bear Debate, 12 Categorized Risks (Company/Industry/Financial/Macro)"],
        ["2. Company 101: Business, History & M&A", "Platform Architecture, 2003–2026 Timeline, $12.5B+ Armis/Moveworks/Veza/Logik.io Deals"],
        ["3. Management Team & Corporate Governance", "Executive Bios (McDermott, Mastantuono, Zavery, Fipps, Canney, Nowbar), DEF 14A Ownership"],
        ["4. Products, Customers & Go-to-Market", "4 Workflow Areas, Super Intelligence Control Tower, Hybrid AI Licensing, 680 >$5M ACV Accounts"],
        ["5. Industry, Competition & TAM Opportunity", "2026 'SaaSpocalypse' Debate, 8 Peer Deep-Dives, Competitive Matrix, Expanded ~$360B TAM"],
        ["6. Financial Analysis, Projections & Scenarios", "FY22A–Q3 26A Historicals, FY26E–FY31E Drivers [ASSUMPTION], GAAP vs. Non-GAAP, Bear/Base/Bull"],
        ["7. Multi-Methodology Valuation Analysis", "9.70% Gross-Cap WACC, SBC-Expensed DCF ($90.95 Perp / $128.41 Mult), 8-Peer Comps, Football Field"],
        ["Appendix A — Extended Financial Statements", "Full 10-Year Historical & Projected IS, Cash Flow & Balance Sheet (Zero Balance Check Error)"],
        ["Appendix B — Data Sources & References", "Dated Clickable Hyperlinks to SEC EDGAR Filings, Earnings Releases, FRED & Market Data"],
        ["Appendix C — Disclosures & Disclaimers", "Mandatory Draft Status Notice, Not Investment Advice, Methodology & Analyst Sign-Off Block"],
    ]
    add_styled_table(doc, toc_outline[0], toc_outline[1:], col_widths=[2.45, 4.55], font_size=8.5, caption="Report Architecture Overview")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Key Risks", level=1)
    add_body_p(
        doc,
        "We initiate coverage of **ServiceNow, Inc. (NYSE: NOW)** with a **HOLD** rating and a **12-month Price Target of $106.00**, "
        "representing **+14.2%** upside from the November 27, 2026 closing price of **$92.80** (split-adjusted post December 17, 2025 5-for-1 stock split). "
        "ServiceNow occupies one of the strongest competitive positions in global enterprise software—delivering **$15.43 billion in LTM revenue (+20.5% Q3 YoY)**, "
        "a **98% gross ACV renewal rate** sustained for seven consecutive years, **$29.7 billion in RPO (+22% YoY)**, and a **36% guided FY2026 Non-GAAP FCF margin**. "
        "Yet 2026 has forced an uncomfortable repricing across enterprise software: ServiceNow shares have fallen 47% from their $175.00 52-week high as investors "
        "confront Q4 cRPO deceleration (18.5% CC guide), $12.5+ billion of debt-and-cash-funded M&A digestion, third-party AI cloud gross margin pressure, and a 4.94% 10-Year Treasury yield. "
        "Our balanced HOLD stance reflects genuine admiration for the franchise tempered by strict SBC-expensed intrinsic valuation discipline ($90.95 Perpetuity DCF vs. $108–$110 Comps)."
    )

    add_section_heading(doc, "1.1 Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Unrivaled 'System of Action' Moat Anchored by 98% Retention and $29.7B RPO.** Unlike departmental SaaS applications vulnerable to point-solution displacement, ServiceNow sits horizontally across IT, security, HR, customer service, and core operations via a single CMDB and Workflow Data Fabric. With 680 accounts exceeding $5M ACV (+23% YoY), 31 accounts crossing $20M ACV in the past 12 months, and 19 deals >$5M net new ACV in Q3 2026 (+135% YoY), multi-year land-and-expand economics remain exceptionally resilient.",
        "**Pillar 2 — Credible Pivot from Pure Per-Seat Licensing to Hybrid AI Consumption ($1.7B AI ACV).** ServiceNow is proactively addressing the 2026 'SaaSpocalypse' seat-compression threat. Its April 2026 AI-native packaging overhaul and Assist Packs consumption model lifted non-seat pricing to ~50% of net new ACV, driving production agentic AI consumption up >13x YoY and enabling management to raise its year-end 2026 AI ACV target twice—from $1.0B to $1.7B.",
        "**Pillar 3 — Transformational Security & CRM Expansion Broadens TAM to ~$360B [ASSUMPTION], but Elevates Execution Risk.** Closing Moveworks ($2.41B), Veza ($1.24B), and Armis ($7.64B) in a four-month window gives ServiceNow an end-to-end Autonomous Security and AI Identity Governance control plane integrated with its Super Intelligence Control Tower. However, digesting $10.01B in goodwill and integrating three distinct codebases without diluting ServiceNow's single-platform edge represents a major 2027 execution test.",
        "**Pillar 4 — Valuation Reset Offers Medium-Term Asymmetry, Yet Strict Ex-SBC Cash Flow Restrains Near-Term Multiple Expansion.** At 5.0x FY27E EV/Revenue and 19.7x FY27E Non-GAAP P/E, shares trade far below historical 12x–18x revenue multiples. Nevertheless, Stock-Based Compensation remains heavy at ~15% of revenue ($2.44B FY26E), creating a 2,140 bps gap between Non-GAAP (31.5%) and GAAP (10.1%) operating margins and keeping Economic FCF ex-SBC ($3.1B FY26E) at ~31x—preventing an immediate Buy rating until organic cRPO re-accelerates above 19%–20%.",
    ]
    for pl in pillars:
        add_bullet_p(doc, pl, symbol="■")

    add_section_heading(doc, "1.2 Comprehensive Risk Assessment (12 Risks Across Four Categories)", level=2)
    render_md_block(doc, parse_md_section(res_md, 9))

    # =========================================================================
    # SECTION 2–5: COMPANY 101 (VERBATIM FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Overview, History & Strategic M&A", level=1)
    add_section_heading(doc, "2.1 Company Overview", level=2)
    render_md_block(doc, parse_md_section(res_md, 1))
    add_chart(doc, "chart_05_rpo_and_crpo_growth.png", "Figure 5 - Remaining Performance Obligations (Total RPO & cRPO, FY22A–FY31E)", "ServiceNow FY2025 10-K, Q3 2026 10-Q ($29.7B RPO / $13.65B cRPO), draft projections [ASSUMPTION].")

    add_section_heading(doc, "2.2 Company History & 2025–2026 Transformational M&A", level=2)
    render_md_block(doc, parse_md_section(res_md, 2))
    add_chart(doc, "chart_07_ma_capital_deployment.png", "Figure 7 - ServiceNow 2025–2026 Transformational M&A Wave ($12.4B Disclosed Deals)", "ServiceNow FY2025 Form 10-K Note 5 & Q3 2026 Form 10-Q Note 5.")

    doc.add_page_break()
    add_section_heading(doc, "3. Management Team & Corporate Governance", level=1)
    render_md_block(doc, parse_md_section(res_md, 3))

    doc.add_page_break()
    add_section_heading(doc, "4. Products, Pricing & Go-to-Market Strategy", level=1)
    add_section_heading(doc, "4.1 Products, Platform Architecture & Hybrid AI Licensing", level=2)
    render_md_block(doc, parse_md_section(res_md, 4))

    add_section_heading(doc, "4.2 Customers, Partner Ecosystem & Go-to-Market", level=2)
    render_md_block(doc, parse_md_section(res_md, 5))
    add_chart(doc, "chart_06_large_acv_customers_and_renewal.png", "Figure 6 - Enterprise Land-and-Expand: >$5M ACV Customers & 98% Renewal Streak", "ServiceNow FY2023/FY2025 Form 10-Ks & Q3 2026 Form 10-Q.")

    doc.add_page_break()
    add_section_heading(doc, "5. Industry Overview, Competitive Landscape & Market Opportunity", level=1)
    add_section_heading(doc, "5.1 Industry Overview & 2026 Macro Inflections", level=2)
    render_md_block(doc, parse_md_section(res_md, 6))

    add_section_heading(doc, "5.2 Competitive Landscape & Economic Moat", level=2)
    render_md_block(doc, parse_md_section(res_md, 7))

    add_section_heading(doc, "5.3 Market Opportunity (TAM / SAM Sizing)", level=2)
    render_md_block(doc, parse_md_section(res_md, 8))
    add_chart(doc, "chart_15_tam_expansion_pillars.png", "Figure 15 - ServiceNow Expanded ~$360B Total Addressable Market by Pillar [ASSUMPTION]", "Analyst TAM synthesis [ASSUMPTION] from ServiceNow Financial Analyst Days (2023–2026) & Gartner/IDC benchmarks.")

    # =========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "6. Financial Analysis, Projection Assumptions & Scenarios", level=1)

    add_section_heading(doc, "6.1 Historical Financial Performance (FY2022A – LTM Q3 2026A)", level=2)
    add_body_p(
        doc,
        "Between FY2022A and FY2025A, ServiceNow more than doubled revenue from **$7,245M to $13,278M (22.4% 3-year CAGR)**, "
        "expanding GAAP operating income more than fivefold from **$355M (4.9% margin) to $1,824M (13.7% margin)** and growing "
        "Management Non-GAAP Free Cash Flow from **$2,173M (30.0% margin) to $4,636M (34.9% margin)** (FY2024 & FY2025 Form 10-Ks). "
        "Through the first nine months of FY2026 (9M 2026A), revenue accelerated slightly to **$11,863M (+22.2% YoY)**—lifting LTM Q3 2026A revenue "
        "to **$15,431M**—while Non-GAAP operating income rose 21.7% YoY to $3,710M (31.3% margin) and Non-GAAP FCF jumped 20% YoY to $3,121M. "
        "However, GAAP profitability diverged sharply in 9M 2026A: GAAP operating income fell 24% YoY to $1,050M (8.9% margin; Q3 2026 9.4%) "
        "due to (i) **$494M** in purchased intangible amortization (up >6x YoY from $79M after Moveworks, Veza, and Armis), "
        "(ii) **$1,846M** in SBC (15.6% of revenue), (iii) **$167M** in AI-driven workforce restructuring severance ($87M in Q3), "
        "and (iv) **$153M** in M&A transaction costs (Q3 2026 Form 10-Q MD&A)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - ServiceNow Total Revenue & YoY Growth Trajectory (FY22A–FY31E)", "ServiceNow SEC Form 10-Ks / Q3 2026 10-Q, internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Stream: Subscription vs. Professional Services (FY22A–FY31E)", "ServiceNow SEC 10-Ks / Q3 2026 10-Q & Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography: North America, EMEA & APAC (FY22A–FY31E)", "ServiceNow SEC 10-Ks / Q3 2026 10-Q Note 19 & Revenue Model tab [ASSUMPTION].")

    # Revenue Model Table (Stream + Geography)
    rm_cols = [3, 4, 5, 7, 8, 9, 10, 12]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY29E, FY31E
    rm_hdrs = ["Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY31E"]
    rm_rows = [
        ["Subscription Revenues"] + [fmt_m(ws_rev.cell(6, c).value) for c in rm_cols],
        ["  Subscription YoY Growth (%)"] + [fmt_pct(ws_rev.cell(7, c).value) for c in rm_cols],
        ["Professional Services & Other"] + [fmt_m(ws_rev.cell(9, c).value) for c in rm_cols],
        ["Total Revenues"] + [fmt_m(ws_rev.cell(10, c).value) for c in rm_cols],
        ["North America"] + [fmt_m(ws_rev.cell(15, c).value) for c in rm_cols],
        ["EMEA"] + [fmt_m(ws_rev.cell(16, c).value) for c in rm_cols],
        ["Asia Pacific & Other"] + [fmt_m(ws_rev.cell(17, c).value) for c in rm_cols],
        ["Current RPO (cRPO, $M)"] + [fmt_m(ws_rev.cell(26, c).value) for c in rm_cols],
    ]
    add_styled_table(doc, rm_hdrs, rm_rows, bold_rows=[0, 3], highlight_rows=[3], font_size=7.8,
                     caption="Table 1 - Revenue Model Summary by Stream & Geography (FY23A–FY31E, Base Case)",
                     source="ServiceNow SEC Form 10-Ks / Q3 2026 10-Q & Revenue Model tab [ASSUMPTION].")

    add_section_heading(doc, "6.2 Projection Assumptions (FY2026E – FY2031E) [ASSUMPTION]", level=2)
    proj_bullets = [
        "**Top-Line Trajectory (14.4% FY26E–FY31E CAGR):** FY2026E total revenue of **$16,247M (+22.4%)** anchors directly to management's October 28, 2026 guidance ($15,782M subscription midpoint + $465M professional services). Thereafter, we model disciplined organic deceleration: **+17.4% in FY27E ($19,078M)**—aligned with the 18.5% CC Q4 cRPO guide as Moveworks and Armis lap acquisition anniversaries—moderating 150 bps/year to **+11.4% in FY31E ($31,836M)**. International mix expands gradually from 37.2% (9M26) to 40.2% by FY31E led by APAC (+25.6% YoY in 9M26).",
        "**Gross Margin Recovery & Cloud Hosting Reality:** GAAP subscription gross margin troughs at **75.2% in FY26E** (matching management's 75% guide) due to peak purchased intangible amortization ($692M FY26E, peaking at $790M FY27E) and higher third-party hyperscaler AI compute spend. As acquired 2–6 year intangibles from Moveworks ($770M), Veza ($356M), and Armis ($2,530M) amortize down toward $420M by FY31E, GAAP total gross margin recovers from **72.3% (FY26E) to 79.8% (FY31E)**, while we conservatively hold Non-GAAP subscription gross margin near 80%–81%.",
        "**GAAP Operating Leverage, SBC Discipline & Non-GAAP Bridge:** Total GAAP OpEx declines from **62.2% of revenue (FY26E) to 56.4% (FY31E)** as M&A/severance costs ($345M in FY26E) fade to zero, AI-driven internal efficiencies cap headcount growth, and SBC moderates gradually from **15.0% (FY26E) to 11.5% (FY31E)**. Consequently, GAAP EBIT margin expands +1,327 bps from **10.1% ($1,646M) in FY26E to 23.4% ($7,451M) in FY31E**, while Non-GAAP operating margin rises modestly from **31.5% to 36.2%** (+470 bps over 5 years).",
        "**CapEx, Negative Working Capital & Balance Sheet De-Leveraging:** Reflecting the 45% YoY CapEx decline in 9M 2026, we model CapEx at **3.0% of revenue in FY26E ($487M)** and **3.5% in FY27E–FY31E**. ServiceNow's upfront annual billing model (~57%–60% deferred revenue/revenue vs. ~68 DSO) generates **$859M–$979M/year in structural working capital cash inflows** across FY27E–FY31E. Operating cash flow ($7.2B–$12.7B/year) comfortably funds full retirement of the **$2,086M commercial paper balance across FY27E–FY28E**, scheduled maturities of the 2028 ($750M) and 2030 ($1,500M) senior notes, and **$2.0B–$3.5B/year in share repurchases** to offset SBC dilution.",
    ]
    for pb in proj_bullets:
        add_bullet_p(doc, pb, symbol="•")

    add_chart(doc, "chart_08_gross_margin_dynamics.png", "Figure 8 - GAAP Subscription & Total Gross Margin Trajectory (FY22A–FY31E)", "ServiceNow SEC filings & Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_gaap_vs_nongaap_operating_margin.png", "Figure 9 - GAAP vs. Non-GAAP Operating Margin & SBC Burden (FY22A–FY31E)", "ServiceNow SEC filings & Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_10_opex_operating_leverage.png", "Figure 10 - GAAP Operating Expense Leverage by Function (FY22A–FY31E)", "ServiceNow SEC filings & Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_margin_trajectory.png", "Figure 11 - GAAP EBITDA & Margin Trajectory (SBC Strictly Expensed, FY22A–FY31E)", "ServiceNow SEC filings & Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_reconciliation_sbc.png", "Figure 12 - Free Cash Flow Quality: Management Non-GAAP FCF vs. Economic FCF Ex-SBC", "ServiceNow SEC filings & Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_13_rule_of_50_dashboard.png", "Figure 13 - ServiceNow 'Rule of 50+' Profile: Management vs. Economic Ex-SBC Basis", "ServiceNow Q3 2026 Earnings Release & Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_14_balance_sheet_net_debt_shift.png", "Figure 14 - Balance Sheet Capital Structure & De-Leveraging Trajectory (FY22A–FY31E)", "ServiceNow FY2023–FY2025 10-Ks, Q3 2026 10-Q & Balance Sheet tab [ASSUMPTION].")

    add_section_heading(doc, "6.3 Scenario Analysis: Bear / Base / Bull Cases (Single Case Selector)", level=2)
    add_body_p(
        doc,
        "Our workbook integrates a single master scenario switch (`Scenarios!Case`: `1 = Bear`, `2 = Base`, `3 = Bull`) that drives "
        "all 9 tabs simultaneously with zero balance-sheet error across every scenario (`Max BS Error = $0.00` in Bear, Base, and Bull). "
        "Table 2 and Figure 16 summarize the operating and valuation spread across our three cases."
    )
    sc_hdrs = ["Scenario Metric (Live Model Cases 1–3)", "Bear Case (25%)", "Base Case (50%)", "Bull Case (25%)"]
    sc_rows = [
        ["FY26E–FY31E Revenue CAGR", "10.4%", "14.4%", "17.7%"],
        ["FY2031E Total Revenue ($M)", "$26,650", "$31,836", "$36,790"],
        ["FY2031E GAAP Operating Margin (EBIT %)", "17.1%", "23.4%", "27.4%"],
        ["Terminal Growth Rate (g) / Exit EBITDA Mult.", "2.50% / 16.0x", "3.00% / 20.0x", "3.50% / 24.0x"],
        ["DCF Perpetuity Implied Share Price (SBC Exp.)", "$56.70", "$90.95", "$128.86"],
        ["DCF Exit Multiple Implied Share Price", "$73.37", "$128.41", "$192.46"],
        ["Blended 12M Target Price (50% DCF / 50% Comps)", "$82.00", "$105.79 ($106)", "$131.63"],
        ["Implied Return vs. Current ($92.80)", "-11.6%", "+14.2% (HOLD)", "+41.8%"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, bold_rows=[0, 2, 6], highlight_rows=[6, 7], font_size=8.3,
                     caption="Table 2 - Bear / Base / Bull Scenario Operating & Valuation Summary [ASSUMPTION]",
                     source="ServiceNow Financial Model (Scenarios, DCF & Valuation Summary tabs — live Case 1/2/3 runs).")
    add_chart(doc, "chart_16_scenario_revenue_ebit_comparison.png", "Figure 16 - Bear / Base / Bull Scenario Operating Projections (FY26E–FY31E) [ASSUMPTION]", "ServiceNow Financial Model (Scenarios tab).")

    # =========================================================================
    # SECTION 7: MULTI-METHODOLOGY VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "7. Multi-Methodology Valuation Analysis", level=1)
    add_body_p(
        doc,
        "We value ServiceNow using a balanced **50% Intrinsic DCF / 50% Relative Trading Comparables** framework "
        "(35% Perpetuity Growth DCF, 15% Exit Multiple DCF, 25% EV/NTM Revenue Comps, 25% NTM Non-GAAP P/E Comps), "
        "treating Precedent Enterprise SaaS M&A (7x–9x NTM Revenue) and the 52-week trading range ($81.24–$175.00) strictly as **0%-weighted cross-checks** "
        "given the improbability of a near-term control transaction at ServiceNow's ~$96B market capitalization."
    )

    # 7.1 WACC & DCF
    add_section_heading(doc, "7.1 WACC Build & Discounted Cash Flow (DCF) Valuation", level=2)
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, Nov 27, 2026)", "4.94%", "FRED DGS10 / Trading Economics"],
        ["Equity Beta (5Y Monthly Observed)", "0.984x", "Yahoo Finance (Nov 27, 2026)"],
        ["Equity Risk Premium (ERP) [ASSUMPTION]", "5.25%", "Damodaran / Kroll institutional band"],
        ["Cost of Equity (Ke = Rf + Beta x ERP)", "10.11%", "CAPM Formula"],
        ["Pre-Tax / After-Tax Cost of Debt (21% Tax)", "5.65% / 4.46%", "Q3 2026 10-Q Note 11 (2036 Notes = 5.68% eff.)"],
        ["Diluted Market Cap (E) / Gross Debt (D) / Pref (P)", "$97,440M / $7,524M / $0M", "Gross-Cap Weights: 92.83% Equity / 7.17% Debt"],
        ["Weighted Average Cost of Capital (WACC)", "9.70%", "Feeds DCF tab (named range DCF_WACC)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     col_widths=[2.9, 1.5, 2.6], bold_rows=[3, 6], highlight_rows=[6], font_size=8.2,
                     caption="Table 3 - ServiceNow Gross-Capitalization WACC Build (as of November 27, 2026)",
                     source="WACC tab, Q3 2026 Form 10-Q Note 11, FRED DGS10, Yahoo Finance.")

    # DCF Explicit UFCF & Bridge Table
    dcf_cols = [2, 3, 4, 5, 6, 7]  # FY26E..FY31E on DCF tab
    dcf_hdrs = ["DCF UFCF Build ($M, SBC Expensed)", "FY26E (Ref)", "FY27E (Y1)", "FY28E (Y2)", "FY29E (Y3)", "FY30E (Y4)", "FY31E (Y5)"]
    dcf_rows_t = [
        ["Total Revenue"] + [fmt_m(ws_dcf.cell(10, c).value) for c in dcf_cols],
        ["GAAP Operating Income (EBIT — SBC Expensed)"] + [fmt_m(ws_dcf.cell(12, c).value) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT (21% FY27E–31E)"] + [fmt_m(ws_dcf.cell(14, c).value) for c in dcf_cols],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(15, c).value) for c in dcf_cols],
        ["Plus: Total D&A (PP&E + Acquired Intangibles)"] + [fmt_m(ws_dcf.cell(16, c).value) for c in dcf_cols],
        ["Less: Capital Expenditures (CapEx)"] + [fmt_m(ws_dcf.cell(17, c).value) for c in dcf_cols],
        ["Less: Change in Net Working Capital (Inflow)"] + [fmt_m(ws_dcf.cell(18, c).value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF — SBC Exp.)"] + [fmt_m(ws_dcf.cell(19, c).value) for c in dcf_cols],
        ["  Economic UFCF Margin (%)"] + [fmt_pct(ws_dcf.cell(20, c).value) for c in dcf_cols],
        ["Mid-Year Present Value of Explicit UFCF"] + ["-"] + [fmt_m(ws_dcf.cell(24, c).value) for c in dcf_cols[1:]],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows_t, bold_rows=[0, 3, 7, 9], highlight_rows=[7, 9], font_size=7.8,
                     caption="Table 4 - 5-Year Explicit Unlevered Free Cash Flow Schedule (FY27E–FY31E, Base Case)",
                     source="ServiceNow Financial Model (DCF tab; mid-year convention t - 0.5; WACC = 9.70%) [ASSUMPTION].")

    add_body_p(
        doc,
        "**Enterprise-to-Equity Bridge & Terminal Value Concentration Disclosure:** Summing mid-year explicit UFCF PVs (**$21,431M**) "
        "and Perpetuity Growth PV of Terminal Value (**$72,584M** at `g = 3.00%`, discounted mid-year at `4.5` years) yields an Implied Enterprise Value "
        "of **$94,015M** (Terminal Value = **77.2% of EV**). While 77.2% exceeds the 50%–70% mature-company diagnostic benchmark, we do not tune WACC or `g` "
        "to force compliance: a high-growth software platform still expanding >11% in Year 5 naturally carries higher terminal weighting, and our Perpetuity TV "
        "implies a highly conservative **12.4x FY31E GAAP EBITDA** exit multiple. Deducting Q3 2026A gross debt (**$7,524M**, excluding ASC 842 operating leases "
        "since rent is expensed in UFCF) and adding cash & marketable securities (**$6,961M**) plus strategic equity investments (**$2,050M**) yields "
        "**$95,502M Equity Value**, or **$90.95/share** across 1,050.0M TSM diluted shares (-2.0% vs. $92.80). Cross-checking via our Exit Multiple method "
        "(20.0x FY31E GAAP EBITDA of $8,891M, discounted strictly at end-of-year `5.0` years) implies **$133,347M EV / $128.41/share (+38.4%)**."
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 18 (Chart 29) - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge", "ServiceNow Financial Model (DCF & Balance Sheet tabs).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 17 (Chart 28) - DCF Perpetuity 5x5 Sensitivity Heatmap ($/sh, WACC vs. Terminal g)", "ServiceNow Financial Model (DCF tab live SUMPRODUCT sensitivity grid).")

    # 7.2 Comparable Companies
    add_section_heading(doc, "7.2 Comparable Company Analysis (8 US Enterprise Software Peers)", level=2)
    comp_hdrs = ["Company (Ticker)", "Price", "EV ($B)", "LTM Rev", "NTM Rev", "Rev Gr", "EBITDA %", "EV/LTM R", "EV/NTM R", "NTM P/E"]
    comp_rows_t = []
    for r in list(range(5, 13)) + [14, 15, 16, 17, 18, 20]:
        nm = ws_comp.cell(r, 1).value
        tk = ws_comp.cell(r, 2).value
        lbl = f"{nm} ({tk})" if tk else nm
        comp_rows_t.append([
            lbl,
            fmt_eps(ws_comp.cell(r, 3).value),
            f"${ws_comp.cell(r, 5).value:,.1f}",
            f"${ws_comp.cell(r, 6).value:,.2f}",
            f"${ws_comp.cell(r, 7).value:,.2f}",
            fmt_pct(ws_comp.cell(r, 9).value),
            fmt_pct(ws_comp.cell(r, 11).value),
            fmt_x(ws_comp.cell(r, 12).value),
            fmt_x(ws_comp.cell(r, 13).value),
            fmt_x(ws_comp.cell(r, 14).value),
        ])
    add_styled_table(doc, comp_hdrs, comp_rows_t, bold_rows=[10, 13], highlight_rows=[10, 13], font_size=7.4,
                     caption="Table 5 - Enterprise Software Comparable Companies & Statistical Summary (as of Nov 27, 2026)",
                     source="Yahoo Finance (2026-11-27), NTM calendarized to CY2027E; ServiceNow metrics from Base Case model.")

    add_body_p(
        doc,
        "Traditional seat-based SaaS leaders (`CRM` 3.8x, `WDAY` 3.7x, `ADBE` 3.2x EV/NTM Revenue) experienced severe multiple compression in 2026 "
        "on 11%–13% revenue growth, whereas AI/consumption cloud leaders (`MSFT` 8.5x, `DDOG` 10.1x, `SNOW` 11.9x) preserved substantial premiums. "
        "ServiceNow's superior **17.4% FY27E revenue growth**, **98% retention**, and **Rule of 53+** cash profile warrant a disciplined midpoint between "
        "the 4.3x peer median and 8.9x 75th percentile: **6.0x FY27E EV/Revenue** (`5.0x–7.0x`, implying **$110.43/share**) and **23.0x FY27E Non-GAAP P/E** "
        "(`19.0x–27.0x` on $4.71 EPS, implying **$108.33/share**)."
    )
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 19 (Chart 30) - Enterprise Software Comps: LTM Revenue Growth vs. EV / NTM Revenue", "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 20 (Chart 31) - Peer Trading Multiples Comparison (EV / NTM Revenue & NTM P/E)", "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab.")

    # 7.3 Valuation Reconciliation, Football Field & Catalysts
    add_section_heading(doc, "7.3 Valuation Reconciliation, Target Price & Catalysts", level=2)
    vs_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return"]
    vs_rows = []
    for r in range(6, 13):
        vs_rows.append([
            ws_val.cell(r, 1).value,
            fmt_eps(ws_val.cell(r, 2).value),
            fmt_eps(ws_val.cell(r, 3).value),
            fmt_eps(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_eps(ws_val.cell(r, 6).value),
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
        ])
    add_styled_table(doc, vs_hdrs, vs_rows, bold_rows=[0, 1, 2, 3, 6], highlight_rows=[6], font_size=7.9,
                     caption="Table 6 - Multi-Methodology Valuation Reconciliation & 12-Month Target Price ($106.00 Rounded)",
                     source="ServiceNow Financial Model (Valuation Summary tab). Precedent M&A & 52-Week Range weighted 0% (cross-checks only).")

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 21 (Chart 32) - ServiceNow (NOW) Multi-Methodology Valuation Football Field", "ServiceNow Financial Model (Valuation Summary tab).")
    add_chart(doc, "chart_33_bear_base_bull_targets.png", "Figure 22 (Chart 33) - Bear / Base / Bull Implied Share Prices & Probability-Weighted Expected Value", "ServiceNow Financial Model (Valuation Summary & Scenarios live Case 1/2/3 runs).")

    add_section_heading(doc, "7.4 Upcoming Catalysts (6–12 Month Horizon)", level=2)
    cats = [
        "**December 8–9, 2026 — Wells Fargo TMT Summit & Barclays Global Tech Conference:** CFO Gina Mastantuono commentary on Q4 bookings pacing, AI ACV tracking toward $1.7B, and commercial paper reduction cadence.",
        "**Late January 2027 — Q4 2026 Earnings & Initial FY2027 Guidance (Primary Catalyst):** Delivering Q4 cRPO growth >=19.5% CC (beating the 18.5% guide) alongside >=18% FY2027 subscription revenue guidance and >=80% Non-GAAP subscription gross margin would directly neutralize the post-Q3 bear narrative.",
        "**May 2027 — Knowledge 2027 & Financial Analyst Day:** First full-year proof points on Armis/Veza Autonomous Security cross-sell, EmployeeWorks adoption, and updated long-term AI ACV and margin targets.",
        "**FY2027 — Commercial Paper Retirement & Interest-Rate Sensitivity:** Retiring $1.1B+ of commercial paper restores net-cash optics; each 50 bps decline in 10Y Treasury yields adds ~$7.40/share (+8%) to Perpetuity DCF intrinsic value.",
    ]
    for ct in cats:
        add_bullet_p(doc, ct, symbol="▪")

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Statements (Base Case)", level=1)
    ap_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    ap_hdrs_is = ["Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    ap_is_rows = [
        ["Total Revenues"] + [f"{ws_is.cell(7,c).value:,.0f}" for c in ap_cols],
        ["Gross Profit"] + [f"{ws_is.cell(12,c).value:,.0f}" for c in ap_cols],
        ["Total OpEx"] + [f"{ws_is.cell(19,c).value:,.0f}" for c in ap_cols],
        ["GAAP EBIT"] + [f"{ws_is.cell(20,c).value:,.0f}" for c in ap_cols],
        ["GAAP EBITDA"] + [f"{ws_is.cell(41,c).value:,.0f}" for c in ap_cols],
        ["SBC Expense"] + [f"{ws_is.cell(43,c).value:,.0f}" for c in ap_cols],
        ["Non-GAAP EBIT"] + [f"{ws_is.cell(46,c).value:,.0f}" for c in ap_cols],
        ["GAAP Net Income"] + [f"{ws_is.cell(29,c).value:,.0f}" for c in ap_cols],
        ["GAAP Dil. EPS ($)"] + [f"{ws_is.cell(35,c).value:.2f}" for c in ap_cols],
        ["Non-GAAP EPS ($)"] + [f"{ws_is.cell(49,c).value:.2f}" for c in ap_cols],
    ]
    add_styled_table(doc, ap_hdrs_is, ap_is_rows, bold_rows=[0, 3, 7, 8, 9], highlight_rows=[3, 9], font_size=6.8,
                     caption="Appendix Table A1 - Consolidated Income Statement Summary (FY22A–FY31E)",
                     source="NOW_Financial_Model_2026-11-28.xlsx (Income Statement tab; 100% split-adjusted).")

    ap_cf_rows = [
        ["GAAP CFO"] + [f"{ws_cf.cell(15,c).value:,.0f}" for c in ap_cols],
        ["CapEx"] + [f"{ws_cf.cell(20,c).value:,.0f}" for c in ap_cols],
        ["Acquisitions"] + [f"{ws_cf.cell(21,c).value:,.0f}" for c in ap_cols],
        ["GAAP FCF"] + [f"{ws_cf.cell(38,c).value:,.0f}" for c in ap_cols],
        ["Mgmt Non-GAAP FCF"] + [f"{ws_cf.cell(41,c).value:,.0f}" for c in ap_cols],
        ["Econ. FCF Ex-SBC"] + [f"{ws_cf.cell(43,c).value:,.0f}" for c in ap_cols],
        ["Share Repurchases"] + [f"{ws_cf.cell(30,c).value:,.0f}" for c in ap_cols],
        ["Ending Cash"] + [f"{ws_cf.cell(35,c).value:,.0f}" for c in ap_cols],
    ]
    add_styled_table(doc, ["Cash Flow ($M)"] + ap_hdrs_is[1:], ap_cf_rows, bold_rows=[0, 4, 5, 7], highlight_rows=[4, 5], font_size=6.8,
                     caption="Appendix Table A2 - Consolidated Cash Flow & FCF Reconciliation (FY22A–FY31E)",
                     source="NOW_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab).")

    ap_bs_rows = [
        ["Cash & Mkt Sec (ST+LT)"] + [f"{ws_bs.cell(47,c).value:,.0f}" for c in ap_cols],
        ["Goodwill & Intangibles"] + [f"{ws_bs.cell(17,c).value+ws_bs.cell(18,c).value:,.0f}" for c in ap_cols],
        ["Total Assets"] + [f"{ws_bs.cell(21,c).value:,.0f}" for c in ap_cols],
        ["Total Deferred Revenue"] + [f"{ws_bs.cell(25,c).value+ws_bs.cell(29,c).value:,.0f}" for c in ap_cols],
        ["Total Gross Debt"] + [f"{ws_bs.cell(46,c).value:,.0f}" for c in ap_cols],
        ["Total Liabilities"] + [f"{ws_bs.cell(33,c).value:,.0f}" for c in ap_cols],
        ["Stockholders' Equity"] + [f"{ws_bs.cell(39,c).value:,.0f}" for c in ap_cols],
        ["Net Debt / (Cash)"] + [f"{ws_bs.cell(48,c).value:,.0f}" for c in ap_cols],
        ["Balance Check (= 0)"] + [f"{ws_bs.cell(41,c).value:.2f}" for c in ap_cols],
    ]
    add_styled_table(doc, ["Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
                     ap_bs_rows, bold_rows=[2, 5, 6, 8], highlight_rows=[7, 8], font_size=6.8,
                     caption="Appendix Table A3 - Consolidated Balance Sheet Highlights (FY22A–FY31E; Zero Balance Error)",
                     source="NOW_Financial_Model_2026-11-28.xlsx (Balance Sheet tab).")

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("ServiceNow, Inc. Form 10-Q (Q3 2026, Period Ended Sep 30, 2026) — Filed 2026-10-28", "https://www.sec.gov/Archives/edgar/data/1373715/000137371526000096/now-20260930.htm"),
        ("ServiceNow, Inc. Form 8-K / Exhibit 99.1 (Q3 2026 Earnings Release) — Filed 2026-10-28", "https://www.sec.gov/Archives/edgar/data/1373715/000137371526000092/erq3fy26.htm"),
        ("ServiceNow, Inc. Schedule 14A (2026 Definitive Proxy Statement) — Filed 2026-04-06", "https://www.sec.gov/Archives/edgar/data/1373715/000137371526000039/now-20260406.htm"),
        ("ServiceNow, Inc. Form 10-K (FY2025, Period Ended Dec 31, 2025) — Filed 2026-01-29", "https://www.sec.gov/Archives/edgar/data/1373715/000137371526000007/now-20251231.htm"),
        ("ServiceNow, Inc. Form 10-K (FY2024, Period Ended Dec 31, 2024) — Filed 2025-01-30", "https://www.sec.gov/Archives/edgar/data/1373715/000137371525000010/now-20241231.htm"),
        ("ServiceNow, Inc. Form 10-K (FY2023, Period Ended Dec 31, 2023) — Filed 2024-01-25", "https://www.sec.gov/Archives/edgar/data/1373715/000137371524000030/now-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001373715) — Retrieved 2026-11-28", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001373715.json"),
        ("Federal Reserve Bank of St. Louis (FRED DGS10) — U.S. 10-Year Treasury Yield (4.94%, 2026-11-27)", "https://fred.stlouisfed.org/series/dgs10"),
        ("ServiceNow Investor Relations (Financial Analyst Day & Earnings Releases)", "https://investors.servicenow.com"),
        ("ServiceNow Community — AI-Native Licensing Packaging Update (2026-06-29)", "https://www.servicenow.com/community/upgrades-and-patching-forum/servicenow-ai-native-licensing-in-2026-a-practical-guide-to/m-p/3565858"),
    ]
    for title, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)
    add_body_p(doc, "Market prices, historical stock series, equity betas, and peer consensus forward estimates sourced from Yahoo Finance (yfinance) as of market close November 27, 2026.", font_size=8.5)

    # Appendix C: Disclosures & Important Disclaimers (MANDATORY)
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security. Investors should consult a qualified financial advisor and review primary SEC filings independently before making any investment decision.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions Notice:** All historical financial data are extracted directly from ServiceNow, Inc.'s primary SEC filings (Forms 10-K, 10-Q, 8-K, and Schedule 14A) cited in Appendix B, retroactively adjusted for the December 17, 2025 5-for-1 stock split. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial projections, TAM allocations, WACC parameters, and target valuation multiples represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review.",
        "**Rating Methodology:** Standardized 12-month expected total return thresholds: **Buy** (`>= +15.0%`), **Hold** (`-10.0% to +15.0%`), **Sell** (`<= -10.0%`).",
    ]
    for d in disc_items:
        add_body_p(doc, d, space_after=4, font_size=8.8)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Prepared for Review By", "Supervisory Review Status", "Draft Date"]):
        c = sign_tbl.rows[0].cells[j]
        set_cell_shading(c, SUB_HEX); set_cell_margins(c, 45, 45, 70, 70)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-28"]):
        c = sign_tbl.rows[1].cells[j]
        set_cell_margins(c, 55, 55, 70, 70)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = DARK_RGB
    for row in sign_tbl.rows:
        for j, w in enumerate([2.7, 2.7, 1.6]):
            row.cells[j].width = Inches(w)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
