#!/usr/bin/env python3
"""
Berkshire Hathaway Inc. (NYSE: BRK-A / BRK-B)
Task 5: Institutional Initiation Report Assembler (.docx via python-docx)
Reads strictly from:
  - research/companies/BRK-A/models/BRK-A_Financial_Model_2026-11-28.xlsx (data_only=True)
  - research/companies/BRK-A/reports/BRK-A_Research_Document_2026-11-28.md
  - research/companies/BRK-A/reports/BRK-A_Valuation_Analysis_2026-11-28.md
  - research/companies/BRK-A/reports/charts/*.png (18 verified 300 DPI charts, <= 6.0" width)
"""

from pathlib import Path
import re
import json
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = Path("research/companies/BRK-A")
MODEL_PATH = BASE_DIR / "models" / "BRK-A_Financial_Model_2026-11-28.xlsx"
RES_MD = BASE_DIR / "reports" / "BRK-A_Research_Document_2026-11-28.md"
VAL_MD = BASE_DIR / "reports" / "BRK-A_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "BRK-A_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
WARN_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xA6, 0x1C, 0x00)


def set_cell_shading(cell, fill_hex: str):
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
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rPr.append(sz)
    col = OxmlElement("w:color"); col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.append(col); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_field(run, instr_text: str):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {instr_text} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` markdown inline tokens cleanly with zero raw markers."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2]); r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1]); r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1]); r.bold = False
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_h1(doc, text: str, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text: str):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = DARK_RGB
    return p


def add_para(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, symbol="•", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.1
    sr = p.add_run(f"{symbol} ")
    sr.font.name = "Calibri"; sr.font.size = Pt(size); sr.font.bold = True; sr.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(caption)
    r_cap.font.name = "Calibri"; r_cap.font.size = Pt(9.5); r_cap.font.bold = True; r_cap.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    r_src = p_src.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"; r_src.font.size = Pt(8.0); r_src.font.italic = True; r_src.font.color.rgb = GREY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.2, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = MBLUE_HEX if is_hl else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_b; r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source_note}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(3)
    return tbl


def fmt_m(v):
    if v is None or isinstance(v, str):
        return "-" if v is None else v
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_px_a(v):
    if v is None or isinstance(v, str):
        return "-" if v is None else v
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_px_b(v):
    if v is None or isinstance(v, str):
        return "-" if v is None else v
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_pct(v, d=1):
    if v is None or isinstance(v, str):
        return "-" if v is None else v
    return f"{v*100:.{d}f}%"


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown file by '## ' headers into a dict of section title -> lines."""
    sections = {}
    curr = "_HEADER"
    sections[curr] = []
    for line in md_path.read_text(encoding="utf-8").splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_lines(doc, lines: list[str], skip_tables=False):
    """Render markdown lines cleanly into python-docx paragraphs, subheadings, bullets, and tables."""
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h2(doc, line[4:].strip())
        elif line.startswith("#### "):
            add_h3(doc, line[5:].strip())
        elif line.startswith("|") and not skip_tables:
            # Parse markdown table block
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                for tl in tbl_lines[2:]:
                    row_c = [c.strip().replace("**", "").replace("`", "") for c in tl.strip("|").split("|")]
                    if len(row_c) == len(hdrs):
                        body.append(row_c)
                if body:
                    add_styled_table(doc, hdrs, body, font_size=7.8)
            continue
        elif line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet(doc, txt, symbol="•", size=9.2)
        else:
            add_para(doc, line, space_after=4.0, size=9.3)
        i += 1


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

    res_secs = parse_md_sections(RES_MD)

    doc = docx.Document()
    # Page Setup: US Letter, 0.75" margins -> 7.0" usable width (charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("BERKSHIRE HATHAWAY INC. (NYSE: BRK-A / BRK-B)  |  INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = GREY_RGB

        # Footer with DRAFT notice + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(4)
    pPr = p_draft._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{WARN_HEX}"/>'))
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(9.0); rd.font.bold = True; rd.font.color.rgb = RED_RGB

    # Masthead Table (Left: Title/Ticker/Date, Right: Rating/Target Box)
    mt = doc.add_table(rows=1, cols=2)
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mt.rows[0].cells[0], mt.rows[0].cells[1]
    c_l.width = Inches(4.6); c_r.width = Inches(2.4)
    set_cell_shading(c_l, NAVY_HEX); set_cell_shading(c_r, MBLUE_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_r, top=80, bottom=80, left=80, right=80)

    pl1 = c_l.paragraphs[0]
    pl1.paragraph_format.space_after = Pt(2)
    r = pl1.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH"); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    pl2 = c_l.add_paragraph(); pl2.paragraph_format.space_after = Pt(2)
    r = pl2.add_run("Berkshire Hathaway Inc."); r.font.name = "Calibri"; r.font.size = Pt(18); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    pl3 = c_l.add_paragraph(); pl3.paragraph_format.space_after = Pt(2)
    r = pl3.add_run("NYSE: BRK-A / BRK-B  |  Diversified Insurance, Rail, Energy & Industrials"); r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
    pl4 = c_l.add_paragraph(); pl4.paragraph_format.space_after = Pt(0)
    r = pl4.add_run("Date: November 28, 2026  |  Prepared for: [ANALYST NAME — REVIEW REQUIRED]"); r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.italic = True; r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    tgt_a = ws_val["C34"].value
    tgt_b = ws_val["C35"].value
    cur_a = ws_val["E34"].value
    cur_b = ws_val["E35"].value
    ret_a = ws_val["G34"].value
    rating = ws_val["I34"].value

    pr1 = c_r.paragraphs[0]; pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr1.paragraph_format.space_after = Pt(2)
    r = pr1.add_run(f"RATING: {rating}"); r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    pr2 = c_r.add_paragraph(); pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr2.paragraph_format.space_after = Pt(1)
    r = pr2.add_run(f"12M Target: {fmt_px_a(tgt_a)} (BRK-A) | {fmt_px_b(tgt_b)} (BRK-B)"); r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.bold = True; r.font.color.rgb = DARK_RGB
    pr3 = c_r.add_paragraph(); pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr3.paragraph_format.space_after = Pt(1)
    r = pr3.add_run(f"Price (11/27/26): {fmt_px_a(cur_a)} / {fmt_px_b(cur_b)}"); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = DARK_RGB
    pr4 = c_r.add_paragraph(); pr4.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr4.paragraph_format.space_after = Pt(0)
    r = pr4.add_run(f"Implied 12M Return: {ret_a*100:+.1f}%  |  Mkt Cap: ${ws_wacc['C21'].value/1000:,.1f}B"); r.font.name = "Calibri"; r.font.size = Pt(8.3); r.font.bold = True; r.font.color.rgb = RED_RGB

    # Headline Subtitle
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(6); p_hook.paragraph_format.space_after = Pt(4)
    r_hk = p_hook.add_run("Fortress Balance Sheet & Proven Abel-Era Capital Deployment; Fully Valued at 1.63x Book — Initiate at HOLD")
    r_hk.font.name = "Calibri"; r_hk.font.size = Pt(11.0); r_hk.font.bold = True; r_hk.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        f"**Initiate at HOLD with {fmt_px_a(tgt_a)} BRK-A ({fmt_px_b(tgt_b)} BRK-B) 12M Target ({ret_a*100:+.1f}%):** Our multi-methodology valuation — blending Two-Column SOTP (40%: {fmt_px_a(ws_val['H22'].value)}), Operating DCF (30%: {fmt_px_a(ws_dcf['C46'].value)}), Forward P/B (20%: {fmt_px_a(ws_comps['H27'].value)} at 1.50x FY27E BVPS), and Operating P/E (10%: {fmt_px_a(ws_comps['H28'].value)}) — signals fair valuation after BRK-A rallied ~16% above CEO Greg Abel's Q3 2026 repurchase zone ($745K–$758K).",
        "**Greg Abel's Year One Proves Capital-Deployment Velocity:** Since succeeding Warren Buffett as CEO on Jan 1, 2026 (with Chuck Chang named CFO June 1 and Howard Buffett elected Chairman Sept 18), Berkshire closed **$16.2B** in all-cash industrial/housing acquisitions (**OxyChem** $9.4B; **Taylor Morrison** $6.8B), turned a net equity buyer ($41.8B bought vs. $30.6B sold in 9M'26, led by a **$36.4B Alphabet** stake and **Tokio Marine**), and repurchased **$14.4B** of stock in 9M'26 ($9.6B in Q3 alone).",
        "**Operating Earnings Momentum Offsets GEICO Normalization:** 9M 2026 Operating Earnings grew **+8.0% YoY to $37.03B** (LTM Q3'26: **$47.23B**; FY27E: **$49.32B**), powered by BNSF (+13.0% YoY; 64.9% OR), 100%-owned BHE (+10.0% YoY; +5.5% AI/data-center retail load growth), and MSR (+14.0% YoY), easily absorbing Q3'26 GEICO combined ratio normalization (91.4% vs. 84.3% YoY).",
        "**Unrivaled $732B Liquid Fortress Meets T-Bill Yield Headwind:** Q3 2026 net Cash & U.S. T-Bills ($356.9B consolidated), Equities ($335.5B), Equity-Method Stakes ($22.5B), and Fixed Maturities ($17.1B) backed by **$178.5B** negative-cost float provide unmatched downside resilience (Bear Target **$762K**, -12.7%), though each -100 bps drop in T-bill yields trims ~$3.5B pre-tax interest income. Accumulate below **$750K** (~1.30x–1.35x forward BVPS)."
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=8.8)

    # Compact Page 1 Figure 1 Stock Chart
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Berkshire Hathaway (BRK-A) 3-Year Price Performance & Q3 2026 Buyback Zone vs. S&P 500",
              "Yahoo Finance closes through Nov 27, 2026; Q3 2026 Form 10-Q; Analyst Model.", width_in=5.65)

    # Page 1 Summary Financial Table (FY24A - FY28E)
    p1_cols = [5, 6, 7, 8, 9, 10]  # FY24A, FY25A, LTM Q3'26A, FY26E, FY27E, FY28E
    p1_hdrs = ["Summary Metrics ($M, except per-share)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Consolidated Revenues ($M)"] + [fmt_m(ws_is.cell(12, c).value) for c in p1_cols],
        ["Berkshire Operating Earnings ($M)"] + [fmt_m(ws_is.cell(46, c).value) for c in p1_cols],
        ["GAAP Net Earnings Attributable ($M)"] + [fmt_m(ws_is.cell(40, c).value) for c in p1_cols],
        ["Operating EPS — Class A ($/sh)"] + [fmt_px_a(ws_is.cell(59, c).value) for c in p1_cols],
        ["Operating EPS — Class B ($/sh)"] + [fmt_px_b(ws_is.cell(60, c).value) for c in p1_cols],
        ["Book Value / Class A Share ($/sh)"] + [fmt_px_a(ws_bs.cell(59, c).value) for c in p1_cols],
        ["Insurance Float ($M)"] + [fmt_m(ws_bs.cell(55, c).value) for c in p1_cols],
        ["Implied P/B at Current ($872,790)"] + [f"{cur_a / ws_bs.cell(59, c).value:.2f}x" for c in p1_cols],
        ["Implied Operating P/E at Current"] + [f"{cur_a / ws_is.cell(59, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows=[1, 3, 5], highlight_rows=[1, 5], font_size=7.6,
                     source_note="FY2025 Form 10-K, Q3 2026 Form 10-Q, Analyst Model (FY2026E–FY2028E [ASSUMPTION]; FY27E+ GAAP assumes $0 equity MTM).")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "Table of Contents", page_break=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(10)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_para(doc, "Note: Table of Contents fields are populated automatically upon rendering in LibreOffice / Microsoft Word. All forward estimates are marked [ASSUMPTION] and staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY.", space_after=8, size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_h1(doc, "1. Investment Thesis & Key Risks", page_break=True)
    add_h2(doc, "1.1 Core Investment Thesis — Four Pillars of Compounding Power")
    add_para(doc, "Berkshire Hathaway Inc. occupies an unmatched position in global capital markets as a permanent-capital holding company uniting four wide-moat operating franchises with a USD 732.0 billion gross liquid investment fortress (USD 356.9B consolidated net cash and U.S. Treasury Bills, USD 335.5B marketable equities, USD 22.5B equity-method stakes, and USD 17.1B fixed maturities as of September 30, 2026). Our **HOLD** rating reflects high conviction in Berkshire's intrinsic durability paired with valuation discipline: at USD 872,790 per Class A share (1.63x Q3 2026 book value and 26.2x LTM Operating EPS), the market already prices in a seamless Greg Abel transition and sustained operating momentum.")
    add_bullet(doc, "**Pillar 1 — Validated Post-Buffett Transition & Capital Velocity:** Greg Abel's first nine months as CEO have decisively answered Wall Street's succession skepticism. Rather than hoarding cash passively, Abel executed USD 16.2B in low-goodwill industrial and homebuilding acquisitions (**OxyChem** at ~7–8x trough EBITDA; **Taylor Morrison** at a modest 24% premium), resumed **USD 14.4B** of 9M 2026 share buybacks (USD 9.6B in Q3 at ~USD 751K avg), and turned Berkshire back into a net public equity buyer (building a USD 36.4B stake in **Alphabet** and adding **Tokio Marine** in Japan).")
    add_bullet(doc, "**Pillar 2 — Perpetual Negative-Cost Insurance Float ($178.5B):** Berkshire's insurance operations (GEICO, BH Primary, BHRG) generated USD 7.26B in FY2025 after-tax underwriting earnings and USD 4.80B in 9M 2026, keeping the economic cost of Berkshire's USD 178.5B float below zero. Even as GEICO's combined ratio normalizes from FY2024's extraordinary 81.5% toward ~90%–92% on stepped-up growth marketing, Berkshire's 10-year average combined ratio (~93%) supports USD 5B–$6B/yr of normalized after-tax underwriting profit plus USD 11B–$13B/yr of investment income.")
    add_bullet(doc, "**Pillar 3 — Irreplaceable Regulated & Rail Infrastructure (BNSF & 100%-Owned BHE):** BNSF accelerated 9M 2026 net earnings +13.0% YoY to USD 4.66B as its operating ratio improved to 64.9% (Q3: 63.9%), with clear upside toward Union Pacific's ~60.5% benchmark under Abel's public operational accountability. Meanwhile, 100%-owned BHE grew 9M 2026 net earnings +10.0% YoY to USD 3.62B on **+5.5% YoY retail electric load growth** fueled by hyperscale AI data centers in Iowa and Nevada, complemented by federal wind Production Tax Credits.")
    add_bullet(doc, "**Pillar 4 — Fortress Downside Protection Meets Fair Valuation:** Our Bear Case (**USD 762,187**, -12.7%) sits directly atop Greg Abel's Q3 2026 repurchase floor (USD 745K–$758K), underscoring exceptional downside protection. However, with our Base 12-month target at **USD 861,000** (-1.4%) and Bull Case at **USD 960,708** (+10.1%), risk-reward at 1.63x book is balanced rather than asymmetric.")

    add_h2(doc, "1.2 Key Investment Risks (Summary across Four Categories)")
    if "9. RISK ASSESSMENT" in res_secs:
        render_md_lines(doc, res_secs["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    add_h1(doc, "2. Company 101 — Business Model, History, Management & Competitive Landscape", page_break=True)

    sec_order_t1 = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", None),
        ("2. COMPANY HISTORY", "2.2 Company History & 2026 Leadership Transition", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS, OPERATING PILLARS & INVESTMENT FORTRESS", "2.4 Operating Pillars & Investment Fortress", ("chart_04_cash_and_investment_portfolio.png", "Figure 4 — Berkshire's $732B Liquid Investment Fortress & Top Equity Holdings (Q3 2026)", "Q3 2026 Form 10-Q (Notes 3–5), Q3 2026 Form 13F-HR, Abel 2026 Letter.")),
        ("5. CUSTOMERS & GO-TO-MARKET ARCHITECTURE", "2.5 Customers & Go-to-Market Architecture", ("chart_07_insurance_float_and_underwriting.png", "Figure 7 — Perpetual Insurance Float Expansion & After-Tax Underwriting Profit", "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Model.")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview", ("chart_08_geico_combined_ratio_trend.png", "Figure 8 — GEICO Underwriting Turnaround & 2026 Growth-Spend Normalization", "FY2025 Form 10-K (p. K-35) & Q3 2026 Form 10-Q (p. 33).")),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape", None),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & Capital Deployment Runway", None),
    ]
    for raw_k, disp_h, chart_spec in sec_order_t1:
        add_h2(doc, disp_h)
        if raw_k in res_secs:
            render_md_lines(doc, res_secs[raw_k])
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2)
    # =========================================================================
    add_h1(doc, "3. Financial Analysis, 5-Year Projections & Scenario Analysis", page_break=True)

    add_h2(doc, "3.1 Historical Financial Performance & Operating vs. GAAP Separation")
    add_para(doc, "Evaluating Berkshire Hathaway requires strict separation between **GAAP Net Earnings**—which fluctuate by tens of billions of dollars annually under FASB ASU 2016-01 mark-to-market equity accounting (swinging from a USD (22.8)B loss in FY2022 to +USD 96.2B in FY2023, +USD 89.0B in FY2024, +USD 67.0B in FY2025, and +USD 77.1B in LTM Q3 2026)—and **Berkshire Operating Earnings**, which isolate recurring after-tax cash earnings across Insurance Underwriting, Investment Income, BNSF, BHE, MSR/Pilot, and Equity-Method/Other operations. From FY2022A through LTM Q3 2026A, Berkshire Operating Earnings compounded from **USD 30.85B to USD 47.23B (+53.1% cumulative)**, while Operating EPS per Class A equivalent share rose from **USD 21,004 to USD 32,921** (USD 14.00 to USD 21.95 per Class B share).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Revenues & YoY Growth Trajectory (FY2022A–FY2031E)",
              "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Consolidated Revenue Mix by Operating Pillar (FY2022A–FY2031E)",
              "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Revenue Model [ASSUMPTION].")

    # Revenue Model Table (FY23A, FY24A, FY25A, LTM Q3'26A, FY26E, FY27E, FY29E, FY31E)
    t_cols = [4, 5, 6, 7, 8, 9, 11, 13]
    t_hdrs = ["Revenue by Pillar ($M)"] + [ws_rev.cell(4, c).value for c in t_cols]
    rev_tbl_rows = [
        ["Insurance Premiums Earned"] + [fmt_m(ws_rev.cell(6, c).value) for c in t_cols],
        ["MSR, Pilot, OxyChem & TMHC Sales/Service"] + [fmt_m(ws_rev.cell(7, c).value) for c in t_cols],
        ["Leasing Revenues"] + [fmt_m(ws_rev.cell(8, c).value) for c in t_cols],
        ["Interest, Dividend & Other Investment Income"] + [fmt_m(ws_rev.cell(9, c).value) for c in t_cols],
        ["Railroad Transportation Revenues (BNSF)"] + [fmt_m(ws_rev.cell(13, c).value) for c in t_cols],
        ["Utilities, Energy & Service Revenues (BHE)"] + [fmt_m(ws_rev.cell(14, c).value + ws_rev.cell(15, c).value) for c in t_cols],
        ["TOTAL CONSOLIDATED REVENUES"] + [fmt_m(ws_rev.cell(18, c).value) for c in t_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_rev.cell(19, c).value) for c in t_cols],
        ["Memo: Non-Investment Operating Revenues"] + [fmt_m(ws_rev.cell(20, c).value) for c in t_cols],
    ]
    add_styled_table(doc, t_hdrs, rev_tbl_rows, bold_rows=[6, 8], highlight_rows=[6], font_size=7.4,
                     source_note="Revenue Model tab (BRK-A_Financial_Model_2026-11-28.xlsx); FY26E–FY31E [ASSUMPTION].")

    add_chart(doc, "chart_05_operating_vs_gaap_earnings.png",
              "Figure 5 — Berkshire Operating Earnings vs. Volatile GAAP Net Earnings (FY2022A–FY2031E)",
              "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Income Statement Model [ASSUMPTION].")
    add_chart(doc, "chart_06_operating_earnings_by_pillar.png",
              "Figure 6 — Operating Earnings Breakdown by Business Pillar (FY2022A–FY2031E)",
              "Income Statement tab (BRK-A_Financial_Model_2026-11-28.xlsx); FY26E–FY31E [ASSUMPTION].")

    add_h2(doc, "3.2 Pillar-Level Projection Assumptions (FY2026E–FY2031E Base Case [ASSUMPTION])")
    add_para(doc, "Our 5-year Base Case forecast (`FY2027E–FY2031E`, anchored on FY2026E full-year run-rates incorporating 9M 2026 actuals, Jan 2026 OxyChem consolidation, and July 24, 2026 Taylor Morrison consolidation) projects **Consolidated Revenues rising from USD 405.9B (FY26E) to USD 512.4B (FY31E; +4.8% CAGR)** and **Operating Earnings compounding from USD 47.68B to USD 60.86B (+5.0% CAGR)**, while ongoing USD 15.0B/year share buybacks lift **Operating EPS per Class A share at a +6.2% CAGR (USD 33,417 to USD 45,091)** and **Book Value per Class A share at a +5.8% CAGR (USD 543,873 to USD 721,756)**.")
    add_bullet(doc, "**Insurance Operations:** Earned premiums grow +4.8%/yr Base (+3.0% Bear / +6.2% Bull). Pre-tax underwriting margin normalizes from 9M'26's 9.2% to a cycle-average **7.0%** (93.0% combined ratio, aligning with Greg Abel's cited 10-year average at the May 2026 Annual Meeting). Blended cash/T-bill yield moderates to **3.70%** Base (3.00% Bear / 4.30% Bull), while equity dividend yield averages 1.90%.")
    add_bullet(doc, "**BNSF Railway:** Freight revenues grow +4.5%/yr Base (+2.5% Bear / +6.0% Bull), driven by West Coast intermodal and agricultural exports offsetting secular coal declines. Operating ratio improves 50 bps/year from 65.0% (FY26E) to **62.5%** by FY2031E (still ~200 bps conservative relative to Union Pacific's ~60.5%), lifting BNSF net earnings from USD 6.02B (FY26E) to USD 8.33B (FY31E).")
    add_bullet(doc, "**Berkshire Hathaway Energy (BHE — 100% Owned):** Energy revenues grow +5.5%/yr Base (+3.5% Bear / +7.0% Bull), net of an estimated USD 600M partial-year FY27E adjustment for PacifiCorp's USD 1.9B Washington utility sale to PGE (expected H1 2027). Regulated grid/renewables CapEx (~USD 11B/yr) and federal wind Production Tax Credits sustain BHE net earnings expansion from USD 4.75B (FY26E) to USD 6.31B (FY31E).")
    add_bullet(doc, "**Manufacturing, Service & Retailing (`MSR` + Pilot + OxyChem + Taylor Morrison):** FY2027E captures a ~USD 4.2B full-year revenue wrap from Taylor Morrison plus +4.6%/yr Base organic growth thereafter, with cost of sales improving to 80.2% as higher-margin industrial manufacturing (PCC, OxyChem, Marmon, Lubrizol) expands mix relative to low-margin Pilot and McLane distribution.")

    add_chart(doc, "chart_09_bnsf_revenue_and_operating_ratio.png",
              "Figure 9 — BNSF Railway Revenue & Operating Ratio Convergence vs. Union Pacific Bar",
              "FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_10_bhe_earnings_and_capex.png",
              "Figure 10 — BHE Core Energy Earnings Recovery & FY2025 Consolidated CapEx by Segment",
              "FY2025 Form 10-K (p. K-43, Note 26) & Q3 2026 Form 10-Q (p. 40).")

    # Full Income Statement & Operating Earnings Summary Table
    is_hdrs = ["Income Statement & Operating Earnings ($M)"] + [ws_is.cell(4, c).value for c in t_cols]
    is_rows = [
        ["Total Consolidated Revenues"] + [fmt_m(ws_is.cell(12, c).value) for c in t_cols],
        ["Total Operating Costs & Expenses (Ex-Interest)"] + [fmt_m(ws_is.cell(23, c).value) for c in t_cols],
        ["Operating Income (EBIT, Incl. Investment Income)"] + [fmt_m(ws_is.cell(25, c).value) for c in t_cols],
        ["  Memo: Operating Business EBIT (Ex-Inv Income)"] + [fmt_m(ws_is.cell(26, c).value) for c in t_cols],
        ["Total Interest Expense (Ins/Other + RUE)"] + [fmt_m(ws_is.cell(30, c).value) for c in t_cols],
        ["Investment Gains (Losses) [ASU 2016-01; $0 FY27E+]"] + [fmt_m(ws_is.cell(33, c).value) for c in t_cols],
        ["Equity Method Earnings (Losses) [FY25 OTTI]"] + [fmt_m(ws_is.cell(34, c).value) for c in t_cols],
        ["Income Tax Expense (Benefit)"] + [fmt_m(ws_is.cell(36, c).value) for c in t_cols],
        ["GAAP Net Earnings Attributable to BRK"] + [fmt_m(ws_is.cell(40, c).value) for c in t_cols],
        ["BERKSHIRE OPERATING EARNINGS (AFTER-TAX)"] + [fmt_m(ws_is.cell(46, c).value) for c in t_cols],
        ["  Insurance — Underwriting"] + [fmt_m(ws_is.cell(49, c).value) for c in t_cols],
        ["  Insurance — Investment Income"] + [fmt_m(ws_is.cell(50, c).value) for c in t_cols],
        ["  BNSF Railway"] + [fmt_m(ws_is.cell(51, c).value) for c in t_cols],
        ["  Berkshire Hathaway Energy (BHE)"] + [fmt_m(ws_is.cell(52, c).value) for c in t_cols],
        ["  Manufacturing, Service & Retailing (incl. Pilot)"] + [fmt_m(ws_is.cell(53, c).value) for c in t_cols],
        ["  Corporate, Equity Method & Other"] + [fmt_m(ws_is.cell(54, c).value) for c in t_cols],
        ["Operating EPS — Class A Equivalent ($/sh)"] + [fmt_px_a(ws_is.cell(59, c).value) for c in t_cols],
        ["Operating EPS — Class B Equivalent ($/sh)"] + [fmt_px_b(ws_is.cell(60, c).value) for c in t_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, bold_rows=[0, 2, 8, 9, 16, 17], highlight_rows=[9, 16], font_size=7.2,
                     source_note="Income Statement tab (BRK-A_Financial_Model_2026-11-28.xlsx); FY26E–FY31E [ASSUMPTION].")

    add_h2(doc, "3.3 Cash Flow Generation, Balance Sheet Fortress & Capital Deployment")
    add_para(doc, "Berkshire's consolidated cash generation remains formidable: Operating Cash Flow totaled USD 45.97B in FY2025A and is projected to climb from USD 54.5B in FY2027E to USD 66.8B by FY2031E. Even after funding **USD 23.4B–$27.9B/year** of heavy infrastructure CapEx (led by BHE grid/renewables and BNSF track/locomotives), **USD 3.0B/year** of routine bolt-on acquisitions, **USD 4.0B/year** of net equity purchases, and **USD 15.0B/year** of Base Case share repurchases, Berkshire's consolidated Net Cash & U.S. Treasury Bills expand organically from USD 356.9B (Q3 2026A) past USD 500B by FY2031E—underscoring enormous dry powder for opportunistic mega-acquisitions or accelerated buybacks during market drawdowns. Crucially, USD 85.0B of Berkshire's USD 130.8B gross debt sits inside BNSF (USD 23.5B) and BHE (USD 61.5B) with **zero parent-company guarantee**, leaving parent Berkshire senior debt at just USD 20.4B against USD 352.3B of net Insurance & Other cash and T-bills.")

    add_chart(doc, "chart_11_bvps_and_roe_compounding.png",
              "Figure 11 — Book Value per Class A Share Compounding & Buyback Share Shrinkage",
              "Balance Sheet & Income Statement tabs (BRK-A_Financial_Model_2026-11-28.xlsx); FY26E–FY31E [ASSUMPTION].")
    add_chart(doc, "chart_12_cash_flow_and_capital_deployment.png",
              "Figure 12 — Cash Flow Generation & Capital Deployment Priorities (FY2022A–FY2031E)",
              "Cash Flow Statement tab (BRK-A_Financial_Model_2026-11-28.xlsx); FY26E–FY31E [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_structure_recourse_vs_nonrecourse.png",
              "Figure 13 — Fortress Liquidity ($356.9B) vs. Ring-Fenced Subsidiary Debt ($130.8B Total)",
              "Q3 2026 Form 10-Q (Balance Sheet & Note 16; Parent does not guarantee BNSF or BHE debt).")

    # Balance Sheet & Cash Flow Highlights Table
    bs_hdrs = ["Balance Sheet & Cash Flow Highlights ($M)"] + [ws_bs.cell(4, c).value for c in t_cols]
    bs_rows = [
        ["Net Cash & U.S. Treasury Bills (Ins & Other)"] + [fmt_m(ws_bs.cell(57, c).value) for c in t_cols],
        ["Marketable Equity Securities (Fair Value)"] + [fmt_m(ws_bs.cell(10, c).value) for c in t_cols],
        ["Total Consolidated Assets"] + [fmt_m(ws_bs.cell(28, c).value) for c in t_cols],
        ["Insurance Float (Memo)"] + [fmt_m(ws_bs.cell(55, c).value) for c in t_cols],
        ["Consolidated Gross Debt (Recourse + Non-Recourse)"] + [fmt_m(ws_bs.cell(58, c).value) for c in t_cols],
        ["Berkshire Shareholders' Equity"] + [fmt_m(ws_bs.cell(51, c).value) for c in t_cols],
        ["Book Value / Class A Share ($/sh)"] + [fmt_px_a(ws_bs.cell(59, c).value) for c in t_cols],
        ["Book Value / Class B Share ($/sh)"] + [fmt_px_b(ws_bs.cell(60, c).value) for c in t_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(10, c).value) for c in t_cols],
        ["Capital Expenditures"] + [fmt_m(-ws_cf.cell(13, c).value) for c in t_cols],
        ["Share Repurchases (Treasury Stock)"] + [fmt_m(ws_cf.cell(22, c).value) for c in t_cols],
        ["Operating + Float-Return UFCF (DCF Basis)"] + [fmt_m(ws_cf.cell(30, c).value) for c in t_cols],
        ["Balance Sheet Check (Assets - Liab - Eq)"] + [f"{ws_bs.cell(61, c).value:.2f}" for c in t_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, bold_rows=[2, 5, 6, 11, 12], highlight_rows=[6, 12], font_size=7.2,
                     source_note="Balance Sheet & Cash Flow Statement tabs (BRK-A_Financial_Model_2026-11-28.xlsx); Check = 0.00 every period.")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Framework")
    scen_hdrs = ["Key Scenario Driver [ASSUMPTION]", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Rationale"]
    scen_tbl = []
    for r in [9, 10, 11, 13, 14, 15, 17, 20, 22, 23, 24]:
        lbl = ws_scen.cell(r, 2).value
        unit = ws_scen.cell(r, 7).value
        def _fv(val):
            if r == 22: return f"${val:,.0f}M"
            if r == 24: return f"{val:.1f}x"
            return f"{val*100:.2f}%" if r == 23 else f"{val*100:.1f}%"
        scen_tbl.append([lbl, _fv(ws_scen.cell(r, 3).value), _fv(ws_scen.cell(r, 4).value), _fv(ws_scen.cell(r, 5).value), ws_scen.cell(r, 8).value])
    add_styled_table(doc, scen_hdrs, scen_tbl, col_widths=[2.25, 0.85, 0.85, 0.85, 2.20], font_size=7.6,
                     source_note="Scenarios tab (BRK-A_Financial_Model_2026-11-28.xlsx); single workbook Case selector.")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 — SOTP, DCF, COMPS, FOOTBALL FIELD)
    # =========================================================================
    add_h1(doc, "4. Valuation Analysis & 12-Month Price Target", page_break=True)

    add_h2(doc, "4.1 Multi-Methodology Reconciliation — Tight Convergence Around $861,000 ($574.00 BRK-B)")
    add_para(doc, "To value Berkshire Hathaway with institutional rigor and zero double-counting, we triangulate four primary standalone methodologies plus an independent Exit-Multiple DCF cross-check. All five methods converge within a tight ~3.6% band (**USD 841K to USD 871K per Class A share**), anchoring our blended 12-month target price of **USD 861,000 per Class A share (USD 574.00 per Class B share)** and **HOLD** rating (-1.4% implied return vs. November 27, 2026 close of USD 872,790 / USD 580.79).")

    v_hdrs = ["Valuation Methodology", "Weight", "Low BRK-A", "Base BRK-A", "High BRK-A", "Base BRK-B", "Weighted Base"]
    v_rows = []
    for r in range(27, 33):
        v_rows.append([
            ws_val.cell(r, 2).value,
            fmt_pct(ws_val.cell(r, 6).value, 0),
            fmt_px_a(ws_val.cell(r, 3).value),
            fmt_px_a(ws_val.cell(r, 4).value),
            fmt_px_a(ws_val.cell(r, 5).value),
            fmt_px_b(ws_val.cell(r, 8).value),
            fmt_px_a(ws_val.cell(r, 7).value),
        ])
    add_styled_table(doc, v_hdrs, v_rows, bold_rows=[5], highlight_rows=[5], font_size=7.8,
                     source_note="Valuation Summary tab (BRK-A_Financial_Model_2026-11-28.xlsx); Rounded 12M Target = $861,000 ($574.00 BRK-B).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 18 — Berkshire Hathaway (BRK-A) Valuation Football Field",
              "Valuation Summary tab (BRK-A_Financial_Model_2026-11-28.xlsx); Yahoo Finance Nov 27, 2026.")

    add_h2(doc, "4.2 Two-Column Sum-of-the-Parts (SOTP) Valuation (40% Weight — Base: $857,033 / $571.36)")
    add_para(doc, "Column 1 isolates Berkshire's net shareholder-owned cash and investment portfolio (USD 356.9B net cash/T-bills, USD 17.1B fixed maturities, USD 335.5B marketable equities, and USD 22.5B equity-method stakes at fair/carrying value, net of 75% PV-weighted statutory deferred taxes on USD 227.1B unrealized gains, 100% of Berkshire's USD 178.5B insurance float liability, USD 20.4B parent senior debt, and USD 2.3B NCI), yielding **USD 495.1B (USD 349,556 per Class A share)**. Column 2 values each operating franchise on FY2027E peer-benchmarked P/E multiples — Insurance Operations (UW + after-tax float yield at 14.5x = USD 153.4B), BNSF (20.5x = USD 132.0B), BHE (18.0x = USD 89.1B), and MSR/Pilot/OxyChem/TMHC (18.0x = USD 354.2B), net of Corporate Overhead (-USD 10.0B) — totaling **USD 718.8B (USD 507,477 per Class A share)**. Combined SOTP reaches **USD 1,213.9B**, or **USD 857,033 per Class A share (USD 571.36 per Class B)**.")

    add_chart(doc, "chart_15_sotp_two_column_waterfall.png",
              "Figure 15 — Two-Column Sum-of-the-Parts (SOTP) Intrinsic Value Build ($K / BRK-A)",
              "Valuation Summary tab (Q3 2026 BS Column 1 + FY2027E Pillar Earnings Column 2 [ASSUMPTION]).")

    sotp_hdrs = ["Two-Column SOTP Component", "Metric ($M)", "Low Mult", "Base Mult", "High Mult", "Base Value ($M)", "Per Class A ($)"]
    sotp_rows = []
    shs_a = ws_wacc["C20"].value
    for r in [6, 7, 8, 9, 10, 11, 12, 13, 15, 16, 17, 18, 19, 20, 21]:
        is_sub = r in (13, 20, 21)
        m_val = "" if is_sub else fmt_m(ws_val.cell(r, 3).value)
        ml = "" if is_sub else f"{ws_val.cell(r, 4).value:.2f}x" if r < 14 else f"{ws_val.cell(r, 4).value:.1f}x"
        mb = "" if is_sub else f"{ws_val.cell(r, 5).value:.2f}x" if r < 14 else f"{ws_val.cell(r, 5).value:.1f}x"
        mh = "" if is_sub else f"{ws_val.cell(r, 6).value:.2f}x" if r < 14 else f"{ws_val.cell(r, 6).value:.1f}x"
        bv = ws_val.cell(r, 8).value
        sotp_rows.append([ws_val.cell(r, 2).value, m_val, ml, mb, mh, fmt_m(bv), fmt_px_a(bv / shs_a)])
    add_styled_table(doc, sotp_hdrs, sotp_rows, bold_rows=[7, 13, 14], highlight_rows=[14], font_size=7.4,
                     source_note="Valuation Summary tab (BRK-A_Financial_Model_2026-11-28.xlsx); 1.4163M equivalent Class A shares (Oct 28, 2026).")

    add_h2(doc, "4.3 Operating Business DCF & WACC Build (30% Weight — Base: $871,377 / $580.92)")
    add_para(doc, f"Our gross-capitalization (`E + D + P`) WACC stands at **{fmt_pct(ws_wacc['C30'].value, 2)}**, combining a **{fmt_pct(ws_wacc['C10'].value, 2)}** Cost of Equity (4.94% 10Y Treasury `^TNX` + 0.713 Blume-adjusted beta × 4.50% ERP) weighted at 90.43% (`E = $1,236.2B`) with a **3.79%** after-tax Cost of Debt (4.80% pre-tax × [1 - 21%]) weighted at 9.57% (`D = $130.8B`; Preferred `P = $0`). Discounting 5-year explicit Operating + Float-Return UFCFs (`FY2027E–FY2031E`: USD 37.3B growing to USD 44.4B) via mid-year convention (`t - 0.5`) yields **USD 169.2B** PV of explicit cash flows, plus **USD 692.2B** mid-year PV of Perpetuity Terminal Value (`g = 3.00%`, implying **13.5x FY31E Operating EBITDA**), for an Operating Enterprise Value of **USD 861.3B**. As transparently disclosed in our `validate_dcf.py` audit, PV of TV comprises 80.4% of Operating EV due to heavy BHE/BNSF CapEx during the explicit window; our independent end-of-year Exit-Multiple DCF (`13.5x` EBITDA, discounted strictly at `(1+WACC)^5`) independently confirms **USD 837.7B EV / USD 854,663 per Class A share**. Adding our complete Q3 2026 Non-Operating Bridge (`+$372.8B` net after deducting 100% of Float, full 21% Investment DTL, Gross Debt, and NCI) delivers **USD 1,234.2B Implied Equity Value**, or **USD 871,377 per Class A share (USD 580.92 per Class B)**.")

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 17 — Operating DCF Enterprise-to-Equity Value Bridge (Zero Double-Counting)",
              "DCF & Balance Sheet tabs (BRK-A_Financial_Model_2026-11-28.xlsx).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 — DCF 5×5 Sensitivity Matrix: Implied BRK-A Price ($K / Share)",
              "DCF tab inline 5×5 live SUMPRODUCT sensitivity (Base WACC 7.73%, Base g 3.00% -> $871.4K).", width_in=5.55)

    # 5x5 Sensitivity Table in DOCX
    s_hdrs = ["WACC \\ Terminal g"] + [fmt_pct(ws_dcf.cell(51, c).value, 2) for c in range(3, 8)]
    s_rows = []
    for r in range(52, 57):
        s_rows.append([fmt_pct(ws_dcf.cell(r, 2).value, 2)] + [fmt_px_a(ws_dcf.cell(r, c).value) for c in range(3, 8)])
    add_styled_table(doc, s_hdrs, s_rows, bold_rows=[2], highlight_rows=[2], font_size=8.0,
                     source_note="DCF tab rows 51–56 (live SUMPRODUCT 5×5 sensitivity; center cell $871,377 matches Base DCF exactly).")

    add_h2(doc, "4.4 Comparable Companies, Forward P/B (20% Wt) & Operating P/E (10% Wt)")
    add_para(doc, "Across our 10-peer cross-sector group (`PGR`, `CB`, `TRV`, `ALL`, `MKL`, `AIG`, `UNP`, `CSX`, `NEE`, `BN`), median Price/Book stands at **2.56x** (Insurance/Conglomerate sub-group median: **2.11x**) and median Forward P/E stands at **14.0x** (Class I Rail peers `UNP`/`CSX`: **20.7x–21.9x**; Regulated Utility `NEE`: **19.4x**). Applying **1.50x** (range 1.35x–1.65x) to FY2027E BVPS (USD 574,697) yields **USD 862,045 per Class A share** (`BRK-B`: USD 574.70), while applying **24.0x** (range 21.0x–26.5x) to FY2027E Operating EPS (USD 35,038) yields **USD 840,920 per Class A share** (`BRK-B`: USD 560.61).")

    add_chart(doc, "chart_14_peer_valuation_pb_vs_roe.png",
              "Figure 14 — Cross-Sector Peer Positioning: Price/Book vs. Forward P/E",
              "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab.")

    # Comparable Companies Table (All 10 peers + Max/75th/Median/25th/Min + Subject)
    c_hdrs = ["Company", "Ticker", "Pillar", "Mkt Cap ($B)", "Price/Book", "Fwd P/E", "Trailing P/E", "ROE", "Beta"]
    c_rows = []
    for r in list(range(5, 15)) + [16, 17, 18, 19, 20, 21, 23]:
        def _fc(val, kind):
            if val is None or isinstance(val, str): return "-" if val is None else val
            if kind == "b": return f"${val:,.1f}B"
            if kind == "m2": return f"{val:.2f}x"
            if kind == "m1": return f"{val:.1f}x"
            if kind == "p": return f"{val*100:.1f}%"
            return f"{val:.2f}"
        c_rows.append([
            ws_comps.cell(r, 2).value,
            ws_comps.cell(r, 3).value or "",
            ws_comps.cell(r, 4).value or "",
            _fc(ws_comps.cell(r, 6).value, "b"),
            _fc(ws_comps.cell(r, 8).value, "m2"),
            _fc(ws_comps.cell(r, 9).value, "m1"),
            _fc(ws_comps.cell(r, 10).value, "m1"),
            _fc(ws_comps.cell(r, 11).value, "p"),
            _fc(ws_comps.cell(r, 12).value, "f"),
        ])
    add_styled_table(doc, c_hdrs, c_rows, bold_rows=[12, 15, 16], highlight_rows=[12, 16], font_size=7.3,
                     source_note="Comparable Companies tab (Yahoo Finance closes as of Nov 27, 2026; BRK-A shown on FY27E Operating P/E & Q3'26 BVPS).")

    add_h2(doc, "4.5 Probability-Weighted Scenario Cross-Check & Catalysts")
    pw_hdrs = ["Scenario", "Probability", "Implied BRK-A", "Implied BRK-B", "vs. Current", "Weighted BRK-A", "Core Drivers"]
    pw_rows = []
    for r in range(40, 44):
        pw_rows.append([
            ws_val.cell(r, 2).value,
            fmt_pct(ws_val.cell(r, 3).value, 0),
            fmt_px_a(ws_val.cell(r, 4).value),
            fmt_px_b(ws_val.cell(r, 5).value),
            f"{ws_val.cell(r, 6).value*100:+.1f}%",
            fmt_px_a(ws_val.cell(r, 7).value),
            ws_val.cell(r, 8).value or "Probability-Weighted Expected Value"
        ])
    add_styled_table(doc, pw_hdrs, pw_rows, bold_rows=[1, 3], highlight_rows=[3], font_size=7.6,
                     source_note="Valuation Summary tab rows 40–43 (BRK-A_Financial_Model_2026-11-28.xlsx).")

    # =========================================================================
    # APPENDICES (A: MODEL AUDIT, B: DATA SOURCES WITH HYPERLINKS, C: DISCLOSURES)
    # =========================================================================
    add_h1(doc, "Appendix A — Financial Model QA Audit & Verification Summary", page_break=True)
    qa_rows = [
        ["Workbook File", "research/companies/BRK-A/models/BRK-A_Financial_Model_2026-11-28.xlsx"],
        ["Tab Architecture (9 Tabs)", "Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios, WACC, DCF, Comparable Companies, Valuation Summary"],
        ["LibreOffice Formula Audit (recalc_xlsx.py)", "PASS (exit 0) — 1,522 live formulas, 0 errors, 0 uncached formulas, 0 What-If data tables"],
        ["DCF Validator Gate (validate_dcf.py)", "PASS (exit 0) — 0 errors, 1 diagnostic disclosure warning (TV = 80.4% of EV, cross-checked via 13.5x Exit Multiple & SOTP)"],
        ["Balance Sheet Integrity Check", "0.00 difference across all 11 historical & projected periods (FY2022A–FY2031E)"],
        ["DCF Sensitivity Center Cell Audit", "Center cell (DCF!E54 = $871,377) matches Base Perpetuity DCF (DCF!C46 = $871,377) identically (Diff = $0.00)"],
    ]
    add_styled_table(doc, ["QA Audit Gate / Integrity Control", "Verified Result"], qa_rows, col_widths=[2.4, 4.6], font_size=8.2)

    add_h1(doc, "Appendix B — Primary Data Sources & References")
    sources_list = [
        ("Berkshire Hathaway Inc. FY2025 Form 10-K (filed March 2, 2026; Accession 0001193125-26-083899)", "https://www.sec.gov/Archives/edgar/data/1067983/000119312526083899/brka-20251231.htm"),
        ("Berkshire Hathaway Inc. Q3 2026 Form 10-Q (filed November 9, 2026; Accession 0001193125-26-452412)", "https://www.sec.gov/Archives/edgar/data/1067983/000119312526452412/brka-20260930.htm"),
        ("Berkshire Hathaway Inc. 2026 Proxy Statement Form DEF 14A (filed March 13, 2026; Accession 0001193125-26-106253)", "https://www.sec.gov/Archives/edgar/data/1067983/000119312526106253/d882687ddef14a.htm"),
        ("Berkshire Hathaway Inc. Q3 2026 Form 13F-HR (filed November 16, 2026; Accession 0001193125-26-463399)", "https://www.sec.gov/Archives/edgar/data/1067983/000119312526463399/"),
        ("Berkshire Hathaway Inc. FY2023 Form 10-K (filed February 26, 2024; Accession 0000950170-24-019719)", "https://www.sec.gov/Archives/edgar/data/1067983/000095017024019719/brka-20231231.htm"),
        ("Berkshire Hathaway Inc. 2025 Annual Report & Greg Abel Inaugural Letter (February 28, 2026)", "https://www.berkshirehathaway.com/2025ar/2025ar.pdf"),
        ("Berkshire Hathaway Inc. Press Release: Howard G. Buffett Elected Chairman (September 18, 2026)", "https://www.berkshirehathaway.com/news/sep1826.pdf"),
        ("Berkshire Hathaway Inc. Q3 2026 Earnings Release (November 7, 2026)", "https://www.berkshirehathaway.com/news/nov0726.pdf"),
        ("SEC EDGAR Company Submissions & XBRL Facts — Berkshire Hathaway Inc. (CIK 0001067983)", "https://www.sec.gov/edgar/browse/?CIK=0001067983"),
    ]
    for title, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2); p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(8.8); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)
    add_para(doc, "• Market & Peer Pricing Data: Yahoo Finance (`yfinance`) closing share prices, betas, market capitalizations, P/B, and forward P/E multiples for BRK-A, BRK-B, ^GSPC, ^TNX, PGR, CB, TRV, ALL, MKL, AIG, UNP, CSX, NEE, and BN as of November 27, 2026.", space_after=6, size=8.6)

    add_h1(doc, "Appendix C — Disclosures & Important Disclaimers (MANDATORY)")
    add_para(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This equity research initiation report is an internal draft staged exclusively for review, verification, and editing by a qualified human equity research analyst. It is **NOT** approved for external publication, client distribution, or trade execution.")
    add_para(doc, "**NOT INVESTMENT ADVICE OR SOLICITATION:** Nothing in this document constitutes personalized investment advice, a recommendation to buy, hold, or sell any security, or an offer or solicitation to purchase or sell Berkshire Hathaway Inc. Class A (`BRK-A`), Class B (`BRK-B`), or any peer securities. All investors must perform independent due diligence and consult licensed financial advisors before making investment decisions.")
    add_para(doc, "**METHODOLOGY, ASSUMPTIONS & NON-GAAP DISCLOSURES:** All historical financial figures are sourced directly from Berkshire Hathaway Inc. SEC filings (`Forms 10-K, 10-Q, DEF 14A, 8-K, and 13F-HR`) through November 19, 2026, and market data through November 27, 2026. All forward financial projections (`FY2026E–FY2031E`), sector TAM estimates, peer multiples, WACC inputs, and SOTP assumptions are explicit analyst estimates tagged `[ASSUMPTION]` and involve substantial uncertainty. GAAP Net Earnings (which incorporate mark-to-market unrealized equity gains and losses under FASB ASU 2016-01) and Non-GAAP Berkshire Operating Earnings are separated explicitly throughout this report and its accompanying Excel model.")
    add_para(doc, "**ANALYST REVIEW & SIGN-OFF BLOCK:**")
    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory / Compliance Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date", "November 28, 2026"],
        ["Distribution Status", "INTERNAL DRAFT ONLY — DO NOT DISTRIBUTE EXTERNALLY"],
    ]
    add_styled_table(doc, ["Review Control", "Status"], sign_rows, col_widths=[2.5, 4.5], font_size=8.5)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:,.1f} KB)")


if __name__ == "__main__":
    main()
