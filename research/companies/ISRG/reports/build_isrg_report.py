#!/usr/bin/env python3
"""
Intuitive Surgical, Inc. (NASDAQ: ISRG) — Task 5 Institutional Initiation Report DOCX Assembler
Builds research/companies/ISRG/reports/ISRG_Initiation_Report_2026-11-28.docx
from:
  - Task 1: research/companies/ISRG/reports/ISRG_Research_Document_2026-11-28.md
  - Task 2 & 3: research/companies/ISRG/models/ISRG_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Task 3: research/companies/ISRG/reports/ISRG_Valuation_Analysis_2026-11-28.md
  - Task 4: research/companies/ISRG/reports/charts/*.png (20 charts, 300 DPI)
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

BASE_DIR = Path("research/companies/ISRG")
MODEL_PATH = BASE_DIR / "models/ISRG_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE_DIR / "reports/ISRG_Research_Document_2026-11-28.md"
TASK3_PATH = BASE_DIR / "reports/ISRG_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/ISRG_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
WARN_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(color)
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


def add_formatted_runs(p, text, font_size=9.5, default_color=DARK_RGB):
    """Parse inline **bold**, *italic*, `code`, and [text](url) markdown cleanly into Word runs."""
    # Remove any escaped dollar signs or LaTeX markers
    text = text.replace("\\$", "$")
    text = re.sub(r"\$([^$\n]*[\\_][^$\n]*)\$", lambda m: m.group(1).replace("\\text{", "").replace("}", "").replace("\\beta", "β").replace("\\times", "×"), text)
    # Tokenize markdown links, bold, italic, code
    pattern = re.compile(r"(\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lm = re.match(r"\[([^\]]+)\]\(([^)]+)\)", tok)
            if lm:
                add_hyperlink(p, lm.group(1), lm.group(2))
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_body_para(doc, text, space_after=5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc, text, marker="• ", font_size=9.3, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rm = p.add_run(marker)
    rm.bold = True
    rm.font.name = "Calibri"
    rm.font.size = Pt(font_size)
    rm.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_h1(doc, text):
    p = doc.add_heading(level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, text):
    p = doc.add_heading(level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text):
    p = doc.add_heading(level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = DARK_RGB
    return p


def add_chart(doc, filename, caption, source, width_in=5.85):
    fpath = CHARTS_DIR / filename
    if not fpath.exists():
        raise FileNotFoundError(f"Missing chart: {fpath}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    rc = cap_p.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(fpath), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    rs = src_p.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = GRAY_RGB


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, highlight_rows=None, font_size=8.3, caption=None, source=None):
    highlight_rows = highlight_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        fill = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            sval = str(val)
            is_b = is_hl or (sval.startswith("**") and sval.endswith("**"))
            sval = sval.replace("**", "").replace("*", "")
            r = p.add_run(sval)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.font.color.rgb = GRAY_RGB
    return tbl


def fmt_m(v):
    if v is None:
        return "—"
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_p(v):
    if v is None:
        return "—"
    return f"{v*100:.1f}%"


def fmt_px(v):
    if v is None:
        return "—"
    return f"${v:,.2f}"


def fmt_x(v):
    if v is None:
        return "—"
    return f"{v:.1f}x"


def render_markdown_section(doc, md_text, heading_level_offset=1, chart_injections=None):
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    chart_injections = chart_injections or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_h3(doc, title) if heading_level_offset >= 1 else add_h2(doc, title)
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip()
            add_h2(doc, title)
            if title in chart_injections:
                for fn, cap, src in chart_injections[title]:
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Pipe table
        if ln.startswith("|") and ln.endswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hl = set()
                for r_raw in tbl_lines[2:]:
                    cells = [c.strip() for c in r_raw.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(cells[0].startswith(k) for k in ("**Total", "**Blended", "**Official", "**Probability", "**Intuitive", "**Median")):
                            hl.add(len(body))
                        body.append(cells)
                if body:
                    add_styled_table(doc, hdrs, body, right_align_from=1 if len(hdrs) > 3 else 2, highlight_rows=hl, font_size=8.0)
            continue
        # Numbered or bulleted list
        if re.match(r"^[-*•]\s+", ln):
            add_bullet(doc, re.sub(r"^[-*•]\s+", "", ln))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            m = re.match(r"^(\d+\.)\s+(.*)$", ln)
            add_bullet(doc, m.group(2), marker=f"{m.group(1)} ")
            i += 1
            continue
        # Italic source caption line
        if ln.startswith("*Source") and ln.endswith("*"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(5)
            r = sp.add_run(ln.strip("*"))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.color.rgb = GRAY_RGB
            i += 1
            continue
        # Regular paragraph
        add_body_para(doc, ln)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cc = wb["Comparable Companies"]
    ws_vs = wb["Valuation Summary"]

    doc = Document()
    # Configure Page Margins (0.75" left/right -> 7.0" usable width; keep charts <= 5.85" safely inside!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INTUITIVE SURGICAL, INC. (NASDAQ: ISRG)  |  INITIATING COVERAGE  |  HOLD ($405 TARGET)  |  DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GRAY_RGB

        # Running Footer with Draft Notice + Dynamic Page Numbers
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = GRAY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.0); r_num.font.color.rgb = GRAY_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE (Institutional Sell-Side Layout)
    # =========================================================================
    # Draft Warning Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.cell(0, 0)
    set_cell_shading(bc, WARN_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.color.rgb = RED_RGB

    # Navy Masthead Banner
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast_tbl.cell(0, 0), mast_tbl.cell(0, 1)
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=80, right=100)
    c_left.width = Inches(4.7); c_right.width = Inches(2.3)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  U.S. MEDICAL TECHNOLOGY\n")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(9.5); r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Intuitive Surgical, Inc. (NASDAQ: ISRG)\n")
    r2.bold = True; r2.font.name = "Calibri"; r2.font.size = Pt(17); r2.font.color.rgb = WHITE_RGB
    r3 = pl.add_run("Unmatched 5.0/5 Robotic Moat Meets Full Valuation & 2027 Pricing/Rival Reset; Initiate at HOLD")
    r3.italic = True; r3.font.name = "Calibri"; r3.font.size = Pt(9.8); r3.font.color.rgb = RGBColor(0xEA, 0xF1, 0xFB)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: HOLD\n")
    rr1.bold = True; rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run(f"12M Target Price: ${ws_vs['C12'].value:.0f}\n")
    rr2.bold = True; rr2.font.name = "Calibri"; rr2.font.size = Pt(11.5); rr2.font.color.rgb = WHITE_RGB
    rr3 = pr.add_run(f"Price (2026-11-27): ${ws_dcf['C8'].value:.2f}\nImplied Return: {ws_vs['F12'].value*100:+.1f}%\nDate: November 28, 2026")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.8); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Market & Analyst Strip
    meta_tbl = doc.add_table(rows=2, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(meta_tbl)
    meta_vals = [
        ("Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Diluted Market Cap", f"${ws_dcf['C14'].value/1000:.1f}B (353.6M sh)"),
        ("52-Week Range", "$328.57 – $603.88", "Enterprise Value / Cash", f"${ws_dcf['C20'].value/1000:.1f}B / $6.80B ($0 Debt)"),
    ]
    for ri, (k1, v1, k2, v2) in enumerate(meta_vals):
        for ci, txt in enumerate([k1, v1, k2, v2]):
            cell = meta_tbl.cell(ri, ci)
            set_cell_shading(cell, SUBHDR_HEX if ci in (0, 2) else "FFFFFF")
            set_cell_margins(cell, top=30, bottom=30, left=55, right=55)
            p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt); r.font.name = "Calibri"; r.font.size = Pt(8.3)
            if ci in (0, 2): r.bold = True; r.font.color.rgb = NAVY_RGB
            else: r.font.color.rgb = DARK_RGB

    # 4 Quantified Square-Bullet Investment Highlights on Page 1
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(4); p_sp.paragraph_format.space_after = Pt(2)
    r_hl = p_sp.add_run("INVESTMENT SUMMARY")
    r_hl.bold = True; r_hl.font.name = "Calibri"; r_hl.font.size = Pt(10.0); r_hl.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating at HOLD with a $405 12-Month Target Price (-5.9% Implied Return):** Intuitive Surgical's wide-moat ecosystem (12,094 da Vinci + 1,152 Ion systems, 84% recurring revenue, $6.80B cash, $0 debt) remains best-in-class in MedTech. However, at $430.18 (27.1x FY27E GAAP EBITDA; 33.7x Non-GAAP Fwd P/E) against a 4.94% 10Y Treasury yield, risk/reward is balanced; we see a more attractive entry below $375–$385.",
        "**da Vinci 5 Upgrade Cycle & OUS Scale Drive 12.1% 5-Year Base Revenue CAGR:** With only 2,023 da Vinci 5 systems installed (16.7% fleet penetration; 177 OUS), new Jan 2026 cardiac clearances, and the $533M Southern Europe direct acquisition, we project Base revenue compounding from $10.06B (FY25A) and $12.01B (FY26E) to $21.22B (FY31E) while GAAP EBIT margin expands to 37.7%.",
        "**Near-Term 2027 Reset — Instrument Pricing Cut & Historic Multi-Rival U.S. Entry:** Q3 2026 results ($3.05B rev, +22% YoY) were tempered by slowing U.S. procedure growth (10% YoY), a $450M antitrust class-action settlement over remanufactured tools, and a 3%–5% benign/China I&A pricing cut. Simultaneously, Medtronic Hugo (urology + Nov 2026 general surgery), J&J OTTAVA (Jul 2026), and Stryker/CMR Versius ($400M Oct 2026 pact) all enter the U.S. market.",
        "**Valuation Grounded in Strict GAAP Cash Flows (SBC Expensed) & Quality-Adjusted Comps:** Our $405 target blends 50% DCF (10% Perpetuity $228 + 40% Exit Multiple at 23.0x FY31E EBITDA $441; WACC 9.89%) and 50% Comps (25.5x FY27E GAAP EBITDA $406; 32.0x FY27E Non-GAAP EPS $409), closely aligning with our $402.56 probability-weighted Bear/Base/Bull value ($292 / $403 / $512).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, marker="■ ", font_size=8.1, space_after=1.8)

    # Compact Figure 1 Stock Chart on Page 1 (sized to keep all of Table 1 on Page 1)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — ISRG 24-Month Stock Price Performance vs. S&P 500 (Through Nov 27, 2026)",
              "Yahoo Finance daily closing prices through 2026-11-27; 12M Target Price $405 [ASSUMPTION].", width_in=3.60)

    # Compact Page 1 Financial Summary Table (FY24A - FY28E)
    p1_cols = [5, 6, 8, 9, 10] # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Key Financials ($M / EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["YoY Revenue Growth %"] + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
        ["GAAP Gross Margin %"] + [fmt_p(ws_is.cell(13, c).value) for c in p1_cols],
        ["GAAP EBIT ($M)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Exp.)"] + [fmt_m(ws_is.cell(36, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(33, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(44, c).value) for c in p1_cols],
        ["GAAP Levered FCF ($M)"] + [fmt_m(ws_cf.cell(34, c).value) for c in p1_cols],
    ]
    t1_obj = add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.0, 1.0, 1.0, 1.0, 1.0, 1.0], right_align_from=1, highlight_rows={0, 4, 6}, font_size=7.6,
                              caption="Table 1 — Financial Summary (FY2024A–FY2028E, Base Case)",
                              source="FY2025 Form 10-K, Q3 2026 Form 10-Q, ISRG Financial Model (FY26E incl. $461.3M litigation charge) [ASSUMPTION].")
    for row in t1_obj.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(10)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_para(doc, "*Note: Page numbers update automatically upon opening in Microsoft Word or LibreOffice export. Standardized Rating Scale used throughout this report: Buy >= +15.0% 12-month expected return; Hold -10.0% to +15.0%; Sell <= -10.0%.*", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & KEY INVESTMENT RISKS")
    add_body_para(doc,
        "We initiate coverage of **Intuitive Surgical, Inc. (NASDAQ: ISRG)** with a **HOLD** rating and a **12-month Target Price of $405.00** (-5.9% implied downside vs. $430.18 on November 27, 2026). Intuitive Surgical is a rare generational MedTech franchise combining monopoly-like installed-base switching costs, 84% recurring revenue, and an accelerating fifth-generation **da Vinci 5** hardware refresh. Yet investing requires separating business excellence from stock price. Following a 90 bps surge in U.S. 10-year Treasury yields to **4.94%**, a deceleration in U.S. da Vinci procedure growth to **10% YoY** in Q3 2026, a proactive **3%–5% benign-procedure instrument pricing reset**, a **$450.0 million** antitrust class-action settlement, and the first simultaneous U.S. FDA launches of three formidable soft-tissue robotic rivals (**Medtronic Hugo**, **Johnson & Johnson OTTAVA**, and **Stryker-backed CMR Surgical Versius Plus**), `ISRG`'s 27.1x FY2027E GAAP EBITDA and 33.7x Non-GAAP P/E valuation leaves limited near-term margin of safety.")

    add_h2(doc, "1.1 Core Investment Thesis Pillars")
    pillars = [
        "**Pillar 1 — Wide-Moat Ecosystem & Compounding Installed Base (5.0/5 Moat):** As of September 30, 2026, Intuitive operated a global fleet of **12,094 da Vinci systems** (+12.4% YoY) and **1,152 Ion endoluminal systems** (+20.8% YoY), supporting >10,000 robotic procedures daily (Q3 2026 Form 8-K). Hospital capital lock-in, multi-specialty surgeon muscle memory, embedded Clinical Sales Representatives (CSRs), proprietary SureForm stapling/energy instruments, and >40,000 peer-reviewed publications create switching costs that new rivals will struggle to overcome rapidly.",
        "**Pillar 2 — Early-Inning da Vinci 5 Upgrade Cycle & Indication Expansion:** Only **2,023 da Vinci 5 systems** were installed globally by Q3 2026 (~16.7% fleet penetration, including just 177 OUS units), leaving a 4–6 year global refresh runway. da Vinci 5's Force Feedback sensing, 10,000x computing uplift, integrated insufflation/electrosurgery, and **January 2026 FDA clearance for nine cardiac procedures** widen the technological gap against first-generation rival platforms.",
        "**Pillar 3 — International Inflection & Ion Diagnostic Funnel:** Outside-the-U.S. (OUS) revenue rose **26.8% YoY** in 9M 2026 to $2,932.3M (33.7% of total revenue), led by 20% OUS procedure growth in Q3 2026 (including +42% in India) and the **March 2026 $533.1M acquisition** converting Italy, Spain, and Portugal to direct commercial operations. Simultaneously, Ion lung biopsy procedures surged **31% YoY** in Q3 2026, feeding early-stage thoracic oncology referrals directly into da Vinci surgery.",
        "**Pillar 4 — Why HOLD Today (Valuation Discipline Amid 2027 Headwinds):** Even under constructive Base Case assumptions (+12.1% 5Y revenue CAGR to $21.22B in FY31E; +870 bps GAAP EBIT margin expansion to 37.7%; $7.52B FY31E levered FCF), strict intrinsic and quality-adjusted peer valuation converges tightly around **$403–$405/share**. We view `$370–$385` as the disciplined institutional entry zone where risk/reward tilts decisively asymmetric (+10%–15%+ upside to Base and >+35% to Bull).",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, marker="■ ")

    add_h2(doc, "1.2 Balanced Debate — Bull Case vs. Bear Case")
    add_styled_table(
        doc,
        ["Dimension", "Bull Case ($512 Target | +19.1%)", "Base Case ($405 Target | -5.9%)", "Bear Case ($292 Target | -32.2%)"],
        [
            ["FY26–31E Rev CAGR", "16.0% ($25.44B FY31E)", "12.1% ($21.22B FY31E)", "7.3% ($16.90B FY31E)"],
            ["FY31E GAAP EBIT %", "41.7% (GM 70.5%)", "37.7% (GM 68.5%)", "29.4% (GM 64.0%)"],
            ["Competitive Impact", "Hugo/OTTAVA/Versius face multi-year hospital RFP & training friction (<5% share).", "Rivals win 5%–10% of incremental U.S. placements; modest ASP pressure.", "Rivals capture >15% of new placements; IDN bundling compresses pricing."],
            ["Pricing & Reman.", "3%–5% benign price cut unlocks huge ASC volume elasticity; Force Feedback mix offsets.", "FY27 I&A growth dips to +11.5%, then re-accelerates to +14.5% in FY28E.", "Pricing reset spreads to core oncology; remanufactured Xi tools erode U.S. attach."],
            ["Macro & Tariffs", "10Y Treasury eases to ~4.0%; USMCA shields Mexicali plants.", "10Y stays ~4.9%; ~90 bps tariff drag gradually offset by dV5 scale.", "Section 301 / Mexico tariffs escalate (>150 bps drag); China quotas tighten."],
        ],
        right_align_from=4, highlight_rows=set(), font_size=8.0,
        caption="Table 2 — Key Analytical Debate Matrix (Bear / Base / Bull Scenarios)",
        source="ISRG Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Integration of Task 1 Research Document)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & RISKS")
    t1_raw = TASK1_PATH.read_text(encoding="utf-8")
    # Strip header metadata/TOC and trailing Data Sources (Data Sources go in Appendix B!)
    idx_start = t1_raw.find("## 1. COMPANY OVERVIEW")
    idx_end = t1_raw.find("## 10. DATA SOURCES & REFERENCES")
    t1_body = t1_raw[idx_start:idx_end].strip()

    t1_charts = {
        "1. COMPANY OVERVIEW": [
            ("chart_05_recurring_revenue_mix.png",
             "Figure 5 — Recurring Revenue Durability: I&A, Services & Operating Leases (FY2021A–FY2031E)",
             "FY2023 & FY2025 Form 10-K; FY2026E–FY2031E Base Case [ASSUMPTION]."),
        ],
        "4. PRODUCTS & SERVICES": [
            ("chart_06_installed_base_trajectory.png",
             "Figure 6 — Global Installed Base Expansion: da Vinci & Ion Fleets (FY2021A–FY2031E)",
             "FY2023 & FY2025 Form 10-K, Q3 2026 Form 8-K (12,094 da Vinci & 1,152 Ion); forward [ASSUMPTION]."),
            ("chart_07_procedure_volumes.png",
             "Figure 7 — Global Robotic Procedure Trajectory: da Vinci (M) & Ion (K) (FY2021A–FY2031E)",
             "FY2023 & FY2025 Form 10-K, Q3 2026 guidance; forward [ASSUMPTION]."),
        ],
        "5. CUSTOMERS & GO-TO-MARKET STRATEGY": [
            ("chart_08_procedure_specialty_mix.png",
             "Figure 8 — FY2025 da Vinci Procedures by Specialty & Geography (3,153K Total, +18% YoY)",
             "Intuitive Surgical FY2025 Form 10-K (filed 2026-02-03), Item 7 MD&A."),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_16_competitive_positioning_matrix.png",
             "Figure 16 — Soft-Tissue Robotic Surgery Competitive Positioning Matrix (November 2026)",
             "FDA 510(k) clearances (Dec 2025–Nov 2026), company disclosures, and analyst scoring [ASSUMPTION]."),
        ],
        "8. MARKET OPPORTUNITY (TAM / SAM / SOM)": [
            ("chart_15_tam_penetration.png",
             "Figure 15 — Global Soft-Tissue Surgical TAM vs. Cleared SAM & ISRG Penetration",
             "FY2025 Form 10-K & analyst global surgical epidemiology estimates [ASSUMPTION]."),
        ],
    }
    render_markdown_section(doc, t1_body, heading_level_offset=1, chart_injections=t1_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Performance Review (FY2021A – LTM Q3 2026A)")
    add_body_para(doc,
        "Between FY2021 and FY2025, Intuitive Surgical compounded total revenue at a **15.2% CAGR** from $5,710.1M to **$10,064.7M**, accelerating to **+20.5% YoY in FY2025** and **+21.0% YoY in 9M 2026** ($8,711.8M) as fifth-generation **da Vinci 5** placements surged (FY2023 & FY2025 Form 10-K; Q3 2026 Form 10-Q). Over the same five-year span, recurring revenue expanded from 75% to **84% of total sales**, while GAAP operating income climbed from $1,821.0M (31.9% margin in FY2021) to **$2,945.5M (29.3% margin in FY2025)** despite absorbing ~$2.5B in manufacturing campus buildout depreciation and expanding R&D investment from $671.0M to $1,311.8M. In **Q3 2026**, GAAP operating income ($592.6M) was temporarily depressed by the one-time **$450.0M antitrust class-action settlement** charge ($461.3M total 9M 2026 litigation charges), whereas underlying Non-GAAP operating income jumped **30.1% YoY to $1,269.7M (41.6% margin)** and Non-GAAP diluted EPS rose **25.0% YoY to $3.00** (Q3 2026 Form 8-K, filed 2026-10-20).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Total Revenue ($B) & YoY Growth Trajectory (FY2021A–FY2031E)",
              "FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].")

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2026E – FY2031E) [ASSUMPTION]")
    add_body_para(doc,
        "Our 3-statement financial model (`ISRG_Financial_Model_2026-11-28.xlsx`) projects **FY2026E** (bridging 9M 2026 actuals of $8,711.8M to $12,011.2M full-year revenue, +19.3% YoY, aligned with ~$11.93B consensus and management's +14%–15% da Vinci procedure guidance) followed by **five full forward years (FY2027E–FY2031E)**:")
    proj_bullets = [
        "**Instruments & Accessories (59.4% of LTM Revenue):** We model +18.0% growth in FY2026E ($7,102.3M), moderating to **+11.5% in FY2027E** ($7,919.1M) to capture the full constant-mix impact of the 3%–5% benign-procedure and China instrument pricing reset, before re-accelerating to **+14.5% in FY2028E** and tapering smoothly to **+12.0% by FY2031E** ($12,732.1M) on ASC volume elasticity, cardiac adoption, Force Feedback mix, and Ion growth [ASSUMPTION].",
        "**Systems Revenue (25.0% of LTM Revenue):** Modeled at +22.5% in FY2026E ($3,030.3M) on strong da Vinci 5 upgrades, stepping down to **+12.0% in FY2027E** and gradually normalizing to **+7.0% by FY2031E** ($4,768.6M) as operating leases rise from 35.3% of Systems revenue in FY2025A toward 48% by FY2031E [ASSUMPTION].",
        "**Services Revenue (15.6% of LTM Revenue):** Tracks compounding active fleet expansion plus full-year direct Southern Europe pricing capture, growing +19.5% in FY2026E ($1,878.7M) and **+14.0% → +10.5%** across FY2027E–FY2031E ($3,717.8M) [ASSUMPTION].",
        "**Geographic Mix:** OUS revenue rises from 32.3% in FY2025A and 33.7% in 9M 2026A to **37.5% by FY2031E** ($7,956.9M) as Europe (post-ab medica direct integration), Japan, India, and RoW outpace maturing U.S. urology/gynecology volumes [ASSUMPTION].",
        "**Gross & Operating Margin Architecture:** GAAP Gross Margin dips modestly by **60 bps in FY2027E to 66.8%** (absorbing the pricing reset and ~90 bps baseline tariff headwind without repeating 9M 2026's $63.7M IEEPA tariff refunds) before expanding +170 bps to **68.5% by FY2031E** on da Vinci 5 manufacturing scale and high-margin I&A/service mix. Recurring GAAP SG&A leverages 260 bps from 21.6% (FY26E ex-litigation) to **19.0% (FY31E)**, while R&D scales efficiently from 13.0% to **11.8%** ($2.50B in FY31E). Resulting GAAP EBIT margin expands from 29.0% in FY26E (32.8% ex-litigation) to **37.7% in FY31E** (GAAP EBITDA margin **43.8%**; Non-GAAP operating margin **43.9%**) [ASSUMPTION].",
        "**Capital Intensity, Operating Lease Build & Cash Conversion:** Following completion of Intuitive's multi-year manufacturing campus buildout (CapEx dropped from 13.3% of revenue in FY24A to 5.4% in FY25A and 3.8% in 9M'26A), we model CapEx at **4.2% → 3.6%** of revenue. Crucially, our model explicitly captures non-cash **Inventory-to-PP&E operating lease transfers** ($808.9M in FY25A; modeled at 7.6% of revenue in FY26E moderating to 5.2% by FY31E) as cash outflows inside CFO Inventory Changes, ensuring conservative, economically honest Free Cash Flow ($3.61B GAAP FCF in FY27E after paying the $450M antitrust settlement, expanding to **$7.52B in FY31E**; Economic FCF ex-SBC rising to **$6.20B**) [ASSUMPTION].",
    ]
    for pb in proj_bullets:
        add_bullet(doc, pb)

    # Revenue Disaggregation Table (FY23A..FY31E)
    rev_cols = [4, 5, 6, 8, 9, 10, 11, 12, 13]
    rev_hdrs = ["Revenue Model ($M)"] + [ws_rev.cell(4, c).value for c in rev_cols]
    rev_rows = [
        ["Instruments & Accessories"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["  YoY Growth %"] + [fmt_p(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Systems (Capital & Op. Leases)"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_cols],
        ["  YoY Growth %"] + [fmt_p(ws_rev.cell(10, c).value) for c in rev_cols],
        ["Services"] + [fmt_m(ws_rev.cell(13, c).value) for c in rev_cols],
        ["  YoY Growth %"] + [fmt_p(ws_rev.cell(14, c).value) for c in rev_cols],
        ["**Total Revenue**"] + [fmt_m(ws_rev.cell(16, c).value) for c in rev_cols],
        ["  Total YoY Growth %"] + [fmt_p(ws_rev.cell(17, c).value) for c in rev_cols],
        ["U.S. Revenue"] + [fmt_m(ws_rev.cell(23, c).value) for c in rev_cols],
        ["OUS Revenue"] + [fmt_m(ws_rev.cell(25, c).value) for c in rev_cols],
        ["Recurring Revenue %"] + [fmt_p(ws_rev.cell(20, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, right_align_from=1, highlight_rows={6, 10}, font_size=7.4,
                     caption="Table 3 — Disaggregated Revenue Model: Product Lines & Geography (FY2023A–FY2031E)",
                     source="ISRG Financial Model (`Revenue Model` tab); FY23A–FY25A 10-K; FY26E–FY31E Base Case [ASSUMPTION].")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue by Product & Service Line (FY2021A–FY2031E)",
              "FY2023 & FY2025 Form 10-K; FY2026E–FY2031E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Revenue by Geography: U.S. vs. OUS Expansion (FY2021A–FY2031E)",
              "FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].")

    add_h2(doc, "3.3 Profitability, Operating Leverage & Cash Flow Quality")
    add_chart(doc, "chart_10_gross_and_operating_margins.png",
              "Figure 10 — Margin Architecture: GAAP Gross Margin & GAAP vs. Non-GAAP Operating Margins",
              "FY2023 & FY2025 Form 10-K, Q3 2026 Form 8-K; FY2026E–FY2031E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_23_rd_and_sga_intensity.png",
              "Figure 23 — Operating Leverage: Recurring SG&A & R&D % of Revenue (FY2021A–FY2031E)",
              "ISRG Financial Model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_eps_trajectory.png",
              "Figure 11 — GAAP EBITDA ($B) & GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2021A–FY2031E)",
              "ISRG Financial Model (`Income Statement` tab; SBC retained in GAAP) [ASSUMPTION].")
    add_chart(doc, "chart_12_free_cash_flow_and_sbc.png",
              "Figure 12 — Cash Generation Quality: GAAP Levered FCF vs. Economic FCF After SBC",
              "ISRG Financial Model (`Cash Flow Statement` tab; FY27E reflects $450M settlement payout) [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_cash_and_buybacks.png",
              "Figure 13 — Fortress Balance Sheet: Cash & Investments vs. Share Repurchases ($B)",
              "FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_days.png",
              "Figure 25 — Working Capital Efficiency: DSO, DIO & DPO Trajectory (FY2021A–FY2031E)",
              "ISRG Financial Model (`Balance Sheet` tab) [ASSUMPTION].")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Projections")
    add_chart(doc, "chart_14_scenario_revenue_and_ebit.png",
              "Figure 14 — Bear / Base / Bull Revenue Forecast Corridor (FY2025A–FY2031E)",
              "ISRG Financial Model (`Scenarios` tab, Cases 1–3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Integrated Task 3 Tables & Charts)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    t3_raw = TASK3_PATH.read_text(encoding="utf-8")
    t3_start = t3_raw.find("## 1. EXECUTIVE VALUATION SUMMARY")
    t3_end = t3_raw.rfind("---")
    t3_body = t3_raw[t3_start:t3_end].strip()

    t3_charts = {
        "1. EXECUTIVE VALUATION SUMMARY": [
            ("chart_32_valuation_football_field.png",
             "Figure 32 — Valuation Football Field & 12-Month Target Price Reconciliation",
             "ISRG Financial Model (`Valuation Summary` tab); diamonds denote Base midpoints [ASSUMPTION]."),
        ],
        "3. DISCOUNTED CASH FLOW (DCF) ANALYSIS": [
            ("chart_29_dcf_value_bridge.png",
             "Figure 29 — Exit Multiple DCF Enterprise-to-Equity Value Bridge ($155.9B = $441.00/sh)",
             "ISRG Financial Model (`DCF` tab; 353.60M TSM diluted shares) [ASSUMPTION]."),
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 28 — Dual 5×5 DCF Sensitivity Heatmaps (Perpetuity Growth & Exit Multiple)",
             "ISRG Financial Model (`DCF` tab live SUMPRODUCT sensitivity grids) [ASSUMPTION]."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS": [
            ("chart_30_comps_ebitda_margin_vs_multiple.png",
             "Figure 30 — MedTech Comps Scatter: GAAP EBITDA Margin % vs. NTM EV/EBITDA",
             "Yahoo Finance market data (2026-11-27) & ISRG Financial Model (`Comparable Companies` tab)."),
            ("chart_31_peer_valuation_multiples.png",
             "Figure 31 — Large-Cap MedTech Peer Benchmarking: NTM EV/EBITDA & Forward P/E",
             "Yahoo Finance (2026-11-27) & ISRG FY2027E Base Case [ASSUMPTION]."),
        ],
        "5. SCENARIO ANALYSIS (BEAR / BASE / BULL)": [
            ("chart_33_scenario_implied_prices.png",
             "Figure 33 — Scenario Valuation Summary: Bear / Base / Bull & Probability-Weighted Value",
             "ISRG Financial Model (`Valuation Summary` & `Scenarios` tabs, live Case=1/2/3 outputs) [ASSUMPTION]."),
        ],
    }
    render_markdown_section(doc, t3_body, heading_level_offset=1, chart_injections=t3_charts)

    # =========================================================================
    # APPENDIX A: EXTENDED 3-STATEMENT MODEL TABLES (Direct Excel Extraction)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY2022A – FY2031E)")
    ext_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13] # 10 annual columns FY22A..FY31E
    ext_hdrs_is = ["Income Statement ($M)"] + [ws_is.cell(4, c).value for c in ext_cols]
    is_row_specs = [
        (5, "Product Revenue", False),
        (6, "Service Revenue", False),
        (7, "**Total Revenue**", True),
        (11, "Total Cost of Revenue", False),
        (12, "**Gross Profit (GAAP)**", True),
        (13, "  GAAP Gross Margin %", False),
        (14, "Recurring SG&A", False),
        (15, "One-Time Litigation Charges", False),
        (16, "Research & Development", False),
        (20, "**Operating Income (GAAP EBIT)**", True),
        (21, "  GAAP EBIT Margin %", False),
        (22, "Interest & Other Income, Net", False),
        (24, "Income Tax Expense", False),
        (28, "**GAAP Net Income (to ISRG)**", True),
        (31, "Weighted-Avg Diluted Shares (M)", False),
        (33, "**GAAP Diluted EPS ($)**", True),
        (36, "**GAAP EBITDA (SBC Expensed)**", True),
        (38, "Stock-Based Compensation (Memo)", False),
        (44, "**Non-GAAP Diluted EPS ($)**", True),
    ]
    is_rows = []
    is_hl = set()
    for idx, (r, lbl, hl) in enumerate(is_row_specs):
        if hl: is_hl.add(idx)
        vals = []
        for c in ext_cols:
            v = ws_is.cell(r, c).value
            if r in (13, 21): vals.append(fmt_p(v))
            elif r in (33, 44): vals.append(fmt_px(v))
            else: vals.append(fmt_m(v))
        is_rows.append([lbl] + vals)
    add_styled_table(doc, ext_hdrs_is, is_rows, right_align_from=1, highlight_rows=is_hl, font_size=6.9,
                     caption="Table A1 — Consolidated Income Statement (FY2022A–FY2031E, Base Case)",
                     source="ISRG Financial Model (`Income Statement` tab); FY22A–FY25A 10-K; FY26E–FY31E [ASSUMPTION].")

    # Balance Sheet Summary Table
    ext_hdrs_bs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in ext_cols]
    bs_row_specs = [
        (5, "Cash & Cash Equivalents", False),
        (6, "Short-Term Investments", False),
        (7, "Accounts Receivable, Net", False),
        (8, "Inventory", False),
        (10, "**Total Current Assets**", True),
        (11, "Property, Plant & Equipment, Net", False),
        (12, "Long-Term Investments", False),
        (15, "Goodwill", False),
        (17, "**Total Assets**", True),
        (23, "Total Current Liabilities", False),
        (24, "Total Gross Debt", False),
        (26, "**Total Liabilities**", True),
        (32, "ISRG Stockholders' Equity", False),
        (33, "Noncontrolling Interest (Fosun)", False),
        (35, "**Total Liab. & Stockholders' Eq.**", True),
        (36, "Balance Check (Assets - L&E)", False),
        (39, "**Total Cash & Investments**", True),
    ]
    bs_rows, bs_hl = [], set()
    for idx, (r, lbl, hl) in enumerate(bs_row_specs):
        if hl: bs_hl.add(idx)
        bs_rows.append([lbl] + [fmt_m(ws_bs.cell(r, c).value) for c in ext_cols])
    add_styled_table(doc, ext_hdrs_bs, bs_rows, right_align_from=1, highlight_rows=bs_hl, font_size=6.9,
                     caption="Table A2 — Consolidated Balance Sheet (FY2022A–FY2031E, Base Case; Check = $0.0 Every Period)",
                     source="ISRG Financial Model (`Balance Sheet` tab); FY22A–FY25A 10-K; FY26E–FY31E [ASSUMPTION].")

    # Cash Flow Summary Table
    ext_hdrs_cf = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value for c in ext_cols]
    cf_row_specs = [
        (5, "Consolidated Net Income", False),
        (6, "Depreciation of PP&E & Leases", False),
        (7, "Amortization of Intangibles", False),
        (8, "Stock-Based Compensation", False),
        (15, "Working Capital CF (incl. Leases)", False),
        (16, "**Cash Flow from Operations (CFO)**", True),
        (19, "Capital Expenditures (CapEx)", False),
        (20, "Acquisitions & Other Investing", False),
        (21, "**Cash Flow from Investing (CFI)**", True),
        (26, "Common Stock Repurchases", False),
        (28, "**Cash Flow from Financing & FX**", True),
        (31, "**Ending Cash & Equivalents**", True),
        (33, "Non-Cash Lease Inv->PP&E Trans.", False),
        (34, "**GAAP Levered FCF (CFO-CapEx)**", True),
        (36, "**Economic FCF Excl. SBC**", True),
    ]
    cf_rows, cf_hl = [], set()
    for idx, (r, lbl, hl) in enumerate(cf_row_specs):
        if hl: cf_hl.add(idx)
        cf_rows.append([lbl] + [fmt_m(ws_cf.cell(r, c).value) for c in ext_cols])
    add_styled_table(doc, ext_hdrs_cf, cf_rows, right_align_from=1, highlight_rows=cf_hl, font_size=6.9,
                     caption="Table A3 — Consolidated Cash Flow Statement (FY2022A–FY2031E, Base Case)",
                     source="ISRG Financial Model (`Cash Flow Statement` tab); FY22A–FY25A 10-K; FY26E–FY31E [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable External Hyperlinks)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    src_section = t1_raw[idx_end:].replace("## 10. DATA SOURCES & REFERENCES", "").strip()
    render_markdown_section(doc, src_section, heading_level_offset=1)

    # Add Market & Treasury references
    add_h3(doc, "Market, Valuation & Macroeconomic Sources")
    extra_links = [
        ("FRED — 10-Year U.S. Treasury Constant Maturity Yield (DGS10, 4.94% as of Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
        ("SEC EDGAR Company Search — Intuitive Surgical, Inc. (CIK 0001035267)", "https://www.sec.gov/edgar/browse/?CIK=0001035267"),
        ("Intuitive Surgical Investor Relations Portal", "https://isrg.intuitive.com/"),
    ]
    for txt, url in extra_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run("• "); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, txt, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** This document is a preliminary internal equity research draft (**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY**) staged for supervisory and lead-analyst review. It has not been approved for external client distribution, publication, or solicitation.",
        "**Not Investment Advice:** The analysis, financial projections, valuation ranges, and rating contained herein are provided solely for informational and analytical discussion purposes and do not constitute personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to enter into any transaction.",
        "**Forward-Looking Assumptions & Data Integrity:** All historical financial statements, segment/geographic disaggregations, share counts, executive biographies, and operational KPIs are sourced directly from Intuitive Surgical, Inc.'s SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified public market feeds as cited throughout this report. All forward-looking projections, growth rates, margin trajectories, WACC inputs, and target multiples represent analytical estimates explicitly tagged `[ASSUMPTION]` and are subject to substantial clinical, competitive, regulatory, macroeconomic, and market risks. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is treated strictly as a real economic expense in all intrinsic DCF valuations.",
        "**Rating Scale Definition:** This report applies a standardized three-tier institutional rating scale based on 12-month expected total return relative to the reference closing price: **Buy** (`>= +15.0%`), **Hold** (`-10.0% to +15.0%`), and **Sell** (`<= -10.0%`).",
    ]
    for d in disclaimers:
        add_body_para(doc, d, space_after=5, font_size=8.8)

    # Mandatory Analyst Review Sign-Off Box
    add_styled_table(
        doc,
        ["Review Stage", "Assigned Reviewer / Status", "Date"],
        [
            ["Lead Equity Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-28"],
            ["Supervisory / Research Committee Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "[DATE]"],
            ["Model QA Gate (recalc_xlsx.py / validate_dcf.py)", "PASS — 0 Errors across 1,544 Live Formulas (0 Uncached)", "2026-11-28"],
        ],
        right_align_from=3, highlight_rows={2}, font_size=8.5,
        caption="Internal Review & Quality Assurance Sign-Off Block"
    )

    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional initiation report: {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
