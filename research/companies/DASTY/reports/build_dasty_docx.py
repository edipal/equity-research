#!/usr/bin/env python3
"""
Programmatically assemble the institutional equity research Initiation Report (.docx)
for Dassault Systèmes SE (EPA: DSY.PA / OTCMKTS: DASTY).

Reads reconciled live cached values directly from DASTY_Financial_Model_2026-11-30.xlsx
(data_only=True), integrates Task 1 prose verbatim (converted cleanly to native Word styles
with zero raw markdown tokens), embeds all 23 300 DPI PNG charts (<= 6.0" width),
and includes Appendices A, B (clickable hyperlinks), and C (Mandatory Disclosures).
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/DASTY")
MODEL_PATH = BASE_DIR / "models" / "DASTY_Financial_Model_2026-11-30.xlsx"
TASK1_MD = BASE_DIR / "reports" / "DASTY_Research_Document_2026-11-30.md"
TASK3_MD = BASE_DIR / "reports" / "DASTY_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "DASTY_Initiation_Report_2026-11-30.docx"

# Institutional Color Palette
HEX_NAVY = "1F4E79"
HEX_STEEL = "2E75B6"
HEX_LTBLUE = "D9E1F2"
HEX_ZEBRA = "F5F7FA"
HEX_MEDBLUE = "BDD7EE"
HEX_BORDER = "BFBFBF"
HEX_BANNER = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_STEEL = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xA6, 0x1C, 0x00)
RGB_GREEN = RGBColor(0x27, 0x67, 0x38)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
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
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(r_fonts)
    r_pr.append(sz)
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)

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


def add_rich_runs(paragraph, text: str, font_size=9.5, base_color=RGB_DARK, base_bold=False):
    """Parse inline **bold**, *italic*, and `code` cleanly into native Word runs with zero raw markdown tokens."""
    # Strip backticks cleanly while keeping content
    clean = text.replace("`", "")
    # Split on **...** first, then *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        is_bold = base_bold
        is_italic = False
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            tok = tok[2:-2]
            is_bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            tok = tok[1:-1]
            is_italic = True
        # Strip any stray single or double asterisks just in case
        tok = tok.replace("**", "")
        r = paragraph.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        r.bold = is_bold
        r.italic = is_italic


def add_section_heading(doc, title: str, level: int = 1):
    p = doc.add_heading(level=level)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        # Add bottom navy border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    elif level == 2:
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3.5)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGB_STEEL
        r.bold = True
    else:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.2)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    return p


def add_body_p(doc, text: str, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text: str, symbol="▪", font_size=9.3, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    sym = p.add_run(f"{symbol} ")
    sym.font.name = "Calibri"
    sym.font.size = Pt(font_size)
    sym.font.color.rgb = RGB_NAVY
    sym.bold = True
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, filename: str, caption: str, source: str, width_inches: float = 5.9):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = RGB_NAVY
    rc.bold = True

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = RGB_GRAY
    rs.italic = True


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None,
                     right_align_from: int = 1, bold_rows=None, highlight_rows=None,
                     font_size=8.2, caption: str = None, source: str = None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])

    if caption:
        p_cap = doc.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(6)
        p_cap.paragraph_format.space_after = Pt(2)
        p_cap.paragraph_format.keep_with_next = True
        rc = p_cap.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.color.rgb = RGB_NAVY
        rc.bold = True

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE
        r.bold = True

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_LTBLUE if is_hl else (HEX_ZEBRA if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            clean_v = str(val).replace("`", "").replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK
            r.bold = is_b

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        p_src = doc.add_paragraph()
        p_src.paragraph_format.space_before = Pt(2)
        p_src.paragraph_format.space_after = Pt(6)
        rs = p_src.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.color.rgb = RGB_GRAY
        rs.italic = True

    return tbl


def fmt_num(v, kind="m"):
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    if kind == "m":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if kind == "m0":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "eur":
        return f"€{v:,.2f}"
    if kind == "usd":
        return f"USD {v:,.2f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct2":
        return f"{v*100:.2f}%"
    if kind == "x":
        return f"{v:.1f}x"
    if kind == "x2":
        return f"{v:.2f}x"
    return str(v)


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown document into {section_heading: lines}."""
    sections = {}
    cur = "_HEADER"
    sections[cur] = []
    for raw in md_path.read_text(encoding="utf-8").splitlines():
        m = re.match(r"^##\s+(.+)$", raw.strip())
        if m:
            cur = m.group(1).strip()
            sections[cur] = []
        else:
            sections[cur].append(raw)
    return sections


def render_md_lines(doc, lines: list[str], font_size=9.4):
    """Convert markdown paragraphs, ### / #### headings, bullets, numbered lists, and pipe tables into native Word."""
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].rstrip()
        s = line.strip()
        if not s or s == "---":
            i += 1
            continue
        # Pipe table block
        if s.startswith("|") and i + 1 < n and re.match(r"^\|[\s\-:|]+\|$", lines[i + 1].strip()):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("`", "").replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            for tl in tbl_lines[2:]:
                body_rows.append([c.strip() for c in tl.strip("|").split("|")])
            # Determine right alignment heuristically (numeric cols)
            ra = len(headers)
            for idx_c in range(1, len(headers)):
                if any(re.match(r"^[€$+\-\d(~]", r[idx_c].replace("**", "").replace("`", "")) for r in body_rows if idx_c < len(r)):
                    ra = min(ra, idx_c)
            add_styled_table(doc, headers, body_rows, right_align_from=ra, font_size=8.0)
            continue
        # H3 / H4
        if s.startswith("#### "):
            add_section_heading(doc, s[5:].replace("`", "").replace("**", ""), level=3)
            i += 1
            continue
        if s.startswith("### "):
            add_section_heading(doc, s[4:].replace("`", "").replace("**", ""), level=2)
            i += 1
            continue
        # Bullet list
        if re.match(r"^[-*]\s+", s):
            add_bullet_p(doc, re.sub(r"^[-*]\s+", "", s), symbol="▪", font_size=font_size - 0.1)
            i += 1
            continue
        # Numbered list
        m_num = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m_num:
            add_bullet_p(doc, m_num.group(2), symbol=f"{m_num.group(1)}.", font_size=font_size - 0.1)
            i += 1
            continue
        # Italic footnote line
        if s.startswith("*Source:") or s.startswith("*Note:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(s.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.color.rgb = RGB_GRAY
            r.italic = True
            i += 1
            continue
        # Standard prose paragraph
        add_body_p(doc, s, font_size=font_size)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page setup (Letter, clean dense margins -> 7.0" usable text width)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.60)
    sec.bottom_margin = Inches(0.60)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Running Header & Footer (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  DASSAULT SYSTÈMES SE (EPA: DSY.PA / OTC: DASTY)")
    hr.font.name = "Calibri"
    hr.font.size = Pt(7.8)
    hr.font.color.rgb = RGB_GRAY

    for ftr in [sec.first_page_footer, sec.footer]:
        fp = ftr.paragraphs[0]
        fp.paragraph_format.space_before = Pt(2)
        ftbl = ftr.add_table(rows=1, cols=2, width=Inches(7.0))
        remove_table_borders(ftbl)
        c_left, c_right = ftbl.rows[0].cells[0], ftbl.rows[0].cells[1]
        c_left.width = Inches(5.4)
        c_right.width = Inches(1.6)
        pl = c_left.paragraphs[0]
        rl = pl.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
        rl.font.name = "Calibri"
        rl.font.size = Pt(7.8)
        rl.font.color.rgb = RGB_GRAY
        rl.italic = True
        pr = c_right.paragraphs[0]
        pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r1 = pr.add_run("Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.0)
        r1.font.color.rgb = RGB_GRAY
        r_pg = pr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        r_pg.font.color.rgb = RGB_GRAY
        add_field(r_pg, "PAGE")
        r2 = pr.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.0)
        r2.font.color.rgb = RGB_GRAY
        r_num = pr.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.0)
        r_num.font.color.rgb = RGB_GRAY
        add_field(r_num, "NUMPAGES")

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Draft notice bar
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner_tbl.rows[0].cells[0]
    bcell.width = Inches(7.0)
    set_cell_shading(bcell, HEX_BANNER)
    set_cell_margins(bcell, top=35, bottom=35, left=80, right=80)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = RGB_RED
    br.bold = True

    # Navy Masthead Bar
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(mast_tbl)
    mc1, mc2 = mast_tbl.rows[0].cells[0], mast_tbl.rows[0].cells[1]
    mc1.width = Inches(4.8)
    mc2.width = Inches(2.2)
    for mc in (mc1, mc2):
        set_cell_shading(mc, HEX_NAVY)
        set_cell_margins(mc, top=70, bottom=70, left=90, right=90)
    mp1 = mc1.paragraphs[0]
    mp1.paragraph_format.space_after = Pt(1)
    r_m1 = mp1.add_run("INITIATING COVERAGE\n")
    r_m1.font.name = "Calibri"
    r_m1.font.size = Pt(9.0)
    r_m1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_m1.bold = True
    r_m2 = mp1.add_run("Dassault Systèmes SE (EPA: DSY.PA / OTCMKTS: DASTY)")
    r_m2.font.name = "Calibri"
    r_m2.font.size = Pt(13.5)
    r_m2.font.color.rgb = RGB_WHITE
    r_m2.bold = True

    mp2 = mc2.paragraphs[0]
    mp2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp2.paragraph_format.space_after = Pt(0)
    r_m3 = mp2.add_run("November 30, 2026\n")
    r_m3.font.name = "Calibri"
    r_m3.font.size = Pt(10.0)
    r_m3.font.color.rgb = RGB_WHITE
    r_m3.bold = True
    r_m4 = mp2.add_run("European Enterprise Software / PLM\nEU-IFRS (EUR) | Market Close: 2026-11-27")
    r_m4.font.name = "Calibri"
    r_m4.font.size = Pt(7.8)
    r_m4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3)
    p_sp.paragraph_format.space_after = Pt(2)

    # Top Split: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    split_tbl = doc.add_table(rows=1, cols=2)
    split_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(split_tbl)
    lc, rc = split_tbl.rows[0].cells[0], split_tbl.rows[0].cells[1]
    lc.width = Inches(2.90)
    rc.width = Inches(4.10)
    set_cell_shading(lc, HEX_ZEBRA)
    set_cell_margins(lc, top=40, bottom=40, left=65, right=65)
    set_cell_margins(rc, top=10, bottom=10, left=45, right=10)

    # Populate Rating Box on Left
    cur_p = float(ws_val["B15"].value)
    tgt_p = float(ws_val["B24"].value)
    ret_p = float(ws_val["B26"].value)
    tot_r = float(ws_val["B27"].value)
    adr_p = float(ws_val["C15"].value)
    adr_t = float(ws_val["C24"].value)
    mcap = float(ws_val["B17"].value) / 1000.0
    ev_v = float(ws_val["B18"].value) / 1000.0
    wacc_v = float(ws_wacc["C30"].value) * 100.0

    rating_lines = [
        ("Rating:", "BUY", RGB_GREEN, True),
        ("Current Price (2026-11-27):", f"€{cur_p:.2f}", RGB_NAVY, True),
        ("12M Price Target:", f"€{tgt_p:.2f} (+{ret_p*100:.1f}%)", RGB_GREEN, True),
        ("Implied 12M Total Return:", f"+{tot_r*100:.1f}% (incl. 1.2% div.)", RGB_DARK, False),
        ("US 1:1 ADR (DASTY):", f"USD {adr_p:.2f} | Target USD {adr_t:.2f}", RGB_DARK, False),
        ("52-Week Close Range:", "€15.75 – €26.19", RGB_DARK, False),
        ("Diluted Market Cap:", f"€{mcap:.2f}B (USD {float(ws_val['C17'].value)/1000:.2f}B)", RGB_DARK, False),
        ("Enterprise Value (EV):", f"€{ev_v:.2f}B (+€1.05B Net Cash)", RGB_DARK, False),
        ("EUR WACC / Term. g / Exit:", f"{wacc_v:.2f}% / 2.50% / 14.5x", RGB_DARK, False),
        ("Scenario Range (B/B/B):", "€21.00 / €31.00 / €42.00", RGB_DARK, False),
    ]
    p_rb = lc.paragraphs[0]
    p_rb.paragraph_format.space_after = Pt(1.5)
    r_rbh = p_rb.add_run("INVESTMENT SUMMARY")
    r_rbh.font.name = "Calibri"
    r_rbh.font.size = Pt(8.5)
    r_rbh.font.color.rgb = RGB_NAVY
    r_rbh.bold = True

    for k, v, col, bld in rating_lines:
        p = lc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0.8)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.7)
        rk.font.color.rgb = RGB_GRAY
        rk.bold = True
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0 if bld else 7.7)
        rv.font.color.rgb = col
        rv.bold = bld

    p_an = lc.add_paragraph()
    p_an.paragraph_format.space_before = Pt(3)
    p_an.paragraph_format.space_after = Pt(0)
    r_an1 = p_an.add_run("Prepared for Review By: ")
    r_an1.font.name = "Calibri"
    r_an1.font.size = Pt(7.3)
    r_an1.font.color.rgb = RGB_GRAY
    r_an1.bold = True
    r_an2 = p_an.add_run("[ANALYST NAME — REVIEW REQUIRED]\nReview Date: 2026-11-30 | DRAFT ONLY")
    r_an2.font.name = "Calibri"
    r_an2.font.size = Pt(7.3)
    r_an2.font.color.rgb = RGB_NAVY

    # Right cell: Figure 1 Stock Chart (sized safely within 4.10" cell with zero clipping)
    p_ch1 = rc.paragraphs[0]
    p_ch1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ch1.paragraph_format.space_after = Pt(1)
    p_ch1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.40))
    p_c1s = rc.add_paragraph()
    p_c1s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_c1s.paragraph_format.space_after = Pt(0)
    r_c1s = p_c1s.add_run("Figure 1: 24M DSY.PA price vs. CAC 40 / EURO STOXX 50. Source: yfinance (2026-11-27).")
    r_c1s.font.name = "Calibri"
    r_c1s.font.size = Pt(7.0)
    r_c1s.font.color.rgb = RGB_GRAY
    r_c1s.italic = True

    # Section Bar below Top Split
    bar2 = doc.add_table(rows=1, cols=1)
    bar2.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_b2 = bar2.rows[0].cells[0]
    c_b2.width = Inches(7.0)
    set_cell_shading(c_b2, HEX_LTBLUE)
    set_cell_margins(c_b2, top=24, bottom=24, left=70, right=70)
    pb2 = c_b2.paragraphs[0]
    pb2.paragraph_format.space_after = Pt(0)
    rb2 = pb2.add_run("INITIATING COVERAGE — BUY (TARGET €31.00)  |  GENERATIONAL TROUGH VALUATION MEETS 3DEXPERIENCE & LIFE SCIENCES INFLECTION")
    rb2.font.name = "Calibri"
    rb2.font.size = Pt(8.3)
    rb2.font.color.rgb = RGB_NAVY
    rb2.bold = True

    p_sp2 = doc.add_paragraph()
    p_sp2.paragraph_format.space_before = Pt(1.5)
    p_sp2.paragraph_format.space_after = Pt(0)

    # 4 Quantified Tearsheet Bullets (concise high-density 1-page fit)
    p1_bullets = [
        "**Initiate at BUY with a €31.00 12M Price Target (+36.9% price upside; +38.1% total return).** At €22.65 (USD 24.85 DASTY ADR), Dassault Systèmes trades at 14.0x EV/LTM IFRS EBITDA (12.3x FY27E) and 17.2x FY26E Non-IFRS P/E — a 40% discount to global engineering software peers (23.3x median EBITDA) and ~48% below Schneider Electric's Oct 2026 USD 24.2B (8.8x Rev) bid for PTC. Our blended target (50% DCF Perp €33.04 / 25% DCF Exit €30.39 / 25% Comps €27.66) yields €31.03 raw (€31.00 rounded) with a ~5:1 Bull/Bear skew (€42.00 vs. €21.00).",
        "**Q3 2026 operational inflection and 2026 CMD roadmap anchor FY27E–FY30E re-acceleration.** After two years of European auto capex digestion, Q3 2026 delivered +5% cc revenue, +25% 3DEXPERIENCE (46% eligible share), +14% Cloud (28% of SW), +150 bps Non-IFRS margin to 31.6%, and €4.50B Group ARR (+6% cc). Base Case projects a +6.7% FY25A–30E IFRS revenue CAGR reaching €8.07B in FY29E (beating >€8.0B CMD target) and €1.75 FY29E Non-IFRS EPS [ASSUMPTION].",
        "**All-cash ArisGlobal acquisition (USD 1.8B) and Medidata stabilization catalyze Life Sciences recovery.** Closed Sep 2026, ArisGlobal adds ~USD 175M of AI-native regulatory/safety SaaS (LifeSphere/NavaX) under new Life Sciences CEO Dr. Ashwini Zenooz (ex-Salesforce HLS). With Medidata stabilizing flat YoY in Q3 2026, we model Life Sciences rebounding +14.0% in FY27E and +8.2% in FY28E–30E while retaining +€1.05B net cash and an S&P 'A' rating [ASSUMPTION].",
        "**Fortress 84% recurring software model & disciplined IFRS cash flow underpin downside protection.** Keeping SBC strictly expensed in IFRS EBIT and DCF UFCF, Dassault generates €11.77B in cumulative FY26E–30E levered FCF (€2.01B FY26E → €2.75B FY30E; >30% margin). Key risks: EU automotive weakness, Veeva clinical competition, ArisGlobal integration, FX volatility, and GIMD >50% voting control precluding hostile M&A.",
    ]
    for btxt in p1_bullets:
        bp_i = add_bullet_p(doc, btxt, symbol="■", font_size=7.6, space_after=1.5)
        bp_i.paragraph_format.line_spacing = 1.04

    # Page 1 Financial & Valuation Summary Table (10 single-line rows fitting 100% on Page 1)
    p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Financial & Valuation Summary (€M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    ev_cur = float(ws_val["B18"].value)
    p1_rows = [
        ["Total IFRS Revenue (€M)"] + [fmt_num(ws_is.cell(8, c).value, "m0") for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_num(ws_is.cell(9, c).value, "pct") for c in p1_cols],
        ["IFRS Gross Margin (%)"] + [fmt_num(ws_is.cell(14, c).value, "pct") for c in p1_cols],
        ["IFRS EBITDA (€M, SBC Expensed)"] + [fmt_num(ws_is.cell(47, c).value, "m0") for c in p1_cols],
        ["IFRS EBITDA Margin (%)"] + [fmt_num(ws_is.cell(48, c).value, "pct") for c in p1_cols],
        ["IFRS / Non-IFRS Diluted EPS (€)"] + [f"{fmt_num(ws_is.cell(39, c).value, 'eur')} / {fmt_num(ws_is.cell(60, c).value, 'eur')}" for c in p1_cols],
        ["Levered Free Cash Flow (€M)"] + [fmt_num(ws_cf.cell(33, c).value, "m0") for c in p1_cols],
        ["EV / IFRS Revenue (x, at €22.65)"] + [fmt_num(ev_cur / float(ws_is.cell(8, c).value), "x") for c in p1_cols],
        ["EV / IFRS EBITDA (x, at €22.65)"] + [fmt_num(ev_cur / float(ws_is.cell(47, c).value), "x") for c in p1_cols],
        ["Non-IFRS P/E (x, at €22.65)"] + [fmt_num(cur_p / float(ws_is.cell(60, c).value), "x") for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.50, 0.90, 0.90, 0.90, 0.90, 0.90],
        right_align_from=1, bold_rows=[0, 3, 5, 6], highlight_rows=[0, 5],
        font_size=7.2,
        source="Dassault Systèmes FY23–FY25 Releases, 2025 URD, Q3 2026 Release (Oct 28, 2026); FY26E–27E Base Case model [ASSUMPTION]. IFRS & Non-IFRS reconciled in Section 3."
    )
    doc.paragraphs[-1].paragraph_format.space_after = Pt(0)
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=50, right=50)

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    h_toc = add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    h_toc.paragraph_format.page_break_before = True
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rt = p_toc_note.add_run("Contents update automatically upon LibreOffice/Word field refresh. All exhibits tie directly to DASTY_Financial_Model_2026-11-30.xlsx (1,604 formulas, 0 errors).")
    rt.font.name = "Calibri"
    rt.font.size = Pt(8.5)
    rt.font.color.rgb = RGB_GRAY
    rt.italic = True

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Clean static executive navigation table below the TOC field for immediate visual readability
    toc_map = [
        ["Page 1", "Initiating Coverage Tearsheet", "BUY Rating, €31.00 Target (+36.9%), Figure 1 Stock Chart, 4 Thesis Bullets, Summary Table"],
        ["Section 1", "Investment Thesis & Comprehensive Risk Assessment", "4 Quantified Thesis Pillars, Disconfirming Evidence & Kill Criteria, 12 Risks Across 4 Categories"],
        ["Section 2", "Company 101: Business, History, Governance & Strategy", "45-Year History, Executive Bios, Product Portfolio, 3-Channel GTM, Industry, Peers & TAM"],
        ["Section 3", "Financial Analysis, Projections & Scenario Modeling", "FY22A–FY30E Revenue Disaggregation, IFRS vs. Non-IFRS IS, Cash Flow, Balance Sheet, Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis & 12-Month Price Target", "EUR Nominal WACC (7.62%), EOY DCF (Perp & Exit), 5×5 Sensitivities, 9-Peer Comps, M&A Floor, Football Field"],
        ["Appendix A", "Extended Financial Model Tables", "Complete Historical & Projected Balance Sheet, Cash Flow & Credit Efficiency Extracts"],
        ["Appendix B", "Data Sources & References", "Primary Filings, Press Releases, Sovereign Yields & Industry Sources (Clickable Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory Draft Notice, Non-Advice Disclaimer, Assumption Policy & Analyst Sign-Off Block"],
    ]
    add_styled_table(
        doc, ["Section", "Report Chapter", "Key Analytical Deliverables & Model Exhibits"], toc_map,
        col_widths=[0.95, 2.35, 3.70], right_align_from=99, font_size=8.3,
        caption="Report Structure & Analytical Roadmap"
    )

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & COMPREHENSIVE RISK ASSESSMENT
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & COMPREHENSIVE RISK ASSESSMENT", level=1)

    add_section_heading(doc, "1.1 Core Investment Thesis: Four Quantified Pillars", level=2)
    add_body_p(
        doc,
        "We initiate coverage of **Dassault Systèmes SE (EPA: DSY.PA / OTCMKTS: DASTY)** with a **BUY** rating and a **12-month Price Target of €31.00** per ordinary share (**USD 34.01** per 1:1 ADR), implying **+36.9% price upside** (**+38.1% total return** including the 1.24% FY26E dividend yield) from the November 27, 2026 close of **€22.65**. Following a 56% share-price drawdown from December 2021 highs (€51.80), the market currently prices Dassault Systèmes like a structurally impaired legacy vendor at **14.0x EV/LTM IFRS EBITDA** (**12.3x FY27E**) and **4.6x EV/LTM Revenue**. Our fundamental research and integrated 9-tab financial model indicate that the cyclical headwinds of 2024–2025 are inflecting into a multi-year compounding cycle driven by four pillars:"
    )

    thesis_pillars = [
        "**Pillar 1 — 3DEXPERIENCE Platform & Cloud Subscription Compounding (46% Eligible Penetration, 84% Recurring SW):** Dassault Systèmes is crossing the tipping point of its multi-year cloud and subscription transition. In Q3 2026, flagship 3DEXPERIENCE software surged +25% YoY cc to reach 46% of eligible software revenue (up from 39% in FY24), while 3DEXPERIENCE Cloud expanded +46% in 9M 2026. Recurring software reached 84% of software revenue (Group ARR €4.50B, +6% cc), with Subscription ARR (SARR) hitting 50% of recurring revenue and growing >2x faster than total ARR. We model recurring software expanding from 81.9% in FY25A to 88.5% by FY30E and Group ARR compounding at +8.8% CAGR to €6.85B [ASSUMPTION].",
        "**Pillar 2 — Life Sciences Inflection via Medidata Stabilization & USD 1.8B ArisGlobal Synergy:** Life Sciences (18.3% of LTM SW; ~21%–22% pro forma) was the primary drag on group valuation during 2023–2025 as post-COVID clinical trial volumes reset. Q3 2026 marked clear stabilization: Medidata reached flat YoY growth with management guiding positive growth from Q4 2026 onward, bolstered by the July 2026 launch of AI-native Medidata Plus. Concurrently, the September 2026 all-cash closing of ArisGlobal (USD 175M 2026E rev; Year-1 EPS accretive) pairs Medidata's ~40% Phase III EDC market share with LifeSphere/NavaX regulatory pharmacovigilance under newly recruited Life Sciences CEO Dr. Ashwini Zenooz (who previously scaled Salesforce Healthcare & Life Sciences to USD 2.5B ARR). We model Life Sciences accelerating to +14.0% in FY27E and +8.2% CAGR in FY28E–FY30E [ASSUMPTION].",
        "**Pillar 3 — Industrial AI & Physical AI Monetization (3D UNIV+RSES Hybrid Pricing):** Unlike horizontal seat-based SaaS threatened by generative AI, industrial engineering and biopharma require deterministic physics certification and regulatory auditability. Through 3D UNIV+RSES, proprietary Industry World Models, and deep partnerships with NVIDIA (Omniverse + DELMIA humanoid robotics with Audi) and Mistral AI, Dassault introduced a hybrid seat + capped-usage Virtual Companion pricing model at its November 17, 2026 Capital Markets Day. Early AI bookings have already reached ~€50M annual run-rate, expanding Dassault's addressable wallet from engineering software licenses into corporate R&D labor and physical prototyping budgets.",
        "**Pillar 4 — Generational Trough Valuation & Scarcity Value Post-PTC Takeout (~5:1 Bull/Bear Skew):** Schneider Electric's October 5, 2026 USD 24.2B (8.8x LTM Revenue / 23.2x LTM EBITDA, +42.3% premium) all-cash acquisition of direct PLM rival PTC removes Dassault's closest pure-play public competitor and underscores extreme strategic scarcity value. Even assigning 0% M&A weight (given GIMD's >50% voting control), Dassault trades at a 40% EV/EBITDA discount to global peers despite above-median 32.9% IFRS EBITDA margins, +€1.05B net cash, and >€2.0B annual levered FCF — limiting our stressed Bear Case to €21.00 (-7.3%) vs. €42.00 (+85.4%) in our Bull Case.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, symbol="■", font_size=9.3, space_after=4.5)

    add_chart(
        doc, "chart_05_recurring_cloud_mix_evolution.png",
        "Figure 5 — Software Revenue Quality: Recurring Mix, Cloud Penetration & Group ARR Compounding (FY22A–FY30E)",
        "Dassault Systèmes FY22–Q3 2026 Earnings Releases; Base Case Revenue Model [ASSUMPTION].",
        width_inches=5.9
    )

    add_section_heading(doc, "1.2 Disconfirming Evidence & Explicit Thesis Kill Criteria", level=2)
    add_body_p(
        doc,
        "Maintaining analytical objectivity requires weighing disconfirming evidence honestly. Bears rightly point to: (1) repeated annual guidance reductions during FY2024–FY2025 (including Q4 2025 decelerating to +1% cc); (2) persistent Life Sciences underperformance (-2% cc in 9M 2026) while direct rival Veeva Systems grew +17.6% LTM; (3) elevated Goodwill & Intangibles reaching €8,662.7M (53.3% of Q3 2026 total assets) after the USD 1.8B ArisGlobal purchase; and (4) GIMD's controlling voting block eliminating hostile takeover optionality. We would **downgrade or exit our BUY rating** if any of the following kill criteria materialize:"
    )
    kill_rows = [
        ["ARR / Core PLM Deceleration", "Group ARR growth slows below +4.0% cc for two consecutive quarters, or 3DEXPERIENCE growth drops below +10% cc."],
        ["Life Sciences Failure to Inflect", "Medidata fails to post positive YoY cc growth by H1 2027, or Top 20 pharma EDC defections to Veeva Vault accelerate."],
        ["ArisGlobal Integration / Impairment", "ArisGlobal integration dilutes Life Sciences margins or triggers goodwill impairment risk on the €8.66B intangible base."],
        ["CMD 2029 Guidance Walk-Back", "Management trims FY2027 guidance or abandons its Nov 2026 CMD 2029 targets (>€8.0B revenue / €1.80 Non-IFRS EPS)."],
    ]
    add_styled_table(
        doc, ["Kill Criterion", "Objective Trigger Requiring Thesis Re-Evaluation / Downgrade"], kill_rows,
        col_widths=[1.95, 5.05], right_align_from=99, font_size=8.3,
        caption="Table 1 — Thesis Monitoring & Explicit Kill Criteria"
    )

    # Pull Section 9 Risk Assessment verbatim from Task 1 Research Document
    t1_secs = parse_md_sections(TASK1_MD)
    add_section_heading(doc, "1.3 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", level=2)
    if "9. COMPREHENSIVE RISK ASSESSMENT" in t1_secs:
        render_md_lines(doc, t1_secs["9. COMPREHENSIVE RISK ASSESSMENT"], font_size=9.2)

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & COMPETITIVE POSITIONING (COMPANY 101)", level=1)

    company_sections = [
        ("1. COMPANY OVERVIEW", "2.1 Business Overview & Revenue Architecture", None),
        ("2. COMPANY HISTORY & STRATEGIC EVOLUTION", "2.2 Company History & 45-Year Strategic Evolution",
         ("chart_06_company_milestones_timeline.png",
          "Figure 6 — Dassault Systèmes 45-Year Strategic Evolution & Landmark M&A Timeline (1981–2026)",
          "Dassault Systèmes Corporate History, 2025 URD, ArisGlobal PR (Jul 2026), CMD 2026 Release (Nov 17, 2026).")),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Executive Leadership & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES PORTFOLIO", "2.4 Products, Platforms & AI-Native 3D UNIV+RSES Portfolio",
         ("chart_08_product_portfolio_mix.png",
          "Figure 7 — Product Line Disaggregation (LTM Q3 2026) & Pro Forma End-Market Diversification",
          "Dassault Systèmes Q3 2026 Release (Oct 28, 2026) & 2025 URD sector disclosures [ASSUMPTION].")),
        ("5. CUSTOMERS, INDUSTRIES & GO-TO-MARKET", "2.5 Customers, End-Markets & Three-Channel Go-to-Market", None),
        ("6. INDUSTRY OVERVIEW & STRUCTURAL TRENDS", "2.6 Industry Structure, Secular Drivers & 2025–2026 M&A Consolidation", None),
        ("7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT", "2.7 Competitive Landscape, Peers & Moat Assessment",
         ("chart_16_competitive_positioning_matrix.png",
          "Figure 14 — Competitive Positioning Matrix: PLM Platform Breadth vs. Physics & AI Moat Depth",
          "Internal strategic positioning synthesis [ASSUMPTION]; equity market caps via yfinance (Nov 27, 2026).")),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.8 Addressable Market Opportunity (TAM / SAM / SOM)",
         ("chart_15_tam_sam_som_evolution.png",
          "Figure 13 — Global Virtual Twin & Life Sciences Software TAM / SAM / SOM Expansion (2026E–2030E)",
          "Dassault Systèmes CMD 2026, ArisGlobal Release (Jul 2026), CIMdata/Cambashi synthesis [ASSUMPTION].")),
    ]

    for md_key, sec_title, chart_spec in company_sections:
        add_section_heading(doc, sec_title, level=2)
        if md_key in t1_secs:
            render_md_lines(doc, t1_secs[md_key], font_size=9.2)
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_inches=5.85)
        if md_key == "7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT":
            add_chart(
                doc, "chart_18_peer_operating_benchmark.png",
                "Figure 15 — Global Peer Operating Profitability Benchmark: LTM EBITDA & Levered FCF Margins",
                "DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance as of Nov 27, 2026.",
                width_inches=5.9
            )

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    # 3.1 Historical Performance & Revenue Disaggregation
    add_section_heading(doc, "3.1 Historical Financial Performance & Revenue Model (FY22A–FY30E)", level=2)
    add_body_p(
        doc,
        "Between FY2022A and FY2025A, Dassault Systèmes grew IFRS revenue from **€5,665.3M** to **€6,235.8M** (+3.2% reported CAGR, weighed down by FX headwinds including -€191.9M in FY25 and post-COVID Life Sciences digestion), while expanding recurring software share from **78.4%** to **81.9%** and maintaining **83.6%–84.2%** IFRS gross margins. LTM Q3 2026A revenue reached **€6,298.1M** (+1.0% vs. FY25A) as Q3 2026 accelerated to +5% cc revenue growth and +25% 3DEXPERIENCE growth. Our Base Case forecast projects consolidated IFRS revenue expanding at a **+6.7% FY25A–FY30E CAGR** to **€6,447.3M** in FY26E (+3.4%, within management's raised €6,399M–€6,459M guidance), **€6,964.4M** in FY27E (+8.0%, capturing three incremental quarters of ArisGlobal plus Medidata recovery), **€8,073.4M** in FY29E (surpassing management's >€8.0B CMD target), and **€8,625.9M** by FY30E [ASSUMPTION]."
    )

    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 2 — Consolidated IFRS Revenue (€M) & YoY Growth Trajectory (FY22A–FY30E)",
        "Dassault Systèmes FY22–FY25 Releases & 2025 URD; FY26E–FY30E Base Case Income Statement [ASSUMPTION].",
        width_inches=5.85
    )

    # Revenue Disaggregation Table from Excel (FY22A, FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY29E, FY30E)
    rev_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    rev_hdrs = ["Revenue Model (€M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows_spec = [
        ("Industrial Innovation", 6, "m0"),
        ("Life Sciences (incl. ArisGlobal)", 8, "m0"),
        ("Mainstream Innovation", 10, "m0"),
        ("Software Revenue (IFRS)", 15, "m0"),
        ("Services Revenue (IFRS)", 17, "m0"),
        ("Total Revenue (IFRS)", 19, "m0"),
        ("YoY Growth %", 20, "pct"),
        ("Recurring Sub. & Support (€M)", 30, "m0"),
        ("Recurring % of Software", 38, "pct"),
        ("Cloud % of Software", 39, "pct"),
        ("Americas Software (€M)", 44, "m0"),
        ("Europe / EMEA Software (€M)", 46, "m0"),
        ("Asia / APAC Software (€M)", 48, "m0"),
    ]
    rev_tbl_rows = []
    for lbl, r_idx, k in rev_rows_spec:
        rev_tbl_rows.append([lbl] + [fmt_num(ws_rev.cell(r_idx, c).value, k) for c in rev_cols])
    add_styled_table(
        doc, rev_hdrs, rev_tbl_rows,
        col_widths=[1.80] + [0.52] * 10, right_align_from=1,
        bold_rows=[3, 5, 7], highlight_rows=[5], font_size=7.0,
        caption="Table 2 — Revenue Model Disaggregation by Product Line, Activity & Geography (FY22A–FY30E, €M)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Revenue Model tab, Base Case = 2). All product, activity, and geographic subtotals reconcile with 0.00 variance."
    )

    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 — Revenue Disaggregation by Product Line & Services (FY22A–FY30E, Stacked Area)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Revenue Model tab); FY26E–FY30E Base Case [ASSUMPTION].",
        width_inches=5.9
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 — Software Revenue by Geography: Americas, Europe/EMEA & Asia/APAC (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Revenue Model tab); FY26E–FY30E Base Case [ASSUMPTION].",
        width_inches=5.9
    )

    # 3.2 Projection Assumptions & Profitability Bridge
    add_section_heading(doc, "3.2 Key Forecast Assumptions (FY26E–FY30E) & Operating Leverage", level=2)
    add_body_p(
        doc,
        "Our Base Case 5-year projections (`Case = 2`) are deliberately calibrated slightly below management's aspirational CMD 2029 EPS target (€1.75 modeled vs. €1.80 CMD goal) to embed analytical conservatism while capturing structural margin expansion as revenue mix shifts toward recurring cloud subscriptions and acquired intangible amortization steps down:"
    )
    assump_bullets = [
        "**Product-Line Drivers [ASSUMPTION]:** Industrial Innovation accelerates from +2.8% in FY26E (European auto trough) to +6.5% in FY27E and +7.2% average in FY28E–FY30E (+6.2% 5Y CAGR) on 3DEXPERIENCE migration (>65% eligible share by FY30E) and Industrial AI usage. Life Sciences stabilizes flat (0.0%) in FY26E (including ~€38M Q4 ArisGlobal stub), jumps +14.0% in FY27E on full-year ArisGlobal consolidation (~+11 pts) plus Medidata recovery, and compounds +8.2% in FY28E–FY30E (+7.6% 5Y CAGR). Mainstream Innovation compounds +7.7% 5Y CAGR on SOLIDWORKS subscription transition and Centric AI. Services growth is disciplined at +5.2%/yr (~9% of total revenue).",
        "**Geographic Mix [ASSUMPTION]:** Americas expands from 39.4% of software revenue (FY25A) to 41.4% (FY30E, +7.9% CAGR) boosted by US-heavy ArisGlobal and Medidata recovery; Asia/APAC grows +7.9% CAGR to 23.3% share; Europe/EMEA grows more conservatively at +5.1% CAGR (35.3% share by FY30E) reflecting cautious European automotive capex.",
        "**Gross Margin & OpEx Operating Leverage [ASSUMPTION]:** IFRS gross margin (ex-acquired intangible amortization) edges up +102 bps from 83.7% (FY25A) to 84.8% (FY30E) as higher-margin software reaches 91.1% of revenue. R&D stays heavily funded at 20.3% of revenue in FY30E (vs. 21.2% FY25A) to support 3D UNIV+RSES and Industry World Models, while Marketing & Sales leverages -183 bps (27.2% → 25.4%) on renewal efficiency and G&A leverages -80 bps (7.4% → 6.6%) post-ArisGlobal integration.",
        "**Strict SBC Expensing & Acquired Intangible Roll-Off [ASSUMPTION]:** Stock-Based Compensation & French employer social charges are modeled at €116.0M in FY26E (per guidance) and 2.0% of revenue in FY27E–FY30E, strictly expensed inside IFRS EBIT and DCF UFCF. Acquired intangible amortization temporarily ticks up from €337.6M (FY25A) to €375.0M (FY27E) following ArisGlobal PPA before tapering toward €285.0M by FY30E — driving +714 bps of IFRS EBIT margin expansion (21.7% → 28.9%) and +503 bps of IFRS EBITDA margin expansion (30.4% → 35.4%).",
        "**Tax Rate, CapEx & Working Capital [ASSUMPTION]:** Effective IFRS tax rate is modeled conservatively at 20.5% (above the 18.9% FY23–25 average to account for French fiscal surcharges while retaining CIR R&D and IP Box credits). CapEx stays asset-light at 2.6% of revenue (€168M–€224M/yr). Negative working capital from upfront annual subscription/maintenance billings (Contract Liabilities growing from €1,536M to €2,574M) generates +€139M–€217M/yr of operating cash inflows.",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab, symbol="▪", font_size=9.1, space_after=3.5)

    # Full Income Statement & Non-IFRS Reconciliation Table
    is_rows_spec = [
        ("Total Revenue (IFRS)", 8, "m0"),
        ("IFRS Gross Profit", 13, "m0"),
        ("Gross Margin %", 14, "pct"),
        ("Research & Development (incl. SBC)", 15, "m0"),
        ("Marketing & Sales (incl. SBC)", 17, "m0"),
        ("General & Administrative (incl. SBC)", 19, "m0"),
        ("Amort. of Acquired Intangibles", 21, "m0"),
        ("IFRS Operating Income (EBIT)", 24, "m0"),
        ("IFRS EBIT Margin %", 25, "pct"),
        ("IFRS EBITDA (SBC Expensed)", 47, "m0"),
        ("IFRS EBITDA Margin %", 48, "pct"),
        ("Financial Income / (Loss), net", 28, "m0"),
        ("Income Tax Expense", 30, "m0"),
        ("IFRS Net Income (Parent)", 34, "m0"),
        ("IFRS Diluted EPS (€)", 39, "eur"),
        ("Memo: Non-IFRS Operating Income", 57, "m0"),
        ("Memo: Non-IFRS Operating Margin %", 58, "pct"),
        ("Memo: Non-IFRS Diluted EPS (€)", 60, "eur"),
    ]
    is_tbl_rows = [[lbl] + [fmt_num(ws_is.cell(r_idx, c).value, k) for c in rev_cols] for lbl, r_idx, k in is_rows_spec]
    add_styled_table(
        doc, ["Income Statement (€M, ex. EPS)"] + rev_hdrs[1:], is_tbl_rows,
        col_widths=[1.80] + [0.52] * 10, right_align_from=1,
        bold_rows=[0, 1, 7, 9, 13, 14, 15, 17], highlight_rows=[7, 9, 17], font_size=6.9,
        caption="Table 3 — Consolidated EU-IFRS Income Statement & Explicit Non-IFRS Reconciliation (FY22A–FY30E)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Income Statement tab). SBC strictly expensed in IFRS EBIT/EBITDA; reconciled explicitly to Non-IFRS."
    )

    add_chart(
        doc, "chart_10_gross_margin_profile.png",
        "Figure 8 — IFRS Gross Profit (€M) & Gross Margin (%) Resilience (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Income Statement tab); FY26E–FY30E Base Case [ASSUMPTION].",
        width_inches=5.85
    )
    add_chart(
        doc, "chart_11_ebit_ebitda_margins.png",
        "Figure 9 — Operating Margin Expansion: IFRS EBIT, IFRS EBITDA & Management Non-IFRS Margins (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Income Statement tab). IFRS margins strictly keep SBC expensed.",
        width_inches=5.85
    )
    add_chart(
        doc, "chart_23_opex_operating_leverage.png",
        "Figure 16 — Operating Expense Intensity (% of Revenue): R&D, Marketing & Sales, G&A & SBC (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Income Statement tab); Base Case [ASSUMPTION].",
        width_inches=5.85
    )

    # 3.3 Cash Flow, Balance Sheet & Capital Allocation
    add_section_heading(doc, "3.3 Cash Flow Compounding, Balance Sheet Fortress & Capital Allocation", level=2)
    add_body_p(
        doc,
        "Cash conversion is one of Dassault Systèmes' most compelling institutional attributes. Even after funding the **€1,538.7M** net cash outflow for ArisGlobal in Q3 2026, Dassault closed September 30, 2026 with **€3,814.0M** in cash and **€2,765.1M** in gross financial borrowings (**+€1,048.9M net cash**), **1.33x gross debt/IFRS EBITDA**, an undrawn **€750M RCF** maturing June 2031 (expandable to €1.25B, zero financial covenants), and an **S&P 'A' (Stable)** credit rating. In our Base Case, IFRS Operating Cash Flow expands from **€1,629.7M** in FY25A to **€2,176.4M** in FY26E, **€2,755.5M** in FY29E (comfortably clearing management's ~€2.5B CMD target), and **€2,972.8M** in FY30E, generating **€11.77 billion** in cumulative FY26E–FY30E Levered Free Cash Flow (30.5%–31.9% FCF margin). After funding progressive dividends (€0.28 → €0.40/sh; €2.01B 5Y cumulative), stepped-up share repurchases (€1.80B 5Y cumulative), and scheduled bond amortizations (€500M in FY29E), net cash rebuilds to **€7.69B** by FY30E while ROIC widens from **14.8%** (FY25A) to **30.4%** (FY30E) — nearly 4x its 7.62% EUR WACC [ASSUMPTION]."
    )

    add_chart(
        doc, "chart_12_free_cash_flow_conversion.png",
        "Figure 10 — Cash Flow Compounding: IFRS CFO, Levered FCF & CMD 2029 ~€2.5B Target (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); CMD 2026 Release (Nov 17, 2026).",
        width_inches=5.9
    )
    add_chart(
        doc, "chart_13_eps_and_cash_returns.png",
        "Figure 11 — IFRS vs. Non-IFRS Diluted EPS Compounding & Post-ArisGlobal Net Cash Build (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Income Statement & Balance Sheet tabs); Base Case [ASSUMPTION].",
        width_inches=5.9
    )
    add_chart(
        doc, "chart_25_roic_and_balance_sheet.png",
        "Figure 17 — Capital Efficiency (ROIC vs. WACC Spread) & Conservative Gross Leverage (FY22A–FY30E)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Balance Sheet & WACC tabs); Base Case [ASSUMPTION].",
        width_inches=5.9
    )

    # 3.4 Bear / Base / Bull Scenario Analysis
    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(
        doc,
        "A single workbook-wide scenario switch (`Scenarios!C4`: 1 = Bear, 2 = Base, 3 = Bull) drives every operating statement, cash flow, balance sheet, and valuation tab in `DASTY_Financial_Model_2026-11-30.xlsx` with Balance Sheet Check = 0.00 across all three scenarios. Weighting Bear (20%), Base (60%), and Bull (20%) produces a probability-weighted expected value of **€31.20** (USD 34.23 ADR), corroborating our **€31.00** Base Case Price Target and demonstrating a highly favorable **~5:1 upside-to-downside skew**:"
    )
    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "20%", "+3.1%", "€7,069M", "22.8%", "€1.33", "€21.00", "USD 23.04", "-7.3% (Hold)"],
        ["Base Case (Case = 2)", "60%", "+6.7%", "€8,073M", "28.9%", "€1.75", "€31.00", "USD 34.01", "+36.9% (Buy)"],
        ["Bull Case (Case = 3)", "20%", "+9.4%", "€8,877M", "33.4%", "€2.13", "€42.00", "USD 46.08", "+85.4% (Buy)"],
        ["Probability-Weighted EV", "100%", "+6.5%", "€8,033M", "28.6%", "€1.74", "€31.20", "USD 34.23", "+37.7% (Buy)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "25–30E CAGR", "FY29E Rev", "FY30E EBIT%", "FY29E NI-EPS", "Target (€)", "ADR (USD)", "12M Return"],
        sc_tbl_rows,
        col_widths=[1.40, 0.48, 0.72, 0.75, 0.75, 0.75, 0.65, 0.75, 0.75],
        right_align_from=1, bold_rows=[1, 3], highlight_rows=[1, 3], font_size=7.6,
        caption="Table 4 — Bear / Base / Bull Scenario Financial Outputs & Probability-Weighted Target",
        source="Live 3-case LibreOffice verification of DASTY_Financial_Model_2026-11-30.xlsx (Scenarios, DCF & Valuation Summary tabs) [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_14_scenario_revenue_ebit_paths.png",
        "Figure 12 — Bear / Base / Bull Scenario Trajectories (Revenue Path, FY30E EBIT Margin & FY29E Non-IFRS EPS)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Scenarios tab, verified across Cases 1–3) [ASSUMPTION].",
        width_inches=5.9
    )

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "4.1 Weighted Average Cost of Capital (EUR Nominal WACC = 7.62%)", level=2)
    add_body_p(
        doc,
        "We derive a **EUR-nominal WACC of 7.62%** (`7.6245%`) using **3-tranche gross capitalization weights (`E + D + P`, excluding NCI)** so that Dassault Systèmes' +€1.05B net cash position never produces an artificial negative debt weight. Matching EUR-nominal WACC to EUR-nominal IFRS cash flows ensures full currency consistency (at November 27, 2026 sovereign yields, 7.62% EUR WACC equates to ~9.29% USD WACC given the 167 bps US 10Y Treasury [4.94%] vs. German 10Y Bund [3.27%] spread)."
    )
    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund, EUR)", "Rf", fmt_num(ws_wacc["C6"].value, "pct2"), "Investing.com (2026-11-27 close: 3.2683%)"],
        ["Raw 5Y Monthly Equity Beta (Global Bench.)", "β_raw", f"{float(ws_wacc['C7'].value):.3f}", "Conservative global beta above raw CAC 40 beta (0.564) [ASSUMPTION]"],
        ["Blume-Adjusted Equity Beta (0.67×Raw+0.33)", "β_adj", f"{float(ws_wacc['C8'].value):.4f}", "Institutional mean-reversion reflecting industrial OEM cyclicality"],
        ["EUR / France Equity Risk Premium", "ERP", fmt_num(ws_wacc["C9"].value, "pct2"), "Damodaran Western Europe + France OAT–Bund spread [ASSUMPTION]"],
        ["Cost of Equity (CAPM, EUR Nominal)", "Ke", fmt_num(ws_wacc["C10"].value, "pct2"), "Rf + β_adj × ERP (equivalent to ~9.7% USD Ke)"],
        ["Pre-Tax Marginal Cost of Debt (10Y EUR)", "Kd", fmt_num(ws_wacc["C14"].value, "pct2"), "DSY Jun 2026 3.375% 5Y bond / S&P 'A' 10Y curve (+68 bps) [ASSUMPTION]"],
        ["France Statutory Marginal Tax Rate", "t", fmt_num(ws_wacc["C15"].value, "pct2"), "25.0% statutory CIT + 3.3% surtax"],
        ["After-Tax Cost of Debt", "Kd(1−t)", fmt_num(ws_wacc["C16"].value, "pct2"), "Interest tax shield at statutory marginal rate"],
        ["Gross Capitalization Weights (E / D / P)", "We / Wd", f"{float(ws_wacc['C25'].value)*100:.2f}% / {float(ws_wacc['C26'].value)*100:.2f}%", "Equity €30,020.3M | Gross Debt €2,765.1M | Pref €0.0M (Sum = 100.0%)"],
        ["Weighted Average Cost of Capital (EUR)", "WACC", fmt_num(ws_wacc["C30"].value, "pct2"), "Named Range DCF_WACC linked live into DCF!C21"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Symbol", "Value", "Source / Methodology Notes"], wacc_rows,
        col_widths=[2.25, 0.65, 0.90, 3.20], right_align_from=2,
        bold_rows=[4, 7, 9], highlight_rows=[9], font_size=7.9,
        caption="Table 5 — EUR Nominal WACC Build (3-Tranche Gross Capitalization Basis)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (WACC tab), Investing.com, yfinance (as of Nov 27, 2026)."
    )

    add_section_heading(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    add_body_p(
        doc,
        "Our Base Case DCF discounts **5-year explicit Unlevered Free Cash Flows (FY26E–FY30E)** — with **SBC strictly expensed** inside IFRS EBIT — on a conservative **End-of-Year (EOY, t = 1..5)** basis at **7.62% EUR WACC**, generating **€8,553.2M** in explicit UFCF present value. Under our primary **Perpetuity Growth method (50% target weight)** at `g = 2.50%` (strictly below the 3.27% German 10Y Bund), PV of Terminal Value equals **€34,194.1M**, yielding Implied Enterprise Value of **€42,747.3M**, Implied Equity Value of **€43,790.8M** (after adding +€1,048.9M Q3 26A net cash and deducting €5.4M NCI; operating leases are excluded from gross debt since lease expense is already deducted in UFCF), and an Implied Share Price of **€33.04** (**USD 36.25** ADR; **+45.9%** upside). Cross-checking via our **Terminal Exit Multiple method (25% target weight)** at a conservative **14.5x FY30E IFRS EBITDA** (€3,054.9M — a 38% discount to peer median 23.3x LTM EBITDA) produces **€30.39/sh** (**USD 33.34** ADR; **+34.2%** upside; implied `g = 1.94%`)."
    )
    add_body_p(
        doc,
        "**Terminal Value Concentration Diagnostic Disclosure:** Terminal Value accounts for **80.0%** of Enterprise Value in our Perpetuity Growth DCF (**78.2%** in our Exit Multiple DCF), exceeding the 50%–70% mature-company diagnostic band. In strict accordance with research integrity standards, we do **not** manipulate WACC or terminal growth to force TV/EV below 70%. An ~80% TV weight is economically normal for an 84%-recurring European enterprise software compounder discounted at 7.62% EUR WACC over a 5-year explicit window during an early-stage growth inflection (ArisGlobal integration + 3DEXPERIENCE cloud migration). Tight cross-validation against our 14.5x Exit Multiple (€30.39) and near-term FY27E Trading Comps (€27.66) confirms intrinsic value is solidly anchored in near-term cash earnings."
    )

    # Explicit UFCF + Valuation Bridge Table
    dcf_cols = [2, 3, 4, 5, 6, 7]  # FY25A..FY30E on DCF sheet
    dcf_rows = [
        ["Total Revenue (IFRS)"] + [fmt_num(ws_dcf.cell(25, c).value, "m") for c in dcf_cols],
        ["IFRS EBIT (SBC Expensed)"] + [fmt_num(ws_dcf.cell(26, c).value, "m") for c in dcf_cols],
        ["Less: Cash Taxes on EBIT (20.5%)"] + [fmt_num(ws_dcf.cell(28, c).value, "m") for c in dcf_cols],
        ["NOPAT"] + [fmt_num(ws_dcf.cell(29, c).value, "m") for c in dcf_cols],
        ["Plus: Total D&A"] + [fmt_num(ws_dcf.cell(30, c).value, "m") for c in dcf_cols],
        ["Less: Capital Expenditures"] + [fmt_num(ws_dcf.cell(31, c).value, "m") for c in dcf_cols],
        ["Plus / (Less): Change in NWC"] + [fmt_num(ws_dcf.cell(32, c).value, "m") for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_num(ws_dcf.cell(33, c).value, "m") for c in dcf_cols],
        ["UFCF Margin (% of Revenue)"] + [fmt_num(ws_dcf.cell(34, c).value, "pct") for c in dcf_cols],
        ["Memo: IFRS EBITDA (SBC Exp.)"] + [fmt_num(ws_dcf.cell(35, c).value, "m") for c in dcf_cols],
        ["EOY Discount Factor (7.62% WACC)", "—"] + [f"{float(ws_dcf.cell(37, c).value):.4f}" for c in dcf_cols[1:]],
        ["PV of Explicit UFCF (€M)", "—"] + [fmt_num(ws_dcf.cell(38, c).value, "m") for c in dcf_cols[1:]],
    ]
    add_styled_table(
        doc, ["DCF UFCF Build (€M) [ASSUMPTION]", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        dcf_rows, col_widths=[2.32] + [0.78] * 6, right_align_from=1,
        bold_rows=[1, 3, 7, 11], highlight_rows=[7, 11], font_size=7.6,
        caption="Table 6 — Base Case Unlevered Free Cash Flow (UFCF) Schedule (FY25A–FY30E, SBC Strictly Expensed)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Rows 24–38, Base Case = 2). Cumulative 5Y PV of Explicit UFCF = €8,553.2M."
    )

    bridge_rows = [
        ["PV of Explicit 5-Year UFCF (FY26E–FY30E)", fmt_num(ws_dcf["C42"].value, "m"), fmt_num(ws_dcf["D42"].value, "m")],
        ["Terminal Parameter (Perp g / Exit FY30E EBITDA)", "2.50%", "14.5x"],
        ["Undiscounted Terminal Value (EOY Year 5)", fmt_num(ws_dcf["C45"].value, "m"), fmt_num(ws_dcf["D45"].value, "m")],
        ["Present Value of Terminal Value (t = 5.0, factor 0.6925)", fmt_num(ws_dcf["C47"].value, "m"), fmt_num(ws_dcf["D47"].value, "m")],
        ["Implied Enterprise Value (EV, €M)", fmt_num(ws_dcf["C48"].value, "m"), fmt_num(ws_dcf["D48"].value, "m")],
        ["Terminal Value as % of EV (Diagnostic Disclosure)", fmt_num(ws_dcf["C49"].value, "pct"), fmt_num(ws_dcf["D49"].value, "pct")],
        ["Less: Gross Debt (€2,765.1M) & NCI (€5.4M)", "(2,770.5)", "(2,770.5)"],
        ["Plus: Q3 2026A Cash & Cash Equivalents (Post-ArisGlobal)", "3,814.0", "3,814.0"],
        ["Implied Equity Value (€M)", fmt_num(ws_dcf["C53"].value, "m"), fmt_num(ws_dcf["D53"].value, "m")],
        ["TSM Fully Diluted Shares (M)", "1,325.40", "1,325.40"],
        ["Implied Share Price — EPA: DSY.PA (EUR)", fmt_num(ws_dcf["C54"].value, "eur"), fmt_num(ws_dcf["D54"].value, "eur")],
        ["Implied 1:1 ADR Price — OTCMKTS: DASTY (USD)", fmt_num(ws_dcf["C55"].value, "usd"), fmt_num(ws_dcf["D55"].value, "usd")],
        ["Implied Upside vs. €22.65 Current Close", f"+{float(ws_dcf['C56'].value)*100:.1f}%", f"+{float(ws_dcf['D56'].value)*100:.1f}%"],
        ["Cross-Check: Implied Exit Multiple / Implied g", f"{float(ws_dcf['C57'].value):.1f}x EBITDA", f"{float(ws_dcf['D57'].value)*100:.2f}% g"],
    ]
    add_styled_table(
        doc, ["DCF Enterprise-to-Equity Valuation Bridge (€M, ex. /sh)", "Perpetuity Growth (50% Wt)", "Exit Multiple (25% Wt)"],
        bridge_rows, col_widths=[3.60, 1.70, 1.70], right_align_from=1,
        bold_rows=[4, 8, 10, 12], highlight_rows=[4, 10], font_size=7.9,
        caption="Table 7 — Base Case DCF Enterprise-to-Equity Valuation Bridge (Perpetuity Growth vs. Exit Multiple)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Rows 41–57)."
    )

    add_chart(
        doc, "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 19 — Base Case DCF (Perpetuity Growth) Enterprise-to-Equity Value Bridge Waterfall (€B)",
        "DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case = 2; 1,325.4M TSM diluted shares).",
        width_inches=5.85
    )

    # 5x5 Sensitivity Table A (WACC vs g) from Excel
    sens_hdrs = ["WACC \\ Terminal g"] + [f"{float(ws_dcf.cell(60, c).value)*100:.2f}%" for c in range(3, 8)]
    sens_rows = []
    for r in range(61, 66):
        w_lbl = f"{float(ws_dcf.cell(r, 2).value)*100:.2f}% ({ws_dcf.cell(r, 1).value.replace('WACC ', '').replace('Base (Live)', 'Base')})"
        vals = [f"€{float(ws_dcf.cell(r, c).value):.2f}" for c in range(3, 8)]
        if r == 63:
            vals[2] = f"[{vals[2]}]"
        sens_rows.append([w_lbl] + vals)
    add_styled_table(
        doc, sens_hdrs, sens_rows, col_widths=[2.00] + [1.00] * 5, right_align_from=1,
        bold_rows=[2], highlight_rows=[2], font_size=8.0,
        caption="Table 8 — DCF Perpetuity Growth 5×5 Live Sensitivity Matrix (WACC vs. Terminal Growth g, EUR/sh)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Rows 59–66). Center cell = €33.04 (0.00 check). ±50bps range = €28.14 – €40.30."
    )

    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 18 — DCF Perpetuity Growth 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g, EUR/share)",
        "DASTY_Financial_Model_2026-11-30.xlsx (DCF tab, Rows 59–66). Even worst corner (€24.61) sits +8.7% above €22.65 spot.",
        width_inches=5.55
    )

    # 4.3 Comparable Companies & Precedent M&A Cross-Check
    add_section_heading(doc, "4.3 Comparable Companies Analysis (9 Global Peers) & Precedent M&A Cross-Check", level=2)
    add_body_p(
        doc,
        "We benchmark Dassault Systèmes against **9 publicly traded CAD, PLM, CAE, Life Sciences, and European vertical software peers** (Ansys excluded following its July 2025 USD 35B acquisition by Synopsys). Despite generating **above-median IFRS EBITDA margins (32.9% vs. 30.2% peer median)**, Dassault trades at **14.0x EV/LTM IFRS EBITDA** (**-40% discount** to peer median 23.3x) and **17.2x FY26E Non-IFRS P/E** (**-24% discount** to peer median 22.7x). Recognizing Dassault's European listing and near-term MSD-to-HSD growth ramp, we apply disciplined discounted FY27E multiples — **15.5x EV/FY27E IFRS EBITDA (60% Comps weight → €28.35)** and **18.5x FY27E Non-IFRS P/E (40% Comps weight → €26.62)** — yielding a **Blended Trading Comps value of €27.66/sh** (range **€22.16 – €32.88**; **USD 30.35** ADR) [ASSUMPTION]."
    )

    # Full Comps Table (9 Peers + Mandatory Max/75th/Median/25th/Min + DSY.PA)
    cmp_hdrs = ["Company (Ticker)", "Ccy", "Mkt Cap", "EV", "LTM Rev", "Rev Grw", "EBITDA%", "FCF%", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    cmp_rows = []
    for r in list(range(6, 15)) + [16, 17, 18, 19, 20, 22]:
        nm = str(ws_cmp.cell(r, 1).value).replace(" [Schneider $205 Bid]", "*").replace(" [incl. Ansys]", "").replace(" [Life Sciences]", "").replace(" [DI Benchmark]", "").replace(" — Current Market", "")
        if r in [16, 17, 18, 19, 20]:
            cmp_rows.append([
                nm, "—", "—", "—", "—",
                fmt_num(ws_cmp.cell(r, 9).value, "pct"),
                fmt_num(ws_cmp.cell(r, 10).value, "pct"),
                fmt_num(ws_cmp.cell(r, 11).value, "pct"),
                fmt_num(ws_cmp.cell(r, 12).value, "x"),
                fmt_num(ws_cmp.cell(r, 13).value, "x"),
                fmt_num(ws_cmp.cell(r, 14).value, "x"),
            ])
        else:
            cmp_rows.append([
                nm, str(ws_cmp.cell(r, 2).value),
                fmt_num(ws_cmp.cell(r, 4).value, "m0"),
                fmt_num(ws_cmp.cell(r, 7).value, "m0"),
                fmt_num(ws_cmp.cell(r, 8).value, "m0"),
                fmt_num(ws_cmp.cell(r, 9).value, "pct"),
                fmt_num(ws_cmp.cell(r, 10).value, "pct"),
                fmt_num(ws_cmp.cell(r, 11).value, "pct"),
                fmt_num(ws_cmp.cell(r, 12).value, "x"),
                fmt_num(ws_cmp.cell(r, 13).value, "x"),
                fmt_num(ws_cmp.cell(r, 14).value, "x"),
            ])
    add_styled_table(
        doc, cmp_hdrs, cmp_rows,
        col_widths=[1.62, 0.34, 0.62, 0.62, 0.56, 0.52, 0.54, 0.50, 0.54, 0.60, 0.54],
        right_align_from=2, bold_rows=[11, 14], highlight_rows=[11, 14], font_size=6.8,
        caption="Table 9 — Global Engineering, PLM & Vertical Software Comparable Companies (Native Currency, 2026-11-27)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance close Nov 27, 2026. *PTC reflects Schneider Electric USD 205/sh cash bid (Oct 5, 2026)."
    )

    add_chart(
        doc, "chart_31_peer_multiples_bar.png",
        "Figure 21 — Global Software Peer Trading Multiples: EV/LTM EBITDA & Forward P/E (As of Nov 27, 2026)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance market close Nov 27, 2026.",
        width_inches=5.9
    )
    add_chart(
        doc, "chart_30_comps_growth_vs_multiple_scatter.png",
        "Figure 20 — Peer Valuation Regression: EV/EBITDA vs. Rule of 40 Score (Highlighting DSY.PA Re-Rating Path)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance market close Nov 27, 2026.",
        width_inches=5.85
    )

    # Precedent M&A Cross-Check Table (0% weight)
    ma_rows = []
    for r in range(33, 38):
        ev_eb = ws_cmp.cell(r, 6).value
        prem = ws_cmp.cell(r, 7).value
        ma_rows.append([
            str(ws_cmp.cell(r, 1).value),
            str(ws_cmp.cell(r, 2).value),
            str(ws_cmp.cell(r, 3).value),
            f"USD {float(ws_cmp.cell(r, 4).value):.1f}B",
            f"{float(ws_cmp.cell(r, 5).value):.1f}x",
            f"{float(ev_eb):.1f}x" if isinstance(ev_eb, (int, float)) else str(ev_eb),
            f"+{float(prem)*100:.1f}%" if isinstance(prem, (int, float)) else str(prem),
        ])
    ma_rows.append(["Median / Cross-Check", "Implied DSY.PA Floor (0% Wt)", "GIMD >50% Votes", "—", "10.3x", "28.6x", "€38.80–€45.93"])
    add_styled_table(
        doc, ["Date", "Target", "Acquirer", "Deal EV", "EV/Rev", "EV/EBITDA", "Prem. / Implied"],
        ma_rows, col_widths=[0.95, 1.45, 1.15, 0.78, 0.65, 0.72, 1.30],
        right_align_from=3, bold_rows=[5], highlight_rows=[5], font_size=7.6,
        caption="Table 10 — Precedent 2025–2026 Industrial / PLM / Life Sciences M&A Transactions (0% Target Weight Cross-Check)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab, Rows 31–39); company announcements. Assigned 0% weight in target price due to GIMD voting control."
    )

    # 4.4 Valuation Reconciliation, Football Field, Catalysts & Risks to Target
    add_section_heading(doc, "4.4 Valuation Reconciliation, Football Field & Catalysts", level=2)
    add_body_p(
        doc,
        "Combining our three standalone methodologies — **50% DCF Perpetuity Growth (€33.04)**, **25% DCF Terminal Exit Multiple (€30.39)**, and **25% Global Software Trading Comparables (€27.66)** — yields a raw blended intrinsic value of **€31.03**, which we round cleanly to our published **12-Month Price Target of €31.00** (**USD 34.01** `DASTY` ADR; **+36.9% price return** / **+38.1% total return** → **BUY**). Precedent M&A (**€38.80–€45.93**) carries **0% weight** as a strategic floor cross-check."
    )

    val_tbl_rows = [
        ["DCF — Perpetuity Growth (EOY)", "50.0%", "€28.14", "€33.04", "€40.30", "€16.52", "USD 36.25"],
        ["DCF — Terminal Exit Multiple (EOY)", "25.0%", "€28.21", "€30.39", "€32.66", "€7.60", "USD 33.34"],
        ["Global Software Trading Comps", "25.0%", "€22.16", "€27.66", "€32.88", "€6.91", "USD 30.35"],
        ["Precedent PLM M&A Cross-Check*", "0.0%", "€38.80", "€42.37", "€45.93", "€0.00", "USD 46.48"],
        ["Blended 12M Target (Raw Unrounded)", "100.0%", "€26.66", "€31.03", "€36.53", "€31.03", "USD 34.05"],
        ["Published 12M Price Target (BUY)", "—", "—", "€31.00", "—", "€31.00", "USD 34.01"],
    ]
    add_styled_table(
        doc, ["Valuation Methodology", "Weight", "Low (€)", "Base (€)", "High (€)", "Weighted (€)", "DASTY ADR"],
        val_tbl_rows, col_widths=[2.35, 0.65, 0.75, 0.80, 0.75, 0.85, 0.85],
        right_align_from=1, bold_rows=[4, 5], highlight_rows=[5], font_size=7.9,
        caption="Table 11 — Multi-Methodology Valuation Summary & 12-Month Price Target Reconciliation",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Current close €22.65 (2026-11-27); EUR/USD 1.0972."
    )

    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 22 — Valuation Football Field: All Standalone Methodologies & M&A Floor vs. Spot (€22.65) & Target (€31.00)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Valuation Summary tab, Rows 31–36). White circles denote midpoint/base.",
        width_inches=5.9
    )
    add_chart(
        doc, "chart_33_scenario_implied_prices.png",
        "Figure 23 — Asymmetric Risk/Reward Profile: Bear (€21.00) / Base (€31.00) / Bull (€42.00) & Prob.-Weighted (€31.20)",
        "DASTY_Financial_Model_2026-11-30.xlsx (Scenarios tab, Rows 47–51; 20%/60%/20% weights) [ASSUMPTION].",
        width_inches=5.85
    )

    # Pull Catalysts & Quantified Downside Risks from Task 3 Valuation Analysis
    t3_secs = parse_md_sections(TASK3_MD)
    add_section_heading(doc, "4.5 Upcoming Catalysts & Quantified Downside Risks to Price Target", level=2)
    if "7. KEY CATALYSTS & QUANTIFIED RISKS TO TARGET PRICE" in t3_secs:
        render_md_lines(doc, t3_secs["7. KEY CATALYSTS & QUANTIFIED RISKS TO TARGET PRICE"], font_size=9.2)

    # ==========================================================================
    # APPENDICES A, B (CLICKABLE HYPERLINKS) & C (MANDATORY DISCLOSURES)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES", level=1)

    # Cash Flow Table (FY22A–FY30E)
    cf_rows_spec = [
        ("IFRS Consolidated Net Income", 7, "m0"),
        ("Depreciation of PP&E", 8, "m0"),
        ("Amortization of Intangibles", 9, "m0"),
        ("Share-Based Comp. (Non-Cash)", 10, "m0"),
        ("Changes in Operating Working Cap.", 12, "m0"),
        ("Operating Cash Flow (IFRS CFO)", 13, "m0"),
        ("Capital Expenditures (PP&E/Intang.)", 15, "m0"),
        ("Acquisitions, net of cash (ArisGlobal)", 16, "m0"),
        ("Investing Cash Flow (CFI)", 18, "m0"),
        ("Cash Dividends Paid", 21, "m0"),
        ("Treasury Stock Repurchases, net", 22, "m0"),
        ("Financing Cash Flow (CFF)", 26, "m0"),
        ("Ending Cash & Equivalents", 27, "m0"),
        ("Levered Free Cash Flow (CFO−CapEx)", 33, "m0"),
        ("Levered FCF Margin (%)", 34, "pct"),
    ]
    cf_tbl_rows = [[lbl] + [fmt_num(ws_cf.cell(r_idx, c).value, k) for c in rev_cols] for lbl, r_idx, k in cf_rows_spec]
    add_styled_table(
        doc, ["Cash Flow Statement (€M)"] + rev_hdrs[1:], cf_tbl_rows,
        col_widths=[1.80] + [0.52] * 10, right_align_from=1,
        bold_rows=[5, 8, 11, 12, 13], highlight_rows=[5, 13], font_size=6.9,
        caption="Table A1 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY22A–FY30E, €M)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab; Cash Tie-Out Check = 0.00 in all periods)."
    )

    # Balance Sheet Table (FY22A–FY30E)
    bs_rows_spec = [
        ("Cash & Cash Equivalents", 7, "m0"),
        ("Trade Accounts Receivable, net", 8, "m0"),
        ("Total Current Assets", 11, "m0"),
        ("Property & Equipment, net (incl. ROU)", 12, "m0"),
        ("Goodwill & Intangible Assets, net", 13, "m0"),
        ("Total Assets", 16, "m0"),
        ("Contract Liabilities (Deferred Rev.)", 20, "m0"),
        ("Borrowings, Current", 21, "m0"),
        ("Total Current Liabilities", 23, "m0"),
        ("Borrowings, Non-Current (Eurobonds)", 24, "m0"),
        ("Total Liabilities", 27, "m0"),
        ("Total Shareholders' Equity (incl. NCI)", 30, "m0"),
        ("Balance Sheet Check (A − L&E)", 32, "m"),
        ("Net Cash / (Net Debt) (€M)", 38, "m0"),
        ("Gross Debt / IFRS EBITDA (x)", 39, "x2"),
        ("ROIC (NOPAT / Invested Cap %)", 42, "pct"),
    ]
    bs_hdrs = ["Balance Sheet (€M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_tbl_rows = [[lbl] + [fmt_num(ws_bs.cell(r_idx, c).value, k) for c in rev_cols] for lbl, r_idx, k in bs_rows_spec]
    add_styled_table(
        doc, bs_hdrs, bs_tbl_rows,
        col_widths=[1.80] + [0.52] * 10, right_align_from=1,
        bold_rows=[2, 5, 10, 11, 13], highlight_rows=[5, 13], font_size=6.9,
        caption="Table A2 — Consolidated Balance Sheet, Net Cash Position & Capital Efficiency (FY22A–FY30E, €M)",
        source="DASTY_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Q3 2026A post-ArisGlobal actuals; Balance Check = 0.00 across Bear/Base/Bull)."
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    add_body_p(doc, "All primary filings, investor releases, sovereign yield benchmarks, and market data sources cited in this initiation draft are cataloged below with clickable links and publication dates:", font_size=9.0)

    ref_groups = [
        ("Primary Company Filings & Investor Relations Disclosures (EU-IFRS / AMF)", [
            ("Dassault Systèmes SE — Q3 2026 & 9M 2026 Earnings Release (Oct 28, 2026)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-strong-q3-performance-improved-fy26-objectives"),
            ("Dassault Systèmes SE — 2026 Capital Markets Day Press Release (Nov 17, 2026)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-2026-capital-markets-day-new-industrial-era/"),
            ("Dassault Systèmes SE — ArisGlobal Acquisition Press Release (Jul 23, 2026)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-acquire-arisglobal-creating-unified-ai"),
            ("Dassault Systèmes SE — 2025 Universal Registration Document Filing Notice (AMF, Mar 31, 2026)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-filing-2025-universal-registration-document/"),
            ("Dassault Systèmes SE — Q4 & Full Year 2025 Earnings Release (Feb 11, 2026)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-q4-revenue-growth-1-solid-operating-margin-and/"),
            ("Dassault Systèmes SE — Q4 & Full Year 2024 Earnings Release (Feb 4, 2025)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-strong-q4-results-driven-new-business"),
            ("Dassault Systèmes SE — Q4 & Full Year 2022 Earnings Release (Feb 2, 2023)", "https://investor.3ds.com/news-releases/news-release-details/dassault-systemes-strong-fy-2022-q4-revenue-and-eps-double/"),
            ("Dassault Systèmes SE — Governance & Chairman/CEO Appointment Release (Feb 21, 2026)", "https://www.3ds.com/newsroom/press-releases/dassault-systemes-ceo-pascal-daloz-becomes-also-chairman-board-directors-dassault-systemes"),
            ("Dassault Systèmes SE — Chairman & CEO Compensation Disclosure (May 20, 2026)", "https://investor.3ds.com/news-releases/news-release-details/05202026-elements-relating-chief-executive-officer-chairmans/"),
            ("Dassault Systèmes SE — Financing Information, Bond Schedule & S&P Credit Rating (Accessed Nov 30, 2026)", "https://investor.3ds.com/financing-information/"),
            ("Dassault Systèmes SE — Executive Leadership Profiles (Accessed Nov 30, 2026)", "https://www.3ds.com/about/company/leadership"),
            ("Dassault Systèmes SE — Corporate History (Accessed Nov 30, 2026)", "https://www.3ds.com/about/company/history"),
        ]),
        ("Market Data, Sovereign Yields & Industry Consolidation Sources", [
            ("Investing.com — Germany 10-Year Bund Yield Historical Data (3.2683%, Nov 27, 2026)", "https://www.investing.com/rates-bonds/germany-10-year-bond-yield-historical-data"),
            ("White & Case LLP — Dassault Systèmes €1 Billion Eurobond & €750M RCF Refinancing (Jun 24, 2026)", "https://www.whitecase.com/news/press-release/white-case-advises-banks-dassault-systemes-eur1-billion-bond-issue-and"),
            ("SimOps — Global Multiphysics CAE & Engineering Software Benchmarks (2026)", "https://www.simops.com/post/top-cae-software-compared"),
            ("Cambashi — PLM, CAD & Industrial AI Market Transformation Overview (2026)", "https://cambashi.com/how-ai-startups-are-transforming-plm-and-cad/"),
        ]),
    ]
    for grp_title, items in ref_groups:
        add_section_heading(doc, grp_title, level=2)
        for label, url in items:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.20)
            p.paragraph_format.first_line_indent = Inches(-0.12)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2.5)
            rb = p.add_run("▪ ")
            rb.font.name = "Calibri"
            rb.font.size = Pt(8.8)
            rb.font.color.rgb = RGB_NAVY
            add_hyperlink(p, label, url)

    add_bullet_p(
        doc,
        "Yahoo Finance (yfinance market data feed, accessed Nov 30, 2026; Market Close Nov 27, 2026): Live closing share prices (DSY.PA €22.65, DASTY USD 24.85), 5-year daily return histories vs. CAC 40 / EURO STOXX 50 / S&P 500, EUR/USD spot rate (1.0972), and 9-peer LTM/NTM trading multiples stored locally in research/companies/DASTY/data/.",
        symbol="▪", font_size=8.8
    )

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_paragraphs = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research initiation draft generated with AI analytical assistance and has not yet been reviewed, verified, or signed off by a licensed equity research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions without full human analyst verification and institutional compliance approval.",
        "**Not Investment Advice or Solicitation:** This research draft is provided solely for internal informational and analytical review purposes. Nothing contained herein constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, financial instrument, or derivative (including ordinary shares of Dassault Systèmes SE listed on Euronext Paris under EPA: DSY.PA or its unsponsored/Level I US ADR OTCMKTS: DASTY).",
        "**Data Integrity, Non-SEC Issuer & Assumption Policy:** Dassault Systèmes SE is a French Societas Europaea reporting under EU-IFRS in Euros (EUR) and regulated by the Autorité des Marchés Financiers (AMF); it is not an SEC registrant. Historical financial figures are sourced from Dassault Systèmes' published Universal Registration Documents (URDs), condensed consolidated financial statements, and official investor releases cited in Appendix B. Forward projections, target valuation multiples, WACC parameters, market share syntheses, and scenario probabilities represent illustrative draft estimates tagged [ASSUMPTION] subject to analyst review. Unverified disclosures are tagged [UNSOURCED].",
        "**IFRS vs. Non-IFRS Accounting Reconciliation:** Management reports both EU-IFRS figures and Non-IFRS figures (excluding acquisition deferred-revenue haircuts, share-based compensation and related social charges, acquired intangible amortization, and non-recurring operating items). Throughout this report and linked financial model, IFRS and Non-IFRS metrics are explicitly separated and reconciled. All Discounted Cash Flow (DCF) Unlevered Free Cash Flows and IFRS EBITDA multiples treat Stock-Based Compensation strictly as a real economic operating expense.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings reflect risk-adjusted standalone 12-month fundamental expectations relative to current market prices and do not incorporate unsolicited M&A control premiums where controlling shareholders preclude hostile transactions.",
    ]
    for dp in disc_paragraphs:
        add_body_p(doc, dp, space_after=4.5, font_size=8.6)

    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING REVIEW"],
        ["Supervisory Analyst / Research Committee", "[SUPERVISORY REVIEW — PENDING]", "PENDING SIGN-OFF"],
        ["Draft Preparation Date", "2026-11-30 (Market Close: 2026-11-27)", "INTERNAL DRAFT ONLY"],
    ]
    add_styled_table(
        doc, ["Review Role", "Assigned Reviewer / Placeholder", "Approval Status"], signoff_rows,
        col_widths=[2.20, 3.10, 1.70], right_align_from=99, bold_rows=[0, 1], highlight_rows=[2], font_size=8.3,
        caption="Mandatory Internal Analyst Review & Sign-Off Block"
    )

    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
