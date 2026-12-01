#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional Equity Research Initiation Report Assembly (.docx)
Company: Cardinal Health, Inc. (NYSE: CAH)
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($282.86)

Reads audited cached values directly from CAH_Financial_Model_2026-11-30.xlsx (data_only=True),
integrates Task 1 Company Research prose verbatim into native Word styles (zero raw markdown),
embeds all 20 300 DPI PNG charts from Task 4 (<= 6.0" width), and appends mandatory Appendices
(Extended Tables, Clickable Data Sources, Disclosures & Important Disclaimers).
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

ROOT = Path("research/companies/CAH")
MODEL_PATH = ROOT / "models" / "CAH_Financial_Model_2026-11-30.xlsx"
RES_MD = ROOT / "reports" / "CAH_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports" / "CAH_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "CAH_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
DARK_BLUE_HEX = "0F2C59"
LIGHT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LIGHT_GREY_HEX = "F2F2F2"
BANNER_RED_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x0F, 0x2C, 0x59)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
BLACK_RGB = RGBColor(0x00, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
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


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text, font_size=9.5, base_color=BLACK_RGB):
    """Parse **bold**, *italic*, and `code` tokens cleanly into native Word runs (zero raw markdown)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_h1(doc, text):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    # Add thin bottom rule under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB
    return p


def add_h3(doc, text):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_body(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc, text, glyph="•", font_size=9.5, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r0 = p.add_run(f"{glyph} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, font_size=8.2, bold_rows=None, source_note=None, right_align_from=1):
    bold_rows = set(bold_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for idx, h in enumerate(headers):
        cell = hdr_row.cells[idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for r_idx, row_data in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        is_bold = r_idx in bold_rows
        bg = MED_BLUE_HEX if is_bold else (LIGHT_GREY_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            cell = row_obj.cells[c_idx]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold or (c_idx == 0 and str(val).startswith("**"))
            r.font.color.rgb = DARK_RGB if is_bold else BLACK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row_obj.cells[c_idx].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


class FigureCounter:
    def __init__(self):
        self.n = 0

    def add_chart(self, doc, filename, title, source, width_in=5.85):
        self.n += 1
        img_path = CHART_DIR / filename
        p_cap = doc.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(6)
        p_cap.paragraph_format.space_after = Pt(2)
        p_cap.paragraph_format.keep_with_next = True
        rc = p_cap.add_run(f"Figure {self.n} - {title}")
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.bold = True
        rc.font.color.rgb = DARK_RGB

        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(0)
        p_img.paragraph_format.space_after = Pt(1)
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

        p_src = doc.add_paragraph()
        p_src.paragraph_format.space_before = Pt(0)
        p_src.paragraph_format.space_after = Pt(6)
        rs = p_src.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = GREY_RGB


def parse_md_section(md_text, header_prefix):
    """Extract markdown lines under a specific ## section header until the next ## header."""
    lines = md_text.splitlines()
    out = []
    capture = False
    for line in lines:
        if line.startswith("## "):
            if capture:
                break
            if line.startswith(header_prefix):
                capture = True
                continue
        elif capture:
            out.append(line)
    return out


def render_md_lines(doc, lines, font_size=9.3):
    """Convert markdown paragraphs, ### subheaders, bullets, and tables into native Word styles."""
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h3(doc, line[4:].replace("**", "").replace("`", ""))
            i += 1
            continue
        # Markdown table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                bold_idx = []
                for r_i, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(c.startswith("**Total") or c.startswith("**Consolidated") or c.startswith("**Cardinal") or c.startswith("**Peer Median") or c.startswith("**Big-3") for c in cells):
                            bold_idx.append(len(rows))
                        rows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in cells])
                add_styled_table(doc, hdrs, rows, font_size=7.8, bold_rows=bold_idx, right_align_from=1)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:], glyph="•", font_size=font_size)
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            add_bullet(doc, m_num.group(2), glyph=f"{m_num.group(1)}.", font_size=font_size)
            i += 1
            continue
        if line.startswith("*Source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.font.italic = True
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        add_body(doc, line, font_size=font_size)
        i += 1


def fmt_m(v):
    if v is None:
        return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_p(v, d=1):
    if v is None or isinstance(v, str):
        return "—"
    return f"{v*100:.{d}f}%"


def fmt_px(v):
    if v is None or isinstance(v, str):
        return "—"
    return f"${v:,.2f}"


def fmt_x(v):
    if v is None or isinstance(v, str):
        return "NM"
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

    res_text = RES_MD.read_text(encoding="utf-8")
    val_text = VAL_MD.read_text(encoding="utf-8")

    doc = Document()
    # Page setup: Letter, 0.75" left/right margins (7.0" usable width; charts capped <= 6.0"!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.60)
        section.bottom_margin = Inches(0.60)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = False

        # Header (subtle draft label on pages 2+)
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CARDINAL HEALTH, INC. (NYSE: CAH) | INITIATING COVERAGE — HOLD ($282.00 PT) | DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GREY_RGB

        # Footer (Mandatory Draft Banner + Page X of Y)
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.bold = True
        fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

    style_norm = doc.styles["Normal"]
    style_norm.font.name = "Calibri"
    style_norm.font.size = Pt(9.5)

    figs = FigureCounter()

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (MOST IMPORTANT PAGE)
    # =========================================================================
    # Draft Warning Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(3)
    pPr = p_draft._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{BANNER_RED_HEX}"/>'))
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.5)
    rd.font.bold = True
    rd.font.color.rgb = RED_RGB

    # Main Title Banner
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_hdr)
    c_l, c_r = t_hdr.rows[0].cells
    c_l.width = Inches(4.8)
    c_r.width = Inches(2.2)
    shade_cell(c_l, NAVY_HEX)
    shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=60, bottom=60, left=90, right=60)
    set_cell_margins(c_r, top=60, bottom=60, left=60, right=90)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(0)
    rl1 = pl.add_run("INITIATING COVERAGE\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Cardinal Health, Inc. (NYSE: CAH)")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(15); rl2.font.bold = True; rl2.font.color.rgb = WHITE_RGB
    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("November 30, 2026\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(10); rr1.font.bold = True; rr1.font.color.rgb = WHITE_RGB
    rr2 = pr.add_run("Healthcare Distribution & Services")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(8); rr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2)
    sp0.paragraph_format.space_after = Pt(2)

    # Top 2-Column Tearsheet Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_top)
    tl_cell, tr_cell = t_top.rows[0].cells
    tl_cell.width = Inches(2.85)
    tr_cell.width = Inches(4.15)
    set_cell_margins(tl_cell, top=20, bottom=20, left=20, right=60)
    set_cell_margins(tr_cell, top=20, bottom=20, left=40, right=20)

    # Nested Rating Box inside left cell
    rbox = tl_cell.add_table(rows=10, cols=2)
    set_table_borders(rbox, "D9D9D9")
    rating_kv = [
        ("Rating", f"{ws_val['C5'].value}"),
        ("Price (2026-11-27 Close)", fmt_px(ws_val["C9"].value)),
        ("12M Price Target", f"{fmt_px(ws_val['C6'].value)} ({ws_val['C8'].value*100:+.1f}%)"),
        ("Total Return (incl. 0.7% Div)", f"{ws_val['C11'].value*100:+.1f}%"),
        ("52-Week Range", f"{fmt_px(ws_dcf['C9'].value)} – {fmt_px(ws_dcf['C10'].value)}"),
        ("Diluted Market Cap", f"${ws_val['G7'].value/1000:.2f}B"),
        ("Enterprise Value (EV)", f"${ws_val['G10'].value/1000:.2f}B"),
        ("Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Date", "2026-11-30"),
        ("Document Status", "DRAFT — INTERNAL REVIEW ONLY"),
    ]
    for idx, (k, v) in enumerate(rating_kv):
        rc0, rc1 = rbox.rows[idx].cells
        rc0.width = Inches(1.45)
        rc1.width = Inches(1.30)
        bg = MED_BLUE_HEX if idx in (0, 2) else (LIGHT_GREY_HEX if idx >= 7 else "FFFFFF")
        shade_cell(rc0, bg); shade_cell(rc1, bg)
        set_cell_margins(rc0, top=22, bottom=22, left=40, right=30)
        set_cell_margins(rc1, top=22, bottom=22, left=30, right=40)
        p0 = rc0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k); r0.font.name = "Calibri"; r0.font.size = Pt(7.6); r0.font.bold = (idx in (0, 2))
        p1 = rc1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v); r1.font.name = "Calibri"; r1.font.size = Pt(7.6); r1.font.bold = (idx in (0, 1, 2)); r1.font.color.rgb = NAVY_RGB if idx in (0, 2) else BLACK_RGB

    # Right cell: Figure 1 Stock Chart
    figs.n += 1
    pf1 = tr_cell.paragraphs[0]
    pf1.paragraph_format.space_before = Pt(0)
    pf1.paragraph_format.space_after = Pt(1)
    rf1 = pf1.add_run(f"Figure {figs.n} - Cardinal Health (CAH) 2-Year Indexed Performance vs. Big-3 & S&P 500")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(8.0); rf1.font.bold = True; rf1.font.color.rgb = DARK_RGB
    pf1_img = tr_cell.add_paragraph()
    pf1_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf1_img.paragraph_format.space_after = Pt(1)
    pf1_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
    pf1_src = tr_cell.add_paragraph()
    pf1_src.paragraph_format.space_after = Pt(0)
    rfs = pf1_src.add_run("Source: Yahoo Finance (yfinance) daily closes (2024-11-27 to 2026-11-27); CAH Form 8-K (2026-10-01).")
    rfs.font.name = "Calibri"; rfs.font.size = Pt(6.8); rfs.font.italic = True; rfs.font.color.rgb = GREY_RGB

    # Thesis Headline Section Bar
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(3)
    p_bar.paragraph_format.space_after = Pt(3)
    p_bar._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
    rb = p_bar.add_run("  INITIATING COVERAGE — HOLD ($282.00 PT) | CVS Locked Through FY32 & Specialty MSO Pivot Accelerating, But Valuation Balanced")
    rb.font.name = "Calibri"; rb.font.size = Pt(8.6); rb.font.bold = True; rb.font.color.rgb = WHITE_RGB

    # 4 Quantified Square Bullets (■)
    page1_bullets = [
        "**Initiating at HOLD with a $282.00 12M Price Target (-0.3% Price Return / +0.4% Total Return).** Cardinal Health has executed an impressive multi-year operational transformation under CEO Jason Hollar and CFO Aaron Alt, driving FY2026 revenue up 14.2% to $254.2B, Non-GAAP diluted EPS up 36.6% to $11.26 ($10.95 ex-IEEPA tariff refund), and Q1 FY2027 Non-GAAP EPS up 27.8% to $3.26 (raising FY27 guidance to $12.80–$13.00 vs. our Base $12.94 [ASSUMPTION]). However, after rallying +57.5% from its 52-week low ($179.64) to $282.86 (21.9x FY27E Non-GAAP EPS vs. Big-3 peer average 18.4x), shares now fully reflect near-term Specialty MSO accretion.",
        "**Core Distribution Oligopoly De-Risked Through June 2032.** On October 1, 2026, Cardinal Health signed a binding Letter of Intent extending pharmaceutical distribution agreements with its largest customer, CVS Health (28% of FY2026 revenue), through June 30, 2032, complementing the Red Oak Sourcing generic JV (through June 2029) and a long-term Kroger renewal. This locks in Cardinal Health's negative cash conversion cycle (~-11 days; $40.9B AP vs. $32.9B AR + Inventory) that supports $3.4B–$4.7B in annual Non-GAAP Adjusted FCF [ASSUMPTION].",
        "**Specialty MSO Roll-Up & 'Other' Crown Jewels Reshape Profit Mix.** Management deployed $7.4B+ across Specialty Networks ($1.2B), ION ($1.1B), GI Alliance ($2.8B), Urology America ($381M), and Solaris Health ($1.9B cash) to form The Specialty Alliance (76% CAH-owned), propelling Pharma profit +38% over FY24–FY26 ($2,783M; FY27E +11.3% [ASSUMPTION]). Simultaneously, 'Other' (NPHS theranostics, at-Home Solutions, OptiFreight) generated $707M in FY2026 segment profit (18.9% of total segment profit at a 10.4% margin; Q1 FY27 10.9%) and commands $18.5B (25% of gross EV) in our SOTP.",
        "**Rigorous Balance Sheet Valuation Discipline Caps Near-Term Upside.** After strictly expensing SBC in GAAP EBIT/UFCF and deducting both the PV of remaining NOSA opioid payouts through 2038 ($2,748M, zero double-count) and vested Level 3 liability-classified Specialty Alliance units ($1,277M) in our bridge, DCF Perpetuity ($305.99 at 7.73% WACC / 2.5% g), DCF Exit Multiple ($275.49 at 13.5x EOY), Trading Comps ($249.90), and SOTP ($283.49) blend to $282.49 ($282.00 rounded). Active IRS NOPA tax disputes ($1.56B potential liability) and FY26's $184M Navista/ION goodwill impairment reinforce our disciplined HOLD stance.",
    ]
    for b in page1_bullets:
        bp = add_bullet(doc, b, glyph="■", font_size=7.7, space_after=1.8)
        bp.paragraph_format.line_spacing = 1.05

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A–FY28E)
    p1_cols = [4, 5, 6, 8, 9]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Financial & Valuation Summary ($M, ex. EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    ev_curr = ws_val["G10"].value
    px_curr = ws_val["C9"].value
    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value, 2) for c in p1_cols],
        ["GAAP EBITDA ($M; SBC Expensed)"] + [fmt_m(ws_is.cell(35, c).value) for c in p1_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_p(ws_is.cell(36, c).value, 2) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(31, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($/sh; Guidance)"] + [fmt_px(ws_is.cell(40, c).value) for c in p1_cols],
        ["P/E (Current Price / Non-GAAP EPS)"] + [fmt_x(px_curr / ws_is.cell(40, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (Current EV $69.7B)"] + [fmt_x(ev_curr / ws_is.cell(35, c).value) for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[2.95, 0.81, 0.81, 0.81, 0.81, 0.81], font_size=7.4,
        bold_rows=[0, 3, 6],
        source_note="CAH FY2026 Form 10-K (2026-08-11), Q1 FY2027 10-Q/8-K (2026-11-05), yfinance (2026-11-27), internal Base Case model [ASSUMPTION]. 'A'=Actual, 'E'=Estimate."
    )
    for row_obj in p1_tbl.rows:
        for cell in row_obj.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "Report Roadmap (Draft Structure for Analyst Review):", font_size=9.5)
    roadmap = [
        "**Section 1 — Investment Thesis & Comprehensive Risks:** 4 quantified investment pillars, disconfirming evidence, and 10 balanced risks across Company, Industry, Financial, and Macroeconomic dimensions.",
        "**Section 2 — Company 101 (Business, History, Leadership, Products, Customers & Industry):** Comprehensive institutional company profile sourced verbatim from primary FY2026 Form 10-K, Q1 FY2027 Form 10-Q, October 1, 2026 CVS LOI Form 8-K, and 2026 DEF 14A disclosures.",
        "**Section 3 — Financial Analysis, Projection Assumptions & Scenario Analysis:** Full historical performance (FY2023A–LTM Q1 FY2027A), Base Case FY2027E–FY2031E operating model, working capital float mechanics, capital allocation, and Bear / Base / Bull stress tests.",
        "**Section 4 — Valuation Analysis:** Gross-capitalization WACC (7.73%), 5-Year DCF Perpetuity & Exit Multiple cross-check with zero-double-counting Opioid PV & Specialty Alliance Unit bridge, 5x5 sensitivity heatmaps, 8-peer Trading Comps, 3-Segment SOTP waterfall, and Valuation Football Field.",
        "**Appendices A–C:** Extended Financial Model Statements, Clickable Primary Data Sources & References, and Mandatory Disclosures & Important Disclaimers.",
    ]
    for item in roadmap:
        add_bullet(doc, item, glyph="•", font_size=9.0)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Key Risks")
    add_h2(doc, "1.1 Core Investment Thesis (HOLD | $282.00 Target Price)")
    add_body(
        doc,
        "We initiate coverage of Cardinal Health, Inc. (NYSE: CAH) with a **HOLD** rating and a **12-Month Price Target of $282.00** ($282.49 exact blended formula), implying **-0.3%** price return (**+0.4%** total return including the $2.06/sh / 0.73% indicated dividend yield) from the November 27, 2026 close of **$282.86**. Cardinal Health represents one of the cleanest operational turnarounds in large-cap U.S. healthcare over the past four years, yet the market has already rewarded management's execution with a +57.5% rally from its 52-week low ($179.64) to 21.9x FY2027E Non-GAAP diluted EPS ($12.94). Our thesis rests on four quantitative pillars:"
    )

    pillars = [
        "**Pillar 1 — De-Risked Core Big-Three Oligopoly Locked In Through FY2032:** Cardinal Health controls ~31%–33% of U.S. wholesale pharmaceutical distribution alongside McKesson and Cencora. On October 1, 2026, Cardinal Health signed a binding Letter of Intent extending its distribution agreements with **CVS Health (28% of FY2026 revenue)** through **June 30, 2032**, reinforcing its **Red Oak Sourcing** generic purchasing JV (extended through June 2029) and a long-term Kroger renewal. This secures Cardinal Health's high-velocity negative working capital float ($40.9B AP vs. $32.9B combined AR + Inventory at Q1 FY2027), enabling $3.4B–$4.7B in annual Non-GAAP Adjusted FCF on minimal CapEx (~0.25% of revenue) [ASSUMPTION].",
        "**Pillar 2 — High-Margin Specialty MSO Transformation ('The Specialty Alliance'):** Over 30 months, Cardinal Health deployed **$7.4 billion+** in cash to assemble **The Specialty Alliance** (76% CAH-owned), uniting **Specialty Networks** ($1.2B), **Integrated Oncology Network** ($1.1B), **GI Alliance** ($2.8B), **Urology America** ($381M), and **Solaris Health** ($1.9B cash + $500M physician rollover units). By owning community GI, urology, and oncology MSO infrastructure alongside specialty GPOs and real-world evidence analytics (e.g., INSIGHT-IBD with Eli Lilly), Cardinal Health expanded Pharma segment profit +38% from FY2024 ($2,015M) to FY2026 ($2,783M) despite exiting OptumRx, and raised FY2027 Pharma profit growth guidance to 10%–12% (Base $3,097M, +11.3% [ASSUMPTION]).",
        "**Pillar 3 — High-Growth, High-Margin Crown Jewels Inside 'Other' (18.9% of Segment Profit):** Although **Other** (**Nuclear and Precision Health Solutions [NPHS]**, **at-Home Solutions**, and **OptiFreight Logistics**) represents only 2.7% of consolidated revenue ($6,792M in FY2026), it delivered **$707 million** in FY2026 segment profit (**18.9%** of total segment profit at a **10.41%** margin, accelerating to **10.94%** in Q1 FY2027). Driven by surging radiopharmaceutical/theranostics demand at NPHS (+17.3% FY26 rev growth) and direct-to-patient diabetes/CGM consolidation at at-Home Solutions (+30.3% via ADSG, plus Strive Medical and pending $235M AdaptHealth Diabetes Health), Other profit is guided up 17%–20% in FY2027 (Base $840M, +18.8%) and commands **$18.5 billion** (25% of gross EV) in our SOTP.",
        "**Pillar 4 — Balanced Valuation After +57.5% Re-Rating & Balance Sheet Rigor:** At $282.86, CAH trades at **21.9x** FY2027E Non-GAAP EPS — a **+19% premium** to the Big-3 Pharma Distributor average (18.4x: McKesson 20.5x, Cencora 16.3x). When we rigorously keep SBC strictly expensed in GAAP EBIT/UFCF and deduct both the Present Value of remaining NOSA opioid payouts through 2038 (**$2,748M**, zero double-count) and vested Level 3 liability-classified Specialty Alliance units (**$1,277M**) in our equity bridge, our four valuation pillars converge cleanly at **$282.49** ($282.00 rounded). Combined with $1.56B in active IRS tax NOPA contingencies and FY2026's $184M Navista/ION goodwill impairment, risk/reward is evenly balanced (Bear $178.18 / Base $282.49 / Bull $394.51; Prob.-Weighted EV $284.03).",
    ]
    for pil in pillars:
        add_bullet(doc, pil, glyph="■", font_size=9.3)

    figs.add_chart(doc, "chart_05_segment_profit_mix.png", "Segment Profit Dollar Expansion & Mix Shift Toward 'Other' Crown Jewels (FY2024A–FY2031E)", "CAH FY2026 Form 10-K Note 13 (2026-08-11), Q1 FY2027 8-K, and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_10_ma_capital_deployment.png", "Strategic M&A Capital Deployment: ~$8.8B Cash Deployed Across Specialty & at-Home (FY24–FY27E)", "CAH FY2026 Form 10-K Note 2, Q1 FY2027 10-Q, AdaptHealth Form 8-K (2026-07-20).")

    add_h2(doc, "1.2 Comprehensive Investment Risks & Disconfirming Evidence")
    render_md_lines(doc, parse_md_section(res_text, "## 9. Comprehensive Risk Assessment"), font_size=9.1)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company Overview & Industry Primer (Company 101)")

    add_h2(doc, "2.1 Company Overview & Segment Economics")
    render_md_lines(doc, parse_md_section(res_text, "## 1. Company Overview"), font_size=9.2)
    figs.add_chart(doc, "chart_06_other_segments_growth.png", "High-Growth 'Other' Operating Units Disaggregated Revenue (FY2024A–FY2031E)", "CAH FY2026 Form 10-K Note 13 (2026-08-11) and internal Base Case estimates [ASSUMPTION].")

    add_h2(doc, "2.2 Company History & Strategic Transformation")
    render_md_lines(doc, parse_md_section(res_text, "## 2. Company History & Strategic Transformation"), font_size=9.2)

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_lines(doc, parse_md_section(res_text, "## 3. Management Team & Corporate Governance"), font_size=9.2)

    add_h2(doc, "2.4 Products, Services & Business Model Mechanics")
    render_md_lines(doc, parse_md_section(res_text, "## 4. Products, Services & Business Model Mechanics"), font_size=9.2)

    add_h2(doc, "2.5 Customers, Contracts & Go-to-Market Strategy")
    render_md_lines(doc, parse_md_section(res_text, "## 5. Customers, Contracts & Go-to-Market Strategy"), font_size=9.2)
    figs.add_chart(doc, "chart_11_customer_gpo_concentration.png", "Customer & Hospital GPO Revenue Concentration (FY2026A; CVS Extended to June 2032)", "CAH FY2026 Form 10-K Item 1 (p. 27, filed 2026-08-11) & Form 8-K CVS LOI (2026-10-01).", width_in=5.7)

    add_h2(doc, "2.6 Industry Overview & Regulatory Landscape")
    render_md_lines(doc, parse_md_section(res_text, "## 6. Industry Overview & Regulatory Landscape"), font_size=9.2)

    add_h2(doc, "2.7 Competitive Landscape & Moat Assessment")
    render_md_lines(doc, parse_md_section(res_text, "## 7. Competitive Landscape & Moat Assessment"), font_size=9.2)

    add_h2(doc, "2.8 Market Opportunity (TAM / SAM / SOM)")
    render_md_lines(doc, parse_md_section(res_text, "## 8. Market Opportunity (TAM / SAM / SOM)"), font_size=9.2)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projections & Scenario Analysis")

    add_h2(doc, "3.1 Historical Financial Performance & Q1 FY2027 Inflection")
    add_body(
        doc,
        "Cardinal Health's financial profile has undergone a structural inflection between FY2023 and Q1 FY2027. Consolidated revenue grew from $204,979 million in FY2023 to $254,248 million in FY2026 (+7.4% 3-year CAGR, overcoming the June 2024 OptumRx contract exit that caused a modest -1.9% revenue dip in FY2025) and reached **$257,752 million** on an LTM Q1 FY2027 basis (`FY2026 Form 10-K`; `Q1 FY2027 Form 10-Q`). More importantly, gross profit dollars accelerated +42.2% over the three-year span — from $6,874 million (3.35% margin) in FY2023 to **$9,774 million (3.84% margin)** in FY2026 and **$10,051 million (3.90% margin)** LTM — reflecting the high-margin contribution of The Specialty Alliance MSOs, Specialty Networks, ADSG, and NPHS theranostics."
    )
    add_body(
        doc,
        "In **Q1 FY2027 (ended September 30, 2026)**, consolidated revenue rose 5.5% YoY to $67,513 million while gross profit jumped 11.9% to $2,596 million (+22 bps gross margin expansion to 3.85%). GAAP operating earnings increased 12.7% YoY to $753 million (Non-GAAP operating earnings +16.8% to $1,001 million), GAAP diluted EPS rose 26.6% to $2.38, and Non-GAAP diluted EPS surged 27.8% to **$3.26** (`Q1 FY2027 Form 8-K`, filed `2026-11-05`). Management raised full-year FY2027 Non-GAAP diluted EPS guidance to **$12.80–$13.00** (from $12.40–$12.60), lifted Pharma profit growth guidance to 10%–12%, raised Other profit growth guidance to 17%–20%, and lowered diluted share count guidance to 231M–232M following its $500M Q1 accelerated share repurchase."
    )

    figs.add_chart(doc, "chart_02_revenue_and_growth.png", "Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2031E)", "CAH FY2026 Form 10-K (2026-08-11), SEC XBRL, and internal Base Case draft estimates [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY24A-FY31E extracted live from Excel)
    is_c = [4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY24A..LTM..FY31E
    is_h = ["Income Statement ($M, ex. EPS)", "FY24A", "FY25A", "FY26A", "LTM Q1", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_tbl_rows = [
        ["Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in is_c],
        ["  YoY Growth %"] + [fmt_p(ws_is.cell(7, c).value) for c in is_c],
        ["Cost of Products Sold"] + [fmt_m(ws_is.cell(8, c).value) for c in is_c],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in is_c],
        ["  Gross Margin %"] + [fmt_p(ws_is.cell(10, c).value, 2) for c in is_c],
        ["SG&A Expenses"] + [fmt_m(ws_is.cell(11, c).value) for c in is_c],
        ["Amortization & Acq.-Related"] + [fmt_m(ws_is.cell(13, c).value) for c in is_c],
        ["Acq. Cash & SBC (Spec. Alliance)"] + [fmt_m(ws_is.cell(14, c).value) for c in is_c],
        ["Restruct., Impair. & Litig., Net"] + [fmt_m(ws_is.cell(12, c).value + ws_is.cell(15, c).value + ws_is.cell(16, c).value) for c in is_c],
        ["Operating Earnings (GAAP EBIT)"] + [fmt_m(ws_is.cell(18, c).value) for c in is_c],
        ["  GAAP Operating Margin %"] + [fmt_p(ws_is.cell(19, c).value, 2) for c in is_c],
        ["Interest & Other, Net"] + [fmt_m(ws_is.cell(20, c).value + ws_is.cell(21, c).value + ws_is.cell(22, c).value) for c in is_c],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(24, c).value) for c in is_c],
        ["Net Income Attrib. to CAH (GAAP)"] + [fmt_m(ws_is.cell(28, c).value) for c in is_c],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(30, c).value:.1f}" for c in is_c],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(31, c).value) for c in is_c],
        ["Memo: GAAP EBITDA ($M)"] + [fmt_m(ws_is.cell(35, c).value) for c in is_c],
        ["Memo: Non-GAAP EBIT ($M)"] + [fmt_m(ws_is.cell(38, c).value) for c in is_c],
        ["Memo: Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(40, c).value) for c in is_c],
    ]
    add_styled_table(
        doc, is_h, is_tbl_rows, col_widths=[1.85] + [0.57]*9, font_size=6.8,
        bold_rows=[0, 3, 9, 13, 15, 18],
        source_note="CAH FY2026 Form 10-K (2026-08-11), Q1 FY2027 Form 10-Q/8-K (2026-11-05), internal draft model (Income Statement tab) [ASSUMPTION]. GAAP & Non-GAAP explicitly separated."
    )

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    add_body(
        doc,
        "Our 5-year Base Case projections (`FY2027E–FY2031E`) are driven directly by the single workbook `Case` selector (`Scenarios` tab) and calibrated to management's raised FY2027 guidance and long-term 12%–14% Non-GAAP EPS growth framework:"
    )
    assump_bullets = [
        "**Pharmaceutical & Specialty Solutions (+4.8% 5Y Revenue CAGR; Margin 1.19% → 1.36%):** FY2027E revenue grows +5.5% to $247.7B (anchored to Q1 FY27 +5.7% actual and CVS contract continuity through FY2032), moderating smoothly to +4.0% by FY2031E ($296.6B) as GLP-1 volume normalizes. Segment profit expands +11.3% in FY2027E to $3,097M (inside management's raised 10%–12% guidance) and compounds at +7.7% annually to $4,033M by FY2031E via Specialty Alliance MSO penetration and biosimilar launches [ASSUMPTION].",
        "**Global Medical Products & Distribution (+2.6% 5Y Revenue CAGR; Margin 1.24% ex-refund → 2.65%):** Revenue grows +2.5% in FY2027E ($13.0B, inside 2%–4% guidance) and ~2.5%–2.8% annually thereafter ($14.5B FY31E). Segment profit rebounds from $158M ex-IEEPA tariff refund in FY2026 to $211M in FY2027E (midpoint of $200M–$220M guidance) and $384M by FY2031E (2.65% margin) via Cardinal Health Brand mix and inflation-indexed hospital contracts [ASSUMPTION].",
        "**Other High-Growth Segments (+10.5% 5Y Revenue CAGR; Margin 10.41% → 12.00%):** Disaggregated across **NPHS** (+14.0% FY27E tapering to +10.5% FY31E on theranostics demand), **at-Home Solutions** (+12.5% FY27E incl. Strive Medical & AdaptHealth Diabetes Health closing Q3 FY27, tapering to +7.5% FY31E), and **OptiFreight Logistics** (+13.5% tapering to +9.5%). Total Other revenue scales from $6,792M in FY2026A to $11,186M by FY2031E, while segment profit nearly doubles from $707M to **$1,342M** (23.3% of total segment profit!) [ASSUMPTION].",
        "**Gross Margin, OpEx Leverage & SBC Discipline:** Consolidated gross margin expands +30 bps over five years (3.84% FY26A → 4.14% FY31E) on Specialty MSO and Other mix shift, while SG&A holds disciplined at 2.46% → 2.42% of revenue as the Indianapolis automated robotics DC opens in 2027. Acquisition intangible amortization ($530M → $410M) and Specialty Alliance unit vesting ($250M → $95M, per Note 14's $407M unrecognized balance vesting over ~4 years) gradually taper, lifting GAAP EBIT margin +52 bps from 1.03% to **1.55%** ($4,980M) with **SBC strictly expensed** throughout [ASSUMPTION].",
        "**Working Capital Float, CapEx & Capital Allocation:** Working capital days remain conservative (DSO 19.8d, DIO 25.8d, DPO tapering slightly from 57.2d to 56.8d), generating $298M–$466M/yr of structural operating cash float. CapEx averages 0.25% of revenue ($698M FY27E right on ~$700M guidance). GAAP CFO reflects scheduled opioid cash outflows (-$385M FY27E, -$340M/yr FY28E–FY31E) while leaving ample cash to fund $1.0B–$1.3B/yr in share repurchases (under the $6.4B authorization), Dividend Aristocrat payouts ($2.06 → $2.19/sh), and $1.6B in cumulative gross debt paydowns [ASSUMPTION].",
    ]
    for ab in assump_bullets:
        add_bullet(doc, ab, glyph="•", font_size=9.0)

    figs.add_chart(doc, "chart_03_revenue_by_segment_stacked_area.png", "Revenue by Reportable Segment — Stacked Area (FY2024A–FY2031E)", "CAH FY2026 Form 10-K Note 13 (2026-08-11) and internal Base Case draft estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geographic Region — U.S. vs. International (FY2024A–FY2031E)", "CAH FY2026 Form 10-K Note 13 (2026-08-11) and internal Base Case draft estimates [ASSUMPTION].")

    # Segment Revenue & Profit Summary Table (FY24A-FY31E)
    rev_c = [3, 4, 5, 7, 8, 9, 10, 11]
    rev_h = ["Segment Revenue & Profit ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_rows = [
        ["Pharma & Specialty Revenue"] + [fmt_m(ws_rev.cell(7, c).value) for c in rev_c],
        ["GMPD Revenue"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_c],
        ["  Other: NPHS (Nuclear)"] + [fmt_m(ws_rev.cell(11, c).value) for c in rev_c],
        ["  Other: at-Home Solutions"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_c],
        ["  Other: OptiFreight Logistics"] + [fmt_m(ws_rev.cell(13, c).value) for c in rev_c],
        ["Total Other Revenue"] + [fmt_m(ws_rev.cell(14, c).value) for c in rev_c],
        ["Consolidated Revenue (incl. Elim.)"] + [fmt_m(ws_rev.cell(18, c).value) for c in rev_c],
        ["Pharma & Specialty Profit"] + [fmt_m(ws_rev.cell(28, c).value) for c in rev_c],
        ["GMPD Segment Profit*"] + [fmt_m(ws_rev.cell(30, c).value) for c in rev_c],
        ["Other Segment Profit"] + [fmt_m(ws_rev.cell(32, c).value) for c in rev_c],
        ["Total Segment Profit"] + [fmt_m(ws_rev.cell(34, c).value) for c in rev_c],
        ["  Other % of Segment Profit"] + [fmt_p(ws_rev.cell(35, c).value) for c in rev_c],
    ]
    add_styled_table(
        doc, rev_h, rev_rows, col_widths=[2.04] + [0.62]*8, font_size=7.0,
        bold_rows=[5, 6, 10],
        source_note="CAH FY2026 Form 10-K Note 13 (2026-08-11) & internal draft model (Revenue Model tab) [ASSUMPTION]. *FY26A GMPD profit includes $100M IEEPA tariff refund."
    )

    figs.add_chart(doc, "chart_07_segment_margins.png", "Segment Operating Margin Divergence & Expansion Trajectory (FY2024A–FY2031E)", "CAH FY2026 Form 10-K Note 13 and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_08_margin_progression.png", "Consolidated GAAP Profitability Margin Expansion (FY2023A–FY2031E)", "CAH FY2026 Form 10-K (2026-08-11) and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_09_gaap_vs_nongaap_eps.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory (Explicit Reconciliation; FY2023A–FY2031E)", "CAH FY2026 10-K, Q1 FY2027 8-K (2026-11-05), and internal Base Case estimates [ASSUMPTION].")

    add_h2(doc, "3.3 Cash Flow Generation, Negative Working Capital & Balance Sheet Architecture")
    add_body(
        doc,
        "Cardinal Health's cash conversion mechanics are structurally superior to its optical P&L margins. Because Accounts Payable ($40,937M at September 30, 2026; ~57 days DPO) consistently exceeds combined Trade Receivables ($14,542M; ~20 days DSO) and Inventories ($18,395M; ~26 days DIO), Cardinal Health operates with an ~$8 billion+ structural supplier float. In FY2026, this engine generated **$5,174 million** in GAAP CFO, **$4,525 million** in GAAP levered FCF (CFO less $649M CapEx), and **$4,971 million** in Non-GAAP Adjusted FCF (excluding $401M litigation payouts and $45M Specialty Alliance unit repurchases). Our Base Case forecasts GAAP FCF expanding from **$2,985M** in FY2027E (Non-GAAP Adjusted FCF **$3,420M**, right alongside management's $3.5B–$4.0B outlook) to **$4,325M** ($4,715M Adjusted) by FY2031E [ASSUMPTION]."
    )
    add_body(
        doc,
        "On the Balance Sheet, Cardinal Health carries **negative book shareholders' equity** (-$2,724M at June 30, 2026; -$2,866M at September 30, 2026) — a direct accounting consequence of cumulative share repurchases ($7,614M treasury stock at FY26 end + $500M Q1 FY27 ASR) and historical opioid litigation charges rather than financial distress. Under our Base Case, strong retained earnings build transitions book equity back into positive territory by **FY2029E (+$671M)** and **+$4,699M by FY2031E**, while Net Financial Debt declines from $3,551M (`0.97x` LTM GAAP EBITDA vs. `4.00x` revolver covenant limit) to a **net cash position by FY2029E** (`-$427M` Net Debt), even after paying ~$1.75B in scheduled opioid settlements and repurchasing $5.9B in common stock over FY2027E–FY2031E [ASSUMPTION]."
    )

    figs.add_chart(doc, "chart_12_cash_flow_fcf.png", "Operating Cash Flow & Free Cash Flow Generation (FY2023A–FY2031E)", "CAH FY2026 10-K, FY2026 8-K Schedule 6, and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_13_working_capital_float.png", "Structural Negative Working Capital Advantage: Accounts Payable vs. AR + Inventory (FY23A–FY31E)", "CAH FY2026 Form 10-K Balance Sheets and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_14_capital_allocation.png", "Organic Capital Allocation: Share Repurchases, Dividends & CapEx (FY2023A–FY2031E)", "CAH FY2026 Form 10-K, Q1 FY2027 10-Q, and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_15_deleveraging_opioid_runoff.png", "Balance Sheet Deleveraging Trajectory & Opioid Settlement Accrual Run-Off (FY23A–FY31E)", "CAH FY2026 Form 10-K Note 6 & Note 7, Q1 FY2027 10-Q, and internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_16_debt_maturity_profile.png", "Debt Maturity Schedule as of June 30, 2026 (Total $8,886M; $4.0B Revolver + $5.26B Q1 Cash)", "CAH FY2026 Form 10-K Note 6 (filed 2026-08-11) & Q1 FY2027 Form 10-Q (2026-11-05).")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_body(
        doc,
        "We stress-tested our integrated 3-statement and DCF workbook across all three scenarios via the single `Scenarios!$C$4` toggle (confirming $0.00 Balance Sheet and Cash Flow checks across Bear, Base, and Bull). The resulting probability-weighted expected value (**$284.03**) aligns within $1.54 (+0.5%) of our Base Blended Target ($282.49), underscoring balanced risk/reward:"
    )
    sc_hdrs = ["Scenario (Case Toggle)", "Prob.", "FY26–31E Rev CAGR", "FY31E GAAP EBIT %", "FY27E Non-GAAP EPS", "DCF Perp. ($/sh)", "Blended Value", "vs. $282.86"]
    sc_rows = [
        ["Bear Case (Case = 1)", "20%", "2.82%", "1.01%", "$10.72", "$153.07", "$178.18", "-37.0%"],
        ["Base Case (Case = 2 — Active)", "60%", "4.85%", "1.55%", "$12.94", "$305.99", "$282.49", "-0.1%"],
        ["Bull Case (Case = 3)", "20%", "6.33%", "1.92%", "$14.60", "$487.87", "$394.51", "+39.5%"],
        ["Probability-Weighted Expected Value", "100%", "—", "—", "—", "—", "$284.03", "+0.4%"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows, col_widths=[1.85, 0.50, 0.80, 0.80, 0.80, 0.78, 0.78, 0.69], font_size=7.6,
        bold_rows=[1, 3],
        source_note="LibreOffice-verified Case 1 / Case 2 / Case 3 outputs from CAH_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary) [ASSUMPTION]."
    )
    figs.add_chart(doc, "chart_17_scenario_comparison.png", "Bear / Base / Bull Scenario Valuation & Fundamental Comparison (Prob.-Weighted EV: $284.03)", "Internal draft financial model (CAH_Financial_Model_2026-11-30.xlsx, Scenarios & Valuation Summary) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Valuation Analysis & 12-Month Price Target")

    add_h2(doc, "4.1 Discounted Cash Flow (DCF) Valuation & Zero-Double-Count Opioid Bridge")
    render_md_lines(doc, parse_md_section(val_text, "## 2. Discounted Cash Flow (DCF) Analysis"), font_size=9.1)
    figs.add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "DCF Perpetuity Implied Share Price Sensitivity: WACC vs. Terminal Growth (Base = $305.99)", "Internal draft model (CAH_Financial_Model_2026-11-30.xlsx, DCF tab). Color centered on $282.86 spot price [ASSUMPTION].", width_in=5.6)

    add_h2(doc, "4.2 Comparable Company Analysis (8 Active Listed Peers)")
    render_md_lines(doc, parse_md_section(val_text, "## 3. Comparable Company Analysis (8 Active Listed Peers)"), font_size=9.1)
    figs.add_chart(doc, "chart_18_peer_multiples_comparison.png", "Peer Valuation Multiples Benchmarking: EV/EBITDA & Forward P/E", "Yahoo Finance (yfinance) as of 2026-11-27 close; CAH* from internal draft model (FY27E GAAP EBITDA & Non-GAAP EPS).")

    add_h2(doc, "4.3 Sum-of-the-Parts (SOTP) Valuation Cross-Check")
    render_md_lines(doc, parse_md_section(val_text, "## 4. Sum-of-the-Parts (SOTP) Valuation Cross-Check"), font_size=9.1)
    figs.add_chart(doc, "chart_19_sotp_waterfall.png", "Sum-of-the-Parts (SOTP) Valuation Bridge — Including Opioid PV & Specialty Units ($283.49/sh)", "Internal draft model (CAH_Financial_Model_2026-11-30.xlsx, Valuation Summary & DCF tabs) [ASSUMPTION].")

    add_h2(doc, "4.4 Multi-Methodology Reconciliation, Football Field & Catalysts")
    render_md_lines(doc, parse_md_section(val_text, "## 5. Multi-Methodology Reconciliation, Scenarios & Football Field"), font_size=9.1)
    figs.add_chart(doc, "chart_32_valuation_football_field.png", "Cardinal Health (NYSE: CAH) — Valuation Football Field & 12-Month Target Price ($282.00)", "Internal draft model (CAH_Financial_Model_2026-11-30.xlsx, Valuation Summary) & yfinance (2026-11-27) [ASSUMPTION].")

    add_h2(doc, "4.5 Catalysts & Upside/Downside Triggers")
    render_md_lines(doc, parse_md_section(val_text, "## 6. Key Catalysts & Risks to Price Target"), font_size=9.1)

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Model Extracts (Balance Sheet & Cash Flow)")

    # Balance Sheet Extract (FY24A–FY31E + Q1FY27A)
    bs_c = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    bs_h = ["Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q1FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Equivalents"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_c],
        ["Trade Receivables, Net"] + [fmt_m(ws_bs.cell(8, c).value) for c in bs_c],
        ["Inventories, Net"] + [fmt_m(ws_bs.cell(9, c).value) for c in bs_c],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(12, c).value) for c in bs_c],
        ["PP&E, Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in bs_c],
        ["Goodwill & Intangibles, Net"] + [fmt_m(ws_bs.cell(14, c).value) for c in bs_c],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(16, c).value) for c in bs_c],
        ["Accounts Payable"] + [fmt_m(ws_bs.cell(19, c).value) for c in bs_c],
        ["Short-Term / Current Debt"] + [fmt_m(ws_bs.cell(20, c).value) for c in bs_c],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(22, c).value) for c in bs_c],
        ["Long-Term Debt"] + [fmt_m(ws_bs.cell(23, c).value) for c in bs_c],
        ["Def. Tax & Other Liab. (Opioid/Spec.)"] + [fmt_m(ws_bs.cell(24, c).value) for c in bs_c],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(25, c).value) for c in bs_c],
        ["TOTAL EQUITY / (DEFICIT)"] + [fmt_m(ws_bs.cell(33, c).value) for c in bs_c],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(35, c).value:.2f}" for c in bs_c],
        ["Total Gross Financial Debt"] + [fmt_m(ws_bs.cell(36, c).value) for c in bs_c],
        ["Net Financial Debt / (Cash)"] + [fmt_m(ws_bs.cell(37, c).value) for c in bs_c],
        ["Net Debt / GAAP EBITDA"] + [fmt_x(ws_bs.cell(38, c).value) for c in bs_c],
    ]
    add_styled_table(
        doc, bs_h, bs_rows, col_widths=[1.85] + [0.57]*9, font_size=6.8,
        bold_rows=[6, 12, 13, 14, 16],
        source_note="CAH FY2026 Form 10-K (2026-08-11), Q1 FY2027 Form 10-Q (2026-11-05), internal draft model (Balance Sheet tab) [ASSUMPTION]."
    )

    # Cash Flow Extract (FY24A–FY31E + LTM)
    cf_h = ["Cash Flow Statement ($M)", "FY24A", "FY25A", "FY26A", "LTM Q1", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["Consolidated Net Earnings"] + [fmt_m(ws_cf.cell(7, c).value) for c in bs_c],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(8, c).value) for c in bs_c],
        ["Share-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in bs_c],
        ["Operating Working Capital Flow"] + [fmt_m(ws_cf.cell(11, c).value) for c in bs_c],
        ["Opioid Outflows & Other Accr."] + [fmt_m(ws_cf.cell(12, c).value) for c in bs_c],
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in bs_c],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(16, c).value) for c in bs_c],
        ["Acquisitions, Net of Cash"] + [fmt_m(ws_cf.cell(17, c).value) for c in bs_c],
        ["Cash from Investing (CFI)"] + [fmt_m(ws_cf.cell(19, c).value) for c in bs_c],
        ["Net Debt Issuance / (Repay)"] + [fmt_m(ws_cf.cell(21, c).value) for c in bs_c],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(22, c).value) for c in bs_c],
        ["Common Dividends Paid"] + [fmt_m(ws_cf.cell(23, c).value) for c in bs_c],
        ["Cash from Financing (CFF)"] + [fmt_m(ws_cf.cell(26, c).value) for c in bs_c],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(29, c).value) for c in bs_c],
        ["GAAP Levered FCF (CFO - CapEx)"] + [fmt_m(ws_cf.cell(33, c).value) for c in bs_c],
        ["Non-GAAP Adjusted FCF"] + [fmt_m(ws_cf.cell(34, c).value) for c in bs_c],
    ]
    add_styled_table(
        doc, cf_h, cf_rows, col_widths=[1.85] + [0.57]*9, font_size=6.8,
        bold_rows=[5, 8, 12, 13, 14, 15],
        source_note="CAH FY2026 Form 10-K (2026-08-11), Q1 FY2027 Form 10-Q (2026-11-05), internal draft model (Cash Flow Statement tab) [ASSUMPTION]."
    )

    # Appendix B: Data Sources & Clickable Hyperlinks
    add_h1(doc, "Appendix B: Data Sources & Primary References")
    sources_list = [
        ("Cardinal Health, Inc. FY2026 Form 10-K (filed 2026-08-11, SEC EDGAR)", "https://www.sec.gov/Archives/edgar/data/721371/000072137126000038/cah-20260630.htm"),
        ("Cardinal Health, Inc. Q1 FY2027 Form 10-Q (filed 2026-11-05, SEC EDGAR)", "https://www.sec.gov/Archives/edgar/data/721371/000072137126000043/cah-20260930.htm"),
        ("Cardinal Health, Inc. Form 8-K — Q1 FY2027 Financial Results & Raised FY2027 Outlook (filed 2026-11-05)", "https://www.sec.gov/Archives/edgar/data/721371/000072137126000042/a27q1_x093026xex991xnewsre.htm"),
        ("Cardinal Health, Inc. Form 8-K — Binding Letter of Intent Extending CVS Health Through June 2032 (filed 2026-10-01)", "https://www.sec.gov/Archives/edgar/data/721371/000072137126000041/cah-20261001.htm"),
        ("Cardinal Health, Inc. 2026 Proxy Statement DEF 14A (filed 2026-09-21, SEC EDGAR)", "https://www.sec.gov/Archives/edgar/data/721371/000130817926000402/cah-20260921.htm"),
        ("Cardinal Health, Inc. Form 8-K — Q4 & Full-Year FY2026 Earnings Release & IEEPA Tariff Refund (filed 2026-08-11)", "https://www.sec.gov/Archives/edgar/data/721371/000072137126000037/a26q4_x063026xex991xnewsre.htm"),
        ("AdaptHealth Corp. Form 8-K — $235M Diabetes Health Divestiture to Cardinal Health (filed 2026-07-20)", "https://www.sec.gov/Archives/edgar/data/1725255/000110465926085086/tm2620877d1_ex99-1.htm"),
        ("Cardinal Health Newsroom — Specialty Networks Acquisition Completion (2024-03-18)", "https://newsroom.cardinalhealth.com/2024-03-18-Cardinal-Health-completes-acquisition-of-Specialty-Networks-and-its-PPS-Analytics-platform"),
        ("Cardinal Health Official Leadership Biographies (cardinalhealth.com)", "https://www.cardinalhealth.com/en/about-us/our-leaders.html"),
        ("Yahoo Finance (yfinance) — Equity Market Data, 52W Ranges, 5Y Betas, ^TNX & Peer Multiples (As of 2026-11-27 Close)", "https://finance.yahoo.com/quote/CAH"),
    ]
    for idx_s, (label, url) in enumerate(sources_list, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(f"{idx_s}. ")
        r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.bold = True
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, emailed to clients, or relied upon for trading decisions prior to full human analyst sign-off.",
        "**Not Investment Advice:** This internal draft is prepared solely for institutional research workflow review and does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted from Cardinal Health, Inc.'s primary SEC EDGAR filings (FY2026 Form 10-K filed August 11, 2026; Q1 FY2027 Form 10-Q and Form 8-K filed November 5, 2026; CVS LOI Form 8-K filed October 1, 2026; 2026 DEF 14A filed September 21, 2026) and live market feeds (Yahoo Finance as of November 27, 2026 close). GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF UFCF. All forward projections, terminal assumptions, and SOTP multiples represent illustrative draft analyst estimates ([ASSUMPTION]) subject to human verification.",
        "**Standardized Rating Definitions:** Buy = expected 12-month price return >= +15.0%; Hold = expected 12-month price return between -10.0% and +15.0%; Sell = expected 12-month price return <= -10.0%.",
    ]
    for d in disclaimers:
        add_body(doc, d, space_after=4.5, font_size=8.8)

    # Mandatory Analyst Review Sign-Off Table
    sign_hdrs = ["Review Role", "Sign-Off Placeholder", "Status", "Date"]
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING REVIEW", "2026-11-30"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "PENDING APPROVAL", "[DATE]"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, col_widths=[2.1, 2.5, 1.3, 1.1], font_size=8.5, right_align_from=4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({figs.n} embedded figures)")


if __name__ == "__main__":
    build_report()
