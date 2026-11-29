#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report Assembly (DOCX)
Assembles research/companies/BLK/reports/BLK_Initiation_Report_2026-11-28.docx using python-docx + openpyxl
(reading cached values from LibreOffice-recalculated BLK_Financial_Model_2026-11-28.xlsx), embedding all 20
300 DPI charts (<= 6.0" width), full Task 1 Company 101 prose, Task 2/3 model tables, clickable hyperlinks,
TOC/page-number fields, and mandatory Disclosures & Important Disclaimers appendix.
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

ROOT = Path("research/companies/BLK")
MODEL_PATH = ROOT / "models/BLK_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = ROOT / "reports/BLK_Research_Document_2026-11-28.md"
TASK3_PATH = ROOT / "reports/BLK_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX   = ROOT / "reports/BLK_Initiation_Report_2026-11-28.docx"

NAVY_HEX   = "1F4E79"
SUB_HEX    = "D9E1F2"
TOTAL_HEX  = "BDD7EE"
ALT_HEX    = "F7F9FC"
BORDER_HEX = "BFBFBF"

RGB_NAVY  = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK  = RGBColor(0x22, 0x22, 0x22)
RGB_GREY  = RGBColor(0x59, 0x59, 0x59)
RGB_RED   = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / python-docx Helpers
# ---------------------------------------------------------------------------
def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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


def set_table_borders(table, border_color=BORDER_HEX):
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


def add_hyperlink(paragraph, text: str, url: str, font_size=9.0):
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
    sz.set(qn("w:val"), str(int(font_size * 2)))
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


def add_styled_runs(p, text: str, base_size=9.5, base_color=RGB_DARK):
    """Parse **bold**, *italic*, `code` markdown tokens into native Word runs cleanly (zero raw syntax left!)."""
    # Strip markdown links [label](url) -> clickable hyperlinks!
    link_pat = re.compile(r'\[([^\]]+)\]\((https?://[^)]+)\)')
    pos = 0
    for m in link_pat.finditer(text):
        if m.start() > pos:
            _emit_inline(p, text[pos:m.start()], base_size, base_color)
        add_hyperlink(p, m.group(1), m.group(2), font_size=base_size)
        pos = m.end()
    if pos < len(text):
        _emit_inline(p, text[pos:], base_size, base_color)


def _emit_inline(p, chunk: str, base_size=9.5, base_color=RGB_DARK):
    chunk = chunk.replace("`", "")
    # Normalize nested **... *...*** patterns cleanly before tokenizing
    chunk = re.sub(r'\*\*\*(.+?)\*\*\*', r'**\1**', chunk)
    tokens = re.split(r'(\*\*[^*]+\*\*|\*[^*]+\*)', chunk)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2].replace("*", ""))
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1].replace("*", ""))
            r.italic = True
        else:
            r = p.add_run(tok.replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_banner(doc, title: str, level=1):
    p = doc.add_heading(title, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = RGB_NAVY
        r.font.size = Pt(13.5 if level == 1 else (11.2 if level == 2 else 10.2))
        r.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p


def add_body(doc, text: str, space_after=5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, glyph="• ", space_after=3.5, size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r0 = p.add_run(glyph)
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.color.rgb = RGB_NAVY
    r0.bold = True
    add_styled_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in=5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.bold = True
    rc.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.italic = True
    rs.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, total_rows=None, right_align_from=1, font_size=8.2, title=None, source=None):
    bold_rows = set(bold_rows or [])
    total_rows = set(total_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.bold = True
        rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Repeat header row on page breaks
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE
        if col_widths:
            cell.width = Inches(col_widths[j])

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_tot = i in total_rows
        is_bld = i in bold_rows or is_tot
        bg = TOTAL_HEX if is_tot else (SUB_HEX if i in bold_rows else (ALT_HEX if i % 2 == 1 else "FFFFFF"))
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_bg(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bld
            r.font.color.rgb = RGB_DARK
            if col_widths:
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.italic = True
        rs.font.color.rgb = RGB_GREY
    return tbl


def parse_md_sections(md_text: str):
    """Split markdown document into dict of {section_heading: body_text} by '## ' headings."""
    sections = {}
    cur_h = None
    buf = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            if cur_h:
                sections[cur_h] = "\n".join(buf).strip()
            cur_h = line[3:].strip()
            buf = []
        else:
            if cur_h is not None:
                buf.append(line)
    if cur_h:
        sections[cur_h] = "\n".join(buf).strip()
    return sections


def render_md_block(doc, md_block: str, heading_offset=2):
    """Render a markdown section cleanly into Word headings, paragraphs, bullets, and tables."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_section_banner(doc, line[4:].strip(), level=heading_offset)
            i += 1
            continue
        if line.startswith("#### "):
            add_section_banner(doc, line[5:].strip(), level=min(heading_offset + 1, 3))
            i += 1
            continue
        # Markdown table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            brows = []
            tots = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip() for c in lines[i].strip("|").split("|")]
                if len(vals) == len(hdrs):
                    if any(k in vals[0].lower() for k in ["total", "blended", "probability-weighted", "long-term subtotal", "calculated wacc"]):
                        tots.append(len(trows))
                    elif vals[0].startswith("**"):
                        brows.append(len(trows))
                    trows.append(vals)
                i += 1
            # Pick sensible right alignment
            ra = 1 if len(hdrs) <= 5 else 2
            add_styled_table(doc, hdrs, trows, bold_rows=brows, total_rows=tots, right_align_from=ra, font_size=8.0)
            continue
        # Numbered list or bullet
        if re.match(r'^(\d+\.|\-|\•)\s+', line):
            m = re.match(r'^(\d+\.)\s+(.*)$', line)
            if m:
                add_bullet(doc, m.group(2), glyph=f"{m.group(1)} ")
            else:
                add_bullet(doc, re.sub(r'^[\-\•]\s+', '', line), glyph="• ")
            i += 1
            continue
        # Italic footnote line
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*"))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.italic = True
            r.font.color.rgb = RGB_GREY
            i += 1
            continue
        # Normal paragraph
        add_body(doc, line)
        i += 1


def fmt_m(val):
    if val is None or not isinstance(val, (int, float)):
        return str(val or "—")
    return f"({abs(val):,.0f})" if val < 0 else f"{val:,.0f}"


def fmt_p(val):
    if val is None or not isinstance(val, (int, float)):
        return str(val or "—")
    return f"{val*100:.1f}%"


def fmt_d(val):
    if val is None or not isinstance(val, (int, float)):
        return str(val or "—")
    return f"${val:,.2f}"


# ---------------------------------------------------------------------------
# Main Assembly
# ---------------------------------------------------------------------------
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_w   = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    t1_sec = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = Document()

    # Page Setup — US Letter, dense institutional 0.65" margins (7.2" usable text width; charts capped <= 6.0")
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.60)
    sec.bottom_margin = Inches(0.60)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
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
    hr = hp.add_run("INITIATING COVERAGE: BlackRock, Inc. (NYSE: BLK) | HOLD — $1,200.00 Target | 2026-11-28")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.0)
    hr.font.color.rgb = RGB_GREY

    for ftr in [sec.first_page_footer, sec.footer]:
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.8)
        r1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.8)
        r2.font.color.rgb = RGB_GREY
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = RGB_GREY
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Notice Bar
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    set_cell_bg(dc, "FCE4D6")
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.bold = True
    dr.font.color.rgb = RGB_RED

    # Main Navy Masthead
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(mast)
    mc0, mc1 = mast.rows[0].cells[0], mast.rows[0].cells[1]
    mc0.width, mc1.width = Inches(4.8), Inches(2.4)
    set_cell_bg(mc0, NAVY_HEX)
    set_cell_bg(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=65, bottom=65, left=90, right=60)
    set_cell_margins(mc1, top=65, bottom=65, left=60, right=90)
    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(0)
    mr0 = mp0.add_run("INITIATING COVERAGE\n")
    mr0.font.name = "Calibri"; mr0.font.size = Pt(14); mr0.bold = True; mr0.font.color.rgb = RGB_WHITE
    mr0b = mp0.add_run("BlackRock, Inc. (NYSE: BLK)  |  Global Asset Management & FinTech")
    mr0b.font.name = "Calibri"; mr0b.font.size = Pt(9.5); mr0b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(0)
    mr1 = mp1.add_run("RATING: HOLD\n")
    mr1.font.name = "Calibri"; mr1.font.size = Pt(14); mr1.bold = True; mr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    mr1b = mp1.add_run("12M Target: $1,200.00 (+2.8%)\nNovember 28, 2026")
    mr1b.font.name = "Calibri"; mr1b.font.size = Pt(8.5); mr1b.font.color.rgb = RGB_WHITE

    # 2-Column Top Grid: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
    top_grid = doc.add_table(rows=1, cols=2)
    top_grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_grid)
    lc, rc = top_grid.rows[0].cells[0], top_grid.rows[0].cells[1]
    lc.width, rc.width = Inches(2.85), Inches(4.35)
    set_cell_margins(lc, top=30, bottom=20, left=40, right=50)
    set_cell_margins(rc, top=25, bottom=20, left=30, right=15)

    curr_p = float(ws_val["B15"].value)
    tgt_p  = float(ws_val["B16"].value)
    upside = float(ws_val["B17"].value)
    tot_r  = float(ws_val["B19"].value)
    mcap_b = float(ws_w["B22"].value) / 1000
    ev_b   = float(ws_cmp["F20"].value) / 1000

    kv_lines = [
        ("Rating:", "HOLD (Standardized Scale)"),
        ("Price (2026-11-27):", f"${curr_p:,.2f}"),
        ("12M Price Target:", f"${tgt_p:,.2f} ({upside:+.1%} / {tot_r:+.1%} TR)"),
        ("Bear / Bull Targets:", "$905.00 / $1,520.00"),
        ("52-Week Range:", "$917.39 – $1,242.12"),
        ("Economic Market Cap:", f"${mcap_b:.1f}B (164.5M dil. shs)"),
        ("Corporate EV:", f"${ev_b:.1f}B (ex-Sep Acct/CIPs)"),
        ("FY27E Div Yield:", f"{float(ws_val['B18'].value)*100:.2f}% ($24.30/sh)"),
        ("Fiscal Year End:", "December 31 (US GAAP)"),
    ]
    lp = lc.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0)
    lp.paragraph_format.space_after = Pt(1)
    lp.paragraph_format.line_spacing = 1.03
    set_cell_bg(lc, ALT_HEX)
    rlh = lp.add_run("KEY MARKET & RATING DATA\n")
    rlh.font.name = "Calibri"; rlh.font.size = Pt(8.2); rlh.bold = True; rlh.font.color.rgb = RGB_NAVY
    for k, v in kv_lines:
        rk = lp.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.7); rk.bold = True; rk.font.color.rgb = RGB_DARK
        rv = lp.add_run(f"{v}\n")
        rv.font.name = "Calibri"; rv.font.size = Pt(7.7); rv.font.color.rgb = RGB_DARK
    ra_hdr = lp.add_run("ANALYST REVIEW BLOCK\n")
    ra_hdr.font.name = "Calibri"; ra_hdr.font.size = Pt(7.9); ra_hdr.bold = True; ra_hdr.font.color.rgb = RGB_NAVY
    ra_txt = lp.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-28 | Status: DRAFT")
    ra_txt.font.name = "Calibri"; ra_txt.font.size = Pt(7.4); ra_txt.font.color.rgb = RGB_GREY

    rp = rc.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_before = Pt(0)
    rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    rp2 = rc.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_before = Pt(0)
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Figure 1: BLK 2Y Performance vs. S&P 500 & $1,200 Target (Yahoo Finance, 2026-11-27)")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(7.2); rr2.italic = True; rr2.font.color.rgb = RGB_GREY

    # Section Bar: Thesis Headline
    bar = doc.add_table(rows=1, cols=1)
    bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar.rows[0].cells[0]
    set_cell_bg(bc, SUB_HEX)
    set_cell_margins(bc, top=25, bottom=25, left=75, right=75)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — HOLD  |  UNRIVALED PUBLIC-PRIVATE-TECH PLATFORM, FAIRLY VALUED AT 18.5x NTM P/E")
    br.font.name = "Calibri"; br.font.size = Pt(8.8); br.bold = True; br.font.color.rgb = RGB_NAVY

    # 4 Quantified Page-1 Thesis Bullets
    p1_bullets = [
        "**Transformative Private-Markets & Data Pivot Drives Record $15.49T AUM.** Completing $28.3B of acquisitions across GIP (Oct 2024), Preqin (Mar 2025), and HPS Investment Partners (Jul 2025) has repositioned BlackRock into an unmatched whole-portfolio platform. In Q3 2026, Private Markets represented just 2.2% of AUM ($336.0B) yet generated 11.1% of base fees ($668M, ~80 bps) alongside 95% of performance fees, while Technology Services (Aladdin + Preqin) reached $588M (+14% YoY, +12% ACV) (Q3 2026 Form 10-Q).",
        "**Best-in-Class Organic Flow Velocity & 47.8% Operating Margin.** BlackRock captured $868.6B in LTM net inflows (10% organic base fee growth; 11% annualized in Q3 2026—its ninth consecutive quarter at or above its 5% target), propelling LTM GAAP revenue to $28.54B (+25.1% YoY in 9M 2026) and As-Adjusted Operating Margin to a record 47.8% in Q3 2026. Our Base Case projects revenue compounding at 8.1% annually from $29.4B in FY2026E to $39.9B in FY2030E (beating management's $35B 2030 target) and $43.3B by FY2031E [ASSUMPTION].",
        "**Disciplined HOLD Rating & $1,200.00 Target Reflect Elevated 4.94% 10Y Treasury Yield.** At $1,166.96 (18.5x FY2027E As-Adjusted EPS of $63.13 vs. 12.5x blended peer median), BLK already prices in strong execution. Using a 10.78% gross-debt WACC (4.94% 10Y UST, 1.26 Blume beta, 5.0% ERP) and clean corporate equity bridge (stripping out $70.5B Separate Accounts and CIPs, while reflecting 164.5M diluted shares incl. 7.6M Subco Units and $5.86B contingent consideration), our Perpetuity DCF yields $1,025.46 (-12.1%) and Exit Multiple DCF yields $1,326.18 (+13.6%). Blending DCF (55%) and Trading Comps (45%) derives our $1,200.00 12M target (+4.9% total return -> HOLD).",
        "**Key Catalysts & Entry Discipline ($1,000–$1,050 Buy Zone).** Upside catalysts include Q4 2026 earnings & January 2027 dividend hike, Aladdin-Preqin private-data bundling, 401(k)/wealth evergreen fund ramps, and long-term rate normalization (+$72/sh per -50 bps WACC). Primary risks include 1.38x equity-market beta on AUM, Vanguard overtaking iShares in U.S. ETFs (June 2026), GIP/HPS integration & CEO succession (Larry Fink, 73), and the 13-state Texas antitrust suit.",
    ]
    for btxt in p1_bullets:
        bp_i = add_bullet(doc, btxt, glyph="■ ", space_after=1.8, size=7.9)
        bp_i.paragraph_format.line_spacing = 1.05

    # Bottom Page-1 Financial & Valuation Summary Table (FY2024A - FY2028E)
    p1_cols = [6, 7, 9, 10, 11]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial & Valuation Summary", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    def rvals(ws, r, fn):
        return [fn(ws.cell(r, c).value) for c in p1_cols]
    p1_rows = [
        ["Ending AUM ($B)"]               + [f"${ws_rev.cell(14, c).value:,.1f}" for c in p1_cols],
        ["Total GAAP Revenue ($M)"]       + rvals(ws_is, 11, fmt_m),
        ["Revenue YoY Growth (%)"]        + rvals(ws_is, 12, fmt_p),
        ["As-Adjusted Operating Income ($M)"] + rvals(ws_is, 48, fmt_m),
        ["As-Adjusted Operating Margin (%)"]  + rvals(ws_is, 49, fmt_p),
        ["GAAP Operating Margin (%)"]     + rvals(ws_is, 25, fmt_p),
        ["GAAP EBITDA ($M)"]              + rvals(ws_is, 45, fmt_m),
        ["As-Adjusted Diluted EPS ($)"]   + rvals(ws_is, 51, fmt_d),
        ["GAAP Diluted EPS ($)"]          + rvals(ws_is, 42, fmt_d),
        ["Corporate FCF Ex-CIPs ($M)"]    + rvals(ws_cf, 33, fmt_m),
        ["P/E (As-Adjusted, x)"]          + [f"{curr_p / ws_is.cell(51, c).value:.1f}x" for c in p1_cols],
        ["EV / EBITDA (Corporate EV, x)"] + [f"{(ev_b * 1000) / ws_is.cell(45, c).value:.1f}x" for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.70, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_rows=[1, 3, 7, 10], right_align_from=1, font_size=7.4,
        source="BlackRock FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2028E internal model [ASSUMPTION]. Multiples at $1,166.96 (2026-11-27)."
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "*Note: Table of Contents updates automatically upon opening in Microsoft Word or exporting via LibreOffice.*", size=8.2)

    add_section_banner(doc, "REPORT ROADMAP & QUICK REFERENCE", level=2)
    toc_map = [
        ["Section 1", "Investment Thesis, Key Monitoring KPIs & Risk Assessment (12 Risks Across 4 Categories)"],
        ["Section 2", "Company 101: Business Overview, 38-Year History, Management & Governance, Products, GTM"],
        ["Section 3", "Industry Overview, Global TAM ($224T by 2031E) & Competitive Landscape (10 Peers)"],
        ["Section 4", "Financial Analysis (FY21A–LTM Q3 26), Projection Assumptions (FY26E–FY31E) & Scenarios"],
        ["Section 5", "Valuation Analysis: WACC, Live 5Y DCF, 5x5 Sensitivity, Peer Comps & Football Field"],
        ["Appendix A", "Extended Model Schedules & GAAP-to-As-Adjusted / Corporate Balance Sheet Reconciliations"],
        ["Appendix B", "Data Sources & References (Primary SEC EDGAR Filings, Transcripts & Industry Reports)"],
        ["Appendix C", "Disclosures, Important Disclaimers & Analyst Review Sign-Off (MANDATORY)"],
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_map, col_widths=[1.2, 6.0], right_align_from=99, font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_body(
        doc,
        "We initiate coverage of **BlackRock, Inc. (NYSE: BLK)** with a **HOLD** rating and a **12-Month Price Target of $1,200.00**, "
        "implying **+2.8% price appreciation** and **+4.9% total return** including a **2.1% forward dividend yield** ($24.30/share FY2027E [ASSUMPTION]) "
        "from the November 27, 2026 closing price of **$1,166.96**. BlackRock has executed one of the most consequential strategic pivots in financial services history—"
        "combining global ETF dominance ($6.36T iShares), enterprise risk technology (Aladdin + eFront + Preqin), and scaled private markets (GIP + HPS)—"
        "yet at **18.5x FY2027E As-Adjusted EPS** against a **4.94% 10-year Treasury yield**, risk/reward is evenly balanced."
    )

    add_section_banner(doc, "1.1 Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — The Private Markets Fee-Rate Multiplier (GIP + HPS + ElmTree):** Private markets represent just **2.2% of BlackRock's $15.49T AUM ($336.0B at Q3 2026)** yet already generate **11.1% of base fees ($668M/quarter, ~80 bps annualized fee rate)** and the overwhelming majority of performance fees ($600M alternatives carry in Q3 2026 alone). In our Base Case [ASSUMPTION], Private Markets AUM compounds at 14.5% annually to **$685.2B by FY2031E**, adding ~$2.8B+ in high-margin incremental base fees and structurally insulating BlackRock from passive equity fee compression.",
        "**Pillar 2 — Aladdin + eFront + Preqin Unifies Public & Private Investment Technology:** Technology Services & Subscription revenue reached **$1,981M in FY2025 (+23.6% YoY)** and **$588M in Q3 2026 (+14.2% YoY; +12% ACV)**, providing an ultra-sticky, non-market-correlated enterprise software franchise. Integrating Preqin's database of 190,000+ private funds with Aladdin and eFront positions BlackRock to standardize private-market risk analytics and indexing—driving projected Tech Services revenue to **$4.1B+ by FY2031E** (12.5% Base CAGR) [ASSUMPTION].",
        "**Pillar 3 — Unrivaled Global ETF & Active-Renaissance Flow Velocity:** Despite Vanguard narrowly edging ahead of iShares in U.S.-domiciled ETF assets in June 2026, BlackRock remains the **#1 global ETF provider ($6.36T AUM; $625.6B LTM net inflows)** and leads in higher-margin growth sleeves: Fixed Income ETFs ($1.33T), Active ETFs ($160B, doubling YoY), EMEA retail ETF savings plans, and Systematic Active Equities ($500B AUM, 92% outperforming benchmarks). Total LTM net inflows reached **$868.6B** (10% organic base fee growth).",
        "**Pillar 4 — Asset-Light Cash Conversion & Fortress AA-/Aa3 Balance Sheet:** Excluding pass-through Separate Accounts ($70.5B) and Consolidated Sponsored Investment Products (CIPs), BlackRock generated **$7,463M Corporate CFO Ex-CIPs in FY2025** and **$6,915M in 9M 2026** against CapEx of just ~1.5% of revenue. Corporate Cash ($12.09B) plus economic seed/equity-method investments ($6.45B) virtually match corporate debt ($12.74B) plus Level 3 contingent consideration ($5.86B), funding steady 6%+ dividend growth and $2.4B–$4.5B in annual share repurchases.",
    ]
    for ptxt in pillars:
        add_bullet(doc, ptxt, glyph="■ ")

    # KPI Monitoring Table
    kpi_rows = [
        ["Organic Base Fee Growth", "10% LTM / 11% Q3 26", "Sustained >= 6%–8%", "Falls < 3% for 2+ consecutive quarters"],
        ["Private Markets Gross Inflows", "$52.5B LTM (Q3 26)", ">= $70B–$80B/yr (pace for $400B 2030)", "Falls < $40B/yr or GIP/HPS exits"],
        ["Tech Services ACV Growth", "+12% YoY (Q3 26)", "Re-accelerates >= 14% via Preqin", "Slows < 8% (Aladdin attrition)"],
        ["As-Adjusted Operating Margin", "47.8% Q3 / 46.2% 9M26", "Sustains 47%–49%+", "Compresses < 43% on market drop"],
        ["10-Year US Treasury / WACC", "4.94% UST / 10.78% WACC", "Rates normalize < 4.25% (+$72/sh per -50bps)", "Yields break > 5.50% (WACC > 11.3%)"],
    ]
    add_styled_table(
        doc, ["Key Thesis KPI", "Latest Baseline", "Bullish Confirmation (Upgrade Trigger)", "Warning / Thesis Breaker"],
        kpi_rows, col_widths=[1.7, 1.4, 2.05, 2.05], right_align_from=99, font_size=8.0,
        title="Table 1 - Key Thesis Monitoring Scorecard & Upgrade / Downgrade Triggers",
        source="BlackRock Q3 2026 Earnings Release & Form 10-Q; internal analyst framework [ASSUMPTION]."
    )

    add_section_banner(doc, "1.2 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", level=2)
    if "9. RISK ASSESSMENT" in t1_sec:
        render_md_block(doc, t1_sec["9. RISK ASSESSMENT"], heading_offset=3)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)

    add_section_banner(doc, "2.1 Business Overview & Revenue Architecture", level=2)
    render_md_block(doc, t1_sec["1. COMPANY OVERVIEW"], heading_offset=3)
    add_chart(doc, "chart_05_aum_by_product_stacked_bar.png",
              "Figure 5 - BlackRock Ending AUM by Asset Class ($ Trillions, FY2021A–FY2031E)",
              "BlackRock FY2025 Form 10-K Table 8, Q3 2026 Earnings Release; internal Revenue Model [ASSUMPTION].")

    add_section_banner(doc, "2.2 Company History & Strategic Transformation (1988–2026)", level=2)
    render_md_block(doc, t1_sec["2. COMPANY HISTORY & STRATEGIC TRANSFORMATION"], heading_offset=3)

    add_section_banner(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_block(doc, t1_sec["3. MANAGEMENT TEAM & CORPORATE GOVERNANCE"], heading_offset=3)

    add_section_banner(doc, "2.4 Products, Services & Technology Stack", level=2)
    render_md_block(doc, t1_sec["4. PRODUCTS & SERVICES"], heading_offset=3)
    add_chart(doc, "chart_06_aum_vs_base_fees_mix.png",
              "Figure 6 - Q3 2026 AUM Share vs. Base-Fee Revenue Share: Private Markets Fee Multiplier",
              "BlackRock Q3 2026 Earnings Release Table 4 (filed October 14, 2026).")
    add_chart(doc, "chart_08_private_markets_growth.png",
              "Figure 8 - Private Markets AUM Scaling (FY2021A–FY2031E) & Q3 2026 Vertical Mix ($336.0B)",
              "BlackRock FY2025 Form 10-K, Q3 2026 Earnings Release Table 9; internal model [ASSUMPTION].")
    add_chart(doc, "chart_09_technology_services_trajectory.png",
              "Figure 9 - Technology Services & Subscription Revenue (Aladdin, eFront & Preqin, FY2021A–FY2031E)",
              "BlackRock FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q; internal Revenue Model [ASSUMPTION].")

    add_section_banner(doc, "2.5 Customers, Channels & Go-to-Market Flywheel", level=2)
    render_md_block(doc, t1_sec["5. CUSTOMERS & GO-TO-MARKET"], heading_offset=3)

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)

    add_section_banner(doc, "3.1 Global Asset Management Industry Overview", level=2)
    render_md_block(doc, t1_sec["6. INDUSTRY OVERVIEW"], heading_offset=3)

    add_section_banner(doc, "3.2 Competitive Landscape & Moat Assessment", level=2)
    render_md_block(doc, t1_sec["7. COMPETITIVE LANDSCAPE"], heading_offset=3)

    add_section_banner(doc, "3.3 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_block(doc, t1_sec["8. MARKET OPPORTUNITY (TAM / SAM / SOM)"], heading_offset=3)
    add_chart(doc, "chart_15_global_aum_tam_evolution.png",
              "Figure 15 - Global Asset Management TAM ($224.1T by 2031E) & Global ETF Expansion ($38.5T)",
              "PwC Asset Management Revolution 2026 (published November 23, 2026); intermediate years interpolated [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_section_banner(doc, "4.1 Historical Financial Performance (FY2021A–LTM Q3 2026)", level=2)
    add_body(
        doc,
        "Over the five-year span from FY2021A through LTM Q3 2026, BlackRock demonstrated exceptional cyclical resilience and post-2023 operating acceleration. "
        "Following the 2022 global equity and bond bear market (when AUM declined 14.1% to $8.59T and GAAP revenue dipped 7.7% to $17,873M), BlackRock rebounded powerfully: "
        "AUM expanded by **$6.89 trillion (+80.2%)** from year-end 2022 to **$15.49 trillion** at September 30, 2026, powered by **$641.4B** of FY2024 inflows, **$698.3B** of FY2025 inflows, "
        "and **$868.6B** in LTM Q3 2026 inflows alongside the GIP and HPS acquisitions. Total GAAP revenue climbed from $17,859M (FY2023) to **$24,216M (FY2025, +18.7% YoY)** and "
        "**$28,542M (LTM Q3 2026)**, with 9M 2026 revenue up +25.1% YoY to $21,534M (FY2025 Form 10-K; Q3 2026 Form 10-Q)."
    )
    add_body(
        doc,
        "Profitability analysis requires strict separation of GAAP and As-Adjusted metrics. GAAP operating margin temporarily compressed from 37.1% (FY2024) to 29.1% (FY2025) due to "
        "$775M of purchase-accounting intangible amortization, $860M of acquisition-related comp/transaction costs, and $720M of non-cash Level 3 contingent consideration fair-value expense. "
        "On an **As-Adjusted basis**, operating income surged from $6,593M (FY2023, 41.7% margin) to $9,600M (FY2025, 44.1% margin) and **$11,763M in LTM Q3 2026 (45.9% margin; 47.8% in Q3 2026)**, "
        "driving As-Adjusted Diluted EPS from $37.77 (FY2023) to $48.09 (FY2025) and **$55.66 LTM Q3 2026** (Q3 2026 Earnings Release)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - BlackRock Total GAAP Revenue ($B) & YoY Growth Rate (FY2021A–FY2031E)",
              "BlackRock FY2023/FY2025 10-Ks, Q3 2026 10-Q; internal Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Stream Stacked Area (FY2021A–FY2031E): Private Markets & Tech Mix Shift",
              "BlackRock SEC filings; internal Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Revenue by Geographic Region (Americas, EMEA, APAC — FY2021A–FY2031E)",
              "BlackRock FY2023/FY2025 10-K Note 25, Q3 2026 10-Q Note 18; internal Revenue Model [ASSUMPTION].")

    # Full Income Statement Table (FY23A, FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY29E, FY31E)
    is_cols = [5, 6, 7, 8, 9, 10, 12, 14]
    is_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value for c in is_cols]
    is_spec = [
        ("Investment Advisory, Admin & Sec Lending", 6, fmt_m, False),
        ("Investment Advisory Performance Fees",     7, fmt_m, False),
        ("Technology Services & Subscription",       8, fmt_m, False),
        ("Distribution Fees",                        9, fmt_m, False),
        ("Advisory & Other Revenue",                10, fmt_m, False),
        ("Total GAAP Revenue",                      11, fmt_m, True),
        ("  YoY Revenue Growth (%)",                12, fmt_p, False),
        ("Employee Compensation & Benefits",        15, fmt_m, False),
        ("Sales, Asset & Account Expense",          None, None, False),  # computed below
        ("General & Administration Expense",        19, fmt_m, False),
        ("Contingent Consid FV & Restructuring",    None, None, False),
        ("Amortization & Impairment of Intangibles",22, fmt_m, False),
        ("Total GAAP Operating Expenses",           23, fmt_m, True),
        ("GAAP Operating Income (EBIT)",            24, fmt_m, True),
        ("  GAAP Operating Margin (%)",             25, fmt_p, False),
        ("Total Nonoperating Income (Expense)",     31, fmt_m, False),
        ("Income Tax Expense",                      33, fmt_m, False),
        ("Net Income Attributable to BLK (GAAP)",   38, fmt_m, True),
        ("Memo: GAAP EBITDA ($M)",                  45, fmt_m, True),
        ("Memo: As-Adjusted Operating Income ($M)", 48, fmt_m, True),
        ("Memo: As-Adjusted Operating Margin (%)",  49, fmt_p, False),
        ("Memo: Diluted Shares (incl. Subco, M)",   41, lambda v: f"{v:,.1f}", False),
        ("GAAP Diluted EPS ($)",                    42, fmt_d, False),
        ("As-Adjusted Diluted EPS ($)",             51, fmt_d, True),
    ]
    is_rows = []
    is_b, is_t = [], []
    for idx_r, (lbl, r_num, fn, is_bflag) in enumerate(is_spec):
        if lbl == "Sales, Asset & Account Expense":
            vals = [fmt_m(ws_is.cell(16, c).value + ws_is.cell(17, c).value + ws_is.cell(18, c).value) for c in is_cols]
        elif lbl == "Contingent Consid FV & Restructuring":
            vals = [fmt_m(ws_is.cell(20, c).value + ws_is.cell(21, c).value) for c in is_cols]
        else:
            vals = [fn(ws_is.cell(r_num, c).value) for c in is_cols]
        is_rows.append([lbl] + vals)
        if lbl in ("Total GAAP Revenue", "GAAP Operating Income (EBIT)", "Net Income Attributable to BLK (GAAP)", "As-Adjusted Diluted EPS ($)"):
            is_t.append(idx_r)
        elif is_bflag:
            is_b.append(idx_r)

    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[2.20, 0.62, 0.62, 0.62, 0.66, 0.62, 0.62, 0.62, 0.62],
        bold_rows=is_b, total_rows=is_t, right_align_from=1, font_size=7.3,
        title="Table 2 - BlackRock Consolidated Income Statement & Non-GAAP Reconciliation (FY2023A–FY2031E)",
        source="BlackRock FY2025 10-K, Q3 2026 10-Q; internal Income Statement tab (BLK_Financial_Model_2026-11-28.xlsx) [ASSUMPTION]."
    )

    add_section_banner(doc, "4.2 Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    add_body(
        doc,
        "Our Base Case model (`Scenarios!Case = 2`) anchors FY2026E directly on 9M 2026 actuals ($21,534M revenue) plus a measured Q4 2026E finish ($29,369M full-year revenue, +21.3% YoY), "
        "and then projects five forward fiscal years (**FY2027E–FY2031E**) built from bottom-up AUM roll-forwards and explicit fee-rate mechanics:"
    )
    assump_bullets = [
        "**AUM Roll-Forward & Net Inflows:** We project **4.5% annual organic net inflows** (% of beginning AUM—conservative vs. LTM Q3 2026 actual 6.5% / $869B) combined with **4.5% normalized blended market appreciation**, compounding total AUM from $15.49T (Q3 2026) to **$21.74T by FY2030E** and **$23.56T by FY2031E**. Private Markets AUM compounds at **14.5% annually** from $336.0B to **$685.2B by FY2031E**, capturing steady institutional and wealth fundraising across GIP infrastructure and HPS private credit.",
        "**Fee Rates & Mix Shift:** Core public/ETF/cash base fee rates drift gently by **-0.15 bps/year** reflecting Vanguard U.S. core beta pricing pressure, while Private Markets sustains **~80 bps** (tapering -0.5 bps/yr for institutional scale tiering). Crucially, rising private-markets mix keeps BlackRock's **consolidated blended base-fee rate highly resilient near ~15.0–15.4 bps** through FY2031E.",
        "**Technology Services & Performance Fees:** Technology Services & Subscription revenue (`Aladdin + eFront + Preqin`) compounds at **12.5% annually** from $2,289M (FY2026E) to **$4,125M (FY2031E)**, lifting Tech to 9.5% of total revenue. Performance fees normalize to ~36 bps of beginning Alternatives AUM (~$1.7B–$2.9B/yr), capturing expanding GIP/HPS carried interest without extrapolating peak cycle realizations.",
        "**Operating Leverage, Taxes, CapEx & Capital Allocation:** Core employee compensation (including SBC as a real economic expense at ~4.2% of revenue) stabilizes at **30.5% of GAAP revenue** while acquisition-related integration costs ($455M FY2026E -> $150M FY2027E -> $0 by FY2028E) roll off. Core G&A holds at **9.4% of revenue**. As-Adjusted Operating Margin expands steadily from 46.8% (FY2026E) to **47.3% (FY2031E)**, while GAAP EBIT margin rebounds to **41.0%** as finite-lived intangible amortization tapers from $1,105M to $720M. Effective cash/GAAP tax rate is modeled at **24.5%**, CapEx at **1.5% of revenue**, dividends grow **6.0%/yr** ($22.92 FY26E -> $30.67 FY31E), and share repurchases scale from **$2.4B (FY26E)** to **$4.5B (FY31E)** reducing diluted shares ~1.1%/yr.",
    ]
    for ab in assump_bullets:
        add_bullet(doc, ab)

    add_chart(doc, "chart_07_net_inflows_and_organic_growth.png",
              "Figure 7 - Annual Net Inflows ($B) & Resilient Blended Base-Fee Rate (bps, FY2021A–FY2031E)",
              "BlackRock SEC filings & Q3 2026 Earnings Release; internal Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_10_gaap_vs_adjusted_margins.png",
              "Figure 10 - GAAP Operating Margin, As-Adjusted Operating Margin & GAAP EBITDA Margin Evolution",
              "BlackRock SEC filings; internal Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_trajectory_and_dividends.png",
              "Figure 11 - Diluted EPS (GAAP vs. As-Adjusted) & Dividends Declared per Share (FY2021A–FY2031E)",
              "BlackRock SEC filings (incl. Subco Units from Q3 2025); internal Income Statement [ASSUMPTION].")

    add_section_banner(doc, "4.3 Cash Flow Generation & Corporate Balance Sheet Strength", level=2)
    add_body(
        doc,
        "A critical analytical distinction in evaluating BlackRock is separating **Corporate Cash Flows** from GAAP pass-through cash flows of **Consolidated Sponsored Investment Products (CIPs)**. "
        "Under US GAAP, client investments made inside newly seeded consolidated funds reduce GAAP Operating Cash Flow (-$3,536M in FY2025; -$3,962M in 9M 2026) while the matching third-party "
        "investor subscriptions appear in Financing Cash Flow. Stripping out CIPs per BlackRock's supplemental disclosures reveals extraordinary asset-light cash generation: **Corporate Levered FCF Ex-CIPs "
        "reached $7,088M in FY2025 and $8,938M in LTM Q3 2026**, projected to expand from **$10,329M (FY2026E)** to **$16,709M (FY2031E)** [ASSUMPTION]."
    )
    add_chart(doc, "chart_12_corporate_fcf_and_capital_return.png",
              "Figure 12 - Corporate Levered Free Cash Flow (Excl. CIPs) vs. Dividends & Share Repurchases",
              "BlackRock FY2023/FY2025 10-K T47, Q3 2026 10-Q T83; internal Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_cash_vs_debt.png",
              "Figure 13 - Corporate Debt Maturity Schedule ($12.84B Par) & Q3 2026 Corporate Liquidity vs. Obligations",
              "BlackRock Q3 2026 Form 10-Q (Tables 41, 79, 84 & Note 13), filed November 4, 2026.")

    # Cash Flow & Balance Sheet Compact Table
    cf_spec = [
        ("Corporate CFO Excl. CIPs ($M)",        ws_cf, 11, True),
        ("Capital Expenditures ($M)",            ws_cf, 16, False),
        ("Corporate Levered FCF Ex-CIPs ($M)",   ws_cf, 33, True),
        ("Dividends & Subco Distributions ($M)", ws_cf, 23, False),
        ("Share & Subco Unit Repurchases ($M)",  ws_cf, 24, False),
        ("Corporate Cash Excl. CIPs ($M)",       ws_bs, 42, True),
        ("Economic Seed & Eq-Method Invest ($M)",ws_bs, 43, False),
        ("Corporate LT Borrowings ($M)",         ws_bs, 44, True),
        ("Contingent Consid Liabilities L3 ($M)",ws_bs, 22, False),
        ("Total GAAP Assets (incl. Sep Acct)",   ws_bs, 15, False),
        ("Balance Sheet Check (Assets - L&E)",   ws_bs, 38, True),
    ]
    cf_rows = [[lbl] + [fmt_m(ws.cell(r, c).value) for c in is_cols] for lbl, ws, r, _ in cf_spec]
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet Highlights ($M)"] + [ws_is.cell(4, c).value for c in is_cols],
        cf_rows, col_widths=[2.20, 0.62, 0.62, 0.62, 0.66, 0.62, 0.62, 0.62, 0.62],
        bold_rows=[0, 5, 7], total_rows=[2, 10], right_align_from=1, font_size=7.3,
        title="Table 3 - Corporate Cash Flow (Excl. CIPs) & Balance Sheet Summary (FY2023A–FY2031E)",
        source="BlackRock FY2025 10-K, Q3 2026 10-Q; internal Cash Flow & Balance Sheet tabs (BS Check = 0.00 every period)."
    )

    add_section_banner(doc, "4.4 Scenario Analysis (Bear / Base / Bull)", level=2)
    sc_tbl_rows = [
        ["Organic Net Inflow Rate (% Beg AUM)", "2.5%", "4.5%", "6.2%"],
        ["Annual Market Appreciation / FX",     "2.0%", "4.5%", "6.5%"],
        ["Private Markets Annual AUM Growth",   "9.0%", "14.5%", "19.5%"],
        ["Core Base Fee Drift (bps/yr ex-mix)", "-0.40", "-0.15", "+0.05"],
        ["Tech Services Annual Growth",         "8.5%", "12.5%", "16.5%"],
        ["Core Compensation Ratio (% Rev)",     "32.5%", "30.5%", "29.0%"],
        ["FY2026E–FY2031E Revenue CAGR",        "2.3%", "8.1%", "13.1%"],
        ["FY2031E GAAP Revenue ($M)",           "$32,799", "$43,255", "$54,311"],
        ["FY2031E As-Adjusted Op Margin",       "43.9%", "47.3%", "49.9%"],
        ["Terminal Growth (g) / Exit Mult",     "2.50% / 13.0x", "3.25% / 15.0x", "3.50% / 17.0x"],
        ["Perpetuity DCF Implied Price ($)",    "$683.06", "$1,025.46", "$1,380.92"],
        ["Blended 12M Scenario Target ($)",     "$903.49", "$1,200.43", "$1,522.15"],
        ["Scenario Probability Weight",         "25%", "55%", "20%"],
    ]
    add_styled_table(
        doc, ["Scenario Parameter / Output [ASSUMPTION]", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"],
        sc_tbl_rows, col_widths=[2.7, 1.5, 1.5, 1.5], bold_rows=[6, 7, 8, 10], total_rows=[11],
        right_align_from=1, font_size=8.2,
        title="Table 4 - Bear / Base / Bull Operating Drivers & Valuation Outputs (Single Workbook Case Toggle)",
        source="Internal Financial Model (Scenarios & Valuation Summary tabs; exact 3-case LibreOffice sweep)."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_eps.png",
              "Figure 14 - Bear / Base / Bull Scenario Comparison: FY2031E Revenue & Blended Implied Share Price",
              "Internal Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    add_body(
        doc,
        "We value BlackRock using a balanced multi-methodology framework weighting **Intrinsic DCF at 55%** (30% Perpetuity Growth + 25% Exit EV/EBITDA Multiple) and "
        "**Relative Trading Comparables at 45%** (30% Forward P/E on FY2027E As-Adjusted EPS + 15% Forward EV/EBITDA). Precedent asset-management M&A transactions are shown strictly "
        "as a **0%-weighted reference cross-check** because a takeover of a $192B market-cap global leader is highly unlikely. Blending all four active methodologies produces a "
        "**12-Month Target Price of $1,200.00** (exact unrounded: **$1,200.43**), corroborated by our probability-weighted scenario expected value of **$1,190.54**."
    )

    add_section_banner(doc, "5.1 WACC Build & Discounted Cash Flow (DCF) Valuation", level=2)
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, 2026-11-27)", f"{ws_w['B6'].value*100:.2f}%", "Yahoo Finance closing yield"],
        ["Blume-Adjusted Beta (0.67 * 1.382 raw + 0.33 * 1.0)", f"{ws_w['B8'].value:.2f}", "5Y monthly vs. S&P 500 [ASSUMPTION]"],
        ["Equity Risk Premium (ERP)", f"{ws_w['B9'].value*100:.2f}%", "Institutional US ERP in ~4.9% Rf regime"],
        ["Cost of Equity (Ke = Rf + Beta * ERP)", f"{ws_w['B10'].value*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Rf + 61 bps Aa3/AA- spread)", f"{ws_w['B14'].value*100:.2f}%", "Matches 2034–2055 senior notes YTM"],
        ["After-Tax Cost of Debt (24.5% Marginal Tax Rate)", f"{ws_w['B16'].value*100:.2f}%", "Pre-Tax Kd * (1 - 24.5%)"],
        ["Gross Capital Weights (E=$192.0B / D=$12.7B / P=$0)", "93.78% / 6.22% / 0.00%", "Includes 7.6M Subco Units in E (164.5M shs)"],
        ["Weighted Average Cost of Capital (DCF_WACC)", f"{ws_w['B32'].value*100:.2f}%", "Gross-capitalization basis (E + D + P)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
        col_widths=[3.1, 1.5, 2.6], bold_rows=[3, 5], total_rows=[7], right_align_from=1, font_size=8.2,
        title="Table 5 - BlackRock 3-Tranche Gross-Capitalization WACC Build",
        source="Yahoo Finance (2026-11-27), Q3 2026 Form 10-Q; internal WACC tab."
    )

    # Explicit 5Y UFCF Table
    ufcf_hdrs = ["DCF Explicit UFCF ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR"]
    ufcf_rows = [
        ["Total GAAP Revenue"]          + [fmt_m(ws_dcf.cell(8, c).value) for c in range(3, 8)] + [fmt_p(ws_dcf["H8"].value)],
        ["GAAP EBIT (SBC Expensed)"]    + [fmt_m(ws_dcf.cell(9, c).value) for c in range(3, 8)] + [fmt_p(ws_dcf["H9"].value)],
        ["Less: Cash Taxes (24.5%)"]    + [fmt_m(ws_dcf.cell(10, c).value) for c in range(3, 8)] + ["—"],
        ["NOPAT"]                       + [fmt_m(ws_dcf.cell(11, c).value) for c in range(3, 8)] + ["—"],
        ["Plus: D&A (incl. Intangibles)"] + [fmt_m(ws_dcf.cell(12, c).value) for c in range(3, 8)] + ["—"],
        ["Less: Capital Expenditures"]  + [fmt_m(ws_dcf.cell(13, c).value) for c in range(3, 8)] + ["—"],
        ["Plus/(Less): Change in NWC"]  + [fmt_m(ws_dcf.cell(14, c).value) for c in range(3, 8)] + ["—"],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(15, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H15"].value)],
        ["Mid-Year Period (t - 0.5)"]   + [f"{ws_dcf.cell(17, c).value:.2f}" for c in range(3, 8)] + ["—"],
        ["PV of Explicit UFCF (@10.78%)"] + [fmt_m(ws_dcf.cell(19, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H19"].value)],
    ]
    add_styled_table(
        doc, ufcf_hdrs, ufcf_rows, col_widths=[2.10, 0.82, 0.82, 0.82, 0.82, 0.82, 1.00],
        bold_rows=[3], total_rows=[7, 9], right_align_from=1, font_size=7.8,
        title="Table 6 - 5-Year Explicit Unlevered Free Cash Flow Schedule (FY2027E–FY2031E)",
        source="Internal DCF Tab (BLK_Financial_Model_2026-11-28.xlsx); SBC remains expensed in GAAP EBIT [ASSUMPTION]."
    )

    add_body(
        doc,
        "**Terminal Value & Diagnostic Concentration Disclosure:** Discounting our 5-year explicit UFCFs ($60,490M cumulative) at 10.78% mid-year yields **$46,538M**. "
        "Under our primary **Perpetuity Growth Method** (`g = 3.25%`, discounted mid-year consistent at `t = 4.5`), PV of Terminal Value is **$122,207M**, giving an Implied EV of **$168,745M** "
        "(implying a conservative 10.1x exit EV/EBITDA). Terminal Value accounts for **72.4% of EV**—modestly above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. "
        "Rather than artificially tuning WACC or `g` to clear this benchmark, we disclose the 72.4% share transparently (a direct reflection of 8%+ asset-light compounding) and cross-check "
        "against our **Exit Multiple DCF** (`15.0x` FY2031E EBITDA of $19,097M, discounted strictly at end-of-year `t = 5.0`), which produces an Implied EV of **$218,214M** and **$1,326.18/share**. "
        "After our exact Q3 2026 corporate equity bridge (`-$12,740M` corporate debt, `-$5,858M` Level 3 contingent consideration, `+$12,090M` corporate cash ex-CIPs, `+$6,451M` economic seed/equity-method investments; net bridge `-$57M`) "
        "divided by **164.5M fully diluted shares (incl. 7.6M Subco Units)**, Perpetuity DCF yields **$1,025.46/share (-12.1%)**."
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 17 - Perpetuity DCF Enterprise-to-Equity Valuation Bridge ($168.7B Equity = $1,025.46/sh)",
              "Internal DCF Tab & BlackRock Q3 2026 Form 10-Q (Excl. Separate Accounts & CIPs).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 - 5x5 Perpetuity DCF Sensitivity Heatmap (WACC vs. Terminal Growth Rate g)",
              "Internal DCF Tab live SUMPRODUCT 5x5 sensitivity matrix; center cell = $1,025.46.")

    # 5x5 Sensitivity Table in DOCX
    sens_hdrs = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(44, c).value*100:.2f}%" for c in range(3, 8)]
    sens_rows = []
    for r in range(45, 50):
        row_s = [f"{ws_dcf.cell(r, 2).value*100:.2f}%"]
        for c in range(3, 8):
            v = ws_dcf.cell(r, c).value
            txt = f"${v:,.2f}"
            if r == 47 and c == 5:
                txt = f"[{txt}]"
            row_s.append(txt)
        sens_rows.append(row_s)
    add_styled_table(
        doc, sens_hdrs, sens_rows, col_widths=[1.45, 1.15, 1.15, 1.15, 1.15, 1.15],
        bold_rows=[2], right_align_from=1, font_size=8.2,
        title="Table 7 - Perpetuity DCF 5x5 Sensitivity Matrix ($/Share; Base Center = [$1,025.46])",
        source="Internal DCF Tab (live SUMPRODUCT formulas; every -50 bps in WACC adds ~$72/share)."
    )

    add_section_banner(doc, "5.2 Comparable Company Analysis", level=2)
    cmp_hdrs = ["Company", "Ticker", "Bucket", "Price", "MCap ($M)", "EV ($M)", "Op Mgn", "NTM P/E", "EV/Rev", "EV/EBITDA"]
    cmp_rows = []
    for r in list(range(6, 14)) + list(range(14, 19)) + [20]:
        nm = ws_cmp.cell(r, 1).value
        tkr = ws_cmp.cell(r, 2).value or ""
        bkt = ws_cmp.cell(r, 3).value or ""
        prc = fmt_d(ws_cmp.cell(r, 4).value) if isinstance(ws_cmp.cell(r, 4).value, (int, float)) else "—"
        mc  = fmt_m(ws_cmp.cell(r, 5).value)
        ev  = fmt_m(ws_cmp.cell(r, 6).value)
        om  = fmt_p(ws_cmp.cell(r, 9).value)
        pe  = f"{ws_cmp.cell(r, 10).value:.1f}x" if isinstance(ws_cmp.cell(r, 10).value, (int, float)) else "NM"
        evr = f"{ws_cmp.cell(r, 11).value:.1f}x" if isinstance(ws_cmp.cell(r, 11).value, (int, float)) else "NM"
        eve = f"{ws_cmp.cell(r, 12).value:.1f}x" if isinstance(ws_cmp.cell(r, 12).value, (int, float)) else "NM"
        cmp_rows.append([nm, tkr, bkt, prc, mc, ev, om, pe, evr, eve])
    add_styled_table(
        doc, cmp_hdrs, cmp_rows,
        col_widths=[1.48, 0.48, 0.72, 0.58, 0.72, 0.72, 0.56, 0.62, 0.62, 0.70],
        bold_rows=[8, 9, 11, 12], total_rows=[10, 13], right_align_from=3, font_size=7.3,
        title="Table 8 - Comparable Companies Valuation & Operating Benchmarks (as of 2026-11-27)",
        source="Yahoo Finance (2026-11-27), SEC Filings & BLK Financial Model (Comparable Companies tab). BLK Op Mgn = 45.9% As-Adj."
    )
    add_chart(doc, "chart_30_comps_margin_vs_pe_scatter.png",
              "Figure 18 - Comparable Companies Scatter: Operating Margin vs. Forward P/E",
              "Yahoo Finance (2026-11-27) & BLK Financial Model (Comparable Companies Tab).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 19 - Peer Trading Multiples Benchmark: Forward P/E & EV/LTM EBITDA",
              "Yahoo Finance (2026-11-27) & BLK Financial Model (Comparable Companies Tab).")

    add_section_banner(doc, "5.3 Valuation Reconciliation, Football Field & Catalysts", level=2)
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_d(ws_val.cell(r, 2).value),
            fmt_d(ws_val.cell(r, 3).value),
            fmt_d(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value),
            fmt_d(ws_val.cell(r, 6).value),
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)"],
        val_rows, col_widths=[2.70, 0.90, 0.90, 0.90, 0.75, 1.05],
        bold_rows=[0, 1, 2, 3], total_rows=[6], right_align_from=1, font_size=8.2,
        title="Table 9 - Blended 12-Month Valuation Summary (Rounded Target: $1,200.00 -> HOLD)",
        source="Internal Valuation Summary Tab (BLK_Financial_Model_2026-11-28.xlsx)."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 20 - BlackRock (BLK) Valuation Football Field vs. Current Price ($1,166.96) & 12M Target ($1,200.00)",
              "Internal Valuation Summary Tab; NYSE closing price as of 2026-11-27.")

    add_section_banner(doc, "5.4 Upcoming 12-Month Catalysts", level=2)
    cats = [
        "**Q4 2026 & Full-Year 2026 Earnings Release (Est. Mid-January 2027):** Expected confirmation of ~$29.4B full-year revenue, Q4 seasonal private-market carry realizations, 2027 share buyback pace ($550M+/qtr), and annual dividend increase.",
        "**Aladdin + Preqin Unified Private-Markets Product Launches (1H 2027):** Commercialization of integrated private-market benchmarks, indices, and Aladdin-Preqin portfolio risk tools re-accelerating Tech Services ACV growth above 14%.",
        "**401(k) & Wealth-Channel Private-Markets Distribution Ramps (2027):** Expansion of GIP/HPS evergreen semi-liquid funds across U.S. wirehouses and LifePath target-date retirement products advancing toward management's $400B 2030 fundraising goal.",
        "**Macro Rate Normalization Tailwind (2027):** Any sustained decline in the 10-year U.S. Treasury yield from 4.94% toward 4.00%–4.25% would lift BlackRock's intrinsic Perpetuity DCF value by ~$72–$140/share while boosting fixed-income AUM.",
    ]
    for ct in cats:
        add_bullet(doc, ct)

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX A: CORPORATE BALANCE SHEET & GAAP/AS-ADJUSTED RECONCILIATION", level=1)
    add_body(
        doc,
        "To ensure strict institutional accounting integrity for an asset manager, Table A1 reconciles BlackRock's Q3 2026 GAAP Balance Sheet ($177,898M) "
        "to its As-Adjusted Corporate Balance Sheet ($102,209M) by stripping out $70,521M of pass-through Separate Account Assets/Securities Lending Collateral and "
        "$5,168M of Consolidated Sponsored Investment Products (CIPs) per Q3 2026 Form 10-Q Table 79."
    )
    bs_rec_rows = [
        ["Cash and Cash Equivalents",                   "$12,877", "$0",      "$787",   "$12,090"],
        ["Accounts Receivable",                         "$5,762",  "$0",      "$0",     "$5,762"],
        ["Investments (Seed, Co-Invest, Carry & CIPs)", "$15,384", "$0",      "$4,298", "$11,086"],
        ["Separate Account Assets & Sec Lending Coll.", "$70,521", "$70,521", "$0",     "$0"],
        ["Goodwill & Intangible Assets, Net",           "$62,343", "$0",      "$0",     "$62,343"],
        ["ROU Assets & Other Assets (incl. $1.6B EqM)", "$11,011", "$0",      "$83",    "$10,928"],
        ["Total Assets",                                "$177,898","$70,521", "$5,168", "$102,209"],
        ["Long-Term Corporate Borrowings",              "$12,740", "$0",      "$0",     "$12,740"],
        ["Separate Account & Sec Lending Liabilities",  "$70,521", "$70,521", "$0",     "$0"],
        ["Contingent Consideration Liabilities (L3)",   "$5,858",  "$0",      "$0",     "$5,858"],
        ["Accrued Comp, AP, DTL, Leases & Other Liab",  "$21,004", "$0",      "$1,061", "$19,943"],
        ["Total Liabilities",                           "$110,123","$70,521", "$1,061", "$38,541"],
        ["BlackRock Stockholders' Equity",              "$58,131", "$0",      "$0",     "$58,131"],
        ["Noncontrolling Interests (CIPs & Subco)",     "$9,644",  "$0",      "$4,107", "$5,537"],
        ["Total Liabilities & Equity",                  "$177,898","$70,521", "$5,168", "$102,209"],
    ]
    add_styled_table(
        doc, ["Balance Sheet Line Item ($M, Sep 30, 2026)", "GAAP Basis", "Separate Accts", "CIPs", "As Adjusted (Corp)"],
        bs_rec_rows, col_widths=[2.70, 1.12, 1.12, 1.00, 1.26],
        bold_rows=[0, 7, 9, 11, 12], total_rows=[6, 14], right_align_from=1, font_size=7.8,
        title="Table A1 - Q3 2026 GAAP to As-Adjusted Corporate Balance Sheet Reconciliation",
        source="BlackRock Q3 2026 Form 10-Q (Table 79, filed November 4, 2026). Net economic seed/co-invest exposure = $4,851M after stripping carried interest ($3,690M) & hedged/deferred comp ($2,457M)."
    )

    add_section_banner(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    if "10. DATA SOURCES & REFERENCES" in t1_sec:
        render_md_block(doc, t1_sec["10. DATA SOURCES & REFERENCES"], heading_offset=2)

    add_section_banner(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed equity research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions without independent human verification.",
        "**Not Investment Advice / No Solicitation:** This draft does not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security or financial instrument. Past performance is not indicative of future results. Investors should consult qualified financial, legal, and tax advisors before making investment decisions.",
        "**Data Sources, GAAP vs. Non-GAAP & Assumption Disclosure:** Historical financial data is extracted from BlackRock, Inc.'s primary SEC filings (FY2023 Form 10-K, FY2025 Form 10-K, 2026 DEF 14A, Q3 2026 Form 10-Q, and Earnings Releases) and market data via Yahoo Finance as of November 27, 2026. GAAP and Non-GAAP ('As Adjusted') financial metrics are explicitly separated and reconciled throughout. All forward projections (FY2026E–FY2031E), scenario probabilities, WACC parameters, and target multiples represent illustrative analyst draft assumptions tagged [ASSUMPTION] subject to human review.",
        "**Valuation & Rating Methodology Disclosure:** Our standardized rating scale assigns Buy (>= +15.0% 12-month expected total return), Hold (-10.0% to +15.0%), and Sell (<= -10.0%). Model calculations are audited via LibreOffice recalculation (`recalc_xlsx.py`: 1,382 live formulas, 0 errors, 0 uncached) and `validate_dcf.py` (status: PASS).",
    ]
    for di in disc_items:
        add_body(doc, di, space_after=4.5, size=8.6)

    # Mandatory Sign-Off Box
    sign_rows = [
        ["Lead Analyst Review:", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Completion Date:", "2026-11-28"],
        ["Approval Status:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT APPROVED FOR PUBLICATION)"],
    ]
    add_styled_table(doc, ["Review Control Field", "Status / Placeholder"], sign_rows,
                     col_widths=[2.2, 5.0], right_align_from=99, font_size=8.4)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
