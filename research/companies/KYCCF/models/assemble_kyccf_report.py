#!/usr/bin/env python3
"""
Task 5 — Institutional Equity Research Initiation Report Assembler (.docx)
Keyence Corporation (TSE: 6861.T / OTC: KYCCF) | Date: 2026-11-28
Reads strictly from the recalculated KYCCF_Financial_Model_2026-11-28.xlsx (data_only=True),
Task 1 Research Document, Task 3 Valuation Analysis, and Task 4 300 DPI PNG charts.
"""

import os
import re
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = "/home/antigravity/edipal/equity-research"
MODEL_PATH = os.path.join(REPO_ROOT, "research/companies/KYCCF/models/KYCCF_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = os.path.join(REPO_ROOT, "research/companies/KYCCF/reports/KYCCF_Research_Document_2026-11-28.md")
VALUATION_MD = os.path.join(REPO_ROOT, "research/companies/KYCCF/reports/KYCCF_Valuation_Analysis_2026-11-28.md")
CHART_DIR = os.path.join(REPO_ROOT, "research/companies/KYCCF/reports/charts")
OUT_DOCX = os.path.join(REPO_ROOT, "research/companies/KYCCF/reports/KYCCF_Initiation_Report_2026-11-28.docx")

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_ICE  = "EBF2F7"
HEX_ZEBRA = "F7F9FC"
HEX_WARN_BG = "FFF3CD"
HEX_WARN_BD = "D97706"
HEX_BORDER = "CBD5E1"
HEX_DARK = "1E293B"
HEX_MUTED = "595959"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_CRIMSON = RGBColor(0xB8, 0x32, 0x27)
RGB_GREEN = RGBColor(0x1E, 0x7E, 0x34)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_MAIN = "Carlito"  # Metric-compatible with Calibri, installed on VM

# Load audited cached workbook values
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

FX_SPOT = 159.55
CUR_JPY = ws_val["C15"].value
CUR_USD = ws_val["F15"].value
TGT_JPY = ws_val["C16"].value
TGT_USD = ws_val["F16"].value
UPSIDE_P = ws_val["C17"].value
DIV_YLD  = ws_val["C18"].value
TOT_RET  = ws_val["C19"].value
RATING   = ws_val["C20"].value

# ==============================================================================
# DOCX XML STYLING HELPERS
# ==============================================================================
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, border_color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>
            <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))

def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

def add_field(paragraph, field_text, font_size=8.5, color=RGB_MUTED, bold=False):
    run = paragraph.add_run()
    run.font.name = FONT_MAIN
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    run.bold = bold
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls('w'), field_text))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def add_hyperlink(paragraph, url, text, color_hex="1F4E79"):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_MAIN)
    rFonts.set(qn("w:hAnsi"), FONT_MAIN)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")  # 8.5pt
    rPr.append(sz)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_p_border_bottom(paragraph, color_hex=HEX_NAVY, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/></w:pBdr>')
    pPr.append(pBdr)

def add_callout_box(doc, title, text, bg_hex=HEX_ICE, border_hex=HEX_NAVY):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>
            <w:top w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>
            <w:right w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>
            <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>
        </w:tcBorders>
    '''))
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r_t = p.add_run(title + "\n")
    r_t.bold = True
    r_t.font.name = FONT_MAIN
    r_t.font.size = Pt(9.5)
    r_t.font.color.rgb = RGB_NAVY if border_hex == HEX_NAVY else RGB_CRIMSON
    r_b = p.add_run(text)
    r_b.font.name = FONT_MAIN
    r_b.font.size = Pt(9.0)
    r_b.font.color.rgb = RGB_DARK
    set_row_cant_split(tbl.rows[0])
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)

def add_styled_table(doc, headers, rows, col_widths=None, alignments=None, bold_rows=None, font_size=8.3, caption=None, source_note=None):
    bold_rows = set(bold_rows or [])
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.bold = True
        rc.font.name = FONT_MAIN
        rc.font.size = Pt(9.5)
        rc.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=60, bottom=60, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if alignments and j < len(alignments):
            p.alignment = alignments[j]
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h_text))
        r.bold = True
        r.font.name = FONT_MAIN
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_bold = i in bold_rows
        bg = HEX_ICE if is_bold else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if alignments and j < len(alignments):
                p.alignment = alignments[j]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.bold = is_bold
            r.font.name = FONT_MAIN
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY if is_bold else RGB_DARK

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(source_note)
        rs.italic = True
        rs.font.name = FONT_MAIN
        rs.font.size = Pt(7.8)
        rs.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)

fig_counter = [0]
def add_chart(doc, filename, caption, source, width_in=5.95):
    fig_counter[0] += 1
    fpath = os.path.join(CHART_DIR, filename)
    if not os.path.exists(fpath):
        raise FileNotFoundError(f"Missing chart: {fpath}")
    # Caption above chart? Keep figure block together
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(fpath, width=Inches(min(width_in, 6.0)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(1)
    p_cap.paragraph_format.space_after = Pt(7)
    r1 = p_cap.add_run(f"Figure {fig_counter[0]}: {caption}  ")
    r1.bold = True
    r1.font.name = FONT_MAIN
    r1.font.size = Pt(8.3)
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(f"| Source: {source}")
    r2.italic = True
    r2.font.name = FONT_MAIN
    r2.font.size = Pt(8.0)
    r2.font.color.rgb = RGB_MUTED

# ==============================================================================
# CLEAN MARKDOWN-TO-DOCX INLINE PARSER (ZERO RAW MARKDOWN TOKENS)
# ==============================================================================
def add_formatted_runs(p, text, base_size=9.5, base_color=RGB_DARK):
    # Strip markdown link syntax [label](url) -> label (clean prose)
    text = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1', text)
    # Remove inline backticks cleanly
    text = text.replace("`", "")
    # Parse **bold** and *italic*
    tokens = re.split(r'(\*\*[^\*]+\*\*|\*[^\*]+\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = FONT_MAIN
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color

def render_markdown_section(doc, md_text, heading_level_offset=1, skip_tables=False):
    """Parse markdown lines cleanly into Word headings, paragraphs, bullets, and styled tables."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped or stripped == "---" or stripped.startswith("<!--"):
            i += 1
            continue
        # Blockquote -> callout or italic note
        if stripped.startswith(">"):
            quote_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quote_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            q_text = " ".join(quote_lines)
            q_text = re.sub(r'\*\*([^\*]+)\*\*', r'\1', q_text)
            add_callout_box(doc, "Analytical Note", q_text)
            continue
        # Markdown Table
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r'^\|[\s\-\:\|]+\|$', lines[i+1].strip()):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                headers = [re.sub(r'\*\*([^\*]+)\*\*', r'\1', c.strip()).replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                rows_parsed = []
                b_rows = []
                for idx_r, r_line in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in r_line.strip("|").split("|")]
                    if len(cells) < len(headers):
                        cells += [""] * (len(headers) - len(cells))
                    cells = cells[:len(headers)]
                    if any("**" in c for c in cells[:2]) and ("Total" in cells[0] or "Blended" in cells[0] or "Keyence" in cells[0] or "Base" in cells[0] or "Median" in cells[0]):
                        b_rows.append(idx_r)
                    clean_cells = [re.sub(r'\[([^\]]+)\]\([^\)]+\)', r'\1', re.sub(r'\*\*([^\*]+)\*\*', r'\1', c)).replace("`", "") for c in cells]
                    rows_parsed.append(clean_cells)
                # Compute sensible column widths totaling 6.9 inches
                n_c = len(headers)
                if n_c == 2:
                    cw = [2.1, 4.8]
                    al = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]
                elif n_c == 3:
                    cw = [1.8, 2.5, 2.6]
                    al = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]
                elif n_c == 4:
                    cw = [1.7, 1.4, 1.5, 2.3]
                    al = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT]
                else:
                    first_w = 1.9
                    rem_w = (6.9 - first_w) / max(n_c - 1, 1)
                    cw = [first_w] + [rem_w] * (n_c - 1)
                    al = [WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * (n_c - 1)
                add_styled_table(doc, headers, rows_parsed, col_widths=cw, alignments=al, bold_rows=b_rows, font_size=7.9)
            continue
        # Headings
        m_h = re.match(r'^(#{1,4})\s+(.*)$', stripped)
        if m_h:
            lvl = min(len(m_h.group(1)) + heading_level_offset, 3)
            h_text = re.sub(r'\*\*([^\*]+)\*\*', r'\1', m_h.group(2)).strip()
            p = doc.add_heading(h_text, level=lvl)
            p.paragraph_format.space_before = Pt(10 if lvl == 1 else (8 if lvl == 2 else 6))
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            for r in p.runs:
                r.font.name = FONT_MAIN
                r.font.color.rgb = RGB_NAVY if lvl <= 2 else RGB_BLUE
                r.font.size = Pt(13.5 if lvl == 1 else (11.2 if lvl == 2 else 10.0))
            if lvl == 1:
                add_p_border_bottom(p, HEX_NAVY, "10")
            i += 1
            continue
        # Bullet or numbered list
        m_b = re.match(r'^(\-|\*|\•|\d+\.)\s+(.*)$', stripped)
        if m_b:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.12
            prefix = "■  " if m_b.group(1) in ["-", "*", "•"] else f"{m_b.group(1)} "
            r_pre = p.add_run(prefix)
            r_pre.bold = True
            r_pre.font.name = FONT_MAIN
            r_pre.font.size = Pt(8.5 if prefix.startswith("■") else 9.5)
            r_pre.font.color.rgb = RGB_NAVY
            add_formatted_runs(p, m_b.group(2), base_size=9.5)
            i += 1
            continue
        # Regular paragraph
        para_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith(">") or nxt == "---" or re.match(r'^(\-|\*|\•|\d+\.)\s+', nxt):
                break
            para_lines.append(nxt)
            i += 1
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4.5)
        p.paragraph_format.line_spacing = 1.15
        add_formatted_runs(p, " ".join(para_lines), base_size=9.5)

def split_md_by_h2(filepath):
    with open(filepath, "r", encoding="utf-8") as f:
        text = f.read()
    parts = re.split(r'\n(?=## )', text)
    sections = {}
    for p in parts:
        first_line = p.strip().splitlines()[0] if p.strip() else ""
        if first_line.startswith("## "):
            title = first_line[3:].strip()
            body = "\n".join(p.strip().splitlines()[1:])
            sections[title] = body
    return sections

def add_section_h1(doc, title, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = FONT_MAIN
        r.font.size = Pt(14.5)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    add_p_border_bottom(p, HEX_NAVY, "12")
    return p

def add_section_h2(doc, title):
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = FONT_MAIN
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGB_BLUE
        r.bold = True
    return p

# ==============================================================================
# BUILD DOCUMENT
# ==============================================================================
doc = Document()

# Page setup (US Letter, 0.75" left/right margins -> 7.0" printable width)
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True

    # Running Header (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("Keyence Corporation (TSE: 6861.T / OTC: KYCCF)  |  Initiating Coverage  |  November 28, 2026")
    hr.font.name = FONT_MAIN
    hr.font.size = Pt(8.0)
    hr.font.color.rgb = RGB_MUTED

    # Running Footer (Pages 2+)
    ftr = sec.footer
    ftbl = ftr.add_table(rows=1, cols=2, width=Inches(7.0))
    ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ftbl.columns[0].width = Inches(5.3)
    ftbl.columns[1].width = Inches(1.7)
    p_fl = ftbl.cell(0, 0).paragraphs[0]
    r_fl = p_fl.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_fl.font.name = FONT_MAIN
    r_fl.font.size = Pt(7.8)
    r_fl.bold = True
    r_fl.font.color.rgb = RGB_CRIMSON
    p_fr = ftbl.cell(0, 1).paragraphs[0]
    p_fr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_pg = p_fr.add_run("Page ")
    r_pg.font.name = FONT_MAIN
    r_pg.font.size = Pt(8.0)
    r_pg.font.color.rgb = RGB_MUTED
    add_field(p_fr, "PAGE", font_size=8.0)
    r_of = p_fr.add_run(" of ")
    r_of.font.name = FONT_MAIN
    r_of.font.size = Pt(8.0)
    r_of.font.color.rgb = RGB_MUTED
    add_field(p_fr, "NUMPAGES", font_size=8.0)

    # First Page Footer
    fftr = sec.first_page_footer
    p_ff = fftr.paragraphs[0]
    p_ff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_ff = p_ff.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
    r_ff.font.name = FONT_MAIN
    r_ff.font.size = Pt(7.8)
    r_ff.bold = True
    r_ff.font.color.rgb = RGB_CRIMSON

# Set default Normal font
style_norm = doc.styles["Normal"]
style_norm.font.name = FONT_MAIN
style_norm.font.size = Pt(9.5)
style_norm.font.color.rgb = RGB_DARK

# ==============================================================================
# PAGE 1 — INSTITUTIONAL COVER & EXECUTIVE SUMMARY SNAPSHOT
# ==============================================================================
# 1. Draft Banner
ban_tbl = doc.add_table(rows=1, cols=1)
ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
ban_tbl.columns[0].width = Inches(7.0)
bcell = ban_tbl.cell(0, 0)
set_cell_shading(bcell, HEX_WARN_BG)
set_cell_margins(bcell, top=45, bottom=45, left=80, right=80)
bcell._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="single" w:sz="8" w:color="{HEX_WARN_BD}"/><w:bottom w:val="single" w:sz="8" w:color="{HEX_WARN_BD}"/><w:left w:val="single" w:sz="8" w:color="{HEX_WARN_BD}"/><w:right w:val="single" w:sz="8" w:color="{HEX_WARN_BD}"/></w:tcBorders>'))
bp = bcell.paragraphs[0]
bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bp.paragraph_format.space_before = Pt(0)
bp.paragraph_format.space_after = Pt(0)
br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
br.bold = True
br.font.name = FONT_MAIN
br.font.size = Pt(9.0)
br.font.color.rgb = RGB_CRIMSON

# 2. Masthead Bar
mh_tbl = doc.add_table(rows=1, cols=2)
mh_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
mh_tbl.columns[0].width = Inches(4.6)
mh_tbl.columns[1].width = Inches(2.4)
for idx_m, txt_m in enumerate(["EQUITY RESEARCH  |  INITIATING COVERAGE", "November 28, 2026"]):
    mc = mh_tbl.cell(0, idx_m)
    set_cell_shading(mc, HEX_NAVY)
    set_cell_margins(mc, top=60, bottom=60, left=90, right=90)
    mp = mc.paragraphs[0]
    mp.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx_m == 0 else WD_ALIGN_PARAGRAPH.RIGHT
    mp.paragraph_format.space_before = Pt(0)
    mp.paragraph_format.space_after = Pt(0)
    mr = mp.add_run(txt_m)
    mr.bold = True
    mr.font.name = FONT_MAIN
    mr.font.size = Pt(10.0)
    mr.font.color.rgb = RGB_WHITE

# 3. Title & Subtitle
p_title = doc.add_paragraph()
p_title.paragraph_format.space_before = Pt(6)
p_title.paragraph_format.space_after = Pt(1)
rt1 = p_title.add_run("Keyence Corporation ")
rt1.bold = True
rt1.font.name = FONT_MAIN
rt1.font.size = Pt(19.0)
rt1.font.color.rgb = RGB_NAVY
rt2 = p_title.add_run("(TSE: 6861.T / OTC: KYCCF)")
rt2.bold = True
rt2.font.name = FONT_MAIN
rt2.font.size = Pt(13.5)
rt2.font.color.rgb = RGB_BLUE

p_sub = doc.add_paragraph()
p_sub.paragraph_format.space_before = Pt(0)
p_sub.paragraph_format.space_after = Pt(3)
r_sub = p_sub.add_run("Unrivaled Fabless Margin Machine Inflecting on AI/Semi Inspection; Initiate at HOLD on Valuation")
r_sub.bold = True
r_sub.italic = True
r_sub.font.name = FONT_MAIN
r_sub.font.size = Pt(10.8)
r_sub.font.color.rgb = RGB_DARK

p_meta = doc.add_paragraph()
p_meta.paragraph_format.space_before = Pt(0)
p_meta.paragraph_format.space_after = Pt(5)
rm = p_meta.add_run("Sector: Information Technology / Factory Automation & Machine Vision  |  Accounting: Japanese GAAP (FY Ends Mar 20)  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]")
rm.font.name = FONT_MAIN
rm.font.size = Pt(8.2)
rm.font.color.rgb = RGB_MUTED

# 4. Rating & Key Market Data Box (4-column compact institutional grid)
box_rows = [
    ("Rating:", f"{RATING}", "Current Price (Nov 27, 2026):", f"¥{CUR_JPY:,.0f} (6861.T) / ${CUR_USD:.2f} (KYCCF)"),
    ("12M Target Price:", f"¥{TGT_JPY:,.0f} / ${TGT_USD:.2f}", "Implied 12M Return:", f"+{UPSIDE_P*100:.1f}% Price (+{TOT_RET*100:.1f}% Total)"),
    ("Market Cap (Split-Adj.):", "¥18.00T ($112.83B)", "52-Week Range (Post-Split):", "¥10,302 – ¥17,584 ($64.57 – $110.21)"),
    ("Headline / Economic EV:", "¥16.50T / ¥14.79T", "Cash & Inv. Securities (2Q27):", "¥3.21T ($20.15B) | Gross Debt: ¥0"),
    ("Bear / Base / Bull:", "¥12,494 / ¥15,780 / ¥18,898", "Spot FX / Shares Out.:", "¥159.55 USD/JPY | 1,212.62M (Zero SBC)"),
]
btbl = doc.add_table(rows=len(box_rows), cols=4)
btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
btbl.autofit = False
set_table_borders(btbl, HEX_BORDER)
b_widths = [1.45, 1.85, 1.75, 1.95]
for r_idx, (k1, v1, k2, v2) in enumerate(box_rows):
    row = btbl.rows[r_idx]
    set_row_cant_split(row)
    bg = HEX_ICE if r_idx in (0, 1) else ("FFFFFF" if r_idx % 2 == 0 else HEX_ZEBRA)
    vals_r = [k1, v1, k2, v2]
    for c_idx, txt in enumerate(vals_r):
        cell = row.cells[c_idx]
        cell.width = Inches(b_widths[c_idx])
        set_cell_shading(cell, bg)
        set_cell_margins(cell, top=36, bottom=36, left=60, right=60)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(txt)
        run.font.name = FONT_MAIN
        run.font.size = Pt(8.5 if r_idx > 1 else 9.0)
        if c_idx in (0, 2):
            run.bold = True
            run.font.color.rgb = RGB_MUTED
        else:
            run.bold = (r_idx in (0, 1))
            run.font.color.rgb = RGB_NAVY if r_idx in (0, 1) else RGB_DARK

# 5. Embedded Figure 1 (Stock Chart) on Page 1
add_chart(doc, "chart_01_stock_price_performance.png",
          "Keyence Corp. (6861.T / KYCCF) 12-Month Split-Adjusted Stock Price Performance",
          "Investing.com (6861.T), Macrotrends (KYCCF), Keyence IR (Nov 27, 2026)", width_in=5.85)

# 6. Executive Thesis Bullets on Page 1
exec_bullets = [
    ("AI & Semiconductor Inspection Inflection Ignites Record 2Q FY2027 Blowout: ",
     "Following two subdued automation years (FY24 +4.9%, FY25 +9.5%), Keyence's 1H FY2027 revenue surged +34.9% YoY to ¥735.4B (2Q +36.8% YoY to ¥388.8B) with operating margin hitting a record 56.9% in 2Q27 (+650 bps YoY), propelled by AI server/advanced-packaging optical inspection and North American/Asian factory reshoring."),
    ("World-Class Fabless & Direct-Sales Moat Delivers 2× Peer Profitability: ",
     "By outsourcing 100% of manufacturing while deploying an elite direct consultative sales force across 46 countries (zero distributors) backed by same-day global shipping, Keyence sustains ~85% gross margins, >53% EBIT margins, ~36% FCF margins, and zero stock-based compensation dilution — dwarfing global peer medians (46% GM / 21% OPM)."),
    ("¥3.21T ($20.15B) Debt-Free Fortress Meets Historic Governance Inflection: ",
     "Keyence holds ¥3.21T in cash and marketable/investment securities (81.3% of assets, 17.9% of market cap) with ¥0 financial debt. Following President Tetsuya Nakano's Dec 2025 appointment, founder Takemitsu Takizaki's June 2026 board retirement, the Nov 2026 5-for-1 split, and the June 2026 AGM buyback charter amendment, capital-return optionality is rising."),
    ("Initiate at HOLD (¥15,800 / $99.03 Target; +6.4% Upside) — Disciplined Entry Near ¥13,000 (~$82): ",
     "Our 60/40 blended valuation (35% Perpetuity DCF ¥13,216, 25% Exit Multiple DCF ¥18,561, 25% FY27E EV/EBITDA ¥16,753, 15% FY27E P/E ¥15,508) yields a ¥15,800 ($99.03) 12M target. At 29.7x FY27E P/E and 19.7x Economic EV/EBITDA following a +32.4% 52-week rally, near-term cyclical perfection is largely priced in; we recommend accumulating on pullbacks toward ¥13,000 (~$82).")
]
for lead, body in exec_bullets:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.08
    r_sq = p.add_run("■ ")
    r_sq.font.name = FONT_MAIN
    r_sq.font.size = Pt(8.5)
    r_sq.font.color.rgb = RGB_NAVY
    r_l = p.add_run(lead)
    r_l.bold = True
    r_l.font.name = FONT_MAIN
    r_l.font.size = Pt(8.8)
    r_l.font.color.rgb = RGB_NAVY
    r_b = p.add_run(body)
    r_b.font.name = FONT_MAIN
    r_b.font.size = Pt(8.8)
    r_b.font.color.rgb = RGB_DARK

# 7. Compact Financial Summary Table (FY24A–FY28E) from audited Excel
def fmt_b(val): return f"{val/1000.0:,.1f}"
def fmt_p(val): return f"{val*100:.1f}%"
def fmt_jpy(val): return f"¥{val:,.1f}"

sum_cols = [4, 5, 6, 8, 9]  # FY24A, FY25A, FY26A, FY27E, FY28E
sum_headers = ["Financial Summary (¥B / ¥)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
sum_rows = [
    ["Net Sales (¥B)"] + [fmt_b(ws_is.cell(6, c).value) for c in sum_cols],
    ["  YoY Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in sum_cols],
    ["Gross Profit (¥B)"] + [fmt_b(ws_is.cell(9, c).value) for c in sum_cols],
    ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in sum_cols],
    ["Operating Income / EBIT (¥B)"] + [fmt_b(ws_is.cell(16, c).value) for c in sum_cols],
    ["  Operating Margin (%)"] + [fmt_p(ws_is.cell(17, c).value) for c in sum_cols],
    ["EBITDA (¥B, Zero SBC)"] + [fmt_b(ws_is.cell(19, c).value) for c in sum_cols],
    ["Net Income (¥B)"] + [fmt_b(ws_is.cell(29, c).value) for c in sum_cols],
    ["Split-Adjusted Diluted EPS (¥)"] + [fmt_jpy(ws_is.cell(32, c).value) for c in sum_cols],
    ["Levered Free Cash Flow (¥B)"] + [fmt_b(ws_cf.cell(24, c).value) for c in sum_cols],
    ["Cash & Inv. Securities (¥B)"] + [fmt_b(ws_bs.cell(42, c).value) for c in sum_cols],
    ["Implied P / E (at ¥14,845)"] + [f"{CUR_JPY / ws_is.cell(32, c).value:.1f}x" for c in sum_cols],
    ["Implied Economic EV / EBITDA"] + [f"{(18001413 - 3214371) / ws_is.cell(19, c).value:.1f}x" for c in sum_cols],
]
add_styled_table(
    doc, sum_headers, sum_rows,
    col_widths=[2.35, 0.93, 0.93, 0.93, 0.93, 0.93],
    bold_rows=[0, 4, 8, 9],
    font_size=8.0,
    caption="Key Financial & Valuation Summary (Base Case, Japanese GAAP, FY Ends March 20)",
    source_note="Source: Keyence Deloitte-Audited Annual Reports (FY24–FY26), 2Q FY27 Filing, Analyst Financial Model [ASSUMPTION]. All per-share figures adjusted for Nov 2026 5-for-1 split."
)

# ==============================================================================
# PAGE 2 — TABLE OF CONTENTS & REPORT ROADMAP
# ==============================================================================
add_section_h1(doc, "Table of Contents", page_break=True)

p_toc_note = doc.add_paragraph()
p_toc_note.paragraph_format.space_after = Pt(4)
rn = p_toc_note.add_run("Dynamic Microsoft Word Table of Contents (right-click → Update Field in Word to refresh page numbers):")
rn.italic = True
rn.font.name = FONT_MAIN
rn.font.size = Pt(8.5)
rn.font.color.rgb = RGB_MUTED

p_toc = doc.add_paragraph()
add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', font_size=9.5, color=RGB_DARK)

# Structured Executive Report Directory Table (always visible in LibreOffice/PDF viewers)
toc_headers = ["Section", "Report Chapter", "Core Analytical Coverage & Key Exhibits"]
toc_rows = [
    ["Cover", "Executive Summary & Initiation Snapshot", "Rating Box (HOLD, ¥15,800 / $99.03), Figure 1 Stock Chart, Thesis Bullets, FY24A–FY28E Table"],
    ["Section 1", "Investment Thesis, Scenarios & Key Risks", "Core Thesis Pillars, Bear/Base/Bull Scenario Matrix, Upcoming Catalysts, Categorized Risk Framework"],
    ["Section 2", "Company 101: Business Model & Competitive Moat", "Fabless & Direct-Sales Architecture, Product Portfolio, Geographic/End-Market Mix, Management & Governance, TAM & Peer Landscape (Figures 2–6)"],
    ["Section 3", "Financial Analysis & 3-Statement Projections", "FY23A–2Q27A Performance, Quarterly AI Inflection, Margin & OpEx Structure, FCF & Working Capital, ¥3.21T Cash Fortress, Capital Allocation (Figures 7–15)"],
    ["Section 4", "Valuation Analysis & 12-Month Target Price", "JPY WACC Build (8.14%), Dual-Method DCF (Perpetuity & Exit Multiple), 5×5 Sensitivity Heatmap, 8-Peer Global Comps, Blended Football Field (Figures 16–20)"],
    ["Appendix A", "Extended 9-Year Financial Statements", "Full FY2023A–FY2031E Consolidated Income Statement, Balance Sheet & Cash Flow Statement (Audited Model)"],
    ["Appendix B", "Data Sources, Primary Filings & References", "Dated SEC/TSE/Keyence IR Primary Sources, Market Data Providers & Third-Party Research Links"],
    ["Appendix C", "Mandatory Disclosures & Analyst Sign-Off", "Draft Notice, Non-Advice Disclaimer, J-GAAP Accounting Notes, Standardized Rating Scale & Review Block"],
]
add_styled_table(
    doc, toc_headers, toc_rows,
    col_widths=[0.95, 2.45, 3.60],
    alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
    font_size=8.5,
    caption="Initiating Coverage Report Directory"
)

# ==============================================================================
# SECTION 1 — INVESTMENT THESIS, SCENARIOS & KEY RISKS
# ==============================================================================
add_section_h1(doc, "1. Investment Thesis, Scenarios & Key Risks", page_break=True)

res_secs = split_md_by_h2(RESEARCH_MD)
val_secs = split_md_by_h2(VALUATION_MD)

# Pull Executive Summary / Investment Thesis framing + Bear/Base/Bull table from audited model
add_section_h2(doc, "1.1 Core Investment Thesis & Rating Rationale")
p_th1 = doc.add_paragraph()
p_th1.paragraph_format.space_after = Pt(5)
p_th1.paragraph_format.line_spacing = 1.15
add_formatted_runs(p_th1,
    "We initiate coverage of **Keyence Corporation (TSE: 6861.T / OTC: KYCCF)** with a **HOLD** rating and a 12-month blended target price of **¥15,800 ($99.03 at ¥159.55 USD/JPY)**, representing **+6.4% price upside (+7.3% total return including the 0.88% forward dividend yield)** from the November 27, 2026 post-split closing price of **¥14,845 ($93.04)**. Keyence is arguably the premier industrial compounder in global public equities: its combination of 100% outsourced fabless manufacturing, an elite direct consultative sales force operating across 46 countries without distributor leakage, same-day global shipping from deep finished-goods inventory, and zero stock-based compensation dilution generates **~85% gross margins** and **51–57% operating margins** — more than double the global factory automation peer median (46.4% gross margin, 21.1% EBIT margin)."
)

p_th2 = doc.add_paragraph()
p_th2.paragraph_format.space_after = Pt(5)
p_th2.paragraph_format.line_spacing = 1.15
add_formatted_runs(p_th2,
    "Operationally, Keyence has entered a powerful cyclical and secular inflection. In 1H FY2027 (six months ended September 20, 2026), consolidated net sales accelerated **+34.9% YoY to ¥735.4B** (2Q FY2027 +36.8% YoY to ¥388.8B), while operating income jumped **+49.9% YoY to ¥408.3B** (55.5% 1H margin; record **56.9% in 2Q**). Demand is being turbocharged by AI server and semiconductor advanced-packaging inspection in Asia (+47% YoY) and factory reshoring in the Americas (+35% YoY). Yet after a +32.4% 52-week rally and November 2026's 5-for-1 stock split, the stock trades at **29.7x FY2027E P/E** and **19.7x Economic EV/EBITDA** (netting out ¥3.21T of cash and investment securities). With Japan's 10-year JGB yield rising to **2.65%** (lifting our JPY WACC to **8.14%**), our intrinsic Perpetuity DCF yields **¥13,216 ($82.83)**. We therefore view the near-term risk/reward as balanced and recommend disciplined accumulation on pullbacks toward **¥13,000–¥13,200 (~$82)** — or upon an inaugural share repurchase announcement deploying Keyence's ¥3.21T balance sheet hoard."
)

# Bear / Base / Bull Scenario Summary Table (Direct from Valuation Summary tab)
sc_headers = ["Scenario Case", "Prob.", "5Y Rev CAGR", "FY31E EBIT%", "Implied (JPY)", "Implied (USD)", "vs. Current"]
sc_rows = []
for r in range(25, 29):
    lbl = ws_val.cell(r, 2).value
    prob = f"{ws_val.cell(r, 3).value*100:.0f}%"
    cagr = f"{ws_val.cell(r, 4).value*100:.1f}%" if ws_val.cell(r, 4).value is not None else "—"
    opm_v = f"{ws_val.cell(r, 5).value*100:.1f}%" if ws_val.cell(r, 5).value is not None else "—"
    jpy_v = f"¥{ws_val.cell(r, 6).value:,.0f}"
    usd_v = f"${ws_val.cell(r, 7).value:,.2f}"
    ups_v = f"{ws_val.cell(r, 8).value*100:+.1f}%"
    sc_rows.append([lbl, prob, cagr, opm_v, jpy_v, usd_v, ups_v])

add_styled_table(
    doc, sc_headers, sc_rows,
    col_widths=[2.45, 0.55, 0.78, 0.80, 0.82, 0.80, 0.80],
    bold_rows=[1, 3],
    font_size=8.1,
    caption="Table 1: Bear / Base / Bull Scenario Valuation Summary & Probability-Weighted Cross-Check",
    source_note="Source: Analyst Financial Model (KYCCF_Financial_Model_2026-11-28.xlsx, Valuation Summary Tab). Current price ¥14,845 ($93.04) as of Nov 27, 2026."
)

add_chart(doc, "chart_14_scenario_revenue_ebitda.png",
          "Bear / Base / Bull Consolidated Revenue & Operating Income (EBIT) Trajectories (FY2026A–FY2031E)",
          "Keyence Audited FY26A Results & Analyst Scenarios Model [ASSUMPTION]")

# Risks from Task 1 Section 8
add_section_h2(doc, "1.2 Key Investment Risks & Thesis-Breaking Red Flags")
for k, v in res_secs.items():
    if "Risk Analysis" in k or "8." in k[:3]:
        render_markdown_section(doc, v, heading_level_offset=1)
        break

# ==============================================================================
# SECTION 2 — COMPANY 101: BUSINESS MODEL, PRODUCTS, GOVERNANCE & COMPETITIVE MOAT
# ==============================================================================
add_section_h1(doc, "2. Company 101: Business Model, Operations & Competitive Moat", page_break=True)

# Render Task 1 sections 1 through 7 systematically with inline charts!
for k, v in res_secs.items():
    if k.startswith("1."):
        add_section_h2(doc, "2.1 Company Overview & Historical Evolution")
        render_markdown_section(doc, v, heading_level_offset=1)
    elif k.startswith("2."):
        add_section_h2(doc, "2.2 Leadership Transition, Founder Legacy & Corporate Governance")
        render_markdown_section(doc, v, heading_level_offset=1)
    elif k.startswith("3."):
        add_section_h2(doc, "2.3 The Keyence Operating System: Fabless & Direct Consultative Sales")
        render_markdown_section(doc, v, heading_level_offset=1)
    elif k.startswith("4."):
        add_section_h2(doc, "2.4 Product Portfolio, End-Market Exposure & Geographic Footprint")
        render_markdown_section(doc, v, heading_level_offset=1)
        add_chart(doc, "chart_03_end_market_industry_mix.png",
                  "Disclosed End-Market Industry Exposure Mix — Japan vs. Overseas (1H FY2027A)",
                  "Keyence 2Q FY2027 Supplementary Presentation (Oct 29, 2026)")
        add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
                  "Consolidated Revenue by Geographic Region (FY2023A–FY2031E)",
                  "Keyence Annual Reports (FY23–FY26), 2Q FY27 Filing, Analyst Model [ASSUMPTION]")
        add_chart(doc, "chart_06_geographic_mix_shift.png",
                  "Geographic Mix Shift — Overseas vs. Japan Share of Consolidated Sales (FY2023A–FY2031E)",
                  "Keyence Annual Reports (FY23–FY26), Analyst Financial Model [ASSUMPTION]")
    elif k.startswith("5."):
        add_section_h2(doc, "2.5 Industry TAM, Secular Growth Drivers & Strategic M&A")
        render_markdown_section(doc, v, heading_level_offset=1)
        add_chart(doc, "chart_15_tam_growth_opportunity.png",
                  "Global Factory Automation Sensors, Machine Vision & Metrology TAM (2025E–2031E)",
                  "Grand View Research, Fortune Business Insights, Mordor Intelligence, Analyst Estimates [ASSUMPTION]")
    elif k.startswith("6."):
        add_section_h2(doc, "2.6 Competitive Landscape & Structural Moat Benchmarking")
        render_markdown_section(doc, v, heading_level_offset=1)
        add_chart(doc, "chart_16_competitive_margin_benchmark.png",
                  "Global Automation & Machine Vision Peer Profitability Benchmark (LTM)",
                  "Keyence 2Q FY27 Filing, S&P Global Market Intelligence Peer Data (Nov 26–27, 2026)")

# ==============================================================================
# SECTION 3 — FINANCIAL ANALYSIS & 3-STATEMENT MODEL PROJECTIONS
# ==============================================================================
add_section_h1(doc, "3. Financial Analysis, 3-Statement Projections & Capital Allocation", page_break=True)

# Include Task 1 Section 7 (Financial History & Capital Allocation) narrative first
for k, v in res_secs.items():
    if k.startswith("7."):
        add_section_h2(doc, "3.1 Historical Performance & 1H FY2027 Inflection")
        render_markdown_section(doc, v, heading_level_offset=1)
        break

add_chart(doc, "chart_02_revenue_and_growth.png",
          "Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2031E)",
          "Keyence Audited Annual Reports (FY23–FY26), 2Q FY27 Filing, Analyst Model [ASSUMPTION]")
add_chart(doc, "chart_05_quarterly_acceleration.png",
          "Quarterly Net Sales & Operating Margin Acceleration (1Q FY2026 – 2Q FY2027)",
          "Keyence Quarterly Consolidated Financial Results Releases (FY2026 & 1H FY2027, Oct 29, 2026)")

# Geographic Revenue Projection Table (from Revenue Model tab)
add_section_h2(doc, "3.2 Regional Revenue Drivers & Profitability Margin Architecture")
p_r_intro = doc.add_paragraph()
p_r_intro.paragraph_format.space_after = Pt(4)
p_r_intro.paragraph_format.line_spacing = 1.15
add_formatted_runs(p_r_intro,
    "Because Keyence operates as a single reportable segment (Factory Automation Equipment) under Japanese GAAP and does not disclose product-line revenue splits, our bottom-up revenue model forecasts the company across its four audited geographic regions: **Japan**, **Americas**, **Asia**, and **Europe & Others**. Following FY2027E's AI/semiconductor-driven breakout (**+29.0% YoY to ¥1,508.0B**), our Base Case models orderly normalization toward **~10% consolidated growth by FY2030E–FY2031E** (5-year FY26A–FY31E CAGR of **13.9%**), with overseas revenue expanding from **66.6% in FY2026A** to **73.6% by FY2031E**."
)

geo_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
geo_headers = ["Region (¥B)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
geo_rows = [
    ["Japan"] + [fmt_b(ws_rev.cell(6, c).value) for c in geo_cols],
    ["Americas"] + [fmt_b(ws_rev.cell(7, c).value) for c in geo_cols],
    ["Asia"] + [fmt_b(ws_rev.cell(8, c).value) for c in geo_cols],
    ["Europe & Others"] + [fmt_b(ws_rev.cell(9, c).value) for c in geo_cols],
    ["Total Overseas"] + [fmt_b(ws_rev.cell(10, c).value) for c in geo_cols],
    ["Total Net Sales"] + [fmt_b(ws_rev.cell(11, c).value) for c in geo_cols],
    ["YoY Growth (%)"] + ["—"] + [fmt_p(ws_rev.cell(12, c).value) for c in geo_cols[1:]],
    ["Overseas Mix (%)"] + [fmt_p(ws_rev.cell(20, c).value) for c in geo_cols],
]
add_styled_table(
    doc, geo_headers, geo_rows,
    col_widths=[1.33] + [0.63]*9,
    bold_rows=[4, 5],
    font_size=7.6,
    caption="Table 2: Consolidated Revenue by Geographic Region (FY2023A–FY2031E, ¥ Billions)",
    source_note="Source: Keyence Audited Annual Reports (FY23–FY26), 2Q FY27 Filing, Analyst Revenue Model [ASSUMPTION]."
)

add_chart(doc, "chart_10_gross_and_operating_margins.png",
          "Profitability Margin Profile — Gross, EBITDA, Operating & Net Margins (FY2023A–FY2031E)",
          "Keyence Audited Annual Reports (FY23–FY26), Analyst Financial Model [ASSUMPTION]")
add_chart(doc, "chart_11_opex_and_rd_intensity.png",
          "Operating Expense Structure — SG&A (excl. R&D) & R&D Intensity (FY2023A–FY2031E)",
          "Keyence Audited Annual Reports (FY23–FY26), Analyst Financial Model [ASSUMPTION]")

# Cash Flow, Working Capital & Balance Sheet Fortress
add_section_h2(doc, "3.3 Free Cash Flow Generation, Working Capital Moat & Balance Sheet Fortress")
p_cf_txt = doc.add_paragraph()
p_cf_txt.paragraph_format.space_after = Pt(4)
p_cf_txt.paragraph_format.line_spacing = 1.15
add_formatted_runs(p_cf_txt,
    "Keyence's fabless model requires minimal maintenance CapEx (**~1.8–2.2% of net sales**, including temporary Takatsuki Logistics Center expansion spend in FY26–FY27), converting **~36–37% of every revenue yen into levered Free Cash Flow**. Deliberate working capital investment — holding **~150–160 days of finished-goods inventory** — represents an intentional strategic moat rather than inefficiency, enabling same-day global shipment across 99%+ of catalog SKUs and eliminating customer line-down losses. Absent major share repurchases, Keyence's debt-free liquid reserve (Cash, Time Deposits, Short-Term Marketable Securities, and Long-Term Investment Securities) grows from **¥3.21T ($20.15B) at 2Q FY2027A** to **¥5.36T by FY2031E**, elevating capital allocation — and potential execution under the June 2026 AGM buyback charter amendment — as the central governance catalyst."
)

add_chart(doc, "chart_12_fcf_and_conversion.png",
          "Operating Cash Flow, Levered Free Cash Flow (¥B) & FCF Margin (FY2023A–FY2031E)",
          "Keyence Audited Cash Flow Statements (FY23–FY26), Analyst Model [ASSUMPTION]")
add_chart(doc, "chart_18_working_capital_cycle.png",
          "Working Capital Efficiency — DSO, DIO, DPO & Cash Conversion Cycle (FY2023A–FY2031E)",
          "Keyence Audited Balance Sheets (FY23–FY26), Analyst Financial Model [ASSUMPTION]")
add_chart(doc, "chart_13_cash_securities_fortress.png",
          "Fortress Balance Sheet — Cash, Short-Term & Long-Term Investment Securities Hoard (FY2023A–FY2031E)",
          "Keyence Audited Balance Sheets (FY23–FY26), 2Q FY27 Filing, Analyst Model [ASSUMPTION]")
add_chart(doc, "chart_27_dividend_and_payout.png",
          "Shareholder Return Evolution — Split-Adjusted Annual DPS & Payout Ratio (FY2023A–FY2031E)",
          "Keyence Dividend Notices, 2Q FY27 Filing (Oct 29, 2026), Analyst Model [ASSUMPTION]")

# ==============================================================================
# SECTION 4 — VALUATION ANALYSIS & TARGET PRICE DERIVATION
# ==============================================================================
add_section_h1(doc, "4. Valuation Analysis & 12-Month Target Price Derivation", page_break=True)

# Render Task 3 Valuation Analysis sections cleanly and interleave our Valuation Exhibits (Charts 28-32)
for k, v in val_secs.items():
    if k.startswith("1."):
        add_section_h2(doc, "4.1 Executive Valuation Summary & Dual-Currency Target Price")
        render_markdown_section(doc, v, heading_level_offset=1)
    elif k.startswith("2."):
        add_section_h2(doc, "4.2 Weighted Average Cost of Capital (WACC — Native JPY Basis)")
        render_markdown_section(doc, v, heading_level_offset=1)
    elif k.startswith("3."):
        add_section_h2(doc, "4.3 Intrinsic Valuation — Dual-Method Discounted Cash Flow (DCF)")
        render_markdown_section(doc, v, heading_level_offset=1)
        add_chart(doc, "chart_29_dcf_ev_equity_bridge.png",
                  "Perpetuity DCF Enterprise Value to Equity Value Bridge (Base Case, ¥ Trillions)",
                  "Keyence 2Q FY27 Balance Sheet (Sep 20, 2026) & Analyst DCF Model")
        add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
                  "DCF Perpetuity Method — 5×5 Implied Share Price Sensitivity Heatmap (WACC × Terminal Growth g)",
                  "Analyst DCF Model (KYCCF_Financial_Model_2026-11-28.xlsx, DCF Tab)")
    elif k.startswith("4."):
        add_section_h2(doc, "4.4 Relative Valuation — Global Factory Automation & Machine Vision Comps")
        render_markdown_section(doc, v, heading_level_offset=1)
        add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
                  "Profitability vs. Valuation — Peer LTM EBITDA Margin vs. LTM EV/EBITDA Multiple",
                  "Keyence 2Q FY27 Filing, S&P Global Market Intelligence (Nov 26–27, 2026)")
        add_chart(doc, "chart_31_peer_valuation_multiples.png",
                  "Comparable Company Trading Multiples — LTM EV/EBITDA & Forward P/E",
                  "S&P Global Market Intelligence, Keyence 2Q FY27 Filing & Analyst Estimates (Nov 27, 2026)")
    elif k.startswith("5.") or k.startswith("6.") or k.startswith("7."):
        add_section_h2(doc, f"4.{k[0]} " + k[3:].strip())
        render_markdown_section(doc, v, heading_level_offset=1)

# Valuation Football Field (Climax Exhibit!)
add_chart(doc, "chart_32_valuation_football_field.png",
          "Institutional Valuation Football Field — Keyence Corp. (TSE: 6861.T / OTC: KYCCF)",
          "Analyst DCF & Comps Models (KYCCF_Financial_Model_2026-11-28.xlsx), StockAnalysis Consensus (Nov 27, 2026)")

# ==============================================================================
# APPENDIX A — EXTENDED 9-YEAR AUDITED MODEL STATEMENTS (FY2023A–FY2031E)
# ==============================================================================
add_section_h1(doc, "Appendix A: Extended 9-Year Financial Model Tables (FY2023A–FY2031E)", page_break=True)

# A.1 Consolidated Income Statement
is_headers = ["Income Statement (¥B)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
is_rows = [
    ["Net Sales"] + [fmt_b(ws_is.cell(6, c).value) for c in geo_cols],
    ["  YoY Growth (%)"] + ["—"] + [fmt_p(ws_is.cell(7, c).value) for c in geo_cols[1:]],
    ["Cost of Sales"] + [fmt_b(ws_is.cell(8, c).value) for c in geo_cols],
    ["Gross Profit"] + [fmt_b(ws_is.cell(9, c).value) for c in geo_cols],
    ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in geo_cols],
    ["SG&A (excl. R&D)"] + [fmt_b(ws_is.cell(11, c).value) for c in geo_cols],
    ["R&D Expense"] + [fmt_b(ws_is.cell(13, c).value) for c in geo_cols],
    ["Operating Income (EBIT)"] + [fmt_b(ws_is.cell(16, c).value) for c in geo_cols],
    ["  EBIT Margin (%)"] + [fmt_p(ws_is.cell(17, c).value) for c in geo_cols],
    ["Memo: EBITDA (Zero SBC)"] + [fmt_b(ws_is.cell(19, c).value) for c in geo_cols],
    ["Non-Operating Income (Net)"] + [fmt_b(ws_is.cell(24, c).value) for c in geo_cols],
    ["Pre-Tax Income (EBT)"] + [fmt_b(ws_is.cell(25, c).value) for c in geo_cols],
    ["Income Taxes"] + [fmt_b(ws_is.cell(27, c).value) for c in geo_cols],
    ["Net Income (Owners)"] + [fmt_b(ws_is.cell(29, c).value) for c in geo_cols],
    ["  Net Profit Margin (%)"] + [fmt_p(ws_is.cell(30, c).value) for c in geo_cols],
    ["Split-Adj. Diluted EPS (¥)"] + [f"{ws_is.cell(32, c).value:,.1f}" for c in geo_cols],
    ["Split-Adj. Annual DPS (¥)"] + [f"{ws_is.cell(34, c).value:,.1f}" for c in geo_cols],
]
add_styled_table(
    doc, is_headers, is_rows,
    col_widths=[1.42] + [0.62]*9,
    bold_rows=[0, 3, 7, 13, 15],
    font_size=7.4,
    caption="Table A-1: Consolidated Statement of Income (Base Case, Japanese GAAP, ¥ Billions except per-share)",
    source_note="Source: Keyence Deloitte-Audited Annual Reports (FY23–FY26), Analyst Model (KYCCF_Financial_Model_2026-11-28.xlsx)."
)

# A.2 Consolidated Balance Sheet Summary
bs_headers = ["Balance Sheet (¥B)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
bs_rows = [
    ["Cash & Cash Equivalents"] + [fmt_b(ws_bs.cell(6, c).value) for c in geo_cols],
    ["ST Deposits & Mkt. Securities"] + [fmt_b(ws_bs.cell(7, c).value + ws_bs.cell(8, c).value) for c in geo_cols],
    ["Accounts Receivable (Net)"] + [fmt_b(ws_bs.cell(9, c).value) for c in geo_cols],
    ["Inventories"] + [fmt_b(ws_bs.cell(10, c).value) for c in geo_cols],
    ["Total Current Assets"] + [fmt_b(ws_bs.cell(12, c).value) for c in geo_cols],
    ["PP&E & Intangibles (Net)"] + [fmt_b(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in geo_cols],
    ["LT Inv. Sec., Assoc. & LT Dep."] + [fmt_b(ws_bs.cell(41, c).value) for c in geo_cols],
    ["TOTAL ASSETS"] + [fmt_b(ws_bs.cell(20, c).value) for c in geo_cols],
    ["Total Current Liabilities"] + [fmt_b(ws_bs.cell(27, c).value) for c in geo_cols],
    ["Total Financial Debt"] + [fmt_b(ws_bs.cell(28, c).value) for c in geo_cols],
    ["Total Liabilities"] + [fmt_b(ws_bs.cell(30, c).value) for c in geo_cols],
    ["Total Shareholders' Equity"] + [fmt_b(ws_bs.cell(36, c).value) for c in geo_cols],
    ["Total Cash & Inv. Securities"] + [fmt_b(ws_bs.cell(42, c).value) for c in geo_cols],
    ["Equity Ratio (%)"] + [fmt_p(ws_bs.cell(43, c).value) for c in geo_cols],
    ["Return on Equity (ROE %)"] + [fmt_p(ws_bs.cell(44, c).value) for c in geo_cols],
]
add_styled_table(
    doc, bs_headers, bs_rows,
    col_widths=[1.51] + [0.61]*9,
    bold_rows=[4, 7, 11, 12],
    font_size=7.4,
    caption="Table A-2: Consolidated Balance Sheet Summary (Base Case, Japanese GAAP, ¥ Billions; Balance Check = ¥0 Every Period)",
    source_note="Source: Keyence Deloitte-Audited Balance Sheets (FY23–FY26), Analyst Model (KYCCF_Financial_Model_2026-11-28.xlsx)."
)

# A.3 Consolidated Cash Flow Summary
cf_headers = ["Cash Flow Statement (¥B)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
cf_rows = [
    ["Net Income"] + [fmt_b(ws_cf.cell(6, c).value) for c in geo_cols],
    ["Depreciation & Amortization"] + [fmt_b(ws_cf.cell(7, c).value) for c in geo_cols],
    ["Stock-Based Comp. (Zero)"] + [fmt_b(ws_cf.cell(8, c).value) for c in geo_cols],
    ["Working Capital Cash Flow"] + [fmt_b(ws_cf.cell(16, c).value) for c in geo_cols],
    ["Operating Cash Flow (CFO)"] + [fmt_b(ws_cf.cell(18, c).value) for c in geo_cols],
    ["Capital Expenditures (CapEx)"] + [fmt_b(ws_cf.cell(20, c).value) for c in geo_cols],
    ["Levered Free Cash Flow (FCF)"] + [fmt_b(ws_cf.cell(24, c).value) for c in geo_cols],
    ["  FCF Margin (%)"] + [fmt_p(ws_cf.cell(25, c).value) for c in geo_cols],
    ["Net Inv. in Mkt. Securities"] + [fmt_b(ws_cf.cell(21, c).value) for c in geo_cols],
    ["Cash Dividends Paid"] + [fmt_b(ws_cf.cell(26, c).value) for c in geo_cols],
    ["Ending Cash & Equivalents"] + [fmt_b(ws_cf.cell(33, c).value) for c in geo_cols],
]
add_styled_table(
    doc, cf_headers, cf_rows,
    col_widths=[1.51] + [0.61]*9,
    bold_rows=[4, 6, 10],
    font_size=7.4,
    caption="Table A-3: Consolidated Statement of Cash Flows Summary (Base Case, ¥ Billions; Cash Tie-Out Check = ¥0 Every Period)",
    source_note="Source: Keyence Deloitte-Audited Cash Flow Statements (FY23–FY26), Analyst Model (KYCCF_Financial_Model_2026-11-28.xlsx)."
)

# ==============================================================================
# APPENDIX B — DATA SOURCES, PRIMARY FILINGS & REFERENCES
# ==============================================================================
add_section_h1(doc, "Appendix B: Data Sources, Primary Filings & References", page_break=True)

sources_list = [
    ("Keyence Investor Relations — Financial Results & Consolidated Statements (2Q FY2027 released Oct 29, 2026; FY2026 Annual Report audited by Deloitte Touche Tohmatsu LLC)",
     "https://www.keyence.com/about/investor/"),
    ("Keyence Annual Reports (FY2024, FY2025, FY2026 — Deloitte-Audited Consolidated Financial Statements, Geographic Revenue & Note 2(l) Zero SBC)",
     "https://www.keyence.com/about/investor/library/annual/"),
    ("Investing.com — TSE: 6861.T Historical & Closing Stock Price Data (Nov 27, 2026 Close ¥14,845, 52W Range ¥10,302–¥17,584, 50D/200D MAs)",
     "https://www.investing.com/equities/keyence-corp"),
    ("Macrotrends — OTC: KYCCF 2-Year Daily Price History & USD/JPY Historical FX Spot Data (Nov 2024 – Nov 27, 2026; Spot ¥159.55)",
     "https://www.macrotrends.net/stocks/charts/KYCCF/keyence/stock-price-history"),
    ("StockAnalysis / S&P Global Market Intelligence — Keyence & Global Automation Peer Financial Statistics, Multiples, Beta (1.06) & 16-Analyst Consensus (Nov 26–27, 2026)",
     "https://stockanalysis.com/quote/tyo/6861/"),
    ("TradingEconomics — Japan 10-Year JGB Government Bond Yield (2.65% as of Nov 27, 2026)",
     "https://tradingeconomics.com/japan/government-bond-yield"),
    ("Aswath Damodaran (NYU Stern) — Country Default Spreads & Equity Risk Premiums (Japan ERP 5.18% = 4.17% Mature + 1.01% Spread, July 2026 Update)",
     "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html"),
    ("Keyence Corporate Announcements — Tetsuya Nakano Presidential Appointment (Dec 22, 2025), Takemitsu Takizaki Board Retirement & Buyback Charter Amendment (June 12, 2026 AGM), 5-for-1 Stock Split (Nov 21, 2026), CADENAS (May 2025) & TraceParts (Oct 2026) Acquisitions",
     "https://www.keyence.com/about/news/"),
]

p_sr_intro = doc.add_paragraph()
p_sr_intro.paragraph_format.space_after = Pt(5)
r_si = p_sr_intro.add_run("All historical financial data, share counts, market prices, macro rates, and corporate governance facts in this report were sourced from primary filings and verified institutional market databases as of November 28, 2026:")
r_si.font.name = FONT_MAIN
r_si.font.size = Pt(9.2)

for idx_s, (desc_s, url_s) in enumerate(sources_list, 1):
    ps = doc.add_paragraph()
    ps.paragraph_format.left_indent = Inches(0.22)
    ps.paragraph_format.first_line_indent = Inches(-0.22)
    ps.paragraph_format.space_before = Pt(2)
    ps.paragraph_format.space_after = Pt(3.5)
    r_num = ps.add_run(f"[{idx_s}] {desc_s}\n")
    r_num.font.name = FONT_MAIN
    r_num.font.size = Pt(8.8)
    r_num.font.color.rgb = RGB_DARK
    add_hyperlink(ps, url_s, url_s)

# ==============================================================================
# APPENDIX C — MANDATORY DISCLOSURES & ANALYST SIGN-OFF BLOCK
# ==============================================================================
add_section_h1(doc, "Appendix C: Mandatory Disclosures, Disclaimers & Analyst Sign-Off", page_break=False)

disclosures = [
    ("DRAFT STATUS & NON-PUBLICATION NOTICE: ",
     "This document is a DRAFT prepared exclusively for internal analyst review, discussion, and verification. It is NOT intended for external distribution, publication, or client solicitation, and does NOT constitute personalized investment advice, a recommendation to buy or sell any security, or an offer of investment services."),
    ("ACCOUNTING BASIS & FISCAL CALENDAR CONVENTION: ",
     "Keyence Corporation reports consolidated financial statements under Japanese GAAP (J-GAAP) with a fiscal year ending March 20. Throughout this report and accompanying Excel model, we use global institutional calendar-year naming: FY2026A refers to the fiscal year ended March 20, 2026 (Japanese 2026年3月期), 1H FY2027A refers to the six months ended September 20, 2026, and FY2027E refers to the fiscal year ending March 20, 2027. Keyence has zero stock-based compensation (SBC) expense and zero dilutive equity options/RSUs; GAAP and Non-GAAP operating earnings are therefore identical. All per-share figures and share counts (1,212.625M shares) are adjusted retroactively for the 5-for-1 stock split effective November 21, 2026."),
    ("DISCLOSURE-BASED OMISSIONS & ASSUMPTION TAGGING: ",
     "Per Deloitte-audited Annual Reports, Keyence operates as a single reportable segment (Factory Automation Equipment) and does not disclose revenue or margin breakdowns by product line. No product-line revenues have been fabricated. All forward financial projections (FY2027E–FY2031E), WACC parameters, terminal growth assumptions, and target multiples represent explicit analyst estimates [ASSUMPTION] subject to change without notice."),
    ("STANDARDIZED RATING SCALE: ",
     "Ratings are assigned strictly on 12-month implied price return from the valuation date: BUY (>= +15.0% implied return), HOLD (-10.0% to +15.0% implied return), SELL (<= -10.0% implied return). Keyence's +6.4% implied 12-month price return (+7.3% total return) places the stock firmly in the HOLD band."),
    ("RISKS TO TARGET PRICE & VALUATION: ",
     "Key risks to our ¥15,800 ($99.03) target price include: (1) a cyclical contraction in Asian AI/semiconductor inspection CapEx; (2) sharper-than-expected competitive pricing pressure from Chinese machine-vision rivals (Hikrobot, OPT); (3) rapid JPY appreciation below ¥135 USD/JPY; (4) further Japanese 10-year JGB yield increases above 3.0% raising JPY WACC; and (5) prolonged balance-sheet cash hoarding without share repurchase execution (upside risk if a material buyback is announced).")
]
for lead_d, body_d in disclosures:
    pd = doc.add_paragraph()
    pd.paragraph_format.space_before = Pt(2)
    pd.paragraph_format.space_after = Pt(4)
    pd.paragraph_format.line_spacing = 1.12
    rl = pd.add_run(lead_d)
    rl.bold = True
    rl.font.name = FONT_MAIN
    rl.font.size = Pt(8.5)
    rl.font.color.rgb = RGB_NAVY
    rb = pd.add_run(body_d)
    rb.font.name = FONT_MAIN
    rb.font.size = Pt(8.5)
    rb.font.color.rgb = RGB_DARK

# Analyst Review & Sign-Off Block
sign_headers = ["Review Stage", "Assigned Reviewer", "Status / Date", "Sign-Off Notes"]
sign_rows = [
    ["Lead Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "DRAFT — 2026-11-28", "Model audited (0 errors, PASS); 20 charts verified"],
    ["Supervisory Analyst / Research Director", "[DIRECTOR NAME — REVIEW REQUIRED]", "PENDING REVIEW", "Required prior to any external release"],
    ["Compliance & Disclosure Check", "[COMPLIANCE — REVIEW REQUIRED]", "PENDING REVIEW", "Confirm holdings, conflicts & regulatory legends"],
]
add_styled_table(
    doc, sign_headers, sign_rows,
    col_widths=[1.75, 2.05, 1.25, 1.95],
    alignments=[WD_ALIGN_PARAGRAPH.LEFT]*4,
    font_size=8.2,
    caption="Internal Analyst Review & Approval Sign-Off Block"
)

doc.save(OUT_DOCX)
print(f"Successfully assembled Initiation Report DOCX: {OUT_DOCX} (Embedded Figures: {fig_counter[0]})")
