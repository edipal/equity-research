#!/usr/bin/env python3
"""
Assemble the institutional Initiating Coverage DOCX report for BYD Company Limited
(HKEX: 1211.HK / OTCMKTS: BYDDF) -> BYDDF_Initiation_Report_2026-11-30.docx.

Reads locked cached model values from BYDDF_Financial_Model_2026-11-30.xlsx (data_only=True),
model_snapshot.json, scenario_audit.json, Task 1 & Task 3 Markdown narratives (converting all
markdown cleanly to native Word styles/tables/hyperlinks with ZERO raw markdown tokens), and
embeds all 25 verified 300-DPI PNG charts sequentially as Figure 1..Figure 25.
"""

import json
import re
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/BYDDF")
DATA_DIR = BASE_DIR / "data"
REPORTS_DIR = BASE_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
MODEL_PATH = BASE_DIR / "models" / "BYDDF_Financial_Model_2026-11-30.xlsx"
OUT_DOCX = REPORTS_DIR / "BYDDF_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_LIGHT_BG = "EDF3F8"
HEX_ZEBRA = "F6F8FB"
HEX_BORDER = "CBD5E1"
HEX_RED_BG = "FDECEC"
HEX_RED_BORDER = "C00000"
HEX_GREEN_BG = "EDF7ED"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x55, 0x55, 0x55)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x2B)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
scen = json.loads((DATA_DIR / "scenario_audit.json").read_text())
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)

FIG_COUNTER = 0


# =============================================================================
# XML / STYLING HELPERS
# =============================================================================
def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, border_color=HEX_BORDER):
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

def set_box_borders(table, border_color=HEX_NAVY, sz="8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))

def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

def add_field(run, field_str):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), field_str))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def add_hyperlink(paragraph, text, url, font_size=9.5):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color"); c.set(qn("w:val"), "1D4ED8"); rPr.append(c)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(font_size * 2))); rPr.append(sz)
    rFonts = OxmlElement("w:rFonts"); rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri"); rPr.append(rFonts)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def clean_md_escapes(text):
    # Remove markdown escapes like \$ -> $, \* -> *
    text = text.replace(r"\$", "$").replace(r"\*", "*").replace(r"\_", "_")
    return text

# Tokenize inline markdown: links [txt](url), **bold**, *italic*, `code`
INLINE_RE = re.compile(
    r'(\[[^\]]+\]\(https?://[^\)]+\)|\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)'
)

def add_formatted_runs(p, text, base_size=9.5, base_color=RGB_DARK, base_bold=False):
    text = clean_md_escapes(text)
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(p, clean_md_escapes(lbl), url, font_size=base_size)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2].replace("`", ""))
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1].replace("`", ""))
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.italic = True; r.bold = base_bold
        elif tok.startswith("`") and tok.endswith("`"):
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = RGB_NAVY; r.bold = True
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("**", "").replace("##", "").replace("`", "")
        r = p.add_run(tail)
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.bold = base_bold


# =============================================================================
# DOCUMENT BUILDER HELPERS
# =============================================================================
def add_section_heading(doc, text, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    # Bottom accent border under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_md_escapes(text))
    r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = RGB_NAVY
    return p

def add_sub_heading(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_md_escapes(text))
    r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = RGB_BLUE
    return p

def add_body_p(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p, text, base_size=size)
    return p

def add_bullet_p(doc, text, symbol="•", size=9.3, space_after=3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    r_sym = p.add_run(f"{symbol} ")
    r_sym.font.name = "Calibri"; r_sym.font.size = Pt(size); r_sym.font.bold = True; r_sym.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=size)
    return p

def add_styled_table(doc, headers, rows, col_widths=None, font_size=8.0, right_align_from=1, highlight_rows=None, source_note=None):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(clean_md_escapes(str(h)).replace("**", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hi = i in highlight_rows
        bg = HEX_LIGHT_BG if is_hi else (HEX_ZEBRA if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            raw_s = str(val) if val is not None else "—"
            is_bold_cell = is_hi or raw_s.strip().startswith("**")
            add_formatted_runs(p, raw_s, base_size=font_size, base_color=RGB_NAVY if is_hi else RGB_DARK, base_bold=is_bold_cell)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source_note}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.5); rs.font.italic = True; rs.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl

def add_figure(doc, filename, caption, source, width_in=5.85):
    global FIG_COUNTER
    FIG_COUNTER += 1
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_num = p_cap.add_run(f"Figure {FIG_COUNTER}: ")
    r_num.font.name = "Calibri"; r_num.font.size = Pt(9.2); r_num.font.bold = True; r_num.font.color.rgb = RGB_NAVY
    r_txt = p_cap.add_run(caption)
    r_txt.font.name = "Calibri"; r_txt.font.size = Pt(9.2); r_txt.font.bold = True; r_txt.font.color.rgb = RGB_DARK

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(7)
    r_s = p_src.add_run(f"Source: {source}")
    r_s.font.name = "Calibri"; r_s.font.size = Pt(7.6); r_s.font.italic = True; r_s.font.color.rgb = RGB_MUTED


# =============================================================================
# MARKDOWN SECTION EXTRACTOR & RENDERER (ZERO RAW TOKENS)
# =============================================================================
def extract_md_section(md_text, heading_prefix):
    """Extract markdown lines under a specific ## heading up to the next ## heading."""
    lines = md_text.splitlines()
    out = []
    capturing = False
    for line in lines:
        if line.startswith("## "):
            if capturing:
                break
            if line.strip().startswith(heading_prefix):
                capturing = True
                continue
        elif capturing:
            out.append(line)
    return out

def render_md_lines(doc, lines, default_right_from=1):
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped or stripped == "---":
            i += 1
            continue

        # Blockquote -> styled callout box
        if stripped.startswith(">"):
            bq = stripped.lstrip(">").strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.18)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(5)
            pPr = p._p.get_or_add_pPr()
            pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="18" w:space="6" w:color="{HEX_BLUE}"/></w:pBdr>')
            pPr.append(pBdr)
            add_formatted_runs(p, bq, base_size=8.8, base_color=RGB_MUTED)
            i += 1
            continue

        # Sub-heading ###
        if stripped.startswith("### "):
            add_sub_heading(doc, stripped[4:].strip())
            i += 1
            continue

        # Markdown pipe table
        if stripped.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2  # skip separator row
            rows = []
            hi = set()
            while i < n and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(cells) < len(hdrs):
                    cells.append("")
                cells = cells[:len(hdrs)]
                first_l = cells[0].lower()
                if any(k in first_l for k in ("total", "blended", "median", "byd company", "implied", "base case", "prob-weighted")):
                    hi.add(len(rows))
                rows.append(cells)
                i += 1
            # Heuristic: if table has descriptive text columns, keep left-aligned
            text_heavy = any(k in " ".join(hdrs).lower() for k in ("strength", "vulnerability", "description", "rationale", "catalyst", "benchmark", "status", "source", "pillar", "thesis"))
            ra_from = len(hdrs) if text_heavy else default_right_from
            fs = 7.6 if len(hdrs) >= 7 else 8.1
            add_styled_table(doc, hdrs, rows, font_size=fs, right_align_from=ra_from, highlight_rows=hi)
            continue

        # Bullet list (- or *)
        if re.match(r'^[-*]\s+', stripped):
            add_bullet_p(doc, re.sub(r'^[-*]\s+', '', stripped))
            i += 1
            continue

        # Numbered list (1. )
        m_num = re.match(r'^(\d+)\.\s+(.*)', stripped)
        if m_num:
            add_bullet_p(doc, m_num.group(2), symbol=f"{m_num.group(1)}.")
            i += 1
            continue

        # Regular paragraph
        add_body_p(doc, stripped)
        i += 1


# =============================================================================
# BUILD COVER PAGE (PAGE 1)
# =============================================================================
def build_cover_page(doc):
    # 1. Prominent Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_box_borders(t_draft, border_color=HEX_RED_BORDER, sz="10")
    c_d = t_draft.cell(0, 0)
    set_cell_shading(c_d, HEX_RED_BG)
    set_cell_margins(c_d, top=40, bottom=40, left=80, right=80)
    p_d = c_d.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0); p_d.paragraph_format.space_after = Pt(0)
    r_d = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_d.font.name = "Calibri"; r_d.font.size = Pt(8.5); r_d.font.bold = True; r_d.font.color.rgb = RGB_RED

    # Small gap
    g = doc.add_paragraph(); g.paragraph_format.space_before = Pt(3); g.paragraph_format.space_after = Pt(0)

    # 2. Institutional Header Banner (INITIATING COVERAGE)
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_box_borders(t_hdr, border_color=HEX_NAVY, sz="8")
    c0, c1 = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
    c0.width = Inches(4.55); c1.width = Inches(2.25)
    set_cell_shading(c0, HEX_NAVY); set_cell_shading(c1, HEX_NAVY)
    set_cell_margins(c0, top=75, bottom=75, left=100, right=80)
    set_cell_margins(c1, top=75, bottom=75, left=80, right=100)

    p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(9.0); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0x9D, 0xC3, 0xE6)
    r0b = p0.add_run("BYD Company Limited\n")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(18.5); r0b.font.bold = True; r0b.font.color.rgb = RGB_WHITE
    r0c = p0.add_run("HKEX: 1211.HK  |  OTCMKTS: BYDDF  |  SZSE: 002594.SZ\nGlobal Automotive, New Energy Vehicles & Energy Storage")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(8.5); r0c.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING: BUY\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14.5); r1a.font.bold = True; r1a.font.color.rgb = RGBColor(0x86, 0xEF, 0xAC)
    r1b = p1.add_run("12M Target: US$10.75 (+41.6%)\n")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(10.5); r1b.font.bold = True; r1b.font.color.rgb = RGB_WHITE
    r1c = p1.add_run("HK$83.50 (+41.5%) | CNY 71.00\n")
    r1c.font.name = "Calibri"; r1c.font.size = Pt(8.8); r1c.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
    r1d = p1.add_run("Report Date: November 30, 2026\nMarket Anchor: November 27, 2026")
    r1d.font.name = "Calibri"; r1d.font.size = Pt(8.0); r1d.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # 3. Headline Title
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(7); p_hl.paragraph_format.space_after = Pt(5)
    r_hl = p_hl.add_run("Global NEV & Battery Juggernaut Priced for Domestic Stagnation: Overseas Majority Crossover & FY27E FCF Inflection Drive Asymmetric Upside — Initiate at Buy")
    r_hl.font.name = "Calibri"; r_hl.font.size = Pt(11.5); r_hl.font.bold = True; r_hl.font.color.rgb = RGB_NAVY

    # 4. Compact Market & Valuation Snapshot Grid
    snap_rows = [
        ["BYDDF Close (2026-11-27)", "US$7.59", "12M Target (BYDDF / 1211.HK)", "US$10.75 / HK$83.50"],
        ["1211.HK Close (2026-11-27)", "HK$59.00", "Implied Return (USD / HKD)", "+41.6% / +41.5%"],
        ["52-Week Range (BYDDF)", "US$7.16 – US$14.95", "Bear / Base / Bull Targets", "$4.75 / $10.75 / $18.75"],
        ["Post-Split Shares (A+H)", "9,117.20M (3-for-1 Jul'25)", "Market Cap / EV (USD M)", "$69,200M / $80,428M"],
        ["LTM EV / EBITDA | Fwd P/E", "4.26x | 11.04x", "WACC / Term. g / Exit Mult.", "9.53% / 2.50% / 6.0x"],
        ["Reporting Currency / GAAP", "CNY (RMB M) / IFRS-CASBE", "Lead Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
    ]
    tbl_snap = add_styled_table(
        doc,
        ["Market & Listing Metric", "Value", "Valuation & Coverage Metric", "Value"],
        snap_rows,
        col_widths=[1.75, 1.55, 1.80, 1.70],
        font_size=7.6,
        right_align_from=99,
        highlight_rows={0, 1}
    )
    for row in tbl_snap.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=24, bottom=24, left=55, right=55)

    # 5. Four Quantified Executive Thesis Bullets (■)
    p_th = doc.add_paragraph(); p_th.paragraph_format.space_before = Pt(1); p_th.paragraph_format.space_after = Pt(2)
    r_th = p_th.add_run("INVESTMENT SUMMARY & KEY THESIS PILLARS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(9.2); r_th.font.bold = True; r_th.font.color.rgb = RGB_NAVY

    bullets = [
        "**Overseas Majority Revenue Crossover Validates Global Profit Engine:** Overseas revenue reached **52.57%** of group revenue in H1 2026 (RMB 181.3B, +33.9% YoY), overtaking Greater China for the first time. Localized factories in Thailand (150k/yr), Brazil (150k/yr), Uzbekistan (50k/yr), and Szeged, Hungary (SOP Q4 2026) bypass EU (27%) and Brazil (35%) import duties while sustaining 21%–22% automotive gross margins.",
        "**Moving Past FY2025 Peak CapEx to FY2027E Free Cash Flow Inflection:** FY2025 marked peak capital intensity (CapEx RMB 156.8B; FCF -RMB 97.7B). Through 9M 2026, CapEx fell **24.0% YoY** (RMB 87.4B) while CFO surged **+33.4% YoY** (RMB 54.5B) and Q3 2026 net profit inflected **+28.1% YoY** (RMB 10.02B). We project Levered FCF turns positive at **+RMB 18.3B in FY2027E** and scales to **+RMB 69.8B by FY2030E**.",
        "**Dilink / 60-Day Supplier Payable Normalization Is Stress-Tested & Fully Modeled:** China's June 2025 60-day SME payment rule drove a 33× jump in Bills Payables (to RMB 78.9B at Q3'26; combined DPO 139.6d). Our Base Case explicitly embeds **DPO compression to 85 days** (-RMB 98.4B cumulative working capital outflow), and our strict 60-day cash stress test (-RMB 143.5B) yields manageable pro forma Gross Debt/EBITDA of **2.06x**.",
        "**Deep Valuation Dislocation Offers 3.9:1 Bull/Bear Risk-Reward:** At **4.26x EV/LTM EBITDA** (vs. **9.25x** ex-TSLA peer median) and a 34% H-share discount to onshore A-shares (`002594.SZ`), the market prices BYD for structural decline despite #1 global NEV scale (4.60M FY25 units) and #2 battery share (16.4%). Our blended target of **US$10.75 / HK$83.50** (60% Perpetuity DCF $11.12 / 20% FY27E EV/EBITDA $11.10 / 20% FY27E P/E $8.93) implies **+41.6% upside**."
    ]
    for b in bullets:
        add_bullet_p(doc, b, symbol="■", size=8.1, space_after=1.8)

    # 6. Financial Summary Table (FY2023A–FY2028E)
    p_fs = doc.add_paragraph(); p_fs.paragraph_format.space_before = Pt(3); p_fs.paragraph_format.space_after = Pt(1.5)
    r_fs = p_fs.add_run("SUMMARY FINANCIAL PROJECTIONS (RMB MILLIONS, EXCEPT PER-SHARE & RATIOS)")
    r_fs.font.name = "Calibri"; r_fs.font.size = Pt(8.8); r_fs.font.bold = True; r_fs.font.color.rgb = RGB_NAVY

    # Indices in snap: FY23A=2, FY24A=3, FY25A=4, FY26E=6, FY27E=7, FY28E=8
    idxs = [2, 3, 4, 6, 7, 8]
    def row_fmt(label, key, fmt_str="{:,.0f}", scale=1.0):
        return [label] + [fmt_str.format(snap[key][k] * scale) for k in idxs]

    fin_rows = [
        row_fmt("Operating Revenue (RMB M)", "rev_total", "{:,.0f}"),
        ["  YoY Growth (%)"] + [f"{(snap['rev_total'][k]/snap['rev_total'][k-1 if k!=6 else 4]-1)*100:+.1f}%" for k in idxs],
        row_fmt("Gross Margin (%)", "gm_pct", "{:.1f}%"),
        row_fmt("Core EBITDA (RMB M)", "ebitda", "{:,.0f}"),
        row_fmt("Core EBIT — SBC Expensed (RMB M)", "ebit", "{:,.0f}"),
        row_fmt("Net Profit to Parent (RMB M)", "ni_parent", "{:,.0f}"),
        row_fmt("Post-Split Diluted EPS (CNY)", "eps_cny", "¥{:.2f}"),
        row_fmt("Levered Free Cash Flow (RMB M)", "fcf", "{:+,.0f}"),
        row_fmt("NEV Deliveries ('000 Units)", "nev_tot", "{:,.0f}"),
    ]
    tbl_fin = add_styled_table(
        doc,
        ["Metric (IFRS / CASBE)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"],
        fin_rows,
        col_widths=[2.12, 0.78, 0.78, 0.78, 0.78, 0.78, 0.78],
        font_size=7.4,
        right_align_from=1,
        highlight_rows={0, 5, 7},
        source_note="BYD Audited HKEX Filings (FY2023–FY2025 restated for CASBE Interp. 18 & 3-for-1 split), Analyst Model (2026-11-30)."
    )
    for row in tbl_fin.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)


# =============================================================================
# TABLE OF CONTENTS PAGE (PAGE 2)
# =============================================================================
def build_toc_page(doc):
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", page_break=False)

    # Native Word TOC field
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(4)
    r_toc = p_toc.add_run()
    add_field(r_toc, r'TOC \o "1-2" \h \z \u')

    # Clean static institutional executive contents directory (always visible in LibreOffice PDF export)
    toc_rows = [
        ["Cover", "Executive Summary, Rating Box, Thesis Bullets & Financial Snapshot", "Page 1"],
        ["Section 1", "Investment Thesis, Monitoring Scorecard & Key Disconfirming Risks", "Section 1"],
        ["Section 2", "Company 101: Overview, History, Governance, Technology & Global Footprint", "Section 2"],
        ["Section 3", "Industry Overview, Competitive Landscape, Moat & TAM / SAM / SOM", "Section 3"],
        ["Section 4", "Financial Analysis, Dilink 60-Day Payable Stress Test & Scenario Modeling", "Section 4"],
        ["Section 5", "Valuation Analysis: WACC, DCF, 5x5 Sensitivity, Global Comps & Football Field", "Section 5"],
        ["Section 6", "Comprehensive Risk Assessment (Company, Industry, Financial & Macro)", "Section 6"],
        ["Appendix A", "Extended 3-Statement Model Schedules (IS, CF & BS FY2021A–FY2030E)", "Appendix A"],
        ["Appendix B", "Primary Filing References & Clickable Data Sources", "Appendix B"],
        ["Appendix C", "Institutional Disclosures, Rating Definitions & Analyst Sign-Off Block", "Appendix C"],
    ]
    add_styled_table(
        doc,
        ["Section", "Report Contents", "Reference"],
        toc_rows,
        col_widths=[1.05, 4.75, 1.00],
        font_size=8.3,
        right_align_from=2
    )

    # Embed Figure 1 Stock Price Performance prominently right below TOC on Page 2!
    add_figure(
        doc,
        "chart_01_stock_price_performance.png",
        "BYD Company Limited (BYDDF / 1211.HK) — 24-Month Price & Relative Performance vs. Hang Seng & S&P 500",
        "Yahoo Finance (yfinance) split-adjusted daily closes (2024-11-27 to 2026-11-27), Analyst Model.",
        width_in=5.95
    )


# =============================================================================
# APPENDIX A: EXTENDED 3-STATEMENT MODEL TABLES FROM LIVE EXCEL
# =============================================================================
def build_appendix_a(doc):
    add_section_heading(doc, "APPENDIX A: EXTENDED 3-STATEMENT MODEL SCHEDULES (FY2021A–FY2030E)", page_break=True)
    add_body_p(doc, "All figures below are extracted directly from the audited, formula-verified Excel workbook (BYDDF_Financial_Model_2026-11-30.xlsx; 1,482 live formulas, zero formula errors, Balance Sheet check = 0.00 across all historical and projected periods in Bear, Base, and Bull cases). Currency: RMB Millions unless otherwise noted.", size=8.8)

    # Columns: FY21A..FY25A, FY26E..FY30E (indices 0,1,2,3,4, 6,7,8,9,10 -> Excel cols 2,3,4,5,6, 8,9,10,11,12)
    xl_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    hdrs = ["Line Item (RMB M)", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    w_cols = [1.55] + [0.525] * 10

    def dump_sheet_rows(ws_name, row_specs, title_text, src_text):
        add_sub_heading(doc, title_text)
        ws = wb[ws_name]
        rows = []
        hi = set()
        for r_idx, lbl, mode, is_hi in row_specs:
            vals = [lbl]
            for c in xl_cols:
                v = ws.cell(r_idx, c).value
                if not isinstance(v, (int, float)):
                    vals.append("—")
                elif mode == "pct":
                    vals.append(f"{v*100:.1f}%")
                elif mode == "dec2":
                    vals.append(f"{v:.2f}")
                elif mode == "dec1":
                    vals.append(f"{v:.1f}")
                else:
                    vals.append(f"{v:,.0f}")  # Native RMB Millions matching model statements!
            if is_hi:
                hi.add(len(rows))
            rows.append(vals)
        tbl = add_styled_table(doc, hdrs, rows, col_widths=w_cols, font_size=6.5, right_align_from=1, highlight_rows=hi, source_note=src_text)
        for row in tbl.rows:
            for cell in row.cells:
                set_cell_margins(cell, top=30, bottom=30, left=30, right=30)

    # A.1 Income Statement (find exact row numbers dynamically to guarantee 100% accuracy)
    ws_is = wb["Income Statement"]

    def find_row(ws, needle):
        for r in range(1, ws.max_row + 1):
            v = str(ws.cell(r, 1).value or "")
            if needle.lower() in v.lower():
                return r
        raise KeyError(f"Row containing '{needle}' not found in {ws.title}")

    is_specs = [
        (find_row(ws_is, "Operating Revenue"), "Operating Revenue", "m", True),
        (find_row(ws_is, "Gross Profit"), "Gross Profit", "m", True),
        (find_row(ws_is, "Gross Profit Margin (%)"), "  Gross Margin (%)", "pct", False),
        (find_row(ws_is, "Research & Development"), "R&D Expense", "m", False),
        (find_row(ws_is, "Core Operating Income (EBIT"), "Core EBIT (SBC Exp.)", "m", True),
        (find_row(ws_is, "Core EBIT Margin (%)"), "  Core EBIT Margin (%)", "pct", False),
        (find_row(ws_is, "Core EBITDA (="), "Core EBITDA", "m", True),
        (find_row(ws_is, "Core EBITDA Margin"), "  Core EBITDA Margin (%)", "pct", False),
        (find_row(ws_is, "Net Profit Attributable to Parent"), "Net Profit to Parent", "m", True),
        (find_row(ws_is, "Diluted EPS (RMB"), "Diluted EPS (CNY)", "dec2", True),
    ]
    dump_sheet_rows("Income Statement", is_specs, "A.1 Consolidated Income Statement Summary (RMB Millions, Base Case)",
                    "BYD Audited Annual Reports (FY2021–FY2025 restated for CASBE Interp. 18), Analyst Model (2026-11-30).")

    # A.2 Cash Flow Statement
    ws_cf = wb["Cash Flow Statement"]
    cf_specs = [
        (find_row(ws_cf, "Net Cash Flow from Operating Activities (CFO)"), "Operating Cash Flow", "m", True),
        (find_row(ws_cf, "Capital Expenditures (Purchase"), "Capital Expenditures", "m", False),
        (find_row(ws_cf, "Levered Free Cash Flow"), "Levered Free Cash Flow", "m", True),
        (find_row(ws_cf, "Net Cash Flow from Investing Activities (CFI)"), "Investing Cash Flow", "m", False),
        (find_row(ws_cf, "Net Cash Flow from Financing Activities (CFF)"), "Financing Cash Flow", "m", False),
        (find_row(ws_cf, "Ending Unrestricted Cash"), "Ending Unrestricted Cash", "m", True),
        (find_row(ws_cf, "CASH TIE-OUT CHECK"), "Cash Tie-Out Check (=0)", "dec1", False),
    ]
    dump_sheet_rows("Cash Flow Statement", cf_specs, "A.2 Consolidated Cash Flow Statement Summary (RMB Millions, Base Case)",
                    "BYD Audited Cash Flow Statements (FY2021–FY2025), Analyst Model (2026-11-30).")

    # A.3 Balance Sheet
    ws_bs = wb["Balance Sheet"]
    bs_specs = [
        (find_row(ws_bs, "Unrestricted Cash & Cash Equivalents"), "Unrestricted Cash", "m", False),
        (find_row(ws_bs, "Financial Assets Held for Trading"), "ST Trading Assets", "m", False),
        (find_row(ws_bs, "Inventories"), "Inventories", "m", False),
        (find_row(ws_bs, "TOTAL ASSETS"), "Total Assets", "m", True),
        (find_row(ws_bs, "Bills Payables & Trade Payables"), "Bills & Trade Payables", "m", False),
        (find_row(ws_bs, "Total Gross Financial Debt & IFRS 16 Leases"), "Gross Debt & Leases", "m", True),
        (find_row(ws_bs, "Other Equity Instruments"), "Perpetual Bonds", "m", False),
        (find_row(ws_bs, "Parent Shareholders' Equity"), "Parent Common Equity", "m", True),
        (find_row(ws_bs, "Non-Controlling Interests"), "Non-Controlling Int.", "m", False),
        (find_row(ws_bs, "Days Payable Outstanding"), "Payables DPO (Days)", "dec1", False),
        (find_row(ws_bs, "BALANCE SHEET CHECK"), "Balance Check (=0)", "dec1", False),
    ]
    dump_sheet_rows("Balance Sheet", bs_specs, "A.3 Consolidated Balance Sheet & Working Capital Summary (RMB Millions, Base Case)",
                    "BYD Audited Balance Sheets (FY2021–FY2025), Analyst Model (BS Check = 0.00 across all columns).")


# =============================================================================
# MAIN ASSEMBLY
# =============================================================================
def main():
    doc = Document()

    # Configure page margins (0.85" L/R, 0.75" T/B -> usable width = 6.80")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.85)
        sec.right_margin = Inches(0.85)
        sec.top_margin = Inches(0.70)
        sec.bottom_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("BYD Company Limited (HKEX: 1211.HK / OTCMKTS: BYDDF)  |  Initiating Coverage  |  DRAFT")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = RGB_MUTED

        # Running Footer (Pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | [ANALYST NAME — REVIEW REQUIRED] | Market Anchor: 2026-11-27")
        r_f1.font.name = "Calibri"; r_f1.font.size = Pt(7.5); r_f1.font.color.rgb = RGB_MUTED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Load Task 1, Task 3, and Living Thesis markdown texts
    res_md = (REPORTS_DIR / "BYDDF_Research_Document_2026-11-30.md").read_text(encoding="utf-8")
    val_md = (REPORTS_DIR / "BYDDF_Valuation_Analysis_2026-11-30.md").read_text(encoding="utf-8")
    ths_md = (BASE_DIR / "thesis.md").read_text(encoding="utf-8")

    # -------------------------------------------------------------------------
    # PAGE 1: COVER & PAGE 2: TOC + FIGURE 1
    # -------------------------------------------------------------------------
    build_cover_page(doc)
    build_toc_page(doc)

    # -------------------------------------------------------------------------
    # SECTION 1: INVESTMENT THESIS, MONITORING SCORECARD & KEY RISKS
    # -------------------------------------------------------------------------
    add_section_heading(doc, "1. INVESTMENT THESIS, MONITORING SCORECARD & CATALYSTS", page_break=True)
    render_md_lines(doc, extract_md_section(ths_md, "## 1."))
    add_figure(doc, "chart_06_quarterly_inflection_2026.png",
               "2026 Quarterly Fundamental Inflection: Q1 Trough to Q3 Revenue (+13.6%), Profit (+28.1%) & 9M CFO (+33.4%)",
               "BYD Q1 2026, H1 2026 Interim, and Q3 2026 HKEX Quarterly Filings.", width_in=5.90)
    render_md_lines(doc, extract_md_section(ths_md, "## 2."))
    add_figure(doc, "chart_10_cfo_capex_fcf_inflection.png",
               "Free Cash Flow Inflection: Moving Past FY2025 Peak CapEx to Positive Cash Generation in FY2027E",
               "BYD Audited Cash Flow Statements (FY2021–FY2025), Analyst Model.", width_in=5.85)
    render_md_lines(doc, extract_md_section(ths_md, "## 3."))
    render_md_lines(doc, extract_md_section(ths_md, "## 4."))
    add_figure(doc, "chart_33_scenario_implied_prices.png",
               "Asymmetric Risk / Reward: Bear ($4.75) vs. Base ($10.75) vs. Bull ($18.75) Implied Targets",
               "BYD Valuation Summary & Scenarios Tabs (25/55/20 probability weights).", width_in=5.80)

    # -------------------------------------------------------------------------
    # SECTION 2: COMPANY 101 (Task 1 Sections 1–5)
    # -------------------------------------------------------------------------
    add_section_heading(doc, "2. COMPANY 101: BUSINESS OVERVIEW, GOVERNANCE, TECHNOLOGY & GLOBAL FOOTPRINT", page_break=True)
    add_sub_heading(doc, "2.1 Company Overview & Post-Split Capital Structure")
    render_md_lines(doc, extract_md_section(res_md, "## 1."))
    add_figure(doc, "chart_18_ah_share_premium_and_dual_listing.png",
               "Dual-Listing Arbitrage & Post-Split Capital Structure: H-Shares (1211.HK / BYDDF) Trade at 34% Discount to A-Shares",
               "BYD H1 2026 Interim Report (9,117.2M shares), Yahoo Finance (2026-11-27 closes & FX).", width_in=5.90)

    add_sub_heading(doc, "2.2 Company History & Strategic Milestones")
    render_md_lines(doc, extract_md_section(res_md, "## 2."))

    add_sub_heading(doc, "2.3 Management Team & Corporate Governance")
    render_md_lines(doc, extract_md_section(res_md, "## 3."))

    add_sub_heading(doc, "2.4 Products, Proprietary Technology Stack & Vertical Integration")
    render_md_lines(doc, extract_md_section(res_md, "## 4."))
    add_figure(doc, "chart_05_nev_deliveries_bev_phev.png",
               "BYD NEV Delivery Mix (Passenger BEV, PHEV, Commercial) & Overseas Volume Share (FY2021A–FY2030E)",
               "BYD Monthly HKEX Production & Sales Releases (FY2021–Oct 2026), Analyst Model.", width_in=5.85)
    add_figure(doc, "chart_09_rd_intensity_and_scale.png",
               "R&D Engineering Scale: ~122K Engineers Powering DM-i 5.0+, God's Eye ADAS & 1MW Charging",
               "BYD Audited Income Statements (FY2021–FY2025; FY25 R&D RMB 58.0B), Analyst Model.", width_in=5.80)

    add_sub_heading(doc, "2.5 Customers, Distribution & Localized Overseas Manufacturing")
    render_md_lines(doc, extract_md_section(res_md, "## 5."))
    add_figure(doc, "chart_17_overseas_footprint_and_tariffs.png",
               "Global Tariff-Bypass Strategy: 850K+ Planned Ex-China Localized Capacity vs. Regional Import Tariffs",
               "BYD Company Disclosures, European Commission Definitive Duties, Brazil MDIC, Reuters (2026).", width_in=5.90)

    # -------------------------------------------------------------------------
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM (Task 1 Sec 6–8)
    # -------------------------------------------------------------------------
    add_section_heading(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY", page_break=True)
    add_sub_heading(doc, "3.1 Global NEV & Energy Storage Industry Dynamics")
    render_md_lines(doc, extract_md_section(res_md, "## 6."))
    add_figure(doc, "chart_15_global_nev_tam_evolution.png",
               "Global NEV TAM Expansion: China vs. Ex-China Volume & Penetration Trajectory (2021–2030E)",
               "IEA Global EV Outlook 2026, CAAM, CPCA (actuals); 2026E–2030E Analyst Estimates [ASSUMPTION].", width_in=5.85)

    add_sub_heading(doc, "3.2 Competitive Positioning, Moat Assessment & Vulnerabilities")
    render_md_lines(doc, extract_md_section(res_md, "## 7."))
    add_figure(doc, "chart_16_global_battery_bess_share.png",
               "Vertical Integration Moat: Global #2 EV Battery Maker (16.4% Share) & BYD Power/BESS Deployments",
               "SNE Research (FY2025), BYD HKEX Monthly Battery Installation Disclosures (FY2021–Oct 2026).", width_in=5.90)

    add_sub_heading(doc, "3.3 Market Opportunity (TAM / SAM / SOM)")
    render_md_lines(doc, extract_md_section(res_md, "## 8."))

    # -------------------------------------------------------------------------
    # SECTION 4: FINANCIAL ANALYSIS, WORKING CAPITAL / DILINK & SCENARIOS
    # -------------------------------------------------------------------------
    add_section_heading(doc, "4. FINANCIAL ANALYSIS, WORKING CAPITAL / DILINK AUDIT & SCENARIOS", page_break=True)

    add_sub_heading(doc, "4.1 Revenue Architecture: Segment Reconciliation & Overseas Majority Crossover")
    add_body_p(doc, "BYD's revenue base expanded nearly fourfold from RMB 216.1B in FY2021A to RMB 804.0B in FY2025A (38.9% 4-year CAGR) before digesting China's 2025 domestic EV price war and Q1 2026 sales trough. We model consolidated revenue compounding at a **7.4% 5-year CAGR** from RMB 804.0B in FY2025A to **RMB 1,150.7B in FY2030E**, driven primarily by international expansion (**16.3% overseas revenue CAGR** to RMB 661.6B, or **57.5% of group revenue** by FY2030E) while Greater China stabilizes at RMB 489.0B (42.5%). Segment revenue and gross profit reconcile to **0.00 variance** against consolidated IFRS statements across all 11 historical and forecast columns.")
    add_figure(doc, "chart_02_revenue_and_growth.png",
               "Consolidated Operating Revenue & YoY Growth Trajectory (FY2021A–FY2030E)",
               "BYD Audited HKEX Annual Reports (FY2021–FY2025 restated), Analyst Model.", width_in=5.85)
    add_figure(doc, "chart_03_revenue_by_product_stacked_area.png",
               "Revenue Mix by Operating Segment: Automobiles & BESS vs. BYD Electronic (Stacked Area)",
               "BYD Audited Segment Footnotes (FY2021–FY2025), Analyst Model.", width_in=5.85)
    add_figure(doc, "chart_04_revenue_by_geography_stacked_bar.png",
               "Geographic Revenue Pivot: Overseas Markets Cross 50% of Group Revenue in 2026E+",
               "BYD Audited Geographic Footnotes (FY2021–H1 2026 Interim Note 4), Analyst Model.", width_in=5.85)

    add_sub_heading(doc, "4.2 Profitability, Margin Trajectory & Strictly Expensed SBC Discipline")
    add_body_p(doc, "Under CASBE Interpretation No. 18 (reclassifying assurance-type warranty costs into COGS), BYD's consolidated gross margin compressed by 170 bps from 19.44% in FY2024A to **17.74% in FY2025A** (Auto GM 20.56%, BYD Electronic GM 5.99%) amid domestic price cuts. As higher-margin overseas exports and localized European/LatAm sales expand past 52% of revenue and premium sub-brands (Denza, Fangchengbao, Yangwang) scale, we model Auto GM recovering gradually to **22.0%** and consolidated GM reaching **19.38%** by FY2030E. Crucially, our model **strictly expenses Share-Based Compensation (SBC)** inside Core Operating Income (EBIT) and DCF Unlevered FCF without add-backs, projecting Core EBIT margin expansion from **4.52% (FY2025A)** to **6.68% (FY2030E)** and Core EBITDA margin rising to **15.18%**.")
    add_figure(doc, "chart_07_gross_margin_segment_bridge.png",
               "Gross Margin Trajectory by Operating Segment (FY2021A–FY2030E, CASBE Interp. 18 Restated)",
               "BYD Audited Annual Reports (FY2021–FY2025), Analyst Model.", width_in=5.80)
    add_figure(doc, "chart_08_ebit_ebitda_margin_trajectory.png",
               "Core Operating Leverage: Core EBITDA, Core EBIT (SBC Expensed) & Net Profit Margins",
               "BYD Audited Income Statements (FY2021–FY2025), Analyst Model.", width_in=5.80)

    add_sub_heading(doc, "4.3 Capital Intensity Normalization, CapEx vs. D&A & ROIC Recovery")
    add_body_p(doc, "Investors have legitimately penalized BYD for FY2025's RMB 156.8B CapEx surge (19.5% of revenue) spanning global factories, vertical battery/semiconductor integration, and Ro-Ro car carriers. Actual 9M 2026 filings confirm the peak is behind us: cash CapEx dropped **24.0% YoY** to RMB 87.4B. Our forecast enforces strict steady-state capital discipline (**CapEx >= D&A** in terminal year FY2030E: **9.0% CapEx vs. 8.5% D&A**), preventing artificial DCF inflation while lifting Return on Invested Capital (**ROIC**) back above BYD's **9.53% WACC** starting in FY2027E.")
    add_figure(doc, "chart_19_capex_vs_da_convergence.png",
               "Capital Intensity Normalization: CapEx Converging Toward D&A (9.0% vs. 8.5% by FY2030E)",
               "BYD Audited Cash Flow Statements (FY2021–FY2025), Analyst Model.", width_in=5.80)
    add_figure(doc, "chart_24_roic_and_roe_vs_wacc.png",
               "Capital Returns vs. Cost of Capital: ROIC Recovers Above 9.53% WACC Starting FY2027E",
               "BYD Audited Financial Statements & Analyst 3-Statement Model.", width_in=5.80)

    add_sub_heading(doc, "4.4 Working Capital, Dilink Payables Audit & 60-Day SME Mandate Stress Test")
    add_body_p(doc, "The single most debated bear thesis on BYD is working capital quality — specifically whether China's June 2025 **60-day SME supplier payment mandate** will trigger a liquidity crunch as BYD unwinds supply-chain financing (`Dilink` promissory notes and extended payables). Our forensic audit of FY2024–Q3 2026 HKEX balance sheets uncovers a critical shift: while Trade Payables declined from RMB 241.6B (YE24) to RMB 172.7B (Q3'26), **Bills Payables (bank acceptance bills) surged 33× from RMB 2.38B to RMB 78.86B** (31.3% of combined payables), keeping combined DPO elevated at **139.6 days**. Simultaneously, ocean export transit lifted Q3'26 Inventories to RMB 221.6B (123.0 DIO). Rather than assuming status-quo negative working capital persists, our Base Case models **DPO compressing to 85 days** by FY2030E (60-day cash SME compliance plus regulated bank acceptance bills) and DIO normalizing to 78 days — absorbing **-RMB 98.4B** of cumulative payable unwind across FY2026E–FY2028E while returning BYD to a Net Cash balance sheet by FY2029E. Even under an extreme **strict 60-day cash-only mandate** (-RMB 143.5B immediate outflow), pro forma Gross Debt / LTM EBITDA rises only to a manageable **2.06x**.")
    add_figure(doc, "chart_11_working_capital_cycle_dso_dio_dpo.png",
               "Working Capital Cycle Normalization: Modeling DPO Compression (139.6d -> 85d) & Inventory Unwind",
               "BYD Audited Balance Sheets (FY2021–Q3 2026 HKEX Filings), Analyst Model.", width_in=5.85)
    add_figure(doc, "chart_12_payables_60day_stress_test.png",
               "Supply-Chain Payables (Dilink) Audit: 33x Surge in Bills Payables & 60-Day Mandate Stress Test",
               "BYD FY2024–Q3 2026 HKEX Balance Sheets, Balance Sheet Tab Stress Test Model.", width_in=5.90)
    add_figure(doc, "chart_13_balance_sheet_liquidity_leverage.png",
               "Balance Sheet Liquidity, Gross Debt & Deleveraging Trajectory (Returns to Net Cash FY2029E)",
               "BYD Audited Balance Sheets (FY2021–Q3 2026), Analyst Model.", width_in=5.85)

    add_sub_heading(doc, "4.5 Operating Scenario Analysis (Bear / Base / Bull)")
    render_md_lines(doc, extract_md_section(val_md, "## 5."))
    add_figure(doc, "chart_14_scenario_comparison_rev_ebitda.png",
               "Operating Scenario Comparison (Bear / Base / Bull): FY2030E Revenue, EBITDA & Cumulative 5Y FCF",
               "BYD Integrated 3-Statement Model Scenarios Tab (live CHOOSE formulas).", width_in=5.90)

    # -------------------------------------------------------------------------
    # SECTION 5: VALUATION ANALYSIS (Task 3 Sections 1–4 & 6)
    # -------------------------------------------------------------------------
    add_section_heading(doc, "5. VALUATION ANALYSIS: WACC, DCF, GLOBAL COMPS & FOOTBALL FIELD", page_break=True)
    add_sub_heading(doc, "5.1 Executive Valuation Summary & Blended Methodology")
    render_md_lines(doc, extract_md_section(val_md, "## 1."))
    add_figure(doc, "chart_32_valuation_football_field.png",
               "BYD Valuation Football Field — Intrinsic DCF & Relative Comps Converge at US$10.75 (HK$83.50)",
               "BYD Valuation Summary Tab (60% Perpetuity DCF / 20% FY27E EV/EBITDA / 20% FY27E P/E).", width_in=5.90)

    add_sub_heading(doc, "5.2 Weighted Average Cost of Capital (WACC) Architecture")
    render_md_lines(doc, extract_md_section(val_md, "## 2."))

    add_sub_heading(doc, "5.3 Discounted Cash Flow (DCF) Valuation, TV% Diagnostic & 5x5 Sensitivity")
    render_md_lines(doc, extract_md_section(val_md, "## 3."))
    add_figure(doc, "chart_29_dcf_ev_to_equity_bridge.png",
               "Base Case DCF Enterprise-to-Equity Value Waterfall Bridge (Q3 2026 Balance Sheet Anchor)",
               "BYD DCF Model Tab Rows 43–59 (WACC 9.53%, g 2.50%, 9,117.2M post-split shares).", width_in=5.90)
    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png",
               "5x5 Live-Formula DCF Sensitivity Matrix: WACC × Terminal Growth (g) — BYDDF USD / Share",
               "BYD DCF Model Tab Rows 64–70 (zero What-If Data Tables; all 25 cells above $7.59 spot).", width_in=5.75)

    add_sub_heading(doc, "5.4 Comparable Company Analysis (10 Global EV, Auto & Battery Peers)")
    render_md_lines(doc, extract_md_section(val_md, "## 4."))
    add_figure(doc, "chart_30_comps_margin_vs_ev_ebitda.png",
               "Peer Profitability vs. Valuation: BYD Offers 2nd-Highest EBITDA Margin at 2nd-Lowest Multiple",
               "Comparable Companies Tab (Yahoo Finance 2026-11-27 closes & latest filings).", width_in=5.80)

    add_sub_heading(doc, "5.5 Upcoming 12-Month Catalysts & Downside Triggers")
    render_md_lines(doc, extract_md_section(val_md, "## 6."))

    # -------------------------------------------------------------------------
    # SECTION 6: COMPREHENSIVE RISK ASSESSMENT (Task 1 Section 9)
    # -------------------------------------------------------------------------
    add_section_heading(doc, "6. COMPREHENSIVE INVESTMENT RISK ASSESSMENT", page_break=True)
    render_md_lines(doc, extract_md_section(res_md, "## 9."))

    # -------------------------------------------------------------------------
    # APPENDIX A: EXTENDED 3-STATEMENT MODEL SCHEDULES
    # -------------------------------------------------------------------------
    build_appendix_a(doc)

    # -------------------------------------------------------------------------
    # APPENDIX B: PRIMARY DATA SOURCES & CLICKABLE REFERENCES
    # -------------------------------------------------------------------------
    add_section_heading(doc, "APPENDIX B: PRIMARY DATA SOURCES & FILING REFERENCES", page_break=True)
    render_md_lines(doc, extract_md_section(res_md, "## 10."))

    # -------------------------------------------------------------------------
    # APPENDIX C: INSTITUTIONAL DISCLOSURES & ANALYST SIGN-OFF BLOCK
    # -------------------------------------------------------------------------
    add_section_heading(doc, "APPENDIX C: IMPORTANT DISCLOSURES, RATING DEFINITIONS & SIGN-OFF", page_break=False)

    disc_rows = [
        ["Buy", "Expected 12-month total return exceeds +15% relative to current market price (BYDDF / 1211.HK)."],
        ["Hold", "Expected 12-month total return falls between -10% and +15%, indicating balanced risk-reward."],
        ["Sell", "Expected 12-month total return is below -10% due to fundamental or valuation downside risk."],
    ]
    add_styled_table(doc, ["Rating", "Institutional Rating Definition"], disc_rows, col_widths=[1.10, 5.70], font_size=8.3, right_align_from=99)

    add_body_p(doc, "**Draft Status & Analytical Scope:** This document is staged strictly as an internal research draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for institutional equity research workflow review. It does not constitute personalized investment advice, an offer to buy or sell any security, or a published sell-side recommendation. All historical financial figures are sourced from BYD Company Limited's audited HKEX/SZSE filings (CASBE/IFRS-converged, restated for CASBE Interpretation No. 18 and the July 2025 3-for-1 share capitalization issue) and verified live market feeds anchored to November 27, 2026 (`yfinance`). Forward estimates, WACC parameters, and target prices represent explicit analyst assumptions subject to supervisory review and material revision.", size=8.4)
    add_body_p(doc, "**Non-SEC Dual-Listed Issuer Notice:** BYD Company Limited is a People's Republic of China joint stock company dual-listed on the Hong Kong Stock Exchange (`1211.HK`) and Shenzhen Stock Exchange (`002594.SZ`), with U.S. over-the-counter ordinary H-share parity trading under `OTCMKTS: BYDDF` (1:1 H-share ratio; distinct from the 2:1 ADR `BYDDY`). BYD does not file Form 10-K or Form 20-F reports with the U.S. Securities and Exchange Commission. Primary statutory disclosures are audited by Ernst & Young Hua Ming LLP under China Accounting Standards for Business Enterprises (CASBE), which are substantially converged with IFRS.", size=8.4)
    add_body_p(doc, "**Currency & FX Risk Notice:** The integrated 3-statement financial model and intrinsic DCF valuation are constructed natively in Chinese Renminbi (CNY / RMB millions) and translated to HKD (`1211.HK`) and USD (`BYDDF`) using November 27, 2026 spot FX rates (`CNY=X 6.6640`, `HKDCNY=X 0.850363`, `HKD=X 7.8365`). Adverse CNY depreciation against USD/HKD would mechanically reduce USD and HKD per-share target values even if underlying CNY cash flows meet projections.", size=8.4)

    sign_rows = [
        ["Prepared / Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Draft Date", "2026-11-30"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Market Anchor", "2026-11-27"],
        ["Model Audit Status", "1,482 Formulas | 0 Errors | BS Check 0.00", "Distribution", "INTERNAL DRAFT ONLY"],
    ]
    add_styled_table(doc, ["Governance Field", "Status / Attribution", "Control Field", "Value"], sign_rows, col_widths=[1.85, 2.05, 1.35, 1.55], font_size=8.0, right_align_from=99)

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB, {FIG_COUNTER} embedded figures)")

if __name__ == "__main__":
    main()
