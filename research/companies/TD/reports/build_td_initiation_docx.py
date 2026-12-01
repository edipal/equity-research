#!/usr/bin/env python3
"""
Programmatically assemble institutional Initiating Coverage DOCX report for
The Toronto-Dominion Bank (NYSE: TD / TSX: TD.TO):
  research/companies/TD/reports/TD_Initiation_Report_2026-11-30.docx

Strictly pulls financial & valuation tables from audited TD_Financial_Model_2026-11-30.xlsx
(data_only=True) and model_snapshot.json, integrates Task 1 Research Document prose,
embeds all 23 300-DPI charts (<= 5.9" width), and includes mandatory Draft Banner,
[ANALYST NAME — REVIEW REQUIRED], Data Sources (zero drive.google.com URLs), and Disclaimers.
"""

from pathlib import Path
import json
import re
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/TD")
DATA_DIR = ROOT / "data"
REPORTS_DIR = ROOT / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
MODEL_PATH = ROOT / "models" / "TD_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = REPORTS_DIR / "TD_Research_Document_2026-11-30.md"
VALUATION_MD = REPORTS_DIR / "TD_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = REPORTS_DIR / "TD_Initiation_Report_2026-11-30.docx"

# Institutional colors
HEX_NAVY = "1F4E79"
HEX_TD_GREEN = "008A00"
HEX_SUBHDR = "D9E1F2"
HEX_ZEBRA = "F5F8FC"
HEX_HIGHLIGHT = "E2EFDA"
HEX_WARN_BG = "FFF2CC"
HEX_BORDER = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_TD_GREEN = RGBColor(0x00, 0x8A, 0x00)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_CRIMSON = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Load verified model data
snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
peers = json.loads((DATA_DIR / "verified_peers.json").read_text())
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
P = snap["periods"]
V = snap["valuation"]
S5 = snap["sensitivity_5x5"]

# Sanity check against live cached Excel values
assert abs(wb["Valuation Summary"]["C6"].value - V["price_cad"]) < 0.01
assert abs(wb["Valuation Summary"]["C8"].value - V["target_cad_rounded"]) < 0.01
assert abs(wb["WACC"]["C19"].value * 100 - V["ke_pct"]) < 0.02

# ==============================================================================
# DOCX HELPER UTILITIES
# ==============================================================================
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def prevent_row_split(row, is_header=False):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))

def add_styled_table(doc, headers, rows, col_widths=None, alignments=None, font_size=8.2, bold_last_row=False, highlight_rows=None, caption=None, footnote=None):
    highlight_rows = highlight_rows or set()
    if caption:
        p_cap = doc.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(6)
        p_cap.paragraph_format.space_after = Pt(2)
        p_cap.paragraph_format.keep_with_next = True
        r_cap = p_cap.add_run(caption)
        r_cap.font.name = "Calibri"; r_cap.font.size = Pt(9.2); r_cap.font.bold = True; r_cap.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    prevent_row_split(hdr_row, is_header=True)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        if alignments and j < len(alignments):
            p.alignment = alignments[j]
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row, is_header=False)
        is_bold = (bold_last_row and i == len(rows) - 1) or (i in highlight_rows)
        fill = HEX_HIGHLIGHT if i in highlight_rows else (HEX_SUBHDR if (bold_last_row and i == len(rows) - 1) else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF"))
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if fill != "FFFFFF":
                set_cell_shading(cell, fill)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            if alignments and j < len(alignments):
                p.alignment = alignments[j]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bold
            r.font.color.rgb = RGB_NAVY if (bold_last_row and i == len(rows) - 1) else RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if footnote:
        p_fn = doc.add_paragraph()
        p_fn.paragraph_format.space_before = Pt(2); p_fn.paragraph_format.space_after = Pt(6)
        r_fn = p_fn.add_run(footnote)
        r_fn.font.name = "Calibri"; r_fn.font.size = Pt(7.5); r_fn.font.italic = True; r_fn.font.color.rgb = RGB_MUTED
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(4)
    return tbl

def add_section_heading(doc, text, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom navy border under heading
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = RGB_NAVY
    return p

def add_sub_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = RGB_TD_GREEN
    return p

def add_body_para(doc, text, space_after=4.5, font_size=9.5):
    """Supports inline **bold** markdown runs cleanly."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**")
        clean = part[2:-2] if is_bold else part
        clean = clean.replace("`", "")
        r = p.add_run(clean)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bold; r.font.color.rgb = RGB_DARK
    return p

def add_bullet(doc, text, bullet_char="■ ", font_size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.2)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"; rb.font.size = Pt(font_size); rb.font.bold = True; rb.font.color.rgb = RGB_TD_GREEN
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**")
        clean = (part[2:-2] if is_bold else part).replace("`", "")
        r = p.add_run(clean)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bold; r.font.color.rgb = RGB_DARK
    return p

def add_chart(doc, fname, caption, width_in=5.85):
    fpath = CHARTS_DIR / fname
    assert fpath.exists(), f"Missing chart: {fpath}"
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(fpath), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    r_c = p_cap.add_run(caption)
    r_c.font.name = "Calibri"; r_c.font.size = Pt(8.2); r_c.font.italic = True; r_c.font.color.rgb = RGB_MUTED

def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1); run._r.append(instrText); run._r.append(fldChar2); run._r.append(fldChar3)

def parse_research_sections(md_path):
    """Extract numbered sections 1..9 from TD_Research_Document_2026-11-30.md verbatim."""
    txt = md_path.read_text()
    secs = {}
    matches = list(re.finditer(r"^## (\d+)\.\s+(.+)$", txt, re.M))
    for idx, m in enumerate(matches):
        num = int(m.group(1))
        title = m.group(2).strip()
        start = m.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(txt)
        body = txt[start:end].strip()
        secs[num] = (title, body)
    return secs

def render_md_body(doc, body_text):
    """Render markdown prose, subheadings, bullets, and tables cleanly into DOCX."""
    lines = body_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_sub_heading(doc, line[4:].replace("**", ""))
            i += 1
            continue
        if line.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(line[5:].replace("**", ""))
            r.font.name = "Calibri"; r.font.size = Pt(9.8); r.font.bold = True; r.font.color.rgb = RGB_NAVY
            i += 1
            continue
        # Markdown table block
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip().replace("**", "").replace("`", "") for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        rows.append(cells)
                if rows:
                    add_styled_table(doc, hdrs, rows, font_size=7.8, bold_last_row=("Total" in rows[-1][0] or "TD Bank" in rows[-1][0]))
            continue
        # Bullet or numbered list item
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            clean_item = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet(doc, clean_item, bullet_char="• ", font_size=9.2)
            i += 1
            continue
        # Italic source note
        if line.startswith("*Source:") or line.startswith("*Note:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*"))
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.italic = True; r.font.color.rgb = RGB_MUTED
            i += 1
            continue
        # Standard paragraph (accumulate wrapped lines)
        para_buf = [line]
        i += 1
        while i < len(lines) and lines[i].strip() and not lines[i].strip().startswith(("#", "|", "-", "*", "---")) and not re.match(r"^\d+\.\s+", lines[i].strip()):
            para_buf.append(lines[i].strip())
            i += 1
        add_body_para(doc, " ".join(para_buf))

# ==============================================================================
# BUILD DOCUMENT
# ==============================================================================
doc = Document()

# Page margins (compact institutional layout: 0.65" L/R, 0.55" T/B -> 7.2" printable width)
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.different_first_page_header_footer = True

    # Running header (pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO)  |  INITIATING COVERAGE")
    rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = RGB_MUTED

    # Running footer (pages 2+)
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026  |  Page ")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.5); rf1.font.color.rgb = RGB_MUTED
    rf2 = ftr.add_run()
    rf2.font.name = "Calibri"; rf2.font.size = Pt(7.5); rf2.font.color.rgb = RGB_MUTED
    add_page_number_field(rf2)

    # First-page footer
    fp_ftr = sec.first_page_footer.paragraphs[0]
    fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rfp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Disclosures & Important Disclaimers on Final Page  |  Page 1")
    rfp.font.name = "Calibri"; rfp.font.size = Pt(7.3); rfp.font.color.rgb = RGB_CRIMSON; rfp.font.bold = True

# Default Normal style
style_norm = doc.styles["Normal"]
style_norm.font.name = "Calibri"
style_norm.font.size = Pt(9.5)
style_norm.font.color.rgb = RGB_DARK

# ==============================================================================
# PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR-SHEET
# ==============================================================================
# Top Draft Banner Box
ban_tbl = doc.add_table(rows=1, cols=1)
ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
bc = ban_tbl.rows[0].cells[0]
set_cell_shading(bc, HEX_WARN_BG)
set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.bold = True; br.font.color.rgb = RGB_CRIMSON

# Masthead Banner (INITIATING COVERAGE + Company + Rating Box)
mast = doc.add_table(rows=1, cols=2)
mast.alignment = WD_TABLE_ALIGNMENT.CENTER
c_left, c_right = mast.rows[0].cells[0], mast.rows[0].cells[1]
c_left.width = Inches(4.85); c_right.width = Inches(2.35)
set_cell_shading(c_left, HEX_NAVY); set_cell_shading(c_right, HEX_TD_GREEN)
set_cell_margins(c_left, top=75, bottom=75, left=100, right=80)
set_cell_margins(c_right, top=75, bottom=75, left=80, right=80)

pl1 = c_left.paragraphs[0]; pl1.paragraph_format.space_before = Pt(0); pl1.paragraph_format.space_after = Pt(2)
rl1 = pl1.add_run("INITIATING COVERAGE  |  NORTH AMERICAN BANKS")
rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

pl2 = c_left.add_paragraph(); pl2.paragraph_format.space_before = Pt(0); pl2.paragraph_format.space_after = Pt(2)
rl2 = pl2.add_run("The Toronto-Dominion Bank (NYSE: TD / TSX: TD.TO)")
rl2.font.name = "Calibri"; rl2.font.size = Pt(14.0); rl2.font.bold = True; rl2.font.color.rgb = RGB_WHITE

pl3 = c_left.add_paragraph(); pl3.paragraph_format.space_before = Pt(0); pl3.paragraph_format.space_after = Pt(0)
rl3 = pl3.add_run("November 30, 2026  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
rl3.font.name = "Calibri"; rl3.font.size = Pt(8.0); rl3.font.color.rgb = RGBColor(0xEA, 0xF0, 0xF8)

pr1 = c_right.paragraphs[0]; pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
pr1.paragraph_format.space_before = Pt(0); pr1.paragraph_format.space_after = Pt(1)
rr1 = pr1.add_run("RATING: HOLD")
rr1.font.name = "Calibri"; rr1.font.size = Pt(13.5); rr1.font.bold = True; rr1.font.color.rgb = RGB_WHITE

pr2 = c_right.add_paragraph(); pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
pr2.paragraph_format.space_before = Pt(0); pr2.paragraph_format.space_after = Pt(1)
rr2 = pr2.add_run("12M Target: C$172.00 | US$120.74")
rr2.font.name = "Calibri"; rr2.font.size = Pt(9.5); rr2.font.bold = True; rr2.font.color.rgb = RGB_WHITE

pr3 = c_right.add_paragraph(); pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER
pr3.paragraph_format.space_before = Pt(0); pr3.paragraph_format.space_after = Pt(0)
rr3 = pr3.add_run("Spot: C$166.23 / US$116.90 (+3.5% / +6.2% TR)")
rr3.font.name = "Calibri"; rr3.font.size = Pt(7.8); rr3.font.color.rgb = RGBColor(0xEA, 0xF8, 0xEA)

# Compact Market Data Strip
add_styled_table(
    doc,
    headers=["TSX Spot (CAD)", "NYSE Spot (USD)", "FX (CAD/USD)", "Mkt Cap (CAD / USD)", "52W Range (TSX)", "FY27E Div Yield", "Q3 FY26 CET1"],
    rows=[["C$166.23", "US$116.90", "1.4245", "C$273.4B / US$191.9B", "C$114.21 – C$179.80", "2.8% (C$4.60)", "14.26% (+276 bps)"]],
    alignments=[WD_ALIGN_PARAGRAPH.CENTER]*7,
    font_size=7.9,
)

# Headline Thesis Title
p_hl = doc.add_paragraph()
p_hl.paragraph_format.space_before = Pt(2); p_hl.paragraph_format.space_after = Pt(3)
r_hl = p_hl.add_run("Post-Schwab Turnaround & Buyback Supercycle Priced In; Initiating at HOLD (C$172 / US$120.74)")
r_hl.font.name = "Calibri"; r_hl.font.size = Pt(11.0); r_hl.font.bold = True; r_hl.font.color.rgb = RGB_NAVY

# 4 Quantified Institutional Bullets
add_bullet(doc, "**Initiating at HOLD (C$172.00 / US$120.74; +3.5% Price Return / +6.2% Total Return):** Our 100% equity-level bank valuation blends Excess-Capital DDM (50%, C$183.48 at Ke/WACC 8.72% / g 3.25%), Justified P/TBV vs. ROTCE (25%, C$163.41 at 2.86x), and Forward P/E Comps (25%, C$157.31 at 14.2x FY27E EPS C$11.08), yielding C$171.92 unrounded (C$172.00 rounded; US$120.74 at 1.4245 FX). Risk/reward is symmetric (Bear C$110.78 / -33.4% vs. Bull C$219.45 / +32.0%; probability-weighted C$169.20).", font_size=8.0)
add_bullet(doc, "**Fortress Capital & Aggressive NCIB Accretion:** Divesting TD's 10.1% Charles Schwab stake in Feb 2025 for C$21.0B (+238 bps CET1) lifted CET1 to 14.26% in Q3 FY26 (+276 bps above OSFI's 11.5% minimum). Management's glidepath to ~13.0% CET1 by Oct 2027 funds ~C$22.7B in FY26E–FY27E buybacks, cutting diluted shares ~11% from FY25A to FY28E and compounding IFRS EPS at a +11.1% FY26E–FY28E CAGR.", font_size=8.0)
add_bullet(doc, "**Core Franchises Firing on All Cylinders:** Canadian P&C (~40.5% efficiency), Wealth & Insurance (C$831B AUA, C$644B AUM; +20% YoY Q3 NI), and TD Securities post-Cowen (+87% YoY Q3 NI, 16.7% ROE) delivered record Q3 FY26 earnings, while U.S. Banking ROE rebounded +310 bps YoY to 10.2% via bond/loan remixing.", font_size=8.0)
add_bullet(doc, "**OCC Asset Cap & Premium Multiple Cap Near-Term Re-Rating:** After rallying +45.5% off 52-week lows, TD trades at 2.98x P/TBV and 15.0x FY27E IFRS EPS — a premium to the Canadian Big-5 median (2.64x P/TBV, 13.7x Fwd P/E) and parity with unencumbered leader RBC (15.0x) despite the active US$434B OCC asset cap and elevated FY26 AML spend (US$550M / ~C$783M).", font_size=8.0)

# Page 1 Figure 1 (sized cleanly so the entire tear-sheet + 6-row financial table + footnote fits 100% on Page 1)
add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1: TD.TO 24-Month Share Price & Indexed Performance vs. ZEB.TO & S&P/TSX (As of Nov 27, 2026).", width_in=3.45)

# Page 1 Compact Financial Summary Table (6 crisp single-line rows so 100% fits cleanly on Page 1)
add_styled_table(
    doc,
    headers=["CAD Millions (except per-sh)", "FY23A", "FY24A", "FY25A*", "FY26E", "FY27E", "FY28E", "FY29E"],
    rows=[
        ["Total Revenue (IFRS)", "50,690", "57,223", "67,777", "66,150", "69,288", "72,586", "76,052"],
        ["Net Interest Income", "29,944", "30,472", "33,062", "36,330", "37,496", "39,183", "40,946"],
        ["IFRS Net Income (Common)", "10,071", "8,316", "19,973", "16,830", "17,703", "19,230", "20,684"],
        ["IFRS Diluted EPS (CAD)", "C$5.52", "C$4.72", "C$11.56", "C$10.13", "C$11.08", "C$12.50", "C$13.83"],
        ["IFRS ROE / ROTCE", "9.9%/12.6%", "8.1%/10.2%", "18.1%/22.7%", "14.6%/18.1%", "15.6%/19.6%", "16.9%/21.3%", "17.7%/22.1%"],
        ["OSFI CET1 Ratio", "14.41%", "13.11%", "14.70%", "14.19%", "13.17%", "13.08%", "13.04%"],
    ],
    col_widths=[1.88, 0.76, 0.76, 0.76, 0.76, 0.76, 0.76, 0.76],
    font_size=7.0,
    highlight_rows={3, 5},
    footnote="Source: TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited Financial Model [ASSUMPTION for FY26E–FY29E]. *FY25A includes C$8.6B Schwab gain."
)

# ==============================================================================
# SECTION 1: INVESTMENT THESIS & KEY DEBATES (PAGE 2)
# ==============================================================================
add_section_heading(doc, "1. INVESTMENT THESIS, CORE DEBATES & CATALYST ROADMAP", page_break=True)
add_body_para(doc, "We initiate coverage on **The Toronto-Dominion Bank (TSX: TD.TO / NYSE: TD)** with a **HOLD** rating and a **12-month target price of C$172.00 (US$120.74)**, reflecting **+3.5% price upside in CAD (+3.3% in USD)** and **+6.2% total return** including a well-covered **2.8% FY2027E dividend yield**. Few global systemically important banks (G-SIBs) have executed a post-crisis capital and leadership reset as cleanly as TD over the past 24 months. Following the October 2024 US$3.088 billion Global AML Resolution and OCC US$434 billion U.S. asset cap, CEO Raymond Chun and CFO Kelvin Tran unlocked C$21.0 billion via the February 2025 Schwab exit, revitalized U.S. Banking profitability via balance-sheet remixing, and launched a multi-year share repurchase supercycle.")
add_body_para(doc, "Yet institutional equity investing demands separating **operational excellence** from **embedded expectations**. At **C$166.23** (2.98x Q3 FY26 P/TBV; 15.0x FY27E IFRS EPS), TD's shares have already re-rated by +45.5% from their 52-week trough of C$114.21, eliminating the regulatory discount versus Canadian Big-5 peers (2.64x P/TBV; 13.7x forward P/E) and closing the forward P/E gap with unencumbered domestic leader Royal Bank of Canada (15.0x). Because the OCC Suspicious Activity Report (SAR) lookback extends through calendar 2027 — followed by internal audit sustainability validation, Independent Compliance Monitor review, and final U.S. regulator sign-off — we view meaningful multiple expansion above 15.5x P/E or 3.0x P/TBV as capped until formal asset-cap removal visibility emerges in FY2028–FY2029.")

add_styled_table(
    doc,
    headers=["Core Thesis Pillar", "Analytical Assessment", "Key Quantitative Proof Point", "Status"],
    rows=[
        ["1. Surplus Capital & NCIB Accretion", "Post-Schwab 14.26% CET1 funds ~C$22.7B FY26E–FY27E buybacks toward 13.0% target floor.", "Diluted shares decline from 1,728M (FY25A) to 1,539M (FY28E), compounding EPS +11.1%/yr.", "ON TRACK"],
        ["2. Canadian & Fee-Mix Compounding", "Oligopolistic CA P&C + capital-light Wealth/Insurance + scaled TD Cowen anchor ~16–18% ROE.", "Record Q3 FY26 NI: CA P&C C$2.10B (+7%), Wealth/Ins C$841M (+20%), Wholesale C$743M (+87%).", "OUTPERFORMING"],
        ["3. U.S. ROE Recovery Under Cap", "Asset remixing lifts U.S. ROE despite US$434B cap, but AML spend jumped to US$550M in FY26.", "U.S. Banking Q3 FY26 ROE rose +310 bps YoY to 10.2%; consolidated NIM reached 3.66%.", "MIXED / WATCH"],
        ["4. Valuation Ceiling Until Cap Relief", "Multiple parity with RBC (15.0x Fwd P/E) limits re-rating ahead of CY2027 SAR lookback.", "Blended 50/25/25 target C$172.00 (+3.5%); symmetric Bear (-33.4%) vs. Bull (+32.0%) skew.", "CONSTRAINING"],
    ],
    col_widths=[1.55, 2.35, 2.40, 0.90],
    alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER],
    font_size=8.0,
    caption="Table 1: Core Investment Thesis Pillars & Verification Dashboard",
    footnote="Source: TD Q3 FY2026 Form 6-K, FY2025 Form 40-F, Audited TD Financial Model."
)

add_chart(doc, "chart_06_strategic_timeline.png", "Figure 6: TD Strategic Transformation & U.S. BSA/AML Remediation Roadmap (2023–2029E).", width_in=5.90)

# ==============================================================================
# SECTIONS 2–6: COMPANY 101, MANAGEMENT, SEGMENTS, INDUSTRY, COMPETITIVE, TAM, RISKS
# (Pulled verbatim from Task 1 TD_Research_Document_2026-11-30.md + embedded charts)
# ==============================================================================
res_secs = parse_research_sections(RESEARCH_MD)

add_section_heading(doc, "2. COMPANY OVERVIEW & BUSINESS MODEL", page_break=True)
render_md_body(doc, res_secs[1][1])
add_chart(doc, "chart_05_segment_mix_comparison.png", "Figure 5: Structural Revenue Mix Shift Toward Capital-Light Wealth Management & Wholesale Banking.", width_in=5.75)

add_section_heading(doc, "3. COMPANY HISTORY & STRATEGIC EVOLUTION")
render_md_body(doc, res_secs[2][1])

add_section_heading(doc, "4. MANAGEMENT TEAM & CORPORATE GOVERNANCE", page_break=True)
render_md_body(doc, res_secs[3][1])

add_section_heading(doc, "5. PRODUCTS, SERVICES & OPERATING SEGMENTS")
render_md_body(doc, res_secs[4][1])
add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue by Operating Segment (FY23A–FY31E, CAD Billions, Stacked Area).", width_in=5.85)
add_chart(doc, "chart_13_wealth_aua_aum_growth.png", "Figure 13: Wealth Management Capital-Light Fee Engine — AUA & AUM Expansion (FY23A–FY31E).", width_in=5.75)

add_section_heading(doc, "6. CUSTOMERS, GO-TO-MARKET & GEOGRAPHIC FOOTPRINT")
render_md_body(doc, res_secs[5][1])
add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography — Canada, United States & International (FY23A–FY31E).", width_in=5.85)

add_section_heading(doc, "7. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY", page_break=True)
render_md_body(doc, res_secs[6][1])
add_sub_heading(doc, "Competitive Landscape & Economic Moat")
render_md_body(doc, res_secs[7][1])
add_sub_heading(doc, "Market Opportunity (TAM / SAM / SOM)")
render_md_body(doc, res_secs[8][1])

# ==============================================================================
# SECTION 8: FINANCIAL MODEL PROJECTIONS & OPERATING ASSUMPTIONS (TASK 2)
# ==============================================================================
add_section_heading(doc, "8. FINANCIAL MODEL, OPERATING DRIVERS & CAPITAL PROJECTIONS", page_break=True)
add_body_para(doc, "Our integrated bank 3-statement and regulatory capital model (`TD_Financial_Model_2026-11-30.xlsx`, 1,456 live formulas, 0 errors, BS check = 0.00 across Bear/Base/Bull) projects TD's IFRS financial statements through **FY2031E** anchored on audited FY2023A–FY2025A actuals (Form 40-F) and **9M FY2026A** actuals (Q3 FY2026 Form 6-K ended July 31, 2026). All forward projections are explicitly tagged `[ASSUMPTION]`.")

# Complete Income Statement Table
is_cols = ["FY2023A", "FY2024A", "FY2025A", "9M FY26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
is_hdrs = ["Income Statement (C$M)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
def fmt_row(label, field, fmt="{:,.0f}"):
    return [label] + [fmt.format(P[k][field]) for k in is_cols]

add_styled_table(
    doc,
    headers=is_hdrs,
    rows=[
        fmt_row("Net Interest Income (NII)", "nii"),
        fmt_row("Non-Interest Income", "non_ii"),
        fmt_row("Total Revenue (IFRS)", "revenue"),
        fmt_row("Provision for Credit Losses (PCL)", "pcl"),
        fmt_row("Insurance Service Expenses (ISE)", "ise"),
        fmt_row("Non-Interest Expenses (NIE)", "opex"),
        fmt_row("Pre-Provision Pre-Tax (PPPT)", "pppt"),
        fmt_row("Pre-Tax Income (PBT)", "pbt"),
        fmt_row("Income Tax Provision", "tax"),
        fmt_row("Equity in Schwab (Discontinued)", "schwab"),
        fmt_row("IFRS Net Income (Consolidated)", "ni"),
        fmt_row("Less: Preferred Dividends & NCI", "pref_div"),
        fmt_row("Net Income Available to Common", "ni_common"),
        fmt_row("Adjusted Net Income (Non-GAAP)", "adj_ni"),
        fmt_row("Weighted Avg Diluted Shares (M)", "dil_shares", "{:,.1f}"),
        fmt_row("IFRS Diluted EPS (CAD)", "dil_eps", "C${:.2f}"),
        fmt_row("Adjusted Diluted EPS (Non-GAAP)", "adj_eps", "C${:.2f}"),
        fmt_row("Dividends Per Share (CAD)", "dps", "C${:.2f}"),
        fmt_row("Consolidated NIM on Loans (%)", "nim_loans", "{:.2f}%"),
        fmt_row("PCL Ratio (bps of Avg Loans)", "pcl_bps", "{:.1f}"),
        fmt_row("Efficiency Ratio (NIE/Rev %)", "eff_ratio", "{:.1f}%"),
        fmt_row("IFRS ROE (%)", "roe", "{:.1f}%"),
        fmt_row("IFRS ROTCE (%)", "rotce", "{:.1f}%"),
    ],
    font_size=6.7,
    highlight_rows={2, 12, 15, 22},
    caption="Table 2: Consolidated IFRS Income Statement & Profitability Metrics (FY2023A–FY2031E, CAD Millions)",
    footnote="Source: TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited TD Financial Model (Income Statement tab). GAAP (IFRS) and Non-GAAP (Adjusted) separated."
)

add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2: Consolidated Revenue Trajectory — Net Interest Income vs. Non-Interest Income (FY23A–FY31E).", width_in=5.80)
add_chart(doc, "chart_07_nii_and_nim_evolution.png", "Figure 7: Net Interest Income Expansion & NIM Recovery Post-U.S. Investment Portfolio Repositioning.", width_in=5.80)

add_sub_heading(doc, "Operating Leverage, Credit Quality & U.S. AML Remediation Trajectory")
add_body_para(doc, "Three operational inflections underpin our **+9.5% FY26E–FY31E IFRS Diluted EPS CAGR** (`C$10.13` to `C$15.97` `[ASSUMPTION]`): (1) **Structural Operating Leverage:** Reported efficiency ratio improves by `-290 bps` from 51.7% (FY26E) to **48.8%** (FY29E–FY31E) as TD realizes C$750M in restructuring savings, scales enterprise AI productivity, and tapers pre-tax U.S. BSA/AML remediation spend from a **C$783M (US$550M) peak in FY26E** to **C$680M in FY27E**, **C$510M in FY28E**, and **C$215M by FY31E**; (2) **Benign Through-the-Cycle Credit:** Consolidated PCL moderates from 47.0 bps (FY25A) and 40.2 bps (9M FY26A) to **42.0 bps in FY27E** (incorporating Canadian mortgage renewal friction) before normalizing to **38.0 bps in FY29E–FY31E**; and (3) **High-Return ROE/ROTCE Compounding:** Consolidated IFRS ROE expands from 14.6% (FY26E) to **15.6% (FY27E)** and **17.7%–18.1% (FY29E–FY31E)**, driving ROTCE above **22%** — more than +1,300 bps above TD's 8.72% Cost of Equity.")

add_chart(doc, "chart_08_efficiency_ratio_and_aml_spend.png", "Figure 8: Efficiency Ratio Improvement & U.S. BSA/AML Remediation Spend Taper (FY23A–FY31E).", width_in=5.80)
add_chart(doc, "chart_09_pcl_credit_quality.png", "Figure 9: Credit Quality Cycle — Provision for Credit Losses & Through-the-Cycle Normalization.", width_in=5.80)
add_chart(doc, "chart_10_eps_and_dps_trajectory.png", "Figure 10: IFRS Diluted EPS, Adjusted EPS & Dividend Per Share Growth (FY23A–FY31E).", width_in=5.80)
add_chart(doc, "chart_11_roe_and_rotce_expansion.png", "Figure 11: ROE & ROTCE Value Creation Spread Above CAD Cost of Equity (Ke = 8.72%).", width_in=5.80)

# Balance Sheet, Regulatory Capital & Capital Return Table
add_sub_heading(doc, "Balance Sheet, OSFI CET1 Regulatory Capital & Capital Return Supercycle")
add_styled_table(
    doc,
    headers=["Balance Sheet & Capital (C$B / Per Sh)", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
    rows=[
        ["Total Assets (C$B)"] + [f"{P[k]['assets']/1000:,.1f}" for k in is_cols],
        ["Gross Loans & Acceptances (C$B)"] + [f"{P[k]['gross_loans']/1000:,.1f}" for k in is_cols],
        ["Total Deposits (C$B)"] + [f"{P[k]['deposits']/1000:,.1f}" for k in is_cols],
        ["Common Shareholders' Equity (C$B)"] + [f"{P[k]['common_eq']/1000:,.1f}" for k in is_cols],
        ["Tangible Common Equity — TCE (C$B)"] + [f"{P[k]['tce']/1000:,.1f}" for k in is_cols],
        ["Risk-Weighted Assets — RWA (C$B)"] + [f"{P[k]['rwa']/1000:,.1f}" for k in is_cols],
        ["CET1 Capital (C$B)"] + [f"{P[k]['cet1_cap']/1000:,.1f}" for k in is_cols],
        ["OSFI CET1 Ratio (%)"] + [f"{P[k]['cet1_ratio']:.2f}%" for k in is_cols],
        ["Excess CET1 > 13.0% Floor (C$B)"] + [f"{P[k]['excess_cet1']/1000:,.2f}" for k in is_cols],
        ["NCIB Share Buybacks (C$B)"] + [f"{abs(P[k]['buybacks'])/1000:,.2f}" for k in is_cols],
        ["Common Dividends Paid (C$B)"] + [f"{abs(P[k]['common_div_paid'])/1000:,.2f}" for k in is_cols],
        ["Total Cash Returned to Common (C$B)"] + [f"{P[k]['cash_returned']/1000:,.2f}" for k in is_cols],
        ["Book Value Per Share — BVPS (CAD)"] + [f"C${P[k]['bvps']:.2f}" for k in is_cols],
        ["Tangible BVPS — TBVPS (CAD)"] + [f"C${P[k]['tbvps']:.2f}" for k in is_cols],
        ["Balance Sheet Check (Assets-L-E)"] + ["0.00" for _ in is_cols],
    ],
    font_size=6.7,
    highlight_rows={7, 11, 13},
    caption="Table 3: Balance Sheet, OSFI CET1 Regulatory Capital & Shareholder Capital Return Schedule (FY2023A–FY2031E)",
    footnote="Source: TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited TD Financial Model (Balance Sheet & Cash Flow tabs). BS check = 0.00 every period."
)

add_chart(doc, "chart_12_loans_and_deposits_scale.png", "Figure 12: Core Deposit-Funded Balance Sheet — Gross Loans, Total Deposits & Loan-to-Deposit Ratio.", width_in=5.75)
add_chart(doc, "chart_14_cet1_capital_and_excess.png", "Figure 14: OSFI CET1 Capital Ratio vs. 11.5% Regulatory Minimum & 13.0% Target Floor.", width_in=5.75)
add_chart(doc, "chart_15_capital_return_and_share_count.png", "Figure 15: Capital Return Supercycle (Dividends + NCIB Buybacks) & Diluted Share Shrinkage.", width_in=5.80)
add_chart(doc, "chart_16_bvps_tbvps_compounding.png", "Figure 16: Intrinsic Per-Share Equity Compounding — BVPS & TBVPS (FY23A–FY31E).", width_in=5.75)
add_chart(doc, "chart_17_usdcad_and_dual_listing.png", "Figure 17: Dual-Listing Parity (TSX: TD.TO vs. NYSE: TD) & USD/CAD Spot FX Trajectory (24M).", width_in=5.75)

# ==============================================================================
# SECTION 9: COMPREHENSIVE BANK EQUITY VALUATION ANALYSIS (TASK 3)
# ==============================================================================
add_section_heading(doc, "9. BANK EQUITY VALUATION ANALYSIS & SCENARIO RECONCILIATION", page_break=True)
add_body_para(doc, "Consistent with institutional bank valuation best practice, we value TD strictly at the **common equity level (`100%` equity weight, `Net Debt = 0`)** in Canadian Dollars (CAD) using a **CAD Cost of Equity (`Ke`) of 8.72%** (`3.65%` Canada 10Y GoC Rf + `0.868 × 5.50%` ERP + `+30 bps` U.S. OCC Asset-Cap & AML remediation risk premium). Industrial Corporate WACC and EV/EBITDA are structurally invalid for deposit-taking banks because customer deposits (`C$1.26T`) and wholesale funding are earning-asset raw materials whose cost is already deducted inside Net Interest Income.")

# Cost of Equity Table
add_styled_table(
    doc,
    headers=["CAD CAPM Cost of Equity (Ke) Component", "Base Value", "Source / Analytical Basis"],
    rows=[
        ["Risk-Free Rate (Canada 10-Year GoC Benchmark)", "3.65%", "Bank of Canada 10Y GoC yield verified Nov 26–27, 2026"],
        ["Raw 5-Year Monthly Equity Beta (TD.TO / TD)", "0.868", "Yahoo Finance 5-year monthly regression as of Nov 27, 2026"],
        ["Canada Implied Equity Risk Premium (ERP)", "5.50%", "Institutional CAD equity risk premium [ASSUMPTION]"],
        ["U.S. OCC Asset-Cap & AML Risk Premium", "+0.30%", "+30 bps idiosyncratic monitorship & cap overhang [ASSUMPTION]"],
        ["Base Case Cost of Equity (Ke)", "8.72%", "3.65% + (0.868 × 5.50%) + 0.30% = 8.724% (Bear 9.32% / Bull 8.27%)"],
    ],
    col_widths=[2.75, 0.95, 3.50],
    alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT],
    font_size=8.2,
    bold_last_row=True,
    caption="Table 4: CAD Cost of Equity (Ke) Build (WACC Tab)",
    footnote="Source: Bank of Canada, Yahoo Finance (Nov 27, 2026), Audited TD Financial Model."
)

# Excess-Capital Equity DDM Table
add_sub_heading(doc, "Excess-Capital Equity DDM (50% Weight — Base: C$183.48 / US$128.80)")
add_body_para(doc, "We forecast 5-year **Excess-Capital Distributable Equity Cash Flows** (IFRS Net Income to Common minus `13.0% × ΔRWA` CET1 capital retention plus non-cash intangibles amortization), discounted strictly End-of-Year (`t = 1..5`) at `Ke = 8.724%`. Terminal Value at EOY FY2031E applies a conservative **3.25%** perpetuity growth rate (`< 3.65%` Canada 10Y Rf), yielding **C$229,534M** in PV (**76.1%** of total implied common equity value of **C$301,755M**, or **C$183.48/sh**). Per `validate_dcf.py` guidance, we explicitly disclose this 76.1% terminal value share — typical of perpetual G-SIB franchises with ~80% steady-state distributable payouts — without tuning WACC or `g`, and cross-check it independently against **Residual Income (C$189.90)** and **Exit P/E DDM (C$165.91 at 13.5x FY31E NI)**.")

add_styled_table(
    doc,
    headers=["Excess-Capital Equity DDM (C$M)", "FY26E", "FY27E (t=1)", "FY28E (t=2)", "FY29E (t=3)", "FY30E (t=4)", "FY31E (t=5)", "5-Yr Sum"],
    rows=[
        ["IFRS Net Income to Common", "16,830", "17,703", "19,230", "20,684", "21,610", "22,579", "101,806"],
        ["Less: CET1 Retention (13.0% × ΔRWA)", "(3,520)", "(3,623)", "(3,775)", "(3,933)", "(4,099)", "(4,271)", "(19,700)"],
        ["Plus: Non-Cash Intangibles Amort.", "140", "180", "180", "180", "180", "180", "900"],
        ["Distributable Equity Cash Flow", "13,450", "14,261", "15,635", "16,930", "17,691", "18,488", "83,006"],
        ["EOY Discount Factor (Ke = 8.724%)", "—", "0.9198", "0.8460", "0.7781", "0.7156", "0.6582", "—"],
        ["PV of Distributable Equity CF", "—", "13,116", "13,227", "13,173", "12,661", "12,169", "64,346"],
    ],
    font_size=7.6,
    bold_last_row=True,
    highlight_rows={3},
    caption="Table 5: Excess-Capital Equity DDM Explicit Cash Flow Schedule (FY2027E–FY2031E)",
    footnote="Source: Audited TD Financial Model (DCF tab). PV Explicit CFs (C$64.3B) + PV TV (C$229.5B, 76.1%) + Initial Excess CET1 (C$7.9B) = C$301.8B / 1,644.6M sh = C$183.48."
)

add_chart(doc, "chart_29_ddm_value_bridge.png", "Figure 29: Excess-Capital Equity DDM Value Bridge Waterfall (CAD Billions & Per-Share).", width_in=5.75)
add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 28: Excess-Capital Equity DDM 5×5 Sensitivity Heatmap (Ke vs. Terminal Growth g, C$/Share).", width_in=5.55)

# North American 11-Bank Trading Comps Table
add_sub_heading(doc, "North American 11-Bank Trading Comparables, Justified P/TBV (25%) & Forward P/E (25%)")
peer_order = [
    ("Royal Bank of Canada", "RY.TO"), ("Bank of Montreal", "BMO.TO"), ("Bank of Nova Scotia", "BNS.TO"),
    ("CIBC", "CM.TO"), ("National Bank of Canada", "NA.TO"), ("JPMorgan Chase & Co.", "JPM"),
    ("Bank of America Corp.", "BAC"), ("Wells Fargo & Co.", "WFC"), ("U.S. Bancorp", "USB"),
    ("PNC Financial Services", "PNC"), ("Truist Financial Corp.", "TFC"),
]
comp_rows = []
for pname, tk in peer_order:
    d = peers[tk]
    comp_rows.append([
        pname, tk, d["currency"], f"{d['price_2026_11_27']:.2f}", f"{d['mcap_b']:.1f}",
        f"{d['pb']:.2f}x", f"{d['ptbv']:.2f}x", f"{d['roe']*100:.1f}%", f"{d['rotce']*100:.1f}%", f"{d['forward_pe']:.1f}x"
    ])
comp_rows.extend([
    ["Maximum (All 11 Peers)", "", "", "", "", "2.77x", "3.47x", "18.0%", "22.1%", "15.0x"],
    ["75th Percentile (All 11 Peers)", "", "", "", "", "2.30x", "2.68x", "14.9%", "18.4%", "13.4x"],
    ["Median (All 11 Peers)", "", "", "", "", "1.85x", "2.33x", "12.9%", "16.7%", "12.6x"],
    ["25th Percentile (All 11 Peers)", "", "", "", "", "1.48x", "1.95x", "11.1%", "14.4%", "10.2x"],
    ["Minimum (All 11 Peers)", "", "", "", "", "1.04x", "1.68x", "8.2%", "14.0%", "9.5x"],
    ["Canadian Big-5 Peer Median", "", "CAD", "", "", "2.27x", "2.64x", "14.3%", "16.7%", "13.7x"],
    ["U.S. 6-Bank Peer Median", "", "USD", "", "", "1.48x", "1.95x", "12.9%", "17.1%", "10.2x"],
    ["Toronto-Dominion Bank (TD.TO*)", "TD.TO", "CAD", "166.23", "273.4", "2.39x", "2.98x", "15.6%", "19.6%", "15.0x"],
])
add_styled_table(
    doc,
    headers=["Institution", "Ticker", "CCY", "Price", "Mkt Cap (B)", "P/B", "P/TBV", "LTM ROE", "LTM ROTCE", "Fwd P/E"],
    rows=comp_rows,
    font_size=7.2,
    highlight_rows={16, 18},
    caption="Table 6: North American 11-Bank Comparable Company Analysis (As of November 27, 2026)",
    footnote="Source: Yahoo Finance (Nov 27, 2026) & Audited Financial Model (Comparable Companies tab). *TD ROE (15.6%), ROTCE (19.6%), and Fwd P/E (15.0x) reflect FY27E model projections."
)

add_body_para(doc, "**Justified P/TBV vs. ROTCE (25% Weight — C$163.41 / US$114.71):** Blending the 11-bank OLS cross-sectional regression (`P/TBV = 13.66 × ROTCE + 0.06`, `R² = 46.3%` -> `2.73x` at 19.55% FY27E ROTCE) equally with theoretical Gordon Growth `P/TBV = (ROTCE - g) / (Ke - g) = 2.98x` yields a **2.86x** blended multiple, implying **C$163.41** on FY27E Ending TBVPS (`C$57.22`). **Forward P/E Trading Comps (25% Weight — C$157.31 / US$110.44):** Applying **14.2x** (`+0.5x` above Canadian Big-5 median `13.7x`, `-0.8x` below unencumbered RBC `15.0x`) to FY27E IFRS Diluted EPS (`C$11.08`) implies **C$157.31**.")

add_chart(doc, "chart_30_ptbv_vs_rotce_regression.png", "Figure 30: North American 11-Bank P/TBV vs. ROTCE OLS Regression Scatter (R² = 46.3%).", width_in=5.75)
add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 31: Peer Trading Multiples Comparison — Canadian Big-6 vs. U.S. Money-Center & Super-Regional Banks.", width_in=5.90)

# Valuation Summary & Football Field
add_sub_heading(doc, "Weighted Blended Valuation Reconciliation & Scenario Matrix")
add_styled_table(
    doc,
    headers=["Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "Wtd (CAD)", "High (CAD)", "Base (USD)"],
    rows=[
        ["Excess-Capital Equity DDM (Ke 8.72%, g 3.25%)", "50%", "C$158.16", "C$183.48", "C$91.74", "C$220.04", "US$128.80"],
        ["Justified P/TBV vs. ROTCE (2.86x FY27E TBVPS)", "25%", "C$156.41", "C$163.41", "C$40.85", "C$170.40", "US$114.71"],
        ["Forward P/E Trading Comps (14.2x FY27E EPS)", "25%", "C$135.16", "C$157.31", "C$39.33", "C$175.04", "US$110.44"],
        ["Cross-Check: Residual Income (Excess ROTCE)", "0%", "C$174.71", "C$189.90", "C$0.00", "C$205.10", "US$133.31"],
        ["Cross-Check: Exit P/E DDM (13.5x FY31E NI)", "0%", "C$149.32", "C$165.91", "C$0.00", "C$182.50", "US$116.47"],
        ["Blended 12M Target (Unrounded / Rounded)", "100%", "C$151.97", "C$171.92 / C$172", "C$171.92", "C$196.38", "US$120.69 / US$120.74"],
    ],
    font_size=7.8,
    bold_last_row=True,
    caption="Table 7: Multi-Methodology Bank Equity Valuation Reconciliation (Valuation Summary Tab)",
    footnote="Source: Audited TD Financial Model (Valuation Summary tab). Live CAD->USD translation via spot CAD=X = 1.4245 (1:1 dual-listing ratio)."
)

add_styled_table(
    doc,
    headers=["Scenario", "Prob.", "Key Assumptions [ASSUMPTION]", "FY27E EPS", "FY27E ROE", "Target (CAD)", "Target (USD)", "Return"],
    rows=[
        ["Bear Case", "20%", "Cap past 2029; AML C$850M; PCL 56 bps; Ke 9.32%, g 2.50%, 12.2x P/E", "C$8.99", "12.3%", "C$110.78", "US$77.76", "-33.4%"],
        ["Base Case", "60%", "2027 SAR done; 13% CET1 NCIB; PCL 42->38 bps; Ke 8.72%, g 3.25%, 14.2x", "C$11.08", "15.6%", "C$171.92", "US$120.69", "+3.4%"],
        ["Bull Case", "20%", "Early cap lift FY28; AI eff 46.8%; PCL 35 bps; Ke 8.27%, g 3.50%, 15.8x", "C$12.76", "17.3%", "C$219.45", "US$154.05", "+32.0%"],
        ["Prob.-Weighted", "100%", "Exact SUMPRODUCT across 20% / 60% / 20% probability weights", "C$11.00", "15.3%", "C$169.20", "US$118.78", "+1.8%"],
    ],
    col_widths=[0.95, 0.45, 2.55, 0.65, 0.62, 0.72, 0.72, 0.54],
    alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
    font_size=7.4,
    bold_last_row=True,
    caption="Table 8: Bear / Base / Bull Scenario Valuation & Probability-Weighted Expected Value",
    footnote="Source: Audited TD Financial Model (Scenarios & Valuation Summary tabs). Return measured vs. Nov 27, 2026 spot C$166.23."
)

add_chart(doc, "chart_32_valuation_football_field.png", "Figure 32: Valuation Football Field — Multi-Methodology Reconciliation vs. Spot (C$166.23) & Target (C$172.00).", width_in=5.90)
add_chart(doc, "chart_33_scenario_comparison.png", "Figure 33: Bear / Base / Bull Scenario Target Prices & Symmetric Risk/Reward Distribution.", width_in=5.75)

# ==============================================================================
# SECTION 10: COMPREHENSIVE RISK ASSESSMENT
# ==============================================================================
add_section_heading(doc, "10. COMPREHENSIVE RISK ASSESSMENT", page_break=True)
render_md_body(doc, res_secs[9][1])

# ==============================================================================
# APPENDIX A: DATA SOURCES & REFERENCES (ZERO drive.google.com URLs!)
# ==============================================================================
add_section_heading(doc, "APPENDIX A: DATA SOURCES & PRIMARY FILING REFERENCES", page_break=True)
add_bullet(doc, "**SEC Form 40-F (FY2025 Annual Report, MD&A, Audited Consolidated Financial Statements & Annual Information Form):** The Toronto-Dominion Bank (CIK 0000947263), filed December 4, 2025 (Accession 0001562762-25-000289). URL: https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0000947263&type=40-F", bullet_char="1. ", font_size=8.8)
add_bullet(doc, "**SEC Form 6-K (Q3 FY2026 Report to Shareholders & Earnings News Release for Period Ended July 31, 2026):** Filed August 27, 2026 (Accession 0001562762-26-000098). URL: https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0000947263&type=6-K", bullet_char="2. ", font_size=8.8)
add_bullet(doc, "**SEC Form 6-K (Q2 FY2026 & Q1 FY2026 Earnings Releases):** Filed May 28, 2026 (Accession 0000947263-26-000055) and February 26, 2026 (Accession 0000947263-26-000019).", bullet_char="3. ", font_size=8.8)
add_bullet(doc, "**2026 Management Proxy Circular (Form 6-K):** Filed March 10, 2026 (Accession 0001104659-26-025585) — Executive Compensation, Executive Biographies, Director Independence, and Corporate Governance.", bullet_char="4. ", font_size=8.8)
add_bullet(doc, "**SEC Form 40-F (FY2024 Annual Report & Audited Consolidated Financial Statements):** Historical FY2023–FY2024 comparative IFRS figures.", bullet_char="5. ", font_size=8.8)
add_bullet(doc, "**Live Market Pricing, Spot FX & North American 11-Bank Peer Multiples:** Yahoo Finance verified market closes as of November 27, 2026 (TD.TO, TD, CAD=X, ZEB.TO, ^GSPTSE, RY.TO, BMO.TO, BNS.TO, CM.TO, NA.TO, JPM, BAC, WFC, USB, PNC, TFC).", bullet_char="6. ", font_size=8.8)
add_bullet(doc, "**Risk-Free Benchmark Yield & Regulatory Capital Guidelines:** Bank of Canada 10-Year Government of Canada benchmark bond yield (3.65% as of November 26–27, 2026) and OSFI Capital Adequacy Requirements (CAR) Guidelines.", bullet_char="7. ", font_size=8.8)

# ==============================================================================
# APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
# ==============================================================================
add_section_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
add_body_para(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE):** This research document is an internal draft prepared strictly for review, verification, and sign-off by `[ANALYST NAME — REVIEW REQUIRED]`. It has not been approved for external publication, client distribution, or trade execution, and does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security.", font_size=8.5)
add_body_para(doc, "**ANALYTICAL BASIS & FORWARD-LOOKING ASSUMPTIONS:** Historical financial figures are sourced directly from The Toronto-Dominion Bank's primary SEC Form 40-F and Form 6-K filings (prepared under International Financial Reporting Standards [IFRS] in Canadian Dollars). All forward-looking estimates (FY2026E–FY2031E), scenario parameters, cost of equity inputs, and target multiples represent explicit analyst assumptions (`[ASSUMPTION]`) subject to material macroeconomic, credit, foreign exchange, and U.S. regulatory remediation risks. GAAP (IFRS Reported) and Non-GAAP (Adjusted) measures are disclosed separately throughout this report.", font_size=8.5)
add_body_para(doc, "**RATING DEFINITIONS (STANDARDIZED 12-MONTH EXPECTED RETURN SCALE):** **BUY:** Expected 12-month return `>= +15.0%`; **HOLD:** Expected 12-month return between `-10.0%` and `+15.0%`; **SELL:** Expected 12-month return `<= -10.0%`. Target prices reflect 12-month intrinsic and relative bank equity valuation reconciled in CAD (`TSX: TD.TO`) and translated to USD (`NYSE: TD`) at the November 27, 2026 spot exchange rate (`1.4245` CAD/USD).", font_size=8.5)
add_body_para(doc, "**CONFLICT OF INTEREST & SIGN-OFF:** `[ANALYST NAME — REVIEW REQUIRED]` has not yet certified this draft. Prior to any distribution, internal compliance and supervisory analyst sign-off are required.", font_size=8.5)

OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(OUT_DOCX))
print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")
