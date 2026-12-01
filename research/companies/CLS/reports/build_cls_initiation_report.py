#!/usr/bin/env python3
"""
Celestica Inc. (NYSE: CLS) — Institutional Initiating Coverage Report Assembler (Task 5)
Programmatically generates research/companies/CLS/reports/CLS_Initiation_Report_2026-11-30.docx
combining Task 1 prose, Task 2/3 live-recalculated Excel tables, Task 4 300-DPI charts (all 23),
clickable SEC EDGAR hyperlinks, native Word TOC & page numbering, and mandatory Disclosures.
"""

import json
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

BASE_DIR = Path("research/companies/CLS")
MODEL_PATH = BASE_DIR / "models/CLS_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports/CLS_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports/CLS_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
SNAPSHOT_JSON = BASE_DIR / "data/model_snapshot.json"
OUT_DOCX = BASE_DIR / "reports/CLS_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
HDR_HEX = "D9E1F2"
MED_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"
GREEN_HEX = "1E6B38"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x38)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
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


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, `code`, and [text](url) cleanly so ZERO raw markdown tokens appear."""
    # First replace markdown links [label](url) with plain label (full clickable URLs are in Appendix B)
    text = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1', text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r'(\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color


def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    h.paragraph_format.keep_with_next = True
    if level == 1:
        h.paragraph_format.space_before = Pt(12); h.paragraph_format.space_after = Pt(5)
        for r in h.runs:
            r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    elif level == 2:
        h.paragraph_format.space_before = Pt(9); h.paragraph_format.space_after = Pt(4)
        for r in h.runs:
            r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    else:
        h.paragraph_format.space_before = Pt(7); h.paragraph_format.space_after = Pt(3)
        for r in h.runs:
            r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return h


def add_body_p(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text, bullet_char="• ", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(size); rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, font_size=8.0, highlight_rows=None, right_align_from=1, caption=None, source=None):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6); cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt).replace("**", "").replace("*", "").replace("`", ""))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    for i, rvals in enumerate(rows):
        row = tbl.rows[1 + i]
        prevent_row_split(row)
        is_hl = i in highlight_rows
        bg = MED_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rvals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            s = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(s)
            r.bold = is_hl or (j == 0 and (s.startswith("Total") or s.startswith("Blended") or s.startswith("Official") or s.startswith("Celestica")))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.color.rgb = MUTED_RGB
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.85):
    p_path = CHARTS_DIR / fname
    if not p_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {p_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6); cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0); ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(p_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.color.rgb = MUTED_RGB


def parse_markdown_section_to_docx(doc, md_text: str, chart_hooks: dict = None):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Skip markdown tables into native styled Word tables
        if line.strip().startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                data_rows = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(headers):
                        data_rows.append(cells)
                if data_rows:
                    hl = {idx for idx, r in enumerate(data_rows) if any(k in r[0] for k in ("Total", "Combined", "Blended", "Official", "Probability-Weighted", "Median", "Celestica"))}
                    add_styled_table(doc, headers, data_rows, font_size=7.6 if len(headers) >= 8 else 8.2, highlight_rows=hl)
            continue
        # Headings
        if line.startswith("## "):
            title = line[3:].strip()
            add_heading(doc, title, level=2)
            if title in chart_hooks:
                for fn, cap, src in chart_hooks[title]:
                    add_chart(doc, fn, cap, src)
            i += 1; continue
        if line.startswith("### "):
            title = line[4:].strip()
            add_heading(doc, title, level=3)
            if title in chart_hooks:
                for fn, cap, src in chart_hooks[title]:
                    add_chart(doc, fn, cap, src)
            i += 1; continue
        if line.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(5); p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(line[5:].strip().replace("**", ""))
            r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(10); r.font.color.rgb = NAVY_RGB
            i += 1; continue
        # Bullets / numbered items
        if re.match(r'^[-*]\s+', line.strip()):
            add_bullet_p(doc, re.sub(r'^[-*]\s+', '', line.strip()), bullet_char="• ")
            i += 1; continue
        m_num = re.match(r'^(\d+\.)\s+(.*)$', line.strip())
        if m_num:
            add_bullet_p(doc, m_num.group(2), bullet_char=f"{m_num.group(1)} ")
            i += 1; continue
        # Source italic paragraph
        if line.strip().startswith("*") and line.strip().endswith("*") and not line.strip().startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(5)
            cleaned = line.strip().strip("*").replace("`", "")
            add_formatted_runs(p, cleaned, base_size=8.0, base_color=MUTED_RGB)
            for rr in p.runs:
                rr.italic = True
            i += 1; continue
        # Regular paragraph
        add_body_p(doc, line.strip())
        i += 1


def fmt_m(v):
    if v is None: return "—"
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v):
    if v is None: return "—"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None: return "—"
    return f"${v:,.2f}"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(SNAPSHOT_JSON) as f:
        snap = json.load(f)

    doc = Document()
    # Configure margins (0.65" left/right -> 7.2" usable width; 0.65" top/bottom for dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CELESTICA INC. (NYSE: CLS) | INITIATING COVERAGE — DRAFT FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = MUTED_RGB

        # Running Footer with Draft Notice + Word PAGE / NUMPAGES
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Celestica Inc. (CLS)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR-SHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.color.rgb = WHITE_RGB

    # Masthead Table (Left: INITIATING COVERAGE + Company | Right: Rating Box)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    mc0.width = Inches(5.0); mc1.width = Inches(2.2)
    set_cell_shading(mc0, NAVY_HEX); set_cell_shading(mc1, MED_HEX)
    set_cell_margins(mc0, top=70, bottom=70, left=100, right=80)
    set_cell_margins(mc1, top=60, bottom=60, left=80, right=80)

    p0 = mc0.paragraphs[0]; p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE   |   EQUITY RESEARCH\n")
    r0a.bold = True; r0a.font.name = "Calibri"; r0a.font.size = Pt(8.5); r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Celestica Inc. (NYSE: CLS / TSX: CLS)\n")
    r0b.bold = True; r0b.font.name = "Calibri"; r0b.font.size = Pt(16.5); r0b.font.color.rgb = WHITE_RGB
    r0c = p0.add_run("AI Data Center Networking & Custom ASIC Rack-Scale ODM   |   November 30, 2026")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(9.0); r0c.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)

    p1 = mc1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(1)
    r1a = p1.add_run("RATING: BUY\n")
    r1a.bold = True; r1a.font.name = "Calibri"; r1a.font.size = Pt(13.5); r1a.font.color.rgb = GREEN_RGB
    r1b = p1.add_run(f"12M Target: ${snap['target_rounded']:.2f}\n")
    r1b.bold = True; r1b.font.name = "Calibri"; r1b.font.size = Pt(11.5); r1b.font.color.rgb = NAVY_RGB
    r1c = p1.add_run(f"Spot: ${snap['spot_price']:.2f}  |  Upside: +{snap['implied_return']*100:.1f}%")
    r1c.bold = True; r1c.font.name = "Calibri"; r1c.font.size = Pt(8.8); r1c.font.color.rgb = DARK_RGB

    # Key Market & Analyst Metadata Strip
    meta_rows = [[
        "Analyst: [ANALYST NAME — REVIEW REQUIRED]",
        f"Market Cap (Diluted): ${snap['market_cap']/1000:.2f}B",
        f"Enterprise Value: ${snap['current_ev']/1000:.2f}B",
        "52W Range: $169.54 – $474.03",
    ], [
        "Sector: Tech Hardware / AI Infrastructure ODM",
        f"Diluted Shares (TSM): {snap['diluted_shares']:.2f}M",
        f"Net Cash (Q3 26A): ${abs(snap['net_debt'])/1000:.2f}B",
        f"FY27E P/E: {ws_comps['N24'].value:.1f}x  |  EV/EBITDA: {ws_comps['M24'].value:.1f}x",
    ]]
    mt = doc.add_table(rows=2, cols=4)
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(mt)
    for ri, rv in enumerate(meta_rows):
        for ci, val in enumerate(rv):
            c = mt.cell(ri, ci); set_cell_shading(c, GREY_HEX); set_cell_margins(c, top=25, bottom=25, left=50, right=50)
            pp = c.paragraphs[0]; pp.paragraph_format.space_after = Pt(0)
            rr = pp.add_run(val); rr.font.name = "Calibri"; rr.font.size = Pt(7.6); rr.bold = (ci == 0)

    # Headline Hook
    hp_t = doc.add_paragraph()
    hp_t.paragraph_format.space_before = Pt(5); hp_t.paragraph_format.space_after = Pt(3)
    hr_t = hp_t.add_run("Asymmetric Dislocation in Hyperscaler AI Networking & Custom Silicon ODM; Initiating BUY with $301 Target (+36.6%)")
    hr_t.bold = True; hr_t.font.name = "Calibri"; hr_t.font.size = Pt(11.0); hr_t.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Premier AI Infrastructure ODM Trading at Trough EMS Multiples:** Following a -53.5% drawdown from its $474.03 June peak and -28.9% discount to its August 2026 $310.00 equity offering ($3.39B net proceeds), CLS trades at **6.8x Base FY27E GAAP EV/EBITDA** and **10.3x FY27E Adj. EPS ($21.30)**—a 31% EV/EBITDA discount to 10-peer median (9.8x) despite guiding +90% FY27E revenue growth to $40.0B and holding **$3.14B in net cash**.",
        "**Dual Growth Engines — 800G/1.6T Switching Dominance + Custom ASIC Racks:** Celestica holds **31% revenue / 44% port share in 800G+ switches** and **58% custom switch share** (Oct 27 Investor Day), while Compute & Storage surged **+242% YoY in Q3 2026** ($1.61B) on Google TPU, OpenAI's Broadcom-co-developed Jalapeño dual-rack system, and AMD Helios—driving our conservative Base Case revenue from $12.39B (FY25A) to **$21.00B (FY26E)** and **$37.94B (FY27E, 5% below guidance)**.",
        "**Margin Durability & Conservative Valuation Margin of Safety:** CCS margins hit **8.9%** in Q3 2026 (ATS **6.6%**, consolidated Adj. Op Margin **8.5%**, ROIC **64.7%**). Our **$301.00** target blends 50% Perpetuity DCF (**$303.09**, WACC 11.46%, g 2.50%, SBC strictly expensed, zero forward TRS gains), 30% EV/EBITDA Comps (**$305.85**), and 20% Fwd P/E Comps (**$289.44**), implying just **7.35x terminal exit EBITDA**.",
        "**Balanced Risk Framing (Bear Case $165 / -25.1%):** Extreme top-3 hyperscaler concentration (**66% of Q3 26 revenue**; Customer #1 at **35%**), **59% Thailand manufacturing share**, collapsing customer deposit coverage (**43.0% to 12.4%** of inventory), **$700.8M off-BS A/R factoring**, and **$1.5B–$2.0B FY27E CapEx** execution are explicitly stress-tested in our Bear Case ($165), yielding a favorable **1.5x Base / 2.9x Bull-to-Bear skew** (Prob.-Weighted EV **$283.40**, +28.6%).",
    ]
    for b in p1_bullets:
        bp_i = add_bullet_p(doc, b, bullet_char="■ ", size=8.1)
        bp_i.paragraph_format.space_after = Pt(2.0)
        bp_i.paragraph_format.line_spacing = 1.05

    # Embedded Figure 1 (sized to keep full Page 1 summary table on Page 1!)
    ip1 = doc.add_paragraph(); ip1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip1.paragraph_format.space_before = Pt(2); ip1.paragraph_format.space_after = Pt(2)
    ip1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.15))

    # Page 1 Summary Financial Table (FY2023A – FY2028E)
    p1_cols = [3, 4, 5, 7, 8, 9]
    p1_hdr = ["Financial Summary ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["   YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["Non-GAAP Adj. Operating Income ($M)"] + [fmt_m(ws_is.cell(40, c).value) for c in p1_cols],
        ["   Non-GAAP Adj. Operating Margin (%)"] + [fmt_pct(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT, $M)"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [fmt_m(ws_is.cell(33, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(44, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdr, p1_rows, font_size=7.4, highlight_rows={0, 6},
                     source="SEC FY24/25 10-Ks, Q3 2026 10-Q; CLS Financial Model Base Case [ASSUMPTION].")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Table of Contents", level=1)
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rt = p_toc_note.add_run("Dynamic Table of Contents (automatically populated on LibreOffice/Word render):")
    rt.italic = True; rt.font.size = Pt(8.5); rt.font.color.rgb = MUTED_RGB

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Clean visual roadmap table underneath TOC field
    toc_map = [
        ["Section 1", "Investment Thesis, Core Pillars & Risk/Reward Asymmetry", "Executive Investment Case, Scenario Payoffs & Thesis Killers"],
        ["Section 2", "Company 101: Business, History, Management & Industry", "Full Task 1 Institutional Research Profile, Moats, TAM & 12 Risks"],
        ["Section 3", "Financial Analysis, Projection Assumptions & Scenarios", "Historical 3-Statement Review, Segment/Geo Model, WC/Deposits & Bear/Base/Bull"],
        ["Section 4", "Multi-Methodology Valuation Analysis", "Gross-Cap WACC, 5Y DCF, 5x5 Sensitivities, 10-Peer Comps & Football Field"],
        ["Appendix A", "Extended 10-Year Financial Model Schedules (FY22A–FY31E)", "Full Income Statement, Cash Flow Statement & Balance Sheet Tables"],
        ["Appendix B", "Primary Data Sources & Clickable SEC EDGAR References", "All 12 SEC Filings (CIK 0001030894) & Live Market Data Feeds"],
        ["Appendix C", "Disclosures, Methodology Guardrails & Important Disclaimers", "Draft Status, Not Investment Advice, [ASSUMPTION] Policy & Sign-Off"],
    ]
    add_styled_table(doc, ["Section", "Report Chapter", "Coverage Scope"], toc_map, right_align_from=3, font_size=8.3,
                     caption="Report Structure & Navigation Guide")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK/REWARD
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "1. Investment Thesis & Risk/Reward Asymmetry", level=1)
    add_body_p(doc,
        "We initiate coverage of **Celestica Inc. (NYSE: CLS / TSX: CLS)** with a **BUY** rating and a **12-month Price Target of $301.00**, "
        "implying **+36.6% upside** from the November 30, 2026 closing price of **$220.35**. Celestica has completed one of the most compelling "
        "structural transformations in global technology hardware—shedding commoditized, low-margin contract assembly (including consciously exiting "
        "over $1 billion of Cisco legacy business in 2018–2020) to become the **#1 Original Design Manufacturer (ODM) for hyperscale 800G/1.6T "
        "white-box Ethernet switches** and a mission-critical **full-rack engineering partner for custom AI accelerators** (Google TPU, OpenAI's "
        "Broadcom-co-developed Jalapeño dual-rack inference system, and AMD's Helios platform)."
    )
    add_body_p(doc,
        "Yet as of late November 2026, public equity markets are pricing Celestica as though the AI infrastructure supercycle ends abruptly in 2027. "
        "Following an offensive **$3.45 billion gross ($3,391.3 million net) equity offering priced at $310.00/share** on August 5–7, 2026 and a "
        "broader Q4 2026 AI-hardware risk-off drawdown, CLS shares fell **-53.5%** from their June 2 peak ($474.03) to a November 25 low of $169.54 "
        "before stabilizing at $220.35. At current levels, Celestica trades at just **6.8x our conservative Base Case FY2027E GAAP EV/EBITDA** "
        "(31% below the 10-peer median of 9.8x) and **10.3x Base FY2027E Non-GAAP Adjusted EPS ($21.30)**—despite holding **$3,142.5 million in net cash** "
        "($24.63/share), posting a record **8.5% Non-GAAP operating margin** and **64.7% annualized Adjusted ROIC** in Q3 2026, and issuing initial "
        "FY2027 guidance of **$40.0 billion in revenue (+90% YoY)** and **$21.50 Adjusted EPS**."
    )

    add_heading(doc, "Five Core Investment Pillars", level=2)
    pillars = [
        "**1. Unmatched Leadership in High-Speed White-Box Switching (HPS Moat):** Per October 27, 2026 Investor Day disclosures, Celestica commands **31% revenue share and 44% port share** in data center Ethernet switches at 800G and above, and **58% revenue share in custom hyperscaler switches**—more than double its closest competitor. Launching the Broadcom Tomahawk 6 Davisson **DS6005 Co-Packaged Optics (CPO)** switch and securing a late-2027 1.6T rack-scale CPO co-design win extends its switching incumbency into the next optical era.",
        "**2. Second Hypergrowth Engine in Custom ASIC Rack-Scale Compute:** Compute & Storage revenue surged **+242% YoY in Q3 2026** to $1,609.1M (+173% in 9M 2026) and is tracking ~$5.7B in FY2026E. With the custom AI accelerator market forecast to exceed **$430B by 2030** (growing >2x faster than merchant GPUs), bespoke ASICs require tightly coupled board, liquid-cooling, and Ethernet scale-up fabric engineering—positioning CLS's Compute & Storage segment to scale toward **$14.8B in FY2027E** and **$22.3B by FY2031E** `[ASSUMPTION]`.",
        "**3. Structural Operating Leverage with Conservative Margin Modeling:** Consolidated Non-GAAP operating margin expanded +360 bps from 4.9% (FY2022) to 8.5% (Q3 2026), led by CCS (8.9%) and recovering ATS (6.6%). Rather than extrapolating margin expansion indefinitely, our Base Case peaks Non-GAAP margin at **8.86% in FY2027E** (below management's 9.0% guide) and conservatively moderates it to **8.38% by FY2031E** while strictly expensing SBC and assuming **$0 forward TRS gains**.",
        "**4. Fortress Balance Sheet De-Risks Hypergrowth Working Capital & CapEx:** While we flag declining customer deposit coverage (43.0% to 12.4% of inventory) and $700.8M of off-balance-sheet A/R factoring as genuine cash-conversion watchpoints, Celestica's **$3,961.3M Q3 cash balance** and **$1,750.0M undrawn Revolver (maturing 2031)** fully fund the **$1.5B–$2.0B FY2027E CapEx** buildout without further dilution—setting up a massive **FCF inflection from $0.27B–$0.46B (FY26E) to $3.10B (FY28E) and $4.08B (FY31E)**.",
        "**5. Compelling Asymmetry Even Under a Severe Bear Stress Test:** Our probability-weighted expected value across Bear (25% weight, **$165.00**), Base (55%, **$301.00**), and Bull (20%, **$383.00**) equals **$283.40 (+28.6%)**. Even our severe Bear Case—modeling a hyperscaler CapEx air-pocket (-6.4% revenue contraction in FY2028E) and margin collapse back to 6.6%—aligns closely with November's $169.54 panic trough, framing a highly asymmetric **1.5x Base / 2.9x Bull-to-Bear risk/reward**.",
    ]
    for pl in pillars:
        add_bullet_p(doc, pl, bullet_char="■ ")

    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 2 — Asymmetric Risk/Reward: Bear ($165), Base ($301), Bull ($383) & Expected Value ($283.40) vs. Spot ($220.35)",
              "CLS Financial Model (Valuation Summary tab; 3-case LibreOffice verified).")

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Research Document Integrated Cleanly)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "2. Company 101: Business, History, Management, Industry & Risks", level=1)

    res_text = RESEARCH_MD.read_text(encoding="utf-8")
    # Slice from "## 1. COMPANY OVERVIEW" up to "## 10. DATA SOURCES" (sources go in Appendix B with clickable hyperlinks!)
    s_start = res_text.find("## 1. COMPANY OVERVIEW")
    s_end = res_text.find("## 10. DATA SOURCES")
    company_101_md = res_text[s_start:s_end]

    company_chart_hooks = {
        "4. PRODUCTS & SERVICES": [
            ("chart_05_hps_vs_non_hps_mix.png",
             "Figure 3 — Hardware Platform Solutions (HPS) ODM Revenue & Share of Consolidated Sales",
             "SEC FY25 10-K & Q3 2026 10-Q MD&A; CLS Financial Model (Revenue Model tab) [ASSUMPTION]."),
        ],
        "5. CUSTOMERS & GO-TO-MARKET": [
            ("chart_07_customer_concentration_risk.png",
             "Figure 4 — Key Structural Risk: Hyperscaler Customer Concentration Escalation (FY2022A–Q3 2026A)",
             "SEC FY24 10-K Note 22, FY25 10-K Note 21, Q3 2026 10-Q Note 3 & MD&A."),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_17_competitive_positioning_matrix.png",
             "Figure 5 — Competitive Positioning Matrix: Revenue Growth vs. EBITDA Margin Across 10 Public Peers",
             "Comparable Companies tab (yfinance Nov 30, 2026); CLS FY27E Base Case [ASSUMPTION]."),
        ],
        "8. MARKET OPPORTUNITY (TAM / SAM / SOM)": [
            ("chart_16_ai_tam_and_switch_share.png",
             "Figure 6 — Data Center Switch Market Share Dominance & Secular AI / Custom ASIC TAM",
             "Celestica Oct 27, 2026 Investor Day disclosures; industry CapEx consensus [ASSUMPTION]."),
        ],
    }
    parse_markdown_section_to_docx(doc, company_101_md, chart_hooks=company_chart_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Modeling", level=1)

    add_heading(doc, "3.1 Historical Financial Inflection & Recent Quarterly Momentum", level=2)
    add_body_p(doc,
        "Celestica's financial trajectory from FY2022 through Q3 2026 reflects a structural upward step-change in scale, margin quality, and "
        "capital efficiency. Consolidated revenue expanded from **$7,250.0M in FY2022** to **$7,961.0M in FY2023 (+9.8%)**, **$9,646.0M in FY2024 (+21.2%)**, "
        "and **$12,390.9M in FY2025 (+28.5%)** (FY2024 & FY2025 Form 10-Ks). Momentum accelerated dramatically in 2026: 9M 2026 revenue reached "
        "**$14,575.3M (+66.8% YoY)**, lifting **LTM Q3 2026 revenue to $18,230.2M**, while Q3 2026 alone delivered **$5,829.7M (+82.5% YoY)**—exceeding "
        "the high end of management's $5.25B–$5.55B guidance range by $280M (Q3 2026 Form 10-Q; Form 8-K filed 2026-10-26)."
    )
    add_body_p(doc,
        "Crucially, investors must distinguish **core operational margin expansion** from **non-cash Total Return Swap (TRS) accounting noise**. "
        "Celestica hedges its stock-based compensation exposure via a TRS derivative whose mark-to-market fair value adjustments (TRS FVAs) are "
        "recorded directly inside GAAP Cost of Sales and SG&A. During CLS's massive equity rally in 2024–H1 2026, TRS FVAs generated **$91.0M (FY2024)**, "
        "**$253.0M (FY2025)**, and **$83.2M (9M 2026)** in non-cash operating expense reductions—artificially inflating FY2025 GAAP operating margin "
        "to **8.4%** above Non-GAAP Adjusted Operating Margin (**7.5%**). On a clean core operational basis (excluding TRS FVAs, SBC, intangible "
        "amortization, and restructuring), **Non-GAAP Adjusted Operating Margin expanded relentlessly for 11 consecutive quarters** from 4.9% (FY2022) "
        "to 5.5% (FY2023), 6.5% (FY2024), 7.5% (FY2025), and a record **8.5% in Q3 2026** (CCS **8.9%**, ATS **6.6%**). In our forward model "
        "(FY2027E–FY2031E), we set **TRS FVAs strictly to $0.0M** and **strictly expense Employee SBC** inside GAAP EBIT and DCF UFCF."
    )

    add_chart(doc, "chart_02_revenue_and_growth_trajectory.png",
              "Figure 7 — Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E, Base Case)",
              "SEC FY24/25 10-Ks, Q3 2026 10-Q; CLS Financial Model Base Case [ASSUMPTION].")
    add_chart(doc, "chart_06_quarterly_momentum_2025_2026.png",
              "Figure 8 — Quarterly Revenue Acceleration & Record Margin Progression (Q1 2025A – Q4 2026E Midpoint)",
              "SEC Q1–Q3 2026 10-Qs, FY2025 10-K, Q3 2026 Earnings Release.")
    add_chart(doc, "chart_09_gaap_vs_nongaap_trs_bridge.png",
              "Figure 9 — Forensic Accounting Bridge: GAAP EBIT vs. Non-GAAP Adj. EBIAT & TRS FVA Gains",
              "SEC FY24/25 10-K Notes 12 & 21; Q3 2026 10-Q; CLS Financial Model [ASSUMPTION].")

    add_heading(doc, "3.2 Segment, End-Market & Geographic Projection Assumptions [ASSUMPTION]", level=2)
    add_body_p(doc,
        "Our Base Case 5-year projection (`FY2027E–FY2031E`, anchored on `FY2026E = $21.00B` in line with Q3 raised guidance) is deliberately "
        "calibrated with **institutional conservatism relative to management's aggressive $40.0B FY2027 outlook**:"
    )
    assump_bullets = [
        "**CCS — Networking ($7.13B FY25A → $11.65B FY26E → $19.11B FY27E → $29.60B FY31E):** Models +63.5% growth in FY26E and +64.0% in FY27E as 800G volume peaks and 1.6T Ethernet switches (`DS6000/DS6001`) plus initial CPO (`DS6005`) ramp across Google, Meta, Amazon, and OpenAI, moderating rapidly to +22.0% (FY28E), +11.0% (FY29E), +7.5% (FY30E), and +6.0% (FY31E) `[ASSUMPTION]`.",
        "**CCS — Compute & Storage ($2.06B FY25A → $5.70B FY26E → $14.82B FY27E → $22.34B FY31E):** Models +176.4% in FY26E (consistent with Investor Day ~$5.6B+ trajectory) and +160.0% in FY27E as multi-generation Google TPU racks, OpenAI's Jalapeño dual-rack system, and AMD Helios enter mass production—tapering to +25.0% (FY28E) and 5.0%–8.5% thereafter `[ASSUMPTION]`.",
        "**ATS Segment ($3.20B FY25A → $3.65B FY26E → $4.02B FY27E → $5.09B FY31E):** Captures the ongoing semi-cap WFE recovery (Applied Materials/Lam Research) and steady A&D/Industrial/HealthTech compounding at +14.0% (FY26E), +10.0% (FY27E), and 5.0%–7.5% through FY31E, with segment margins improving from 5.3% (FY25A) to 6.4% (FY26E) and stabilizing at 7.2% `[ASSUMPTION]`.",
        "**CCS Margin & OpEx Moderation:** Rather than assuming permanent margin expansion above 9.0%, Base CCS segment margin peaks at **9.1% in FY27E** (consolidated Non-GAAP Adj. Op Margin **8.86%**, below management's 9.0% guide) and gently mean-reverts to **8.5% by FY31E** (consolidated **8.38%**; GAAP EBIT margin **7.95%** after strictly expensing 0.30% SBC and ~$35M–$42M intangible amortization) to reflect dual-sourcing competition from Accton, Jabil, Flex, Sanmina, and Taiwanese ODMs `[ASSUMPTION]`.",
        "**Geographic Diversification:** Thailand's revenue share gradually declines from **59% (FY25A) / 60% (FY26E)** toward **54% by FY31E** as the $1.5B–$2.0B FY27E CapEx program scales U.S. capacity (Texas/Oregon/Minnesota) from **10% to 17%** and Malaysia from **10% to 12%** `[ASSUMPTION]`.",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    # Segment Revenue & Margin Table from Excel
    seg_cols = [2, 3, 4, 5, 7, 8, 9, 10, 12]
    seg_hdr = ["Segment Model ($M)"] + [ws_rev.cell(4, c).value for c in seg_cols]
    seg_rows = [
        ["CCS — Networking"] + [fmt_m(ws_rev.cell(6, c).value) for c in seg_cols],
        ["CCS — Compute & Storage"] + [fmt_m(ws_rev.cell(8, c).value) for c in seg_cols],
        ["Total CCS Segment"] + [fmt_m(ws_rev.cell(10, c).value) for c in seg_cols],
        ["   CCS Segment Margin %"] + [fmt_pct(ws_rev.cell(25, c).value) for c in seg_cols],
        ["ATS Segment"] + [fmt_m(ws_rev.cell(12, c).value) for c in seg_cols],
        ["   ATS Segment Margin %"] + [fmt_pct(ws_rev.cell(27, c).value) for c in seg_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(14, c).value) for c in seg_cols],
        ["Memo: HPS ODM Revenue"] + [fmt_m(ws_rev.cell(19, c).value) for c in seg_cols],
        ["Total Segment Income (Adj. EBIAT)"] + [fmt_m(ws_rev.cell(28, c).value) for c in seg_cols],
        ["   Consolidated Adj. Op Margin %"] + [fmt_pct(ws_rev.cell(29, c).value) for c in seg_cols],
    ]
    add_styled_table(doc, seg_hdr, seg_rows, font_size=7.2, highlight_rows={2, 6, 8},
                     caption="Table 1 — Segment Revenue, HPS Mix & Operating Margin Model (FY2022A–FY2031E, Base Case)",
                     source="CLS_Financial_Model_2026-11-30.xlsx (Revenue Model tab); SEC FY24/25 10-Ks, Q3 2026 10-Q.")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 10 — Revenue by Reportable Segment & End Market (Stacked Area, FY2022A–FY2031E)",
              "CLS Financial Model (Revenue Model tab); SEC FY24/25 10-K Note 21, Q3 2026 10-Q Note 3.")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 11 — External Revenue by Manufacturing Geography (Stacked Bar, FY2022A–FY2031E)",
              "CLS Financial Model (Revenue Model tab); SEC FY24/25 10-K Note 21.")
    add_chart(doc, "chart_08_segment_margin_evolution.png",
              "Figure 12 — CCS vs. ATS Segment Operating Margin & Consolidated Non-GAAP Margin Evolution",
              "CLS Financial Model Base Case (Revenue Model tab) [ASSUMPTION].")
    add_chart(doc, "chart_10_gross_and_ebitda_margins.png",
              "Figure 13 — Consolidated Gross Margin, GAAP EBITDA Margin & GAAP EBIT Margin",
              "CLS Financial Model Base Case (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_growth_trajectory.png",
              "Figure 14 — GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)",
              "CLS Financial Model Base Case (Income Statement tab) [ASSUMPTION].")

    add_heading(doc, "3.3 Working Capital, Customer Deposits, CapEx & Free Cash Flow Inflection", level=2)
    add_body_p(doc,
        "A core differentiator of institutional coverage on Celestica is rigorous scrutiny of **working capital mechanics and Free Cash Flow conversion** "
        "during hypergrowth. In Q3 2026, management trimmed FY2026 FCF guidance from $600M to **$460M** due to upfront working capital investments "
        "supporting the 2027 ramp—an announcement that contributed directly to November's sell-off. Forensic review of the Q3 2026 Form 10-Q reveals "
        "three vital balance-sheet dynamics: **(1)** Inventories more than doubled in nine months from **$2,188.0M to $4,509.7M** (raw materials $3,537.8M); "
        "**(2)** **Customer Cash Deposits for Inventory** rose in dollar terms to **$560.7M**, yet deposit coverage of inventory fell from **43.0% (YE 2023)** "
        "and **29.1% (YE 2024)** to just **12.4% at Q3 2026**; and **(3)** Celestica expanded its uncommitted Credit Agricole **A/R Sales Program** from "
        "$450M to **$1,000M** in September 2026, leaving **$700.8M of sold receivables off-balance-sheet at Q3 2026** (up from $0 at YE 2025)."
    )
    add_body_p(doc,
        "Our Base Case explicitly stress-tests these dynamics by modeling conservative YE2026 working capital absorption (DSO 66.0 days, DIO 80.0 days, "
        "DPO 76.0 days—yielding **$270.6M** FY2026E FCF, conservatively below management's $460M guide) and the exact midpoint of management's FY2027E "
        "CapEx guidance (**$1,745.3M**, 4.6% of sales). Crucially, because Celestica already pre-funded this growth via its **$3,391.3M August 2026 equity "
        "raise** (ending Q3 2026 with **$3,961.3M cash** and **$5.70B total liquidity** including its $1.74B available Revolver maturing April 2031), "
        "the company navigates peak FY2027 CapEx with zero liquidity stress—and subsequently unleashes a dramatic **Free Cash Flow inflection**: "
        "Levered FCF climbs from **$1,435.2M (FY2027E)** to **$3,096.2M (FY2028E)**, **$3,554.3M (FY2029E)**, **$3,978.7M (FY2030E)**, and **$4,078.4M (FY2031E)** "
        "as CapEx normalizes toward 1.9%–2.3% of revenue and working capital turns stabilize `[ASSUMPTION]`."
    )

    add_chart(doc, "chart_12_free_cash_flow_and_capex.png",
              "Figure 15 — Cash Flow Trajectory: Peak FY27E CapEx ($1.75B) Followed by $3B–$4B Annual FCF Inflection",
              "CLS Financial Model Base Case (Cash Flow Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_13_working_capital_and_deposits.png",
              "Figure 16 — Working Capital Forensic Watchpoint: Surging Inventory vs. Falling Deposit Coverage & A/R Sales",
              "SEC FY24/25 10-Ks, Q1–Q3 2026 Form 10-Qs (Notes 4, 5 & 7).")
    add_chart(doc, "chart_18_working_capital_cycle.png",
              "Figure 17 — Working Capital Days (DSO, DIO, DPO) & Cash Conversion Cycle Forecast",
              "CLS Financial Model Base Case (Balance Sheet tab) [ASSUMPTION].")
    add_chart(doc, "chart_15_balance_sheet_liquidity_and_roic.png",
              "Figure 18 — Post-Offering Net Cash Fortress ($3.14B) & Annualized Adjusted ROIC Expansion (64.7%)",
              "SEC Q3 2026 10-Q; Oct 27, 2026 Investor Day 8-K Ex 99.1; Balance Sheet tab.")
    add_chart(doc, "chart_19_debt_and_liquidity_profile.png",
              "Figure 19 — Liquidity Profile ($5.70B Available) vs. Long-Dated 2031 Term Loan Maturities",
              "SEC Q3 2026 Form 10-Q Note 8.")

    add_heading(doc, "3.4 Bear / Base / Bull Scenario Framework", level=2)
    add_body_p(doc,
        "A single workbook-wide `Case` selector (`Scenarios!C5`: 1=Bear, 2=Base, 3=Bull) dynamically drives all 9 tabs of `CLS_Financial_Model_2026-11-30.xlsx` "
        "with verified `0.00` balance-sheet and cash tie-outs in every scenario:"
    )
    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "$20.59B", "$27.19B", "$25.45B (-6.4%)", "$28.35B", "6.62%", "$13.40", "$131.92", "$165.00 (-25.1%)"],
        ["Base Case (Case = 2)", "55%", "$21.00B", "$37.94B", "$46.15B (+21.6%)", "$57.03B", "8.38%", "$21.30", "$303.09", "$301.00 (+36.6%)"],
        ["Bull Case (Case = 3)", "20%", "$21.27B", "$40.72B", "$53.40B (+31.1%)", "$72.87B", "9.38%", "$23.69", "$435.44", "$383.00 (+73.8%)"],
    ]
    add_styled_table(doc,
                     ["Scenario", "Prob.", "FY26E Rev", "FY27E Rev", "FY28E Rev (% YoY)", "FY31E Rev", "FY31E OpM", "FY27E Adj EPS", "DCF Perp.", "Blended Target (%)"],
                     sc_tbl_rows, font_size=7.4, highlight_rows={1},
                     caption="Table 2 — Three-Scenario Financial & Valuation Comparison (Verified Across All 3 LibreOffice Runs)",
                     source="CLS_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    add_chart(doc, "chart_14_scenario_revenue_and_margin.png",
              "Figure 20 — Bear / Base / Bull Consolidated Revenue Scenarios (FY2025A–FY2031E)",
              "CLS Financial Model (Scenarios tab; 3-case LibreOffice verified) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 + Core Valuation Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "4. Multi-Methodology Valuation Analysis", level=1)

    val_text = VALUATION_MD.read_text(encoding="utf-8")
    v_start = val_text.find("## 1. EXECUTIVE VALUATION SUMMARY")
    val_body_md = val_text[v_start:]

    val_chart_hooks = {
        "1. EXECUTIVE VALUATION SUMMARY": [
            ("chart_32_valuation_football_field.png",
             "Figure 21 — Valuation Football Field: Multi-Methodology Triangulation vs. Spot ($220.35) & Target ($301.00)",
             "CLS Financial Model (Valuation Summary tab); white dots denote Base midpoint per methodology."),
        ],
        "3. DISCOUNTED CASH FLOW (DCF) ANALYSIS": [
            ("chart_29_dcf_value_bridge_waterfall.png",
             "Figure 22 — Base Case Perpetuity DCF Enterprise-to-Equity Value Waterfall ($303.09/share)",
             "CLS Financial Model (DCF tab; WACC 11.46%, g 2.50%, 127.60M TSM diluted shares)."),
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 23 — Live-Formula 5x5 DCF Sensitivity Heatmap: WACC vs. Terminal Growth Rate (g)",
             "CLS Financial Model (DCF!A59:F64 SUMPRODUCT sensitivity); Base center = $303.09."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS": [
            ("chart_30_comps_growth_vs_multiple.png",
             "Figure 24 — Comparable Companies: EV/EBITDA vs. EBITDA Margin (CLS FY27E Deep Discount Callout)",
             "Comparable Companies tab (yfinance Nov 30, 2026); ANET 40.7x outlier omitted from axis scale."),
            ("chart_31_peer_multiples_comparison.png",
             "Figure 25 — Peer Trading Multiples Comparison: EV/EBITDA & Forward P/E vs. 10-Peer Medians",
             "Comparable Companies tab (yfinance Nov 30, 2026); CLS FY27E Base estimates [ASSUMPTION]."),
        ],
    }
    parse_markdown_section_to_docx(doc, val_body_md, chart_hooks=val_chart_hooks)

    # =========================================================================
    # APPENDIX A: EXTENDED 10-YEAR FINANCIAL STATEMENT TABLES (FY22A–FY31E)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix A: Extended Financial Statement Schedules (FY2022A–FY2031E)", level=1)

    ext_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ext_hdr = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value for c in ext_cols]
    is_rows = [
        ["Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in ext_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(8, c).value) for c in ext_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in ext_cols],
        ["   Gross Margin %"] + [fmt_pct(ws_is.cell(10, c).value) for c in ext_cols],
        ["SG&A"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["R&D"] + [fmt_m(ws_is.cell(12, c).value) for c in ext_cols],
        ["Intangible Amortization & Restructuring"] + [fmt_m((ws_is.cell(13, c).value or 0) + (ws_is.cell(14, c).value or 0)) for c in ext_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(16, c).value) for c in ext_cols],
        ["   GAAP Operating Margin %"] + [fmt_pct(ws_is.cell(17, c).value) for c in ext_cols],
        ["Net Finance & Misc. Costs"] + [fmt_m((ws_is.cell(18, c).value or 0) - (ws_is.cell(19, c).value or 0) + (ws_is.cell(20, c).value or 0)) for c in ext_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(21, c).value) for c in ext_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(22, c).value) for c in ext_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(24, c).value) for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(29, c).value) for c in ext_cols],
        ["GAAP EBITDA ($M)"] + [fmt_m(ws_is.cell(33, c).value) for c in ext_cols],
        ["Non-GAAP Adj. Operating Income"] + [fmt_m(ws_is.cell(40, c).value) for c in ext_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(44, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdr, is_rows, font_size=6.8, highlight_rows={0, 7, 12, 15, 16},
                     caption="Table A-1 — Consolidated Income Statement (U.S. GAAP & Non-GAAP, FY2022A–FY2031E Base Case)",
                     source="CLS_Financial_Model_2026-11-30.xlsx (Income Statement tab); SEC FY24/25 10-Ks, Q3 2026 10-Q.")

    cf_hdr = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value for c in ext_cols]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in ext_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in ext_cols],
        ["Stock-Based Compensation (SBC)"] + [fmt_m(ws_cf.cell(8, c).value) for c in ext_cols],
        ["TRS FVA, Deferred Taxes & Other Non-Cash"] + [fmt_m((ws_cf.cell(9, c).value or 0) + (ws_cf.cell(10, c).value or 0) + (ws_cf.cell(11, c).value or 0)) for c in ext_cols],
        ["Change in Net Working Capital"] + [fmt_m(ws_cf.cell(16, c).value) for c in ext_cols],
        ["Cash from Operating Activities (CFO)"] + [fmt_m(ws_cf.cell(17, c).value) for c in ext_cols],
        ["Capital Expenditures (PP&E)"] + [fmt_m(ws_cf.cell(19, c).value) for c in ext_cols],
        ["Acquisitions & Other Investing"] + [fmt_m((ws_cf.cell(20, c).value or 0) + (ws_cf.cell(21, c).value or 0)) for c in ext_cols],
        ["Cash from Investing Activities (CFI)"] + [fmt_m(ws_cf.cell(22, c).value) for c in ext_cols],
        ["Net Debt Issuance / (Repayment)"] + [fmt_m(ws_cf.cell(24, c).value) for c in ext_cols],
        ["Equity Offering / Issuance, net"] + [fmt_m(ws_cf.cell(25, c).value) for c in ext_cols],
        ["Share Repurchases & SBC Settlements"] + [fmt_m((ws_cf.cell(26, c).value or 0) + (ws_cf.cell(28, c).value or 0)) for c in ext_cols],
        ["Cash from Financing Activities (CFF)"] + [fmt_m(ws_cf.cell(29, c).value) for c in ext_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(31, c).value) for c in ext_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(36, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, cf_hdr, cf_rows, font_size=6.8, highlight_rows={5, 13, 14},
                     caption="Table A-2 — Consolidated Statement of Cash Flows (FY2022A–FY2031E Base Case)",
                     source="CLS_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); SEC FY24/25 10-Ks, Q3 2026 10-Q.")

    bs_c = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    bs_hdr = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in bs_c]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_c],
        ["Accounts Receivable, net"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_c],
        ["Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in bs_c],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in bs_c],
        ["PP&E, net"] + [fmt_m(ws_bs.cell(11, c).value) for c in bs_c],
        ["Goodwill & Intangibles, net"] + [fmt_m((ws_bs.cell(13, c).value or 0) + (ws_bs.cell(14, c).value or 0)) for c in bs_c],
        ["Total Assets"] + [fmt_m(ws_bs.cell(18, c).value) for c in bs_c],
        ["Accounts Payable"] + [fmt_m(ws_bs.cell(21, c).value) for c in bs_c],
        ["Accrued & Other Current Liabilities"] + [fmt_m(ws_bs.cell(22, c).value) for c in bs_c],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(24, c).value) for c in bs_c],
        ["Total Gross Debt & Finance Leases"] + [fmt_m(ws_bs.cell(38, c).value) for c in bs_c],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in bs_c],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(36, c).value) for c in bs_c],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(39, c).value) for c in bs_c],
        ["Balance Check (Assets - L&E)"] + [fmt_m(ws_bs.cell(40, c).value) for c in bs_c],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, font_size=6.8, highlight_rows={6, 12, 13, 14},
                     caption="Table A-3 — Consolidated Balance Sheet & Net Cash Summary (FY2023A–FY2031E Base Case)",
                     source="CLS_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); Balance Check = $0.0M every period across Bear/Base/Bull.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix B: Data Sources & Primary SEC EDGAR References", level=1)
    add_body_p(doc,
        "Every historical financial figure, segment disclosure, share count, debt balance, and customer concentration metric in this draft "
        "initiation report is extracted directly from Celestica Inc.'s primary SEC EDGAR filings (CIK `0001030894`) and verified live market feeds "
        "(November 30, 2026 close). Clickable links below navigate directly to the authoritative filings:"
    )

    sec_links = [
        ("FY2025 Form 10-K (Period ended Dec 31, 2025; filed Feb 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000011/cls-20251231.htm"),
        ("FY2024 Form 10-K (First U.S. Domestic Filer Form 10-K; filed Mar 3, 2025)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089425000014/cls-20241231.htm"),
        ("Q3 2026 Form 10-Q (Period ended Sep 30, 2026; filed Oct 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000050/cls-20260930.htm"),
        ("Q2 2026 Form 10-Q (Period ended Jun 30, 2026; filed Jul 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000044/cls-20260630.htm"),
        ("Q1 2026 Form 10-Q (Period ended Mar 31, 2026; filed Apr 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000032/cls-20260331.htm"),
        ("2026 Definitive Proxy Statement (DEF 14A; filed Apr 9, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000018/cls-20260408.htm"),
        ("Form 8-K — Q3 2026 Earnings Release & 2026/2027 Outlook (filed Oct 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000049/cls-20260930prcondensedfs.htm"),
        ("Form 8-K — 2026 Investor & Analyst Day Non-GAAP / ROIC Reconciliations (filed Oct 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000110465926118978/tm2628147d1_ex99-1.htm"),
        ("Form 8-K — 2026 Normal Course Issuer Bid (NCIB) Launch (filed Oct 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000054/ncibpressrelease-oct302026.htm"),
        ("Form 8-K — Executive Leadership Structure (Chawla / Ankenmann; filed Sep 11, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000110465926107079/tm2625204d1_ex99-1.htm"),
        ("Form 8-K — $3.45B Underwritten Public Equity Offering at $310/sh (filed Aug 7, 2026)", "https://www.sec.gov/Archives/edgar/data/1030894/000110465926092676/tm2621135d2_8k.htm"),
        ("FY2023 Form 20-F (Historical IFRS Reference; filed Mar 11, 2024)", "https://www.sec.gov/Archives/edgar/data/1030894/000103089424000009/cls-20231231.htm"),
        ("SEC EDGAR Company Filings Portal — Celestica Inc. (CIK 0001030894)", "https://www.sec.gov/edgar/browse/?CIK=0001030894"),
    ]
    for label, url in sec_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    add_body_p(doc,
        "Market & Peer Data: Live Yahoo Finance (`yfinance`) equity closes, 5-year daily price series (`CLS`, `^GSPC`, `XLK`), "
        "10-Year U.S. Treasury yield (`^TNX`: 4.923%), USD/TWD exchange rate (`32.859`), and 10-peer operating/valuation data captured "
        "as of November 30, 2026 (`research/companies/CLS/data/market_peers_raw.json`).",
        size=8.8
    )

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status — Internal Review Only:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved by supervisory research review or compliance and must not be published, redistributed externally, emailed to clients, or relied upon as a final institutional research publication.",
        "**Not Investment Advice or Solicitation:** Nothing in this draft constitutes personalized investment advice, a fiduciary recommendation, an offer to buy or sell any security, or a solicitation of any investment strategy. All equity investments—particularly high-beta, customer-concentrated AI hardware suppliers—carry substantial risk of capital loss.",
        "**Forward Estimates & Disclosure Guardrails:** Forward financial projections, scenario drivers, WACC inputs, and valuation ranges represent explicit analyst estimates tagged **[ASSUMPTION]** and are subject to material revision. Any figure unavailable in primary SEC filings is explicitly labeled **[UNSOURCED]**. GAAP and Non-GAAP metrics (including Stock-Based Compensation and Total Return Swap fair value adjustments) are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating Definitions:** **Buy** = 12-month expected total return `>= +15.0%`; **Hold** = `-10.0%` to `+15.0%`; **Sell** = `<= -10.0%`.",
        "**Conflicts & Independence:** No analyst personal holdings, investment banking compensation, or issuer affiliations are represented herein. All identities remain placeholder fields pending human analyst ownership.",
    ]
    for d_txt in disclosures:
        add_bullet_p(doc, d_txt, bullet_char="■ ", size=8.5)

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Sign-Off"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending Sign-Off"],
        ["Draft Staging Date & Market Anchor", "November 30, 2026 (NYSE Close: $220.35)", "Verified via verify_coverage.py"],
    ]
    add_styled_table(doc, ["Review Role", "Assigned Reviewer / Status", "Approval State"], sign_rows, right_align_from=3, font_size=8.3,
                     caption="Internal Review & Sign-Off Block")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
