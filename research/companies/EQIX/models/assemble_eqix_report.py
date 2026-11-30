#!/usr/bin/env python3
"""
Equinix, Inc. (NASDAQ: EQIX) — Task 5 Institutional Initiation Report DOCX Assembler
Reads cached values from recalculated EQIX_Financial_Model_2026-11-28.xlsx (data_only=True),
integrates Task 1 prose verbatim (converted cleanly to native Word styles), embeds all 16
300 DPI PNG charts (<= 6.0" width), and appends mandatory Data Sources (clickable links) &
Disclosures & Important Disclaimers.
"""

import re
from pathlib import Path
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT       = Path("/home/antigravity/edipal/equity-research/research/companies/EQIX")
MODEL_PATH = ROOT / "models/EQIX_Financial_Model_2026-11-28.xlsx"
TASK1_MD   = ROOT / "reports/EQIX_Research_Document_2026-11-28.md"
TASK3_MD   = ROOT / "reports/EQIX_Valuation_Analysis_2026-11-28.md"
CHART_DIR  = ROOT / "reports/charts"
OUT_DOCX   = ROOT / "reports/EQIX_Initiation_Report_2026-11-28.docx"

NAVY_HEX   = "1F4E79"
SUB_HEX    = "D9E1F2"
SOFT_HEX   = "EDF2F8"
HIGHL_HEX  = "BDD7EE"
RED_HEX    = "C00000"
NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x22, 0x22, 0x22)
GREY_RGB   = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)

# ---------------------------------------------------------------------------
# Word XML Helpers (Shading, Borders, Hyperlinks, Fields, Charts, Tables)
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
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
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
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

def add_styled_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly so ZERO raw markdown survives."""
    # Strip markdown links [label](url) -> clickable hyperlink
    link_pattern = re.compile(r'\[([^\]]+)\]\((https?://[^\)]+)\)')
    pos = 0
    for m in link_pattern.finditer(text):
        if m.start() > pos:
            _append_formatted_text(p, text[pos:m.start()], base_size, base_color)
        add_hyperlink(p, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        _append_formatted_text(p, text[pos:], base_size, base_color)

def _append_formatted_text(p, text: str, base_size=9.5, base_color=DARK_RGB):
    # Remove backticks around plain tags/tickers
    text = text.replace("`", "")
    tokens = re.split(r'(\*\*[^*]+\*\*|\*[^*]+\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2]); r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1]); r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color

def add_p(doc, text: str, size=9.5, space_after=4, bold=False, italic=False, color=DARK_RGB, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold or italic:
        r = p.add_run(text.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"; r.font.size = Pt(size); r.bold = bold; r.italic = italic; r.font.color.rgb = color
    else:
        add_styled_runs(p, text, base_size=size, base_color=color)
    return p

def add_section_h1(doc, title: str):
    p = doc.add_heading(level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(14); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p

def add_section_h2(doc, title: str):
    p = doc.add_heading(level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(11.5); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p

def add_section_h3(doc, title: str):
    p = doc.add_heading(level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(10.5); r.bold = True; r.font.color.rgb = DARK_RGB
    return p

def add_chart(doc, fname: str, caption: str, source: str, width_in=5.9):
    img_path = CHART_DIR / fname
    if not img_path.exists():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(caption)
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.bold = True; r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    rs = src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB

def add_table(doc, headers, rows, title=None, source=None, bold_rows=None, highlight_rows=None, col_widths=None, font_size=8.0):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6); tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.bold = True; rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for c_i, h in enumerate(headers):
        cell = hdr_row.cells[c_i]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB

    # Data rows
    for r_i, row_data in enumerate(rows):
        row_obj = tbl.rows[r_i + 1]
        is_hl = r_i in highlight_rows
        is_b  = r_i in bold_rows or is_hl
        fill  = HIGHL_HEX if is_hl else (SOFT_HEX if r_i % 2 == 1 else "FFFFFF")
        for c_i, val in enumerate(row_data):
            cell = row_obj.cells[c_i]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for c_i, w in enumerate(col_widths):
                row_obj.cells[c_i].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = GREY_RGB
    return tbl

def fmt_m(v):
    if v is None: return "—"
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"

def fmt_m0(v):
    if v is None: return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"

def fmt_p(v):
    if v is None: return "—"
    return f"{v*100:.1f}%"

def fmt_p2(v):
    if v is None: return "—"
    return f"{v*100:.2f}%"

def fmt_px(v):
    if v is None: return "—"
    return f"${v:,.2f}"

def fmt_x(v):
    if v is None: return "—"
    return f"{v:.1f}x"

def render_markdown_section(doc, md_text: str, chart_injections=None):
    """Convert clean Markdown prose/bullets/tables into native Word paragraphs/tables."""
    chart_injections = chart_injections or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            title = line[4:].strip()
            add_section_h3(doc, title)
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_section_h2(doc, title)
            if title in chart_injections:
                for ch_args in chart_injections[title]:
                    add_chart(doc, *ch_args)
            i += 1
            continue
        # Markdown pipe table
        if line.startswith("|") and i + 1 < len(lines) and lines[i+1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip().replace("**", "").replace("*", "") for c in lines[i].strip("|").split("|")])
                i += 1
            add_table(doc, hdrs, trows, font_size=7.8)
            continue
        # Bullet or numbered item
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            bullet_txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.12
            add_styled_runs(p, bullet_txt, base_size=9.2)
            i += 1
            continue
        # Blockquote
        if line.startswith("> "):
            add_p(doc, line[2:].strip(), size=9.0, italic=True, color=NAVY_RGB, space_after=4)
            i += 1
            continue
        # Regular paragraph
        add_p(doc, line, size=9.5, space_after=4.5)
        i += 1

def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    doc = docx.Document()

    # Page Margins (0.75" left/right -> 7.0" usable width; charts capped at <= 6.0")
    for sec in doc.sections:
        sec.top_margin    = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin   = Inches(0.75)
        sec.right_margin  = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("EQUINIX, INC. (NASDAQ: EQIX) — INITIATING COVERAGE | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.8); rh.font.color.rgb = GREY_RGB

        # Running Footer (Pages 2+) with PAGE of NUMPAGES
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(7.8); rf1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(7.8); rf2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rfp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared November 28, 2026 | [ANALYST NAME — REVIEW REQUIRED]")
        rfp.font.name = "Calibri"; rfp.font.size = Pt(7.8); rfp.bold = True; rfp.font.color.rgb = RED_RGB

    # Key Model Outputs (live read from Excel!)
    cur_px    = ws_dcf["C8"].value
    tgt_px    = ws_val["C16"].value
    upside    = ws_val["C18"].value
    div_yld   = ws_val["C19"].value
    tot_ret   = ws_val["C20"].value
    rating    = ws_val["C21"].value
    mkt_cap_b = ws_dcf["C14"].value / 1000.0
    ev_b      = ws_dcf["C20"].value / 1000.0
    wacc_v    = ws_wacc["C29"].value
    tg_v      = ws_dcf["C22"].value
    exit_m    = ws_dcf["C23"].value

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Top Draft Notice Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.bold = True; br.font.color.rgb = WHITE_RGB

    # Main Navy Masthead
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    mc0.width = Inches(4.7); mc1.width = Inches(2.3)
    for c in (mc0, mc1):
        set_cell_shading(c, NAVY_HEX); set_cell_margins(c, top=70, bottom=70, left=90, right=90)
    mp0 = mc0.paragraphs[0]; mp0.paragraph_format.space_after = Pt(2)
    r_ic = mp0.add_run("INITIATING COVERAGE\n"); r_ic.font.name = "Calibri"; r_ic.font.size = Pt(10); r_ic.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = mp0.add_run("Equinix, Inc. (NASDAQ: EQIX)\n"); r_co.font.name = "Calibri"; r_co.font.size = Pt(17); r_co.bold = True; r_co.font.color.rgb = WHITE_RGB
    r_su = mp0.add_run("Real Estate — Specialized Data Center & Interconnection REIT | USD"); r_su.font.name = "Calibri"; r_su.font.size = Pt(9); r_su.font.color.rgb = WHITE_RGB

    mp1 = mc1.paragraphs[0]; mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1.paragraph_format.space_after = Pt(0)
    r_rt = mp1.add_run(f"RATING: {rating}\n"); r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14); r_rt.bold = True; r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_tp = mp1.add_run(f"12M Target Price: ${tgt_px:,.0f}\n"); r_tp.font.name = "Calibri"; r_tp.font.size = Pt(11.5); r_tp.bold = True; r_tp.font.color.rgb = WHITE_RGB
    r_dt = mp1.add_run("Date: November 28, 2026\n[ANALYST NAME — REVIEW REQUIRED]"); r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Headline Market Snapshot Bar
    snap_hdrs = ["Current Price (11/27)", "12M Target Price", "Price / Total Return", "52-Week Range", "Diluted Mkt Cap", "Enterprise Value", "FY26E Div. Yield"]
    snap_vals = [[f"${cur_px:,.2f}", f"${tgt_px:,.2f}", f"+{upside*100:.1f}% / +{tot_ret*100:.1f}%", "$720.62 – $1,128.68", f"${mkt_cap_b:,.1f}B", f"${ev_b:,.1f}B", f"{div_yld*100:.1f}% ($20.64)"]]
    add_table(doc, snap_hdrs, snap_vals, highlight_rows=[0], font_size=8.0)

    # Executive Headline & 4 Quantified Square Bullets
    add_p(doc, "**Premier Interconnection Moat Fully Priced for a 5% Rate Environment & $5B–$7B Peak CapEx Cycle**", size=10.5, bold=False, color=NAVY_RGB, space_after=3)
    bullets = [
        "**Unmatched 529,600-Link Interconnection Moat Driving Record Demand:** Equinix delivered record Q3 2026 annualized gross bookings of $533M (+35% YoY), +12% YoY new-deal pricing, 1.7% quarterly churn, and 27% stabilized cash-on-cash yields across 193 mature IBX facilities, prompting management's third consecutive FY2026 guidance raise ($10.35B rev mid; $43.91/sh AFFO mid).",
        "**AI Inference & JV-Funded Hyperscale Extend Multi-Year Runway:** Management lifted its FY2027–FY2029 outlook to 10%–13% annual revenue growth, 53%+ Adjusted EBITDA margins, and 9%–12% AFFO/share growth, backed by 35,500+ planned retail cabinets, ~3 GW of developable power, the $15B+ U.S. xScale JV (GIC/CPP), and September 2026's $4B Nordic atNorth JV.",
        "**Elevated CapEx & 4.94% 10-Year Treasury Cap Near-Term Re-Rating:** Peak expansion CapEx ($5.5B in FY26E; $5.3B–$5.6B/yr in FY27–29E) keeps GAAP FCF negative through FY2029E, lifts net leverage to 4.2x, and exposes $8.7B of 2027–2030 debt maturities to 5.0%–5.8% refinancing rates vs. Equinix's 3.2% historical blended coupon.",
        "**Initiate at HOLD ($1,005 Target; +4.1% Total Return):** At 22.3x FY26E P/AFFO (20.5x FY27E) vs. our 17.9x peer median (DLR 20.1x), risk/reward is balanced (Bear $880 / Base $1,005 / Bull $1,106). We await a pullback toward ~$880 (~18.3x FY27E AFFO) or meaningfully lower Treasury yields to turn constructive."
    ]
    for b in bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18); p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5); p.paragraph_format.line_spacing = 1.08
        r_sq = p.add_run("■ "); r_sq.font.name = "Calibri"; r_sq.font.size = Pt(8.5); r_sq.font.color.rgb = NAVY_RGB
        add_styled_runs(p, b, base_size=8.6)

    # Page 1 Figure 1 Stock Chart (sized so full Summary Financials table fits 100% on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Equinix (EQIX) 24-Month Stock Price Performance vs. S&P 500 & 12M Target ($1,005)",
              "Yahoo Finance closing prices through Nov 27, 2026; Analyst 12M Target Price [ASSUMPTION].", width_in=4.4)

    # Page 1 Compact Financial Summary Table (FY24A, FY25A, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 8, 9, 10]
    p1_hdrs = ["Summary Financials ($M, exc. /sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"]        + [fmt_m0(ws_is.cell(7, c).value) for c in p1_cols],
        ["Revenue YoY Growth %"]      + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
        ["Adjusted EBITDA ($M)"]      + [fmt_m0(ws_is.cell(40, c).value) for c in p1_cols],
        ["Adjusted EBITDA Margin %"]  + [fmt_p(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"]      + [fmt_px(ws_is.cell(31, c).value) for c in p1_cols],
        ["REIT Diluted AFFO / sh ($)"]+ [fmt_px(ws_is.cell(56, c).value) for c in p1_cols],
        ["Annual Cash Dividend / sh"] + [fmt_px(ws_is.cell(58, c).value) for c in p1_cols],
        ["P / AFFO (at $984.87)"]     + [fmt_x(cur_px / ws_is.cell(56, c).value) for c in p1_cols],
        ["EV / Adjusted EBITDA"]      + [fmt_x(ws_dcf["C20"].value / ws_is.cell(40, c).value) for c in p1_cols],
    ]
    add_table(doc, p1_hdrs, p1_rows, bold_rows=[0, 2, 5], highlight_rows=[5], font_size=7.4,
              source="EQIX SEC Filings (FY24A-FY25A); Analyst Integrated Model (FY26E-FY28E [ASSUMPTION]). Standardized Scale: Buy >=+15%, Hold -10% to +15%, Sell <=-10%.")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"; toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_p(doc, "Note: Table of Contents page numbers populate automatically upon LibreOffice PDF rendering or Microsoft Word field update.", size=8.5, italic=True, color=GREY_RGB, space_after=8)

    nav_rows = [
        ["Page 1", "Initiating Coverage Summary", "Rating (HOLD), $1,005 Target Price, Key Thesis Bullets, Figure 1 Stock Chart, Summary Financials"],
        ["Section 1", "Investment Thesis & Key Risks", "Four Core Thesis Pillars, Disconfirming Evidence, 11 Categorized Risks"],
        ["Section 2", "Company 101 & Industry Deep Dive", "Business Model, History, Executive Bios (DEF 14A), Products, GTM, Industry, Competition & TAM"],
        ["Section 3", "Financial Analysis & 3-Statement Model", "Historical Review, Revenue Model, REIT FFO/AFFO Bridge, CapEx Cycle, Balance Sheet & Scenarios"],
        ["Section 4", "Valuation Analysis & Recommendation", "Gross-Cap WACC (8.42%), DCF (Perp & Exit), 5×5 Sensitivities, REIT Comps & Football Field"],
        ["Appendices", "Model Reference, Sources & Disclosures", "Extended Model Tables, Dated Clickable Hyperlinks, Mandatory Disclosures & Analyst Sign-Off"],
    ]
    add_table(doc, ["Section", "Title", "Key Analytical Scope"], nav_rows, title="Report Structure Overview", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "1. INVESTMENT THESIS & BALANCED RISK ASSESSMENT")
    add_section_h2(doc, "1.1 Core Investment Thesis — Why HOLD at $984.87")
    add_p(doc, "We initiate coverage of Equinix, Inc. (NASDAQ: EQIX) with a **HOLD** rating and a **12-month Price Target of $1,005.00** (+2.0% price appreciation; **+4.1% total return** including the $20.64/share dividend). Our neutral stance reflects a deliberate separation between **business quality**—which we rate among the highest in global real estate—and **valuation entry point** inside a 4.94% 10-Year Treasury rate regime and peak $5B–$7B/year AI CapEx buildout.")

    pillars = [
        "**Pillar 1 — Irreplaceable Network-Effect Moat Driving 27% Stabilized Yields:** Equinix's 257 consolidated IBX facilities host **529,600 active interconnections** (454,900 physical cross-connects + 74,700 virtual Equinix Fabric circuits), more than double its nearest public rival. Because relocating live production workloads and dozens of direct carrier/cloud cross-connects risks catastrophic downtime, quarterly MRR churn sits at just **1.7%** (Q3 2026) and stabilized IBXs earn **27% cash-on-cash returns**—supporting +12% YoY pricing on new deals.",
        "**Pillar 2 — Commercial Inflection from AI Training to Distributed Enterprise Inference:** While 2023–2025 AI spending favored remote wholesale GPU training shells, 2026–2030 is witnessing enterprise adoption of latency-sensitive AI inference and agentic AI across hybrid multicloud architectures. Equinix's Q3 2026 record bookings ($533M, +35% YoY), Equinix Fabric growth (+24% YoY), 10x YoY surge in liquid-cooling bookings, and launch of Fabric One and the NVIDIA/Together AI Inference Exchange validate its strategic positioning.",
        "**Pillar 3 — Capital-Efficient Hyperscale Scaling via xScale & atNorth JVs:** By partnering with GIC and CPP Investments (75%–80% third-party equity), Equinix captures hyperscale AI training demand without diluting consolidated ROIC. Its xScale portfolio (604 MW, 96.5% leased) plus the $15B+ U.S. AMER 3 JV and September 2026's $4B atNorth Nordic JV (1 GW secured renewable power) generate recurring fees, equity income, and ecosystem pull-through.",
        "**Pillar 4 — Why HOLD (Disconfirming Evidence & Valuation Discipline):** Despite exceptional operational momentum, Equinix's elevated $5.0B–$6.0B FY2026E CapEx (rising to $5B–$7B/yr in FY27–29E) drives negative GAAP FCF through FY2029E and lifts net leverage to 4.1x–4.2x right as **$8.7B of 2027–2030 debt matures** into a 5.0%–5.8% refinancing window (vs. 3.2% blended historical rate). At 22.3x FY26E P/AFFO (20.5x FY27E) with 10Y Treasury yields at 4.94%, pure Perpetuity DCF ($614/sh at 8.42% WACC) underscores rate sensitivity while our blended REIT target ($1,005) implies modest +4.1% total return—warranting patience for a more attractive entry near $880/sh."
    ]
    for pil in pillars:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(4); p.paragraph_format.line_spacing = 1.12
        add_styled_runs(p, pil, base_size=9.4)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "2. COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & COMPETITION")
    t1_raw = TASK1_MD.read_text(encoding="utf-8")
    # Strip header block and Section 10 Data Sources (which goes in Appendix B with live clickable links)
    m_start = re.search(r"^## 1\. COMPANY OVERVIEW", t1_raw, re.MULTILINE)
    m_end   = re.search(r"^## 10\. DATA SOURCES", t1_raw, re.MULTILINE)
    t1_body = t1_raw[m_start.start():m_end.start()].strip() if (m_start and m_end) else t1_raw

    # Inject relevant Task 4 charts inline under Company 101 sections!
    c101_charts = {
        "1. COMPANY OVERVIEW": [
            ("chart_05_global_ibx_portfolio_owned_vs_leased.png", "Figure 5 — Owned vs. Leased IBX Real Estate Recurring Revenue Mix (Q3 2026)", "Equinix Q3 2026 Earnings Presentation p.29 (Oct 28, 2026).", 5.8)
        ],
        "4. PRODUCTS & SERVICES": [
            ("chart_06_interconnection_ecosystem_growth.png", "Figure 6 — Global Interconnection Moat: 529,600 Physical & Virtual Links", "Equinix Q3 2026 Earnings Presentation p.23 (Oct 28, 2026).", 5.8),
            ("chart_07_cabinet_utilization_and_mrr.png", "Figure 7 — Regional MRR per Cabinet & Portfolio Utilization Trends", "Equinix Q3 2026 Earnings Presentation p.23 & p.30 (Oct 28, 2026).", 5.9)
        ],
        "8. MARKET OPPORTUNITY (TAM)": [
            ("chart_15_global_colocation_tam.png", "Figure 15 — Global Data Center Colocation Total Addressable Market (2025–2033E)", "Grand View Research (2026); Precedence Research (2026).", 5.8)
        ],
    }
    render_markdown_section(doc, t1_body, chart_injections=c101_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "3. FINANCIAL ANALYSIS, 3-STATEMENT MODEL & SCENARIOS")

    add_section_h2(doc, "3.1 Historical Financial Performance & Revenue Model Projections")
    add_p(doc, "Equinix has compounded consolidated revenue from **$7,263.1M in FY2022A to $9,217.0M in FY2025A** (8.3% 3-year reported CAGR) and accelerated to **$10,060.0M on an LTM Q3 2026A basis** (+12.4% YoY in 9M 2026). Recurring revenues consistently represent **94%–95% of total revenue**, anchored by Colocation (70%) and high-margin Interconnection (18%). Our Base Case projects FY2026E revenue of **$10,345.5M** (+12.2% YoY, matching management's $10,325–$10,365M guidance midpoint) and expands to **$16,148.5M by FY2031E** (**9.3% 5-year CAGR** `[ASSUMPTION]`), led by Colocation (+10.0% CAGR on +12% new-deal pricing and 35,500+ new cabinets) and Interconnection (+11.2% CAGR on Equinix Fabric and Inference Exchange adoption).")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)", "EQIX SEC Filings; FY26E–FY31E Analyst Model [ASSUMPTION].", 5.9)

    # Revenue Model Table (FY23A..FY31E compact 8 cols)
    r_cols = [4, 5, 6, 7, 8, 9, 11, 13] # FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY29E, FY31E
    r_hdrs = ["Revenue Disaggregation ($M)"] + [ws_rev.cell(5, c).value for c in r_cols]
    r_rows = [
        ["Colocation"]             + [fmt_m(ws_rev.cell(7, c).value) for c in r_cols],
        ["Interconnection"]        + [fmt_m(ws_rev.cell(9, c).value) for c in r_cols],
        ["Managed Infrastructure"] + [fmt_m(ws_rev.cell(11, c).value) for c in r_cols],
        ["Other Recurring"]        + [fmt_m(ws_rev.cell(13, c).value) for c in r_cols],
        ["Total Recurring Revenue"]+ [fmt_m(ws_rev.cell(15, c).value) for c in r_cols],
        ["Non-Recurring Revenue"]  + [fmt_m(ws_rev.cell(18, c).value) for c in r_cols],
        ["Total Consolidated Rev"] + [fmt_m(ws_rev.cell(20, c).value) for c in r_cols],
        ["Americas"]               + [fmt_m(ws_rev.cell(24, c).value) for c in r_cols],
        ["EMEA"]                   + [fmt_m(ws_rev.cell(26, c).value) for c in r_cols],
        ["Asia-Pacific"]           + [fmt_m(ws_rev.cell(28, c).value) for c in r_cols],
        ["Cabinets Billed (EOP)"]  + [f"{ws_rev.cell(35, c).value:,.0f}" for c in r_cols],
        ["Total Interconnections"] + [f"{ws_rev.cell(37, c).value:,.0f}" for c in r_cols],
    ]
    add_table(doc, r_hdrs, r_rows, title="Table 1 — Revenue by Service Line, Geography & Operating KPIs (FY2023A–FY2031E)",
              bold_rows=[4, 6], highlight_rows=[6], font_size=7.4,
              source="EQIX FY2025 10-K, Q3 2026 Earnings Release & IR Presentation; FY26E–FY31E Analyst Model (`Revenue Model` tab) [ASSUMPTION].")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Service Line (Stacked Area, FY2022A–FY2031E)", "EQIX Revenue Model tab [ASSUMPTION].", 5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Geographic Revenue Mix: Americas, EMEA & Asia-Pacific", "EQIX Revenue Model tab [ASSUMPTION].", 5.8)

    add_section_h2(doc, "3.2 Profitability, Margin Expansion & REIT FFO / AFFO Reconciliation")
    add_p(doc, "Equinix exhibits robust operating leverage as high-margin interconnection scales and management executes functionalization and automation across SG&A. GAAP Gross Margin expanded +340 bps from 48.3% (FY22A) to 51.1% (FY25A) and is projected to reach **55.0% by FY2031E**, lifting GAAP Operating (EBIT) Margin from **20.0% (FY25A) to 29.1% (FY31E)** while retaining Stock-Based Compensation (~5.0%–5.4% of revenue) as a full GAAP expense. On a REIT Non-GAAP basis, **Adjusted EBITDA Margin** expands from 49.1% (FY25A) and 51.4% (FY26E) to **53.6% by FY2029E** (exceeding CFO Leonetti's 53%+ target) and **54.5% by FY2031E** ($8,800.9M). Diluted **AFFO per share** compounds from $38.33 (FY25A) and $44.26 (FY26E) to **$48.10 in FY27E (+8.7%)**, **$56.51 in FY29E**, and **$65.52 in FY31E (8.2% 5-year CAGR)**—incorporating rising refinancing interest expense and a conservative drift in recurring CapEx from 2.9% to 3.5% of revenue.")

    is_rows = [
        ["Total Revenues"]                 + [fmt_m(ws_is.cell(7, c).value) for c in r_cols],
        ["Cost of Revenues (GAAP)"]        + [fmt_m(ws_is.cell(9, c).value) for c in r_cols],
        ["Gross Profit (GAAP)"]            + [fmt_m(ws_is.cell(10, c).value) for c in r_cols],
        ["  GAAP Gross Margin %"]          + [fmt_p(ws_is.cell(11, c).value) for c in r_cols],
        ["Total Operating Expenses"]       + [fmt_m(ws_is.cell(15, c).value) for c in r_cols],
        ["Operating Income (GAAP EBIT)"]   + [fmt_m(ws_is.cell(16, c).value) for c in r_cols],
        ["  GAAP EBIT Margin %"]           + [fmt_p(ws_is.cell(17, c).value) for c in r_cols],
        ["Interest Expense"]               + [fmt_m(ws_is.cell(19, c).value) for c in r_cols],
        ["Income Tax Expense (REIT/TRS)"]  + [fmt_m(ws_is.cell(22, c).value) for c in r_cols],
        ["Net Income Attr. to Common"]     + [fmt_m(ws_is.cell(26, c).value) for c in r_cols],
        ["Diluted GAAP EPS ($)"]           + [fmt_px(ws_is.cell(31, c).value) for c in r_cols],
        ["Adjusted EBITDA (Non-GAAP)"]     + [fmt_m(ws_is.cell(40, c).value) for c in r_cols],
        ["  Adjusted EBITDA Margin %"]     + [fmt_p(ws_is.cell(41, c).value) for c in r_cols],
        ["NAREIT FFO ($M)"]                + [fmt_m(ws_is.cell(48, c).value) for c in r_cols],
        ["REIT AFFO ($M)"]                 + [fmt_m(ws_is.cell(54, c).value) for c in r_cols],
        ["Diluted AFFO per Share ($)"]     + [fmt_px(ws_is.cell(56, c).value) for c in r_cols],
        ["Annual Cash Dividend / Share"]   + [fmt_px(ws_is.cell(58, c).value) for c in r_cols],
        ["Dividend Payout % of AFFO"]      + [fmt_p(ws_is.cell(59, c).value) for c in r_cols],
    ]
    add_table(doc, ["Income Statement & REIT Metrics ($M)"] + [ws_is.cell(5, c).value for c in r_cols], is_rows,
              title="Table 2 — Consolidated Income Statement & REIT FFO / AFFO Reconciliation (FY2023A–FY2031E)",
              bold_rows=[0, 2, 5, 9, 11, 14, 15], highlight_rows=[11, 15], font_size=7.3,
              source="EQIX SEC Filings; Analyst Model (`Income Statement` tab) [ASSUMPTION]. GAAP & Non-GAAP explicitly separated.")

    add_chart(doc, "chart_10_gross_and_ebit_margins.png", "Figure 10 — GAAP Gross Margin & Operating (EBIT) Margin Progression", "EQIX Income Statement tab [ASSUMPTION].", 5.8)
    add_chart(doc, "chart_11_adjusted_ebitda_and_margin.png", "Figure 11 — Adjusted EBITDA ($M) & Margin Path vs. 53%+ 2029 Target", "EQIX Income Statement & Q3'26 IR Pres p.27 [ASSUMPTION].", 5.8)
    add_chart(doc, "chart_13_affo_and_dividend_per_share.png", "Figure 13 — Diluted AFFO/Share, Dividend Growth & Payout Ratio", "EQIX Income Statement tab [ASSUMPTION].", 5.8)

    add_section_h2(doc, "3.3 Cash Flow, Maintenance vs. Expansion CapEx & Balance Sheet Leverage")
    add_p(doc, "The central analytical distinction in valuing Equinix is the chasm between **Recurring (Maintenance) CapEx** ($284M in FY25A; $300M guided in FY26E, ~2.9% of revenue) and **Non-Recurring (Expansion) CapEx** ($4,027M in FY25A; ~$5,204M in FY26E). Because Equinix is executing a historic **$5.3B–$5.6B/year expansion cycle in FY2026E–FY2029E** to capture ~3 GW of power-constrained retail demand, **GAAP Levered Free Cash Flow remains negative through FY2029E** (-$1,064M in FY26E; -$923M in FY27E) before inflecting sharply positive to **+$2,135M in FY2030E** and **+$4,606M in FY2031E** as expansion CapEx moderates. By contrast, **REIT Maintenance-Adjusted FCF (CFO less Recurring CapEx)** already exceeds **$4.1B in FY2026E** (covering the $2.05B cash dividend by ~2.0x). Net Debt/Adjusted EBITDA peaks manageably at **4.21x in FY2027E** before organically deleveraging toward **3.25x by FY2031E**, preserving Equinix's `Baa1 / BBB+ / BBB+ Positive` investment-grade ratings—though $8.7B of 2027–2030 debt maturities create a persistent refinancing cost headwind.")

    cf_rows = [
        ["Operating Cash Flow (CFO)"]           + [fmt_m(ws_cf.cell(12, c).value) for c in r_cols],
        ["  (-) Recurring (Maintenance) CapEx"] + [fmt_m(ws_cf.cell(15, c).value) for c in r_cols],
        ["  (-) Non-Recurring (Expansion) CapEx"]+ [fmt_m(ws_cf.cell(16, c).value) for c in r_cols],
        ["Total PP&E Capital Expenditures"]     + [fmt_m(ws_cf.cell(17, c).value) for c in r_cols],
        ["GAAP Levered Free Cash Flow"]         + [fmt_m(ws_cf.cell(35, c).value) for c in r_cols],
        ["REIT Maintenance-Adjusted FCF"]       + [fmt_m(ws_cf.cell(37, c).value) for c in r_cols],
        ["Cash Dividends Paid"]                 + [fmt_m(ws_cf.cell(26, c).value) for c in r_cols],
        ["Total Gross Debt (Carrying, BS)"]     + [fmt_m(ws_bs.cell(44, c).value) for c in r_cols],
        ["Cash & Short-Term Investments (BS)"]  + [fmt_m(ws_bs.cell(45, c).value) for c in r_cols],
        ["Net Debt (Gross Debt - Cash/STI)"]    + [fmt_m(ws_bs.cell(46, c).value) for c in r_cols],
        ["Net Debt / Adjusted EBITDA (x)"]      + [fmt_x(ws_bs.cell(47, c).value) for c in r_cols],
        ["Balance Sheet Check (Assets - L&E)"]  + [fmt_m(ws_bs.cell(41, c).value) for c in r_cols],
    ]
    add_table(doc, ["Cash Flow & Balance Sheet Summary ($M)"] + [ws_cf.cell(5, c).value for c in r_cols], cf_rows,
              title="Table 3 — Cash Flow, CapEx Dichotomy, Leverage & Balance Sheet Integrity (FY2023A–FY2031E)",
              bold_rows=[0, 3, 4, 5, 9, 10, 11], highlight_rows=[4, 10], font_size=7.3,
              source="EQIX Cash Flow Statement & Balance Sheet tabs (`EQIX_Financial_Model_2026-11-28.xlsx`). Balance Check = $0.0 across all 11 periods.")

    add_chart(doc, "chart_12_capex_breakdown_and_fcf.png", "Figure 12 — Recurring vs. Expansion CapEx, Operating Cash Flow & GAAP FCF", "EQIX Cash Flow Statement tab [ASSUMPTION].", 5.8)
    add_chart(doc, "chart_26_debt_maturity_profile.png", "Figure 26 — Debt Maturity Wall ($8.7B in 2027–2030) vs. Marginal Borrowing Rate", "EQIX Q3 2026 10-Q Note 8 & Q3 2026 IR Presentation p.19.", 5.8)
    add_chart(doc, "chart_27_net_leverage_trajectory.png", "Figure 27 — Gross Debt, Liquidity & Net Leverage Trajectory (FY2022A–FY2031E)", "EQIX Balance Sheet tab [ASSUMPTION].", 5.8)

    add_section_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_p(doc, "Our single workbook scenario switch (`Scenarios!Case`) toggles simultaneously across all 3-statement and valuation tabs to evaluate three coherent macro and AI demand trajectories. Our probability-weighted expected value across Bear (20% weight: **$880**), Base (60% weight: **$1,005**), and Bull (20% weight: **$1,106**) equals **$1,000.43/share**, reconciling closely with our **$1,005.00** blended 12-month Price Target.")

    sc_rows = [
        ["Bear Case", "20%", fmt_p(ws_val["D26"].value), fmt_p(ws_val["E26"].value), fmt_px(ws_val["F26"].value), fmt_px(ws_val["G26"].value), "AI bookings pause, 5%+ rates persist, maint. CapEx drifts to 4.5%"],
        ["Base Case", "60%", fmt_p(ws_val["D27"].value), fmt_p(ws_val["E27"].value), fmt_px(ws_val["F27"].value), fmt_px(ws_val["G27"].value), "Mgmt 10–13% rev & 53.6% FY29E EBITDA; tempered 8.5% AFFO/sh"],
        ["Bull Case", "20%", fmt_p(ws_val["D28"].value), fmt_p(ws_val["E28"].value), fmt_px(ws_val["F28"].value), fmt_px(ws_val["G28"].value), "AI inference surge, >13% pricing, UST eases toward 4.0%"],
        ["Prob.-Weighted", "100%", "—", "—", "—", fmt_px(ws_val["G29"].value), "Aligns within 0.5% of $1,005 Blended 12M Price Target"],
    ]
    add_table(doc, ["Scenario", "Prob.", "5Y Rev CAGR", "FY29E EBITDA %", "Implied Target", "Weighted", "Key Scenario Assumptions"], sc_rows,
              title="Table 4 — Bear / Base / Bull Probability-Weighted Scenario Cross-Check", bold_rows=[1, 3], highlight_rows=[3], font_size=7.6,
              source="EQIX Scenarios & Valuation Summary tabs [ASSUMPTION].")

    add_chart(doc, "chart_14_scenario_revenue_and_affo.png", "Figure 14 — Bear / Base / Bull Implied Valuation & Revenue CAGR Comparison", "EQIX Scenarios & Valuation Summary tabs [ASSUMPTION].", 5.8)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & RECOMMENDATION
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

    add_section_h2(doc, "4.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Analysis")
    add_p(doc, f"We compute Equinix's WACC strictly on a gross-capitalization (`E + D + P`) basis as of November 27, 2026: **WACC = {wacc_v*100:.2f}%**, combining a **9.31% Cost of Equity** (4.94% 10-Year U.S. Treasury `^TNX` + 0.97 5Y Beta × 4.50% implied ERP `[ASSUMPTION]`) at a **79.80%** equity weight with a **4.91% After-Tax Cost of Debt** (5.45% blended marginal USD/EUR senior notes rate × [1 - 10.0% REIT TRS/foreign tax shield]) at a **20.20%** debt weight ($0 preferred; $25M redeemable NCI excluded from parent WACC and deducted in the equity bridge).")
    add_p(doc, f"Explicit 5-year Unlevered Free Cash Flows (**FY2027E–FY2031E**, with **SBC retained as a real operating expense**) are discounted on a mid-year convention (`t = 0.5..4.5`), yielding **$6,460.9M** in explicit PV. Under **Perpetuity Growth (`g = {tg_v*100:.2f}%`, discounted mid-year at `t = 4.5`)**, PV of Terminal Value is **$75,121.1M** (**92.1% of EV**), yielding Implied EV of **$81,582.0M** and Implied Equity Value of **$61,679.0M ($614.37/share)** after bridging for Gross Debt (-$25,025.0M), Redeemable NCI (-$25.0M), Cash & ST Investments (+$3,597.0M), and Equity Method JVs (+$1,550.0M for xScale & atNorth per Q3 2026 10-Q Note 4) across **100.40M fully diluted shares** (98.99M basic + 1.41M unvested RSUs). Under **Exit Multiple (`{exit_m:.1f}x` FY31E Adjusted EBITDA of $8,800.9M, discounted strictly at end-of-year `t = 5.0`)**, PV of Terminal Value is **$123,388.2M**, yielding Implied EV of **$129,849.1M** and **$1,095.12/share** (+11.2%).")
    add_p(doc, "Terminal Value Concentration Diagnostic Disclosure: Perpetuity Terminal Value represents 92.1% of Enterprise Value (above the 50%–70% mature-company benchmark flagged by validate_dcf.py). We retain our fundamental assumptions rather than tuning WACC or terminal growth: front-loaded $16.5B FY27E–FY29E AI CapEx depresses explicit 5-year UFCF while creating 20+ year revenue-producing IBX real estate assets. Consequently, institutional REIT valuation weights P/NTM AFFO (35%), EV/NTM Adjusted EBITDA (25%), and Exit Multiple DCF (25%) alongside a 15% Perpetuity DCF cash-flow anchor.", size=9.0, italic=True, color=NAVY_RGB, space_after=5)

    dcf_tbl_rows = [
        ["PV of Explicit 5-Year UFCF (FY27E–FY31E)", fmt_m(ws_dcf["C46"].value), fmt_m(ws_dcf["D46"].value), "Mid-year discounting (t = 0.5..4.5); SBC expensed"],
        ["Undiscounted Terminal Value",              fmt_m(ws_dcf["C48"].value), fmt_m(ws_dcf["D48"].value), "Perp: g=3.25% | Exit: 21.0x FY31E Adj. EBITDA"],
        ["Present Value of Terminal Value",          fmt_m(ws_dcf["C50"].value), fmt_m(ws_dcf["D50"].value), "Perp: Mid-Year (t=4.5) | Exit: EoY (t=5.0)"],
        ["Implied Enterprise Value (EV)",            fmt_m(ws_dcf["C51"].value), fmt_m(ws_dcf["D51"].value), "PV Explicit + PV Terminal Value"],
        ["  Terminal Value % of Enterprise Value",   fmt_p(ws_dcf["C52"].value), fmt_p(ws_dcf["D52"].value), "High due to $16.5B FY27–29E AI CapEx wave"],
        ["Less: Gross Debt & Redeemable NCI",        fmt_m(ws_dcf["C53"].value + ws_dcf["C54"].value), fmt_m(ws_dcf["D53"].value + ws_dcf["D54"].value), "Q3'26 BS Debt (-$25,025M) + NCI (-$25M); excl. Op Leases"],
        ["Plus: Cash/STI & Equity Method JVs",       fmt_m(ws_dcf["C55"].value + ws_dcf["C56"].value), fmt_m(ws_dcf["D55"].value + ws_dcf["D56"].value), "Cash/STI (+$3,597M) + xScale/atNorth JVs (+$1,550M)"],
        ["Implied Equity Value ($M)",                fmt_m(ws_dcf["C57"].value), fmt_m(ws_dcf["D57"].value), "Divided by 100.40M fully diluted shares (Basic + RSUs)"],
        ["Implied Value per Diluted Share ($)",      fmt_px(ws_dcf["C59"].value),fmt_px(ws_dcf["D59"].value),"vs. $984.87 Close (Nov 27, 2026)"],
    ]
    add_table(doc, ["DCF Valuation Bridge ($M, exc. /sh)", "Perpetuity (3.25% g)", "Exit Multiple (21.0x)", "Methodology Notes"], dcf_tbl_rows,
              title="Table 5 — DCF Enterprise-to-Equity Valuation Bridge (WACC = 8.42%)", bold_rows=[3, 7, 8], highlight_rows=[8], font_size=7.8,
              source="EQIX DCF & WACC tabs (`EQIX_Financial_Model_2026-11-28.xlsx`) [ASSUMPTION].")

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Base Case)", "EQIX DCF tab [ASSUMPTION].", 5.8)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — Two-Way DCF Sensitivity Matrices (Perpetuity & Exit Multiple)", "EQIX DCF tab live SUMPRODUCT grids [ASSUMPTION].", 6.0)

    add_section_h2(doc, "4.2 Comparable Companies & Blended Valuation Summary")
    add_p(doc, "Relative to six institutional digital-infrastructure and specialty REIT peers (**DLR, IRM, AMT, CCI, SBAC, PLD**), Equinix trades at **22.3x FY26E P/AFFO** (20.5x FY27E) vs. the **17.9x peer median** (and **20.1x** for direct data center peer Digital Realty) and **22.3x FY26E EV/Adjusted EBITDA** (20.0x FY27E) vs. the **20.4x peer median** (DLR **24.5x**). Equinix's ~4.0x net leverage is dramatically stronger than the **6.8x peer median**, and its 529,600-link interconnection moat and ~10%–12% revenue growth justify a premium multiple (**22.0x FY27E P/AFFO → $1,058**; **21.5x FY27E EV/Adj. EBITDA → $1,077**). Combining all four methodologies yields an unrounded blended value of **$1,005.45/share**, rounded to our **12-Month Target Price of $1,005.00** (**HOLD**).")

    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 19, 20]:
        nm = ws_comp.cell(r, 2).value
        tk = ws_comp.cell(r, 3).value or "—"
        px = fmt_px(ws_comp.cell(r, 4).value) if ws_comp.cell(r, 4).value else "—"
        ev = fmt_m0(ws_comp.cell(r, 8).value) if ws_comp.cell(r, 8).value else "—"
        ev_r = fmt_x(ws_comp.cell(r, 12).value) if isinstance(ws_comp.cell(r, 12).value, (int, float)) else "—"
        ev_e = fmt_x(ws_comp.cell(r, 13).value) if isinstance(ws_comp.cell(r, 13).value, (int, float)) else "—"
        p_af = fmt_x(ws_comp.cell(r, 15).value) if isinstance(ws_comp.cell(r, 15).value, (int, float)) else "—"
        dy   = fmt_p(ws_comp.cell(r, 16).value) if isinstance(ws_comp.cell(r, 16).value, (int, float)) else "—"
        nd_e = fmt_x(ws_comp.cell(r, 17).value) if isinstance(ws_comp.cell(r, 17).value, (int, float)) else "—"
        comp_rows.append([nm, tk, px, ev, ev_r, ev_e, p_af, dy, nd_e])
    add_table(doc, ["Company", "Ticker", "Price", "EV ($M)", "EV/Rev", "EV/EBITDA", "P/AFFO*", "Div Yld", "ND/EBITDA"], comp_rows,
              title="Table 6 — Digital Infrastructure & Data Center REIT Comparable Companies (Nov 27, 2026)",
              bold_rows=[8, 11], highlight_rows=[8, 11], font_size=7.4,
              source="Yahoo Finance (Nov 27, 2026) & Q3 2026 Guidance (`Comparable Companies` tab). *DLR/PLD Core FFO; EQIX/IRM/AMT/CCI/SBAC AFFO.")

    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 31 — Peer Benchmarking: P/FY26E AFFO & EV/FY26E Adjusted EBITDA", "EQIX Comparable Companies tab (Nov 27, 2026).", 5.9)

    val_rows = []
    for r in [7, 8, 9, 10, 11, 12, 13]:
        val_rows.append([
            ws_val.cell(r, 2).value,
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_px(ws_val.cell(r, 5).value),
            fmt_p(ws_val.cell(r, 6).value),
            fmt_px(ws_val.cell(r, 7).value),
        ])
    add_table(doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted ($)"], val_rows,
              title="Table 7 — Multi-Methodology Valuation Summary & Blended 12-Month Target Price ($1,005.00)",
              bold_rows=[6], highlight_rows=[6], font_size=7.8,
              source="EQIX Valuation Summary tab [ASSUMPTION]. Precedent M&A assigned 0% weight (cross-check only; M&A unlikely for $98B REIT).")

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 32 — Equinix (EQIX) Valuation Football Field vs. Current Price ($984.87)", "EQIX Valuation Summary tab [ASSUMPTION].", 5.9)

    add_section_h2(doc, "4.3 Key Upcoming Catalysts (Next 12 Months)")
    cats = [
        "**Q4 2026 Earnings & FY2027 Guidance (Est. Feb 2027):** Delivery of a record 13,450 retail cabinets (20%+ pre-sold), confirmation of 12th consecutive annual dividend hike (~$22.50/sh), and FY2027 AFFO/sh & CapEx guidance.",
        "**xScale AMER 3 Atlanta Campus Commissioning (Q2 & Q4 2027):** Launch of Atlanta 10x-1 (60 MW) and 11x-1 (60 MW)—both 100% pre-leased—validating returns on the $15B+ U.S. hyperscale JV with GIC and CPP Investments.",
        "**Enterprise AI Inference & Fabric One Adoption (FY2027):** Sustained >20% Equinix Fabric growth, commercial traction of the NVIDIA/Together AI Inference Exchange, and rising >7 kW/cabinet density.",
        "**Macro Rate Path & Debt Refinancing Execution (FY2027):** Any decline in 10-Year U.S. Treasury yields from 4.94% toward 4.00%–4.25% provides immediate multiple expansion (+$30–$100/sh sensitivity per -50 bps WACC) and eases refinancing on $8.7B of 2027–2030 debt maturities."
    ]
    for c_txt in cats:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(3)
        add_styled_runs(p, c_txt, base_size=9.2)

    # =========================================================================
    # APPENDICES: A (MODEL REFERENCE), B (DATA SOURCES), C (DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "APPENDIX A — WACC BUILD & SENSITIVITY REFERENCE TABLES")
    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury, Nov 27, 2026)", fmt_p2(ws_wacc["C7"].value), "Yahoo Finance ^TNX (4.936%)"],
        ["Equity Beta (5Y Monthly vs. S&P 500)",             f"{ws_wacc['C8'].value:.2f}", "Yahoo Finance (0.966)"],
        ["Implied Equity Risk Premium (ERP)",                fmt_p2(ws_wacc["C9"].value), "[ASSUMPTION] Damodaran U.S. ERP at ~5% UST"],
        ["Cost of Equity (Ke)",                              fmt_p2(ws_wacc["C10"].value),"CAPM = Rf + Beta × ERP"],
        ["Pre-Tax Marginal Cost of Debt (Kd)",               fmt_p2(ws_wacc["C13"].value),"Aug'26 USD (5.80%) & Nov'26 EUR (4.15–5.45%) notes"],
        ["REIT Marginal Tax Shield Rate",                    fmt_p2(ws_wacc["C14"].value),"[ASSUMPTION] TRS & foreign tax shield (9M'26=9.8%)"],
        ["After-Tax Cost of Debt",                           fmt_p2(ws_wacc["C15"].value),"Kd × (1 - Tax Rate)"],
        ["Equity Weight (E / [E + D + P])",                  fmt_p2(ws_wacc["C23"].value),f"Diluted Mkt Cap ${ws_wacc['C19'].value:,.1f}M"],
        ["Gross Debt Weight (D / [E + D + P])",              fmt_p2(ws_wacc["C24"].value),f"Gross Debt ${ws_wacc['C20'].value:,.1f}M (excl. Op Leases)"],
        ["Preferred Stock Weight (P / [E + D + P])",         fmt_p2(ws_wacc["C25"].value),"$0.0M Preferred Stock"],
        ["Weighted Average Cost of Capital (WACC)",          fmt_p2(ws_wacc["C29"].value),"Gross-Cap WACC (Single source DCF!C21)"],
    ]
    add_table(doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows, title="Table A1 — Gross-Capitalization WACC Build", bold_rows=[3, 6, 10], highlight_rows=[10], font_size=8.0)

    # Sensitivity Tables from DCF
    s4a_hdrs = ["WACC \\ Terminal g"] + [fmt_p2(ws_dcf.cell(65, c).value) for c in range(3, 8)]
    s4a_rows = [[fmt_p2(ws_dcf.cell(r, 2).value)] + [fmt_px(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)]
    add_table(doc, s4a_hdrs, s4a_rows, title="Table A2 — Perpetuity Growth DCF Sensitivity ($/Share): WACC × Terminal Growth (g)", bold_rows=[2], highlight_rows=[2], font_size=8.0, source="EQIX DCF tab (Section 4A live SUMPRODUCT matrix).")

    s4b_hdrs = ["WACC \\ Exit EV/EBITDA"] + [fmt_x(ws_dcf.cell(74, c).value) for c in range(3, 8)]
    s4b_rows = [[fmt_p2(ws_dcf.cell(r, 2).value)] + [fmt_px(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(75, 80)]
    add_table(doc, s4b_hdrs, s4b_rows, title="Table A3 — Exit Multiple DCF Sensitivity ($/Share): WACC × FY31E Exit EV/Adj. EBITDA", bold_rows=[2], highlight_rows=[2], font_size=8.0, source="EQIX DCF tab (Section 4B live SUMPRODUCT matrix).")

    add_section_h1(doc, "APPENDIX B — DATA SOURCES & REFERENCES")
    sources = [
        ("Equinix FY2025 Form 10-K (filed Feb 11, 2026)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1101239/000110123926000032/eqix-20251231.htm"),
        ("Equinix Q3 2026 Form 10-Q (filed Oct 28, 2026)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1101239/000110123926000180/eqix-20260930.htm"),
        ("Equinix 2026 Definitive Proxy Statement / DEF 14A (filed Apr 2, 2026)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1101239/000110123926000073/eqix-20260401.htm"),
        ("Equinix Form 8-K — Q3 2026 Earnings Release & Non-GAAP Tables (Oct 28, 2026)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1101239/000110123926000178/a991eqix-q326xpr.htm"),
        ("Equinix Form 8-K — EUR 2.5B Senior Green Notes Issuance (Nov 9, 2026)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1104659/000110465926124509/tm2628000d9_8k.htm"),
        ("Equinix Form 8-K — Q4 2025 Earnings Release (Feb 11, 2026)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1101239/000110123926000030/february112026pressrelease-.htm"),
        ("Equinix Form 8-K — Q4 2023 Earnings Release (Feb 14, 2024)", "SEC EDGAR Filing", "https://www.sec.gov/Archives/edgar/data/1101239/000162828024004799/eqix-123123xpr8kupload.htm"),
        ("Equinix Q3 2026 Earnings Presentation & IR Overview Deck (Oct 28, 2026)", "Equinix Investor Relations", "https://investor.equinix.com/"),
        ("Equinix Q3 2026 Earnings Call Transcript (Oct 28, 2026)", "The Motley Fool / IR", "https://www.fool.com/earnings/call-transcripts/2026/10/29/equinix-eqix-q3-2026-earnings-call-transcript/"),
        ("CPP Investments & Equinix Complete $4B atNorth Acquisition (Sep 2, 2026)", "CPP Investments Newsroom", "https://www.cppinvestments.com/newsroom/cpp-investments-and-equinix-complete-atnorth-acquisition-to-support-growth-of-leading-nordic-data-center-platform/"),
        ("Equinix, GIC & CPP Investments $15B+ U.S. xScale JV Announcement (Oct 1, 2024)", "Equinix Investor Relations", "https://investor.equinix.com/news-events/press-releases/detail/1053/equinix-agrees-to-form-greater-than-15b-jv-to-expand"),
        ("Grand View Research — Data Center Colocation Market Size Report (2026)", "Industry Market Research", "https://www.grandviewresearch.com/industry-analysis/data-center-colocation-market"),
        ("Precedence Research — Data Center Colocation Market 2026–2035", "Industry Market Research", "https://www.precedenceresearch.com/data-center-colocation-market"),
        ("Yahoo Finance Market Data & Peer Multiples (Nov 27, 2026 close)", "Market Data Feed", "https://finance.yahoo.com/quote/EQIX"),
    ]
    for idx, (label, cat, url) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(f"{idx}. [{cat}] "); r.font.name = "Calibri"; r.font.size = Pt(8.8); r.bold = True; r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    add_section_h1(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status — Internal Review Only:** This document is staged strictly as a **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has been prepared for internal equity research evaluation and has not been approved by supervisory research review for external publication, client distribution, or trading execution.",
        "**Not Investment Advice or Solicitation:** Nothing contained herein constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to engage in any securities transaction. Investors should consult qualified financial, legal, and tax advisors before making any investment decision.",
        "**Methodology, Forward Estimates & Data Provenance:** All historical financial figures are sourced from Equinix, Inc.'s primary SEC filings (Form 10-K, Form 10-Q, Form DEF 14A, Form 8-K) and official Investor Relations releases through November 9, 2026, with market pricing as of November 27, 2026. All forward projections, scenario parameters, WACC inputs, and target multiples represent explicit analyst estimates marked `[ASSUMPTION]` and are subject to substantial forecasting, interest-rate, operational, and market risk. GAAP and Non-GAAP REIT metrics (Adjusted EBITDA, NAREIT FFO, AFFO) are explicitly separated and reconciled throughout.",
        "**Rating Scale Definition:** Standardized 12-Month Expected Total Return scale: **BUY** (`>= +15.0%`), **HOLD** (`-10.0% to +15.0%`), **SELL** (`<= -10.0%`).",
        "**Internal Review Sign-Off Block:** Prepared For Review By: `[ANALYST NAME — REVIEW REQUIRED]` | Supervisory Analyst Review: `[SUPERVISORY REVIEW — PENDING]` | Date: `November 28, 2026`."
    ]
    for d_txt in disclaimers:
        add_p(doc, d_txt, size=8.8, space_after=4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")

if __name__ == "__main__":
    main()
