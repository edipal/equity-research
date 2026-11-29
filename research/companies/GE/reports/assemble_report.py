#!/usr/bin/env python3
"""
GE Aerospace (NYSE: GE) — Task 5: Institutional Initiating Coverage DOCX Assembly
Programmatically assembles research/companies/GE/reports/GE_Initiation_Report_2026-11-28.docx
integrating:
  - Page 1 Initiating Coverage Cover Sheet (DRAFT banner, Rating Box, Figure 1, 4 bullets, Summary Table)
  - Page 2 Table of Contents (Word TOC field)
  - Section 1: Investment Thesis & Key Risks
  - Section 2: Company 101 (verbatim prose from Task 1 GE_Research_Document_2026-11-28.md converted to native Word styles + inline charts)
  - Section 3: Financial Analysis, Projection Assumptions & Scenario Analysis (live Excel tables + charts)
  - Section 4: Valuation Analysis (WACC, DCF, Sensitivities, Peer Comps, Football Field, Scenarios, Catalysts)
  - Appendix A: Extended Financial Model Tables (Balance Sheet & Cash Flow Statement)
  - Appendix B: Data Sources & References (clickable hyperlinks)
  - Appendix C: Disclosures & Important Disclaimers (MANDATORY draft & review sign-off)
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

MODEL_PATH = Path("research/companies/GE/models/GE_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/GE/reports/GE_Research_Document_2026-11-28.md")
VAL_MD = Path("research/companies/GE/reports/GE_Valuation_Analysis_2026-11-28.md")
CHART_DIR = Path("research/companies/GE/reports/charts")
OUT_DOCX = Path("research/companies/GE/reports/GE_Initiation_Report_2026-11-28.docx")

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
PALE_HEX = "F2F2F2"
HILITE_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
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


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18"); rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, highlight_rows=None, font_pt=8.2):
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=60, bottom=60, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_pt); r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        fill = HILITE_HEX if is_hi else (PALE_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_hi or (j == 0 and str(val).startswith(("TOTAL", "BLENDED", "Core ", "Adjusted ", "Free Cash", "Peer Median", "GE Aerospace")))
            r.font.name = "Calibri"; r.font.size = Pt(font_pt); r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname, caption, source, width_in=5.95):
    img_path = CHART_DIR / fname
    if not img_path.exists():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6); p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True; rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0); p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0); p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = GREY_RGB


def add_inline_formatted_runs(p, text, font_size=9.5, default_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    # Remove markdown links [label](url) -> label
    text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
    # Remove inline LaTeX wrappers $R_f$ -> Rf, $\beta$ -> Beta, etc.
    text = text.replace("$R_f$", "Rf").replace("$\\beta$", "Beta").replace("$ERP$", "ERP")
    text = text.replace("$K_e$", "Ke").replace("$K_d$", "Kd").replace("$K_d(1-t)$", "Kd(1-t)")
    text = text.replace("$t$", "t").replace("$E$", "E").replace("$D$", "D").replace("$P$", "P").replace("$t - 0.5$", "t - 0.5")
    text = text.replace("`", "")
    # Split on **bold** tokens
    parts = re.split(r'(\*\*[^*]+\*\*)', text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
        else:
            # Handle *italic* inside non-bold spans
            subparts = re.split(r'(\*[^*]+\*)', part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(sp)
                r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = default_color
            continue
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = default_color


def add_section_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p


def add_body_p(doc, text, space_after=4, font_size=9.5, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(p, text, font_size=font_size, default_color=(GREY_RGB if italic else DARK_RGB))
    if italic:
        for r in p.runs:
            r.italic = True
    return p


def add_bullet(doc, text, symbol="■ ", font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(symbol)
    r_sym.bold = True; r_sym.font.name = "Calibri"; r_sym.font.size = Pt(font_size); r_sym.font.color.rgb = NAVY_RGB
    add_inline_formatted_runs(p, text, font_size=font_size)
    return p


def render_markdown_section(doc, md_text, chart_hooks=None):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")]
                if len(vals) == len(hdrs):
                    t_rows.append(vals)
                i += 1
            hi_idx = [idx for idx, r in enumerate(t_rows) if any(k in r[0] for k in ("Total", "Adjusted", "BLENDED", "Median", "GE Aerospace", "Probability-Weighted"))]
            add_styled_table(doc, hdrs, t_rows, right_align_from=1, highlight_rows=hi_idx, font_pt=7.8)
            continue
        # Subheadings
        if ln.startswith("#### "):
            title = ln[5:].strip()
            add_section_heading(doc, title, level=3)
            i += 1; continue
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_section_heading(doc, title, level=2)
            i += 1; continue
        if ln.startswith("## "):
            title = ln[3:].strip()
            add_section_heading(doc, title, level=1)
            if title in chart_hooks:
                for fn, cap, src in chart_hooks[title]:
                    add_chart(doc, fn, cap, src)
            i += 1; continue
        # Bullets or numbered lists
        if re.match(r'^[-*]\s+', ln):
            add_bullet(doc, re.sub(r'^[-*]\s+', '', ln), symbol="• ")
            i += 1; continue
        if re.match(r'^\d+\.\s+', ln):
            m = re.match(r'^(\d+\.\s+)(.*)', ln)
            add_bullet(doc, m.group(2), symbol=m.group(1))
            i += 1; continue
        # Italic footnote line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            add_body_p(doc, ln.strip("*"), space_after=4, font_size=8.2, italic=True)
            i += 1; continue
        add_body_p(doc, ln)
        i += 1


def fmt_m(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_px(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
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

    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C16"].value)
    upside = float(ws_val["C17"].value)
    tot_ret = float(ws_val["C19"].value)
    rating = str(ws_val["C20"].value)
    mcap_b = float(ws_dcf["C14"].value) / 1000.0
    ev_b = float(ws_comps["F20"].value) / 1000.0
    wacc_v = float(ws_wacc["C30"].value)

    doc = docx.Document()
    # Page setup: Letter with clean 0.75" margins (usable width = 7.0"; charts capped <= 6.0" per Task 5 rule)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("GE Aerospace (NYSE: GE) — Initiating Coverage | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"; rh.font.size = Pt(8.0); rh.font.color.rgb = GREY_RGB; rh.italic = True

        # Running footer (pages 2+) with PAGE of NUMPAGES
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = ftr.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(8.0); r2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

        # First page footer
        fftr = sec.first_page_footer.paragraphs[0]
        fftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        rf.font.name = "Calibri"; rf.font.size = Pt(8.0); rf.font.color.rgb = RED_RGB; rf.bold = True

    normal_st = doc.styles["Normal"]
    normal_st.font.name = "Calibri"
    normal_st.font.size = Pt(9.5)

    # ========================================================================
    # PAGE 1: INITIATING COVERAGE COVER SHEET
    # ========================================================================
    # Draft Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.5); br.font.color.rgb = WHITE_RGB

    # Masthead Table (INITIATING COVERAGE + Rating Box)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width = Inches(4.5); c_right.width = Inches(2.5)
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, LT_BLUE_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=100, right=80)

    pl = c_left.paragraphs[0]; pl.paragraph_format.space_after = Pt(2)
    rl0 = pl.add_run("INITIATING COVERAGE\n"); rl0.bold = True; rl0.font.size = Pt(10); rl0.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl1 = pl.add_run("GE Aerospace (NYSE: GE)\n"); rl1.bold = True; rl1.font.size = Pt(18); rl1.font.color.rgb = WHITE_RGB
    rl2 = pl.add_run("Best-in-Class 5.0/5 Moat Propulsion Monopoly, Priced Beyond Perfection at 35x Fwd P/E"); rl2.italic = True; rl2.font.size = Pt(9.5); rl2.font.color.rgb = WHITE_RGB

    pr = c_right.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr0 = pr.add_run(f"RATING: {rating}\n"); rr0.bold = True; rr0.font.size = Pt(15); rr0.font.color.rgb = RED_RGB
    rr1 = pr.add_run(f"12M Target Price: ${tgt_px:.2f}\n"); rr1.bold = True; rr1.font.size = Pt(11); rr1.font.color.rgb = NAVY_RGB
    rr2 = pr.add_run(f"Current Price: ${cur_px:.2f} ({upside*100:+.1f}%)\n"); rr2.bold = True; rr2.font.size = Pt(9.5); rr2.font.color.rgb = DARK_RGB
    rr3 = pr.add_run(f"Total Return (incl. 0.6% Div): {tot_ret*100:+.1f}%\nMkt Cap: ${mcap_b:.1f}B | Core EV: ${ev_b:.1f}B\nDate: November 28, 2026\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]")
    rr3.font.size = Pt(8.0); rr3.font.color.rgb = DARK_RGB

    # Key Thesis Bullets on Page 1
    p_hd = doc.add_paragraph()
    p_hd.paragraph_format.space_before = Pt(6); p_hd.paragraph_format.space_after = Pt(2)
    rhd = p_hd.add_run("HEADLINE INVESTMENT SUMMARY")
    rhd.bold = True; rhd.font.size = Pt(10); rhd.font.color.rgb = NAVY_RGB

    add_bullet(doc, "**Initiating at SELL with $288.00 12-Month Target Price (-11.1% downside):** GE Aerospace owns an extraordinary 5.0/5.0 wide-moat commercial propulsion franchise (~75% flight departure coverage, $212.1B backlog), but at $323.94 (29.4x LTM Core EV/EBITDA, 35.0x FY27E P/E) under a 4.94% 10-Year US Treasury yield (9.63% WACC), valuation embeds near-Bull-Case execution and an asymmetric ~1:3 risk/reward (+11.8% Bull vs. -32.7% Bear).", font_size=8.8)
    add_bullet(doc, "**Durable Aftermarket Annuity Anchors Multi-Year Compounding:** High-margin services represent 71.3% of FY25 Adjusted Revenue ($30.2B, 45.0% GAAP gross margin) and 84.3% of Q3 2026 RPO ($178.7B). We project Base Case Adjusted Revenue compounding at an 8.4% CAGR (FY26E $50.6B -> FY31E $75.7B) with Core Operating Margins expanding +430 bps to 25.9% via FLIGHT DECK and LEAP shop-visit ramp.", font_size=8.8)
    add_bullet(doc, "**Pending $11.75B CPP Acquisition Addresses Casting Bottlenecks but Adds Execution & Leverage Risk:** Announced in Q3 2026 (~$7B cash + ~$4.75B new debt; closing H2 2027), acquiring Consolidated Precision Products vertically integrates critical castings while lifting gross debt toward ~$24B and introducing antitrust scrutiny across rival OEM customers.", font_size=8.8)
    add_bullet(doc, "**Disciplined Entry Discipline ($260–$280 Target Zone):** Our multi-methodology valuation blends 20% DCF Perpetuity ($212.99), 35% DCF Exit Multiple ($332.55 at 22.0x FY31E EBITDA), 25% FY27E EV/EBITDA Comps ($298.73 at 22.7x), and 20% FY27E P/E Comps ($270.70 at 29.2x) to $288.00 (prob.-weighted EV: $288.71). Await pullback toward $260–$280 for attractive risk-adjusted entry.", font_size=8.8)

    # Figure 1 Stock Chart on Page 1 (compact 5.3" width to fit Page 1 cleanly!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — GE Aerospace Post-Spin Stock Price vs. ITA Aerospace ETF & S&P 500 (Apr 2024 – Nov 2026)",
              "Yahoo Finance daily closing prices as of November 27, 2026.", width_in=5.35)

    # Page 1 Financial Summary Table (FY2023A – FY2028E)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Summary Financials ($M, exc. EPS)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["Adjusted Revenue (ex-Insurance)"] + [fmt_m(ws_is.cell(8, c).value) for c in p1_cols],
        ["  YoY Growth %"] + [fmt_pct(ws_rev.cell(18, c).value) for c in p1_cols],
        ["Total GAAP Revenue"] + [fmt_m(ws_is.cell(10, c).value) for c in p1_cols],
        ["Core Aerospace Operating Profit"] + [fmt_m(ws_is.cell(32, c).value) for c in p1_cols],
        ["  Core Operating Margin %"] + [fmt_pct(ws_is.cell(33, c).value) for c in p1_cols],
        ["Core Aerospace EBITDA"] + [fmt_m(ws_is.cell(35, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(39, c).value) for c in p1_cols],
        ["Free Cash Flow (CFOA - Net CapEx)"] + [fmt_m(ws_cf.cell(32, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, right_align_from=1, highlight_rows=[0, 3, 6, 7], font_pt=7.8)

    doc.add_page_break()

    # ========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ========================================================================
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Update Table of Contents fields in Microsoft Word / LibreOffice Writer (populated automatically on PDF export).", space_after=8, font_size=8.2, italic=True)
    doc.add_page_break()

    # ========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # ========================================================================
    add_section_heading(doc, "1. Investment Thesis & Key Risks", level=1)
    add_body_p(doc, "We initiate coverage on **GE Aerospace (NYSE: GE)** with a **SELL** rating and a **12-Month Target Price of $288.00**, representing **-11.1% price downside** (-10.5% total return including the 0.6% dividend yield) from the November 27, 2026 closing price of $323.94. Our thesis draws a sharp distinction between **extraordinary business quality** (a 5.0/5.0 wide-moat commercial propulsion monopoly with $212.1B in backlog and industry-leading 27%+ commercial operating margins) and **stretched equity valuation** (29.4x LTM Core EV/EBITDA and 35.0x FY2027E Adjusted P/E under a 4.94% 10-Year US Treasury yield).")

    add_section_heading(doc, "Four Core Investment Pillars", level=2)
    add_bullet(doc, "**Pillar 1 — Unrivaled Commercial Propulsion Monopoly & Captive Aftermarket Annuity:** Across ~50,000 commercial and ~30,000 military engines in service (~75% of global commercial airline departures via GE and 50/50 JV CFM International), GE Aerospace commands a multi-decade aftermarket cash-flow stream. Services generated $30.2B (71.3% of Adjusted Revenue) in FY2025 at a 45.0% GAAP gross margin and accelerated +26.2% YoY in CES during 9M 2026. Remaining Performance Obligations hit $212.1B in Q3 2026—84.3% ($178.7B) in long-duration services—underpinning management's forecast for low-double-digit commercial services growth in FY2027.")
    add_bullet(doc, "**Pillar 2 — FLIGHT DECK Lean Execution Driving Margin & Output Inflection:** Under Chairman & CEO Larry Culp, GE Aerospace deployed its proprietary FLIGHT DECK lean system directly into priority Tier-1/Tier-2 suppliers, lifting priority supplier material inputs >40% YoY in FY2025 and expanding LEAP deliveries +28% in FY2025 (1,802 units) and +26% in 9M 2026 (1,565 units). Combined with mid-single-digit spare parts pricing and LEAP-1A/1B durability upgrades restoring time-on-wing to CFM56 parity (17,000–18,000 cycles in neutral environments), we model Core Aerospace Operating Margins expanding +430 bps from 21.6% (FY26E) to 25.9% (FY31E).")
    add_bullet(doc, "**Pillar 3 — Valuation Leaves Zero Margin of Safety Under Higher-for-Longer Rates:** At $323.94 ($337.7B diluted market cap; $347.0B Core EV), GE trades at a +45% EV/EBITDA premium to our 7-peer aerospace propulsion/aftermarket median (20.3x) and comparable to smaller pure-play component monopolies (Howmet 29.6x, HEICO 34.1x) despite carrying negative-margin OE engine ramp exposure and $34.1B in legacy run-off LTC insurance liabilities. With 10-Year US Treasury yields at 4.94% (9.63% WACC), even a generous 22.0x FY2031E Exit Multiple DCF yields $332.55 (+2.7%), while Perpetuity Growth DCF ($212.99) and forward peer multiples ($270.70–$298.73) pull blended intrinsic value to $288.00.")
    add_bullet(doc, "**Pillar 4 — Transformational $11.75B CPP Acquisition & Capital Allocation Shift:** GE Aerospace's Q3 2026 agreement to acquire Consolidated Precision Products (CPP) for $11.75B (~$7B cash + ~$4.75B debt, closing H2 2027) strategically vertically integrates constrained precision castings, but absorbs ~1.2 years of FCF, lifts pro forma gross debt toward ~$24B, introduces antitrust scrutiny over rival OEM customers (Pratt & Whitney, Rolls-Royce), and may moderate near-term share buyback velocity.")

    add_section_heading(doc, "Balanced Risk Profile & Asymmetric Skew", level=2)
    add_body_p(doc, "While long-term secular tailwinds (Boeing/Airbus 42,000–44,000 20-year aircraft delivery forecasts, Pratt & Whitney GTF groundings extending CFM56 shop visits, NATO defense re-armament) remain formidable, investor positioning at 35x forward earnings creates an unfavorable **~1:3 risk/reward skew**: our Bull Case ($362.23; 10.7% 5Y CAGR, 29.0% EBIT margin, 25x exit multiple) implies just **+11.8% upside**, whereas our Bear Case ($217.89; air-traffic slowdown, casting/forging bottlenecks, multiple compression to 18x) exposes holders to **-32.7% downside**. Full categorized analysis of 11 company, industry, financial, and macroeconomic risks is detailed in Section 2.9.")

    # ========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # ========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Business, Management, Industry & Risks", level=1)
    add_body_p(doc, "This section incorporates our primary-source Company Research Report (GE_Research_Document_2026-11-28.md), grounded in GE Aerospace's FY2025 Form 10-K, Q3 2026 Form 10-Q, Q3 2026 Earnings Release, and 2026 Proxy Statement (DEF 14A).", italic=True, font_size=8.5)

    res_text = RESEARCH_MD.read_text(encoding="utf-8")
    # Extract from "## 1. COMPANY OVERVIEW" up to "## 10. DATA SOURCES"
    m_start = re.search(r'^## 1\. COMPANY OVERVIEW', res_text, re.M)
    m_end = re.search(r'^## 10\. DATA SOURCES', res_text, re.M)
    core_company_md = res_text[m_start.start():m_end.start()] if (m_start and m_end) else res_text
    # Demote Task 1 "## N." headings to "### 2.N" so Section 2 hierarchy is crisp
    core_company_md = re.sub(r'^## (\d+)\.\s+', r'### 2.\1 ', core_company_md, flags=re.M)
    core_company_md = re.sub(r'^### ', '#### ', core_company_md, flags=re.M)

    # Inject relevant Task 4 charts right into Company 101 sub-sections!
    # We'll split by "### 2." subsections and insert charts neatly after matching subsections
    sub_blocks = re.split(r'(?=^### 2\.\d+ )', core_company_md, flags=re.M)
    sub_chart_map = {
        "2.1 ": [("chart_05_services_vs_equipment_mix.png", "Figure 5 — Razor-and-Blade Economics: Recurring Services Mix (>71% of Adjusted Revenue)", "GE Aerospace FY2025 10-K, Q3 2026 10-Q & Analyst Model [ASSUMPTION]."),
                 ("chart_06_backlog_rpo_trajectory.png", "Figure 6 — Record $212B+ Backlog (RPO): 84% Multi-Decade Services Coverage", "GE Aerospace FY2025 10-K (p.72), Q3 2026 10-Q (p.4) & Model [ASSUMPTION].")],
        "2.4 ": [("chart_08_segment_margin_comparison.png", "Figure 8 — Segment Operating Margins: Commercial Engines & Services (~27%) vs. Defense & Propulsion (~13%)", "GE Aerospace FY2025 10-K (Note 25) & Q3 2026 10-Q (pp.5–6).")],
        "2.7 ": [("chart_18_peer_margin_benchmarking.png", "Figure 18 — Competitive Operating Benchmarking: EBITDA Margin & Revenue Growth vs. 7 Global Peers", "Yahoo Finance LTM financials & GE Q3 2026 10-Q (2026-11-27).")],
        "2.8 ": [("chart_15_tam_and_mro_market.png", "Figure 15 — Global Jet Engine ($88.9B -> $162.1B) & Engine MRO ($50.5B -> $74.6B) Addressable Markets", "TrendX Insights (Aug 2026) & Coherent Market Insights (Nov 2026).")],
    }
    for blk in sub_blocks:
        if not blk.strip():
            continue
        render_markdown_section(doc, blk)
        for prefix, clist in sub_chart_map.items():
            if blk.strip().startswith(f"### {prefix}"):
                for fn, cap, src in clist:
                    add_chart(doc, fn, cap, src)

    # ========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # ========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & FY2026 Guidance Calibration", level=2)
    add_body_p(doc, "Following the April 2024 spin-off of GE Vernova, GE Aerospace delivered accelerating top-line and earnings expansion across FY2024, FY2025, and 9M 2026. Adjusted Revenue (ex-run-off insurance) expanded +9.9% in FY2024 ($35.1B), +20.5% in FY2025 ($42.3B), and +23.2% YoY in 9M 2026 ($37.5B), driving LTM Q3 2026 Adjusted Revenue to $49.4B (Total GAAP Revenue: $52.6B). Core Aerospace Operating Profit climbed from $7.25B (20.7% margin) in FY2024 to $9.06B (21.4%) in FY2025 and $10.53B (21.3%) LTM Q3 2026. Management raised full-year 2026 guidance for the third time in October 2026 to ~19–20% Adjusted Revenue growth (~$50.4B–$50.8B), $10.9B–$11.0B Non-GAAP Operating Profit, $8.00–$8.10 Adjusted EPS, and $9.1B–$9.4B Non-GAAP Free Cash Flow.")
    add_body_p(doc, "Our FY2026E Base Case anchors tightly to this guidance: Adjusted Revenue of $50,585M (+19.5% YoY), Core Operating Profit of $10,924M (21.6% margin), Core EBITDA of $12,239M (24.2% margin), and Adjusted Diluted EPS of $7.84 (reflecting a conservative 18.0% effective tax rate vs. ~16.5% implied in guidance). Strictly GAAP CFOA less Net CapEx reaches $8,217M in FY2026E (before management's ~$0.9B–$1.1B non-GAAP separation/pension cash adjustments included in its $9.1B–$9.4B FCF* definition).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Core Adjusted Revenue (ex-Insurance) & Annual Growth Trajectory (FY2023A–FY2031E)",
              "GE Aerospace FY2025 10-K, Q3 2026 10-Q & Analyst Base Case Model [ASSUMPTION].")

    add_section_heading(doc, "3.2 Segment & Geographic Projection Assumptions [ASSUMPTION]", level=2)
    add_body_p(doc, "Our 5-year forward model (FY2027E–FY2031E) is built bottom-up by segment and revenue type in the Revenue Model tab of GE_Financial_Model_2026-11-28.xlsx:")
    add_bullet(doc, "**CES Services (Commercial Aftermarket — 59% of FY25 Adj. Rev):** Modeled at +22.0% in FY26E, decelerating smoothly to +12.0% in FY27E (matching management's October 2026 low-double-digit outlook), +10.5% in FY28E, +9.0% in FY29E, +8.0% in FY30E, and +7.0% in FY31E. Growth combines +20%+ annual LEAP shop-visit expansion, an extended CFM56 overhaul plateau through 2028, GEnx widebody maturity, and +5%–6% annual spare-parts catalog pricing.")
    add_bullet(doc, "**CES Equipment (Commercial OE — 20% of FY25 Adj. Rev):** Modeled at +22.5% in FY26E, +11.5% in FY27E, +9.5% in FY28E, +8.0% in FY29E, +6.5% in FY30E, and +5.0% in FY31E as LEAP deliveries scale above 2,200+/yr and GEnx/GE9X widebody deliveries accelerate.")
    add_bullet(doc, "**Defense & Propulsion Technologies (DPT — 25% of FY25 Adj. Rev):** DPT Equipment grows +13.5% in FY26E moderating to +5.0%–8.5% (FY27E–FY31E) supported by a +22% YTD jump in DPT backlog ($31.4B as of Q3 2026); DPT Services compounds steadily at +5.0%–7.0%.")
    add_bullet(doc, "**Margin & Cost Structure Drivers:** Cost of Equipment improves gradually from 101.8% of equipment revenue (FY26E) to 98.5% (FY31E) as LEAP manufacturing learning curves offset early GE9X launch dilution; Cost of Services improves -240 bps from 55.0% (FY26E) to 52.6% (FY31E) on pricing and FLIGHT DECK repair productivity; SG&A leverages -110 bps from 8.9% to 7.8%; company-funded R&D holds steady at 3.6% of Adjusted Revenue (~$2.7B by FY31E) to fund RISE and XA102. Stock-Based Compensation (~0.9% of revenue) is retained as a real operating expense inside Core EBIT and EBITDA.")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Operating Segment Revenue Build: Equipment vs. Services (FY2023A–FY2031E)",
              "GE Aerospace FY2025 10-K (Note 25), Q3 2026 10-Q & Analyst Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Consolidated GAAP Revenue by Geographic Region (FY2023A–FY2031E)",
              "GE Aerospace FY2025 10-K (Note 25, p.71); FY2026E–FY2031E mix [ASSUMPTION].")

    # Extracted Income Statement Table (FY2023A – FY2031E, compact 8 cols: 23A, 24A, 25A, 26E, 27E, 28E, 29E, 31E)
    is_cols = [2, 3, 4, 6, 7, 8, 9, 11]
    is_hdrs = ["Income Statement ($M, exc. EPS)"] + [ws_is.cell(5, c).value for c in is_cols]
    is_tbl_rows = [
        ["Sales of Equipment"] + [fmt_m(ws_is.cell(6, c).value) for c in is_cols],
        ["Sales of Services"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["Adjusted Revenue (ex-Insurance)"] + [fmt_m(ws_is.cell(8, c).value) for c in is_cols],
        ["Run-off Insurance Revenue"] + [fmt_m(ws_is.cell(9, c).value) for c in is_cols],
        ["Total GAAP Revenue"] + [fmt_m(ws_is.cell(10, c).value) for c in is_cols],
        ["Aerospace Gross Profit (ex-Ins.)"] + [fmt_m(ws_is.cell(13, c).value) for c in is_cols],
        ["  Aerospace Gross Margin %"] + [fmt_pct(ws_is.cell(14, c).value) for c in is_cols],
        ["SG&A Expense"] + [fmt_m(ws_is.cell(16, c).value) for c in is_cols],
        ["Research & Development"] + [fmt_m(ws_is.cell(17, c).value) for c in is_cols],
        ["Core Aerospace Operating Profit"] + [fmt_m(ws_is.cell(32, c).value) for c in is_cols],
        ["  Core Operating Margin %"] + [fmt_pct(ws_is.cell(33, c).value) for c in is_cols],
        ["Core Aerospace EBITDA"] + [fmt_m(ws_is.cell(35, c).value) for c in is_cols],
        ["  Core EBITDA Margin %"] + [fmt_pct(ws_is.cell(36, c).value) for c in is_cols],
        ["GAAP Cont. Net Income (Attr.)"] + [fmt_m(ws_is.cell(27, c).value) for c in is_cols],
        ["Adjusted Net Income (Non-GAAP)"] + [fmt_m(ws_is.cell(38, c).value) for c in is_cols],
        ["Diluted Shares (Millions)"] + [f"{ws_is.cell(28, c).value:,.1f}" for c in is_cols],
        ["GAAP Continuing Diluted EPS"] + [fmt_px(ws_is.cell(29, c).value) for c in is_cols],
        ["Adjusted Diluted EPS (Non-GAAP)"] + [fmt_px(ws_is.cell(39, c).value) for c in is_cols],
    ]
    add_styled_table(doc, is_hdrs, is_tbl_rows, right_align_from=1, highlight_rows=[2, 4, 9, 11, 17], font_pt=7.5)

    add_chart(doc, "chart_10_gross_and_operating_margins.png",
              "Figure 10 — Core Aerospace Gross, EBITDA & Operating Margin Expansion (FY2023A–FY2031E)",
              "GE Aerospace SEC Filings & Analyst Base Case Model [ASSUMPTION] (SBC retained in EBIT).")
    add_chart(doc, "chart_11_ebitda_and_eps_trajectory.png",
              "Figure 11 — Core Aerospace EBITDA ($B) & Adjusted Diluted EPS ($/sh) Trajectory",
              "GE Aerospace SEC Filings & Analyst Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png",
              "Figure 12 — Cash Generation Profile: CFOA, Free Cash Flow & FCF Margin (FY2023A–FY2031E)",
              "GE Aerospace FY2025 10-K, Q3 2026 10-Q & Analyst Base Case Model [ASSUMPTION].")

    add_section_heading(doc, "3.3 Balance Sheet Strength, Liquidity & Capital Allocation", level=2)
    add_body_p(doc, "GE Aerospace carries a fortress investment-grade balance sheet upgraded by Moody's to A2 (Positive) in February 2026 and affirmed by S&P at A- (Positive) in April 2026. As of September 30, 2026, Total Gross Debt stood at $19,326M ($2,335M short-term incl. $480M commercial paper + $16,991M long-term senior/subordinated notes, 65% maturing after 2030) against $10,264M in operating cash and short-term time deposits ($8,764M cash/equivalents + $1,500M time deposits >3 months, excluding $784M run-off insurance cash and $735M discontinued ops cash), yielding Net Debt of just $9,062M (~0.77x LTM Core EBITDA). On a standalone organic basis (excluding the unclosed $11.75B CPP deal), GE transitions to net cash in FY2027E even while funding $5.0B+/yr in buybacks and +10%/yr dividend growth. Upon H2 2027 CPP closing (~$7B cash + ~$4.75B new debt), pro forma net leverage remains comfortably investment grade at <1.5x EBITDA.")

    add_chart(doc, "chart_25_capital_allocation_and_net_debt.png",
              "Figure 25 — Standalone Balance Sheet Deleveraging: Gross Debt, Operating Cash & Net Debt",
              "GE Aerospace FY2025 10-K, Q3 2026 10-Q & Standalone Model [ASSUMPTION] (ex-CPP deal).")
    add_chart(doc, "chart_26_debt_maturity_profile.png",
              "Figure 26 — Well-Laddered Long-Term Debt Maturity Schedule (FY2025 10-K Note 10)",
              "GE Aerospace FY2025 Form 10-K, Note 10 Borrowings (p.51).")

    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, "Our workbook incorporates a single live Case selector (Scenarios!B4) toggling simultaneously across all 9 tabs:")
    add_bullet(doc, "**Bear Case (Case = 1, 20% probability):** Global air-traffic slowdown and persistent casting/forging bottlenecks cap 5Y Adjusted Revenue CAGR at 5.5% ($65.3B by FY31E); Core Operating Margin plateaus at 22.7%; exit multiple compresses to 18.0x → Blended 12M Value **$217.89 (-32.7%)**.")
    add_bullet(doc, "**Base Case (Case = 2, 60% probability):** Sustained low-double-digit to high-single-digit commercial services growth delivers 8.4% 5Y CAGR ($75.7B by FY31E), 25.9% Core Operating Margin, and 22.0x exit multiple → Blended 12M Value **$287.81 (-11.2%)**.")
    add_bullet(doc, "**Bull Case (Case = 3, 20% probability):** Extended Pratt & Whitney GTF groundings, strong +7% aftermarket pricing, and rapid FLIGHT DECK leverage lift 5Y CAGR to 10.7% ($85.3B by FY31E), 29.0% Core Operating Margin, and 25.0x exit multiple → Blended 12M Value **$362.23 (+11.8%)**.")

    add_chart(doc, "chart_14_scenario_revenue_and_ebit.png",
              "Figure 14 — Bear / Base / Bull Scenario Operating Comparison (FY2026E–FY2031E)",
              "GE_Financial_Model_2026-11-28.xlsx (Scenarios tab) [ASSUMPTION].")

    # ========================================================================
    # SECTION 4: VALUATION ANALYSIS (INTEGRATED FROM TASK 3 + CHARTS)
    # ========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & Investment Recommendation", level=1)

    val_text = VAL_MD.read_text(encoding="utf-8")
    vm_start = re.search(r'^## 1\. EXECUTIVE VALUATION SUMMARY', val_text, re.M)
    core_val_md = val_text[vm_start.start():] if vm_start else val_text
    core_val_md = re.sub(r'^## (\d+)\.\s+', r'### 4.\1 ', core_val_md, flags=re.M)
    core_val_md = re.sub(r'^### ', '#### ', core_val_md, flags=re.M)

    val_blocks = re.split(r'(?=^### 4\.\d+ )', core_val_md, flags=re.M)
    val_chart_map = {
        "4.1 ": [("chart_32_valuation_football_field.png", "Figure 32 — GE Aerospace Valuation Football Field (Diamond = Base Case Midpoint)", "GE_Financial_Model_2026-11-28.xlsx (Valuation Summary) & Yahoo Finance (2026-11-27).")],
        "4.3 ": [("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — DCF Enterprise-to-Equity Value Bridge Waterfall (Exit Multiple Method)", "GE_Financial_Model_2026-11-28.xlsx (DCF tab, Q3 2026 10-Q bridge)."),
                 ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF 5×5 Valuation Sensitivity Heatmaps (Perpetuity & Exit Multiple)", "GE_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT sensitivity grids).")],
        "4.4 ": [("chart_31_peer_multiples_bar.png", "Figure 31 — Peer Trading Multiples Comparison (LTM EV/EBITDA & Forward P/E)", "Yahoo Finance (2026-11-27) & GE_Financial_Model_2026-11-28.xlsx."),
                 ("chart_30_comps_growth_vs_multiple.png", "Figure 30 — Relative Valuation Scatter: LTM EV/EBITDA vs. EBITDA Margin", "Yahoo Finance (2026-11-27) & Comparable Companies tab.")],
        "4.5 ": [("chart_33_scenario_implied_prices.png", "Figure 33 — Bear, Base, Bull & Probability-Weighted Implied Share Prices vs. Current", "GE_Financial_Model_2026-11-28.xlsx (Valuation Summary tab).")],
    }
    for blk in val_blocks:
        if not blk.strip():
            continue
        render_markdown_section(doc, blk)
        for prefix, clist in val_chart_map.items():
            if blk.strip().startswith(f"### {prefix}"):
                for fn, cap, src in clist:
                    add_chart(doc, fn, cap, src)

    # ========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BALANCE SHEET & CASH FLOW)
    # ========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Tables", level=1)

    add_section_heading(doc, "A.1 Consolidated Balance Sheet (FY2024A–FY2031E, Standalone Post-Spin)", level=2)
    bs_cols = [2, 3, 4, 5, 6, 7, 9, 10]
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in bs_cols]
    bs_rows = [
        ["Cash, Equivalents & Restr. Cash"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Current Receivables"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in bs_cols],
        ["Contract & Other Current Assets"] + [fmt_m((ws_bs.cell(9, c).value or 0) + (ws_bs.cell(10, c).value or 0)) for c in bs_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in bs_cols],
        ["Run-off Insurance Inv. Securities"] + [fmt_m(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Property, Plant & Equipment — Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in bs_cols],
        ["Goodwill & Intangibles — Net"] + [fmt_m((ws_bs.cell(14, c).value or 0) + (ws_bs.cell(15, c).value or 0)) for c in bs_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(21, c).value) for c in bs_cols],
        ["Short-Term Borrowings"] + [fmt_m(ws_bs.cell(24, c).value) for c in bs_cols],
        ["Accounts Payable"] + [fmt_m(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Progress Coll. & Contract Liab."] + [fmt_m((ws_bs.cell(26, c).value or 0) + (ws_bs.cell(27, c).value or 0)) for c in bs_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in bs_cols],
        ["Long-Term Borrowings"] + [fmt_m(ws_bs.cell(32, c).value) for c in bs_cols],
        ["Run-off Insurance Liabilities"] + [fmt_m(ws_bs.cell(33, c).value) for c in bs_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(38, c).value) for c in bs_cols],
        ["TOTAL EQUITY (incl. NCI)"] + [fmt_m(ws_bs.cell(47, c).value) for c in bs_cols],
        ["Balance Check (Assets - L&E)"] + [f"${ws_bs.cell(49, c).value:,.1f}" for c in bs_cols],
        ["Total Gross Debt"] + [fmt_m(ws_bs.cell(54, c).value) for c in bs_cols],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(56, c).value) for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, right_align_from=1, highlight_rows=[8, 15, 16, 17, 19], font_pt=7.3)

    add_section_heading(doc, "A.2 Consolidated Cash Flow Statement (FY2023A–FY2031E)", level=2)
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value for c in is_cols]
    cf_rows = [
        ["Net Income (Continuing Ops)"] + [fmt_m(ws_cf.cell(6, c).value) for c in is_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in is_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in is_cols],
        ["Working Capital Cash Impact"] + [fmt_m(ws_cf.cell(16, c).value) for c in is_cols],
        ["Cash from Operations (CFOA)"] + [fmt_m(ws_cf.cell(17, c).value) for c in is_cols],
        ["Net Capital Expenditures"] + [fmt_m(ws_cf.cell(21, c).value) for c in is_cols],
        ["Cash from Investing (CFI)"] + [fmt_m(ws_cf.cell(23, c).value) for c in is_cols],
        ["Net LT Debt Issuance / (Repay)"] + [fmt_m(ws_cf.cell(26, c).value) for c in is_cols],
        ["Share Repurchases (Treasury)"] + [fmt_m(ws_cf.cell(27, c).value) for c in is_cols],
        ["Common Dividends Paid"] + [fmt_m(ws_cf.cell(28, c).value) for c in is_cols],
        ["Cash from Financing (CFF)"] + [fmt_m(ws_cf.cell(30, c).value) for c in is_cols],
        ["Free Cash Flow (CFOA - Net CapEx)"] + [fmt_m(ws_cf.cell(32, c).value) for c in is_cols],
        ["  FCF Margin (% of Adj. Rev.)"] + [fmt_pct(ws_cf.cell(33, c).value) for c in is_cols],
        ["Ending Cash & Restricted Cash"] + [fmt_m(ws_cf.cell(36, c).value) for c in is_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, right_align_from=1, highlight_rows=[4, 11, 13], font_pt=7.3)

    # ========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # ========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("GE Aerospace FY2025 Form 10-K (filed January 29, 2026) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/40545/000004054526000008/ge-20251231.htm"),
        ("GE Aerospace Q3 2026 Form 10-Q (filed October 20, 2026) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/40545/000004054526000064/ge-20260930.htm"),
        ("GE Aerospace Q3 2026 Earnings Release Form 8-K (filed October 20, 2026) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/40545/000004054526000063/ge3q2026earningsrelease.htm"),
        ("GE Aerospace 2026 Definitive Proxy Statement Form DEF 14A (filed March 12, 2026) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/40545/000004054526000018/ge-20260312.htm"),
        ("GE Aerospace Investor Relations & 2025 Annual Report", "https://www.geaerospace.com/investor-relations/annual-report"),
        ("GE Aerospace GEnx-1B 50 Million Flight Hours Press Release (July 19, 2026)", "https://www.geaerospace.com/news/press-releases/genx-1b-engines-surpass-50-million-flight-hours"),
        ("United Airlines 300 GEnx Engine Selection Press Release (February 16, 2026)", "https://www.geaerospace.com/news/press-releases/united-airlines-selects-ge-aerospace-genx-engines-power-new-787-dreamliners"),
        ("Coherent Market Insights — Global Engine MRO Market Report (November 23, 2026)", "https://www.coherentmarketinsights.com/industry-reports/engine-mro-market"),
        ("TrendX Insights — Jet Engine Market 2026 Leaders & Sizing (August 30, 2026)", "https://trendxinsights.com/blogs/jet-engine-market-leaders-2026/"),
        ("Yahoo Finance Market Data (GE, RTX, RR.L, SAF.PA, MTX.DE, TDG, HWM, HEI, ^TNX; Close November 27, 2026)", "https://finance.yahoo.com/quote/GE"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2); p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("• "); r_b.bold = True; r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # ========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # ========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    add_body_p(doc, "**DRAFT STATUS — INTERNAL REVIEW ONLY:** This equity research initiating coverage report and all accompanying financial models, valuation workbooks, and charts are staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY**. This document has not been approved by a supervisory analyst or compliance officer and MUST NOT be distributed externally, published, or relied upon to execute securities transactions.")
    add_body_p(doc, "**NOT INVESTMENT ADVICE:** Nothing in this draft report constitutes personalized investment advice, legal or tax advice, or an offer or solicitation to buy, sell, or hold any security (including shares or debt obligations of General Electric Company / GE Aerospace or any comparable peer). Any investment decision requires independent judgment, verification of live market conditions, and consideration of specific portfolio objectives and risk tolerances.")
    add_body_p(doc, "**METHODOLOGY, ASSUMPTIONS & NON-GAAP RECONCILIATIONS:** Historical financial data are sourced from primary U.S. SEC filings (Form 10-K, Form 10-Q, Form 8-K, Form DEF 14A) and verified public market feeds as cited throughout. Forward projections, WACC parameters, terminal growth rates, and valuation weights represent explicit analytical estimates tagged `[ASSUMPTION]` and are subject to substantial forecasting uncertainty. GAAP and Non-GAAP metrics (including GE Aerospace's Adjusted Revenue excluding run-off insurance operations, Non-GAAP Operating Profit, Adjusted EPS, and Free Cash Flow) are explicitly separated and reconciled; Stock-Based Compensation is retained as a real economic expense in Core EBIT, EBITDA, and Unlevered Free Cash Flow.")
    add_body_p(doc, "**STANDARDIZED RATING SYSTEM:** Ratings reflect 12-month expected share price return relative to current market price as of the report date: **Buy** (>= +15.0%), **Hold** (-10.0% to +15.0%), and **Sell** (<= -10.0%). Target prices and ratings may change without notice upon new earnings, regulatory rulings, M&A developments (including the pending Consolidated Precision Products transaction), or interest-rate shifts.")

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    s_hdrs = ["Lead Research Analyst", "Supervisory / Compliance Review", "Draft Date"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 28, 2026"]
    for j in range(3):
        c0 = sign_tbl.cell(0, j); set_cell_shading(c0, LT_BLUE_HEX); set_cell_margins(c0)
        p0 = c0.paragraphs[0]; r0 = p0.add_run(s_hdrs[j]); r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = NAVY_RGB
        c1 = sign_tbl.cell(1, j); set_cell_shading(c1, "FFFFFF"); set_cell_margins(c1)
        p1 = c1.paragraphs[0]; r1 = p1.add_run(s_vals[j]); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
