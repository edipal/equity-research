#!/usr/bin/env python3
"""
Broadcom Inc. (AVGO) — Task 5 Institutional Initiating Coverage Report Assembly (.docx)
Reads live cached values from LibreOffice-recalculated AVGO_Financial_Model_2026-11-28.xlsx (data_only=True),
integrates Task 1 prose verbatim into native Word styles, embeds all 22 300-DPI charts (<= 6.0" width),
and includes clickable Data Sources and mandatory Disclosures & Important Disclaimers appendices.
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

MODEL_PATH = Path("research/companies/AVGO/models/AVGO_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/AVGO/reports/AVGO_Research_Document_2026-11-28.md")
VALUATION_MD = Path("research/companies/AVGO/reports/AVGO_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/AVGO/reports/charts")
OUT_DOCX = Path("research/companies/AVGO/reports/AVGO_Initiation_Report_2026-11-28.docx")

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` markdown cleanly into Word runs (zero raw markdown left)."""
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
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_h1(doc, text):
    p = doc.add_heading(level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    # Bottom accent border
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_heading(level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text):
    p = doc.add_heading(level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text, space_after=4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=9.5)
    return p


def add_bullet(doc, text, symbol="▪ "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(symbol)
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(9.5)
    r_sym.font.color.rgb = NAVY_RGB
    r_sym.bold = True
    add_formatted_runs(p, text, base_size=9.5)
    return p


def add_chart(doc, filename, caption, source, width_in=5.95):
    fpath = CHARTS_DIR / filename
    if not fpath.exists():
        raise FileNotFoundError(f"Missing chart: {fpath}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(caption)
    r_cap.font.name = "Calibri"; r_cap.font.size = Pt(9.5); r_cap.bold = True; r_cap.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fpath), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    r_src = p_src.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"; r_src.font.size = Pt(8.0); r_src.italic = True; r_src.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, source=None, font_size=8.2):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_b = i in bold_rows
        is_hi = i in highlight_rows
        bg = MEDBLUE_HEX if is_hi else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b or is_hi; r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.space_before = Pt(2); p_s.paragraph_format.space_after = Pt(6)
        r = p_s.add_run(f"Source: {source}")
        r.font.name = "Calibri"; r.font.size = Pt(7.8); r.italic = True; r.font.color.rgb = MUTED_RGB
    return tbl


def fmt_m(v):
    if v is None:
        return "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_p(v, d=1):
    if v is None:
        return "—"
    return f"{v*100:.{d}f}%"


def fmt_px(v):
    if v is None:
        return "—"
    return f"${v:,.2f}"


def fmt_x(v):
    if v is None:
        return "—"
    return f"{v:.1f}x"


def render_md_section(doc, md_text, start_heading, end_heading=None):
    """Extract a section from Task 1 Research Markdown and render verbatim into native Word styles."""
    pattern_start = re.compile(rf"^##\s+{re.escape(start_heading)}.*$", re.MULTILINE)
    m1 = pattern_start.search(md_text)
    if not m1:
        return
    body = md_text[m1.end():]
    if end_heading:
        pattern_end = re.compile(rf"^##\s+{re.escape(end_heading)}.*$", re.MULTILINE)
        m2 = pattern_end.search(body)
        if m2:
            body = body[:m2.start()]

    lines = body.strip().splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Markdown Table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            # Parse header and data rows (skip separator row index 1)
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            for tl in tbl_lines[2:]:
                cells = [c.strip().replace("**", "").replace("`", "") for c in tl.strip("|").split("|")]
                data_rows.append(cells)
            add_styled_table(doc, hdrs, data_rows, font_size=7.8)
            continue
        if line.startswith("#### "):
            add_h3(doc, line[5:].strip().replace("**", ""))
        elif line.startswith("### "):
            add_h2(doc, line[4:].strip().replace("**", ""))
        elif re.match(r"^\d+\.\s+", line):
            add_bullet(doc, line, symbol="")
        elif line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), symbol="▪ ")
        else:
            add_body(doc, line)
        i += 1


def main():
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

    md_research = RESEARCH_MD.read_text(encoding="utf-8")

    # Key live cached metrics from Excel
    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C15"].value)
    upside = float(ws_val["C16"].value)
    div_y = float(ws_val["C17"].value)
    tot_ret = float(ws_val["C18"].value)
    rating = str(ws_val["C19"].value)
    mcap_b = float(ws_dcf["C14"].value) / 1000.0
    ev_b = (float(ws_dcf["C14"].value) + float(ws_dcf["C15"].value) - float(ws_dcf["C18"].value)) / 1000.0
    wacc_v = float(ws_wacc["C30"].value)
    g_v = float(ws_dcf["C45"].value)
    perp_px = float(ws_dcf["C59"].value)
    em_px = float(ws_dcf["C70"].value)
    prob_ev = float(ws_val["G26"].value)

    doc = Document()

    # Configure page setup (Letter, 0.75" margins => 7.0" usable width; charts capped <= 6.0" per rule!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = False

        # Running header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("BROADCOM INC. (NASDAQ: AVGO)  |  INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = MUTED_RGB

        # Running footer with PAGE of NUMPAGES
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 28, 2026   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.5); r1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.5); r2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Top Draft Banner Box
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.rows[0].cells[0]
    bc.width = Inches(7.0)
    shade_cell(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.bold = True; br.font.color.rgb = WHITE_RGB

    # Masthead Table (Left: Title & Analyst Block | Right: Rating & Target Box)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.rows[0].cells[0], mast.rows[0].cells[1]
    c_l.width = Inches(4.55); c_r.width = Inches(2.45)
    shade_cell(c_l, NAVY_HEX); shade_cell(c_r, LTBLUE_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_r, top=80, bottom=80, left=90, right=90)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2)
    r = pl.add_run("INITIATING COVERAGE\n"); r.font.name = "Calibri"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r = pl.add_run("Broadcom Inc. (NASDAQ: AVGO)\n"); r.font.name = "Calibri"; r.font.size = Pt(16.5); r.bold = True; r.font.color.rgb = WHITE_RGB
    r = pl.add_run("Custom AI Silicon Dominance Meets Near-Term TPU & Financing Overhangs; Initiate at HOLD ($333 PT)\n")
    r.font.name = "Calibri"; r.font.size = Pt(9.2); r.italic = True; r.font.color.rgb = WHITE_RGB
    r = pl.add_run("Date: November 28, 2026  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nSector: Semiconductors, AI Networking & Enterprise Infrastructure Software")
    r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    for lbl, val, bld, col in [
        ("RATING: ", f"{rating}\n", True, NAVY_RGB),
        ("12M Target Price: ", f"${tgt_px:,.2f}\n", True, NAVY_RGB),
        ("Current Price (Nov 27): ", f"${cur_px:,.2f}\n", True, DARK_RGB),
        ("Implied Price Upside: ", f"{upside*100:+.1f}%\n", False, DARK_RGB),
        ("Expected Total Return: ", f"{tot_ret*100:+.1f}% (incl. {div_y*100:.2f}% div)\n", True, NAVY_RGB),
        ("52-Week Range: ", "$278.00 – $495.00\n", False, DARK_RGB),
        ("Market Cap / EV: ", f"${mcap_b:,.0f}B / ${ev_b:,.0f}B\n", False, DARK_RGB),
        ("Next Catalyst: ", "Q4 FY26 Earnings (Dec 9, 2026)", True, RED_RGB),
    ]:
        rl = pr.add_run(lbl); rl.font.name = "Calibri"; rl.font.size = Pt(8.3); rl.bold = True; rl.font.color.rgb = DARK_RGB
        rv = pr.add_run(val); rv.font.name = "Calibri"; rv.font.size = Pt(8.5 if bld else 8.3); rv.bold = bld; rv.font.color.rgb = col

    # Compact Investment Highlights (4 quantified ■ bullets)
    p_hd = doc.add_paragraph()
    p_hd.paragraph_format.space_before = Pt(6); p_hd.paragraph_format.space_after = Pt(2)
    r_hd = p_hd.add_run("INVESTMENT SUMMARY & KEY TAKEAWAYS")
    r_hd.font.name = "Calibri"; r_hd.font.size = Pt(10); r_hd.bold = True; r_hd.font.color.rgb = NAVY_RGB

    for btxt in [
        f"**Initiate Coverage at {rating} with a ${tgt_px:.0f} 12-Month Target Price ({upside*100:+.1f}% Upside / {tot_ret*100:+.1f}% Total Return):** Broadcom is the defining dual-engine infrastructure franchise of the AI era, pairing a ~70%–80% custom AI accelerator (XPU) co-design share and merchant AI Ethernet near-monopoly with an 80%+ margin VMware Cloud Foundation software engine. Yet after a 37% pullback from its $495 peak, our strict SBC-expensed Perpetuity DCF ($312.64 at 10.56% WACC) shows balanced risk/reward ahead of December 9 Q4 earnings.",
        "**$179.2B RPO & $126.8B Supply Commitments Anchor Explosive AI Scale:** Q3 FY2026 AI semiconductor revenue jumped +221% YoY to $16.7B (Q4 guided to $21.7B, an $86.8B annualized run-rate), putting FY2026E consolidated revenue on track for $105.9B (+65.7% YoY) and Base Case FY2027E for $165.9B (+56.7%) across Google, Meta, OpenAI (10 GW), Anthropic (3.5 GW), Apple, and ByteDance.",
        "**Near-Term Controversies Warrant Discipline:** Rising top-5 customer concentration (~50% of 9M FY26 revenue), November 20 supply-chain reports of a ~20% Google 2027 TPU 8i trim toward MediaTek, HBM gross-margin dilution (75% → 73% → 70.5% cash GM), and $72.5B+ in off-balance-sheet AI XPV / SPV lease backstops temper near-term multiple expansion.",
        f"**Actionable Entry Zone ($265–$280):** Our blended target (${tgt_px:.0f} = 50% Perpetuity DCF $312.64 / 30% Peer EV/EBITDA $367.66 / 20% Fwd P/E $332.06; probability-weighted scenario EV ${prob_ev:.2f}) points to compelling Buy asymmetry on pullbacks toward $265–$280 (+19%–26% upside).",
    ]:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Inches(0.18); p_b.paragraph_format.first_line_indent = Inches(-0.14)
        p_b.paragraph_format.space_before = Pt(0); p_b.paragraph_format.space_after = Pt(2.2); p_b.paragraph_format.line_spacing = 1.06
        rs = p_b.add_run("■ "); rs.font.name = "Calibri"; rs.font.size = Pt(8.5); rs.font.color.rgb = NAVY_RGB
        add_formatted_runs(p_b, btxt, base_size=8.4)

    # Page 1 Figure 1 Stock Chart (compact height so entire Page 1 + 10-row summary table fit on Page 1!)
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(2); p_f1.paragraph_format.space_after = Pt(1)
    p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.85))

    # Page 1 Financial Summary Table (FY2024A–FY2028E directly from Excel)
    p1_cols = [3, 4, 6, 7, 8]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Summary Financials ($M, ex. EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Consolidated Net Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(12, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(37, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA"] + [fmt_m(ws_is.cell(40, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(33, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(42, c).value) for c in p1_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(28, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (at $312.34)"] + [fmt_x((ev_b*1000)/float(ws_is.cell(37, c).value)) for c in p1_cols],
    ]
    t_p1 = add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 6, 7, 8}, highlight_rows={0, 8},
                            source="Broadcom SEC Filings (FY24A–FY25A) & Analyst Financial Model [ASSUMPTION] (FY26E–FY28E).", font_size=7.4)
    for row_obj in t_p1.rows:
        for cell in row_obj.cells:
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE SNAPSHOT
    # =========================================================================
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    p_tn = doc.add_paragraph()
    rn = p_tn.add_run("Note: Table of Contents page numbers populate automatically upon PDF export / Word field update.")
    rn.font.name = "Calibri"; rn.font.size = Pt(8); rn.italic = True; rn.font.color.rgb = MUTED_RGB

    add_h2(doc, "Executive Snapshot: Valuation & Scenario Matrix")
    snap_hdrs = ["Scenario / Metric", "Probability", "FY26–31 Rev CAGR", "FY31E EBIT Margin", "Perpetuity DCF", "Blended Target", "vs. $312.34"]
    snap_rows = [
        ["Bear Case (Case = 1)", "25%", fmt_p(ws_val["C23"].value), fmt_p(ws_val["D23"].value), fmt_px(ws_val["E23"].value), fmt_px(ws_val["F23"].value), fmt_p(float(ws_val["F23"].value)/cur_px - 1)],
        ["Base Case (Case = 2)", "50%", fmt_p(ws_val["C24"].value), fmt_p(ws_val["D24"].value), fmt_px(ws_val["E24"].value), fmt_px(ws_val["F24"].value), fmt_p(float(ws_val["F24"].value)/cur_px - 1)],
        ["Bull Case (Case = 3)", "25%", fmt_p(ws_val["C25"].value), fmt_p(ws_val["D25"].value), fmt_px(ws_val["E25"].value), fmt_px(ws_val["F25"].value), fmt_p(float(ws_val["F25"].value)/cur_px - 1)],
        ["Probability-Weighted Expected Value", "100%", "—", "—", "—", fmt_px(ws_val["G26"].value), fmt_p(float(ws_val["G26"].value)/cur_px - 1)],
    ]
    add_styled_table(doc, snap_hdrs, snap_rows, bold_rows={1, 3}, highlight_rows={1, 3},
                     source="Broadcom Analyst Financial Model (Valuation Summary & Scenarios tabs [ASSUMPTION]).", font_size=8.2)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY DEBATES
    # =========================================================================
    add_h1(doc, "1. INVESTMENT THESIS & KEY DEBATES")
    add_body(doc,
        f"We initiate coverage of **Broadcom Inc. (NASDAQ: AVGO)** with a **{rating}** rating and a 12-month target price of **${tgt_px:,.2f}**, "
        f"implying **{upside*100:+.1f}%** price appreciation and **{tot_ret*100:+.1f}%** expected total return (including the $2.60/share annualized cash dividend, "
        f"{div_y*100:.2f}% yield) from the November 27, 2026 closing price of **${cur_px:,.2f}**. Over the past two years, Broadcom has transformed from a mature "
        "semiconductor consolidator into the indispensable silicon and networking co-design partner to the world's largest hyperscalers and frontier AI laboratories, "
        "while simultaneously turning its $69 billion VMware acquisition into an 83.7% operating-margin recurring private-cloud software powerhouse."
    )
    add_body(doc,
        "Our **HOLD** stance is strictly a valuation and risk-reward call — not a critique of franchise quality (we rate Broadcom's economic moat **4.8/5.0** and "
        "secular growth prospects **4.6/5.0**). Even after correcting 37% from its June 2026 peak of $495.00, Broadcom's $1.54 trillion fully diluted market capitalization "
        "already prices in rapid multi-year AI scaling under today's elevated **4.94% 10-year U.S. Treasury yield** (`10.56%` WACC) when Stock-Based Compensation "
        "($8.5B LTM, rising to $12.5B by FY2031E) is properly treated as a real economic expense. Ahead of the December 9, 2026 Q4 FY2026 earnings release — where management "
        "must address the November 20 supply-chain report of a ~20% Google 2027 TPU 8i trim toward MediaTek and clarify $72.5B+ in off-balance-sheet AI XPV / SPV lease "
        "backstop commitments — we recommend patience, viewing pullbacks toward **$265–$280/share** as an attractive **BUY** entry point."
    )

    add_h2(doc, "Four Core Investment Pillars")
    add_bullet(doc, "**Pillar 1 — Structural Custom AI Silicon (XPU) & Ethernet Interconnect Dominance:** Broadcom controls an estimated 70%–80% of the custom AI ASIC co-design market [ASSUMPTION], anchored by multi-generational agreements with Google (extended through 2031), Apple (extended through 2031), Meta Platforms, OpenAI (10 GW collaboration; first-gen 'Jalapeno' units shipped in Q3 FY2026), Anthropic (3.5 GW TPU compute starting 2027), and ByteDance. Q3 FY2026 AI semiconductor revenue jumped +221% YoY to $16.7B (73% XPUs, 27% AI Ethernet switching/optics), with Q4 guided to $21.7B (+236% YoY; $86.8B annualized run-rate), backed by **$179.2 billion in Remaining Performance Obligations (RPO)** and **$126.8 billion in unconditional purchase commitments** (Q3 FY2026 Form 10-Q).")
    add_bullet(doc, "**Pillar 2 — VMware Cloud Foundation (VCF) Recurring Cash-Flow Ballast:** Following the November 2023 VMware closing, Broadcom collapsed 168+ perpetual SKUs into four subscription suites led by VCF (VCF 9.1 shipped May 2026 with VMware Private AI Cloud and AgentMinder). Infrastructure Software reached $8,752M in Q3 FY2026 (+29% YoY) at an extraordinary **83.7% segment operating margin** (80.5% 9M FY2026), with ~15% VMware ARR growth and landmark 10-year enterprise renewals (NTT DOCOMO, FedEx).")
    add_bullet(doc, "**Pillar 3 — Exceptional Operating Leverage Offsetting HBM Mix Dilution:** While HBM3E/HBM4 pass-through content in custom XPUs compressed Non-GAAP gross margin by 210 bps sequentially to 75.0% in Q3 FY2026 (guided to ~73% in Q4 and modeled at 70.5% long-term cash GM [ASSUMPTION]), disciplined R&D and lean Global-2000 SG&A leverage drove Q3 GAAP operating margin to **53.9%** (+1,700 bps YoY) and LTM Free Cash Flow to **$39.4 billion** (44.2% FCF margin).")
    add_bullet(doc, "**Pillar 4 — Rapid Post-VMware Deleveraging & Disciplined Capital Allocation:** Broadcom retired all VMware acquisition term loans by July 2025, reducing gross leverage to **1.13x LTM GAAP EBITDA** ($59.4B carrying debt vs. $24.0B cash) and earning upgrades to **A- / A3 (Positive)** (Fitch affirmed Oct 27, 2026). Management has raised its annual dividend for **15 consecutive years** ($2.60/share for FY2026) while repurchasing $8.45B of stock in 9M FY2026. The June 2026 appointment of former Alphabet Chief Accounting Officer **Amie Thuener** as CFO further strengthens financial governance across complex AI infrastructure financing structures.")

    add_h2(doc, "Key Bull vs. Bear Debates Ahead of Q4 FY2026 Earnings (December 9, 2026)")
    add_body(doc,
        "**The Bull Debate:** Bulls emphasize that Q4 FY2026 AI semiconductor guidance ($21.7B = $86.8B annualized) already matches management's prior FY2027 SAM ceiling one full year early, before OpenAI's 1.3 GW (2027) and Anthropic's 3.5 GW ramps contribute meaningfully. With $52.7B in FY2027 and $73.0B in FY2028 unconditional foundry/HBM purchase commitments, bulls argue FY2027E–FY2028E revenue could exceed $180B–$250B+, supporting our Bull Case target of **$415–$433+** (and Exit-Multiple DCF of **$427–$645**)."
    )
    add_body(doc,
        "**The Bear Debate:** Bears highlight three tangible risks that triggered November's selloff: (1) escalating customer concentration (top 5 end customers ~50% of 9M FY2026 revenue) and hyperscaler multi-sourcing — underscored by Ming-Chi Kuo's November 20 report of Google cutting 2027 Broadcom TPU 8i units by 20% (~1M chips) toward MediaTek's TPU 8t; (2) **$72.5B+ in cumulative off-balance-sheet AI XPV / SPV lease backstop & residual value support obligations** ($29B Q3 10-Q + $43.5B Oct 26 8-K, plus $42B undrawn convertible note facility) exposing Broadcom to frontier AI lab credit cycles; and (3) valuation vulnerability under ~5% Treasury yields if hyperscaler AI capex pauses in FY2028–FY2029 (our Bear Case yields **$158.00 Perpetuity DCF / $219.47 Blended**)."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Prose + Inline Charts)
    # =========================================================================
    add_h1(doc, "2. COMPANY 101: BUSINESS MODEL, HISTORY, MANAGEMENT & MARKET")

    add_h2(doc, "2.1 Company Overview")
    render_md_section(doc, md_research, "1. COMPANY OVERVIEW", "2. COMPANY HISTORY")
    add_chart(doc, "chart_05_ai_quarterly_acceleration.png",
              "Figure 2: Quarterly AI Semiconductor Revenue Inflection (Q1 FY2025 – Q4 FY2026E Guide)",
              "Broadcom Q1 FY2025–Q3 FY2026 Form 8-K Earnings Releases & Management Guidance (2026-09-02).")

    add_h2(doc, "2.2 Company History & Strategic Evolution")
    render_md_section(doc, md_research, "2. COMPANY HISTORY", "3. MANAGEMENT TEAM")

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_section(doc, md_research, "3. MANAGEMENT TEAM", "4. PRODUCTS & SERVICES")

    add_h2(doc, "2.4 Products & Services Portfolio")
    render_md_section(doc, md_research, "4. PRODUCTS & SERVICES", "5. CUSTOMERS & GO-TO-MARKET")
    add_chart(doc, "chart_06_segment_operating_margins.png",
              "Figure 3: Reportable Segment Operating Margin Profile (Semiconductor Solutions vs. Infrastructure Software)",
              "Broadcom FY2025 Form 10-K Note 17 & Q3 FY2026 Form 10-Q Segment Reporting (before unallocated SBC & amortization).")

    add_h2(doc, "2.5 Customers, Concentration & Go-to-Market")
    render_md_section(doc, md_research, "5. CUSTOMERS & GO-TO-MARKET", "6. INDUSTRY OVERVIEW")
    add_chart(doc, "chart_15_rpo_and_purchase_commitments.png",
              "Figure 4: Forward AI Visibility ($179.2B RPO & $126.8B Purchase Commitments) vs. Off-Balance-Sheet Backstops",
              "Broadcom Q3 FY2026 Form 10-Q Notes 2 & 10 (2026-09-10), Form 8-K (2026-10-27), Fitch Ratings (2026-10-27).")

    add_h2(doc, "2.6 Industry Overview & Secular Drivers")
    render_md_section(doc, md_research, "6. INDUSTRY OVERVIEW", "7. COMPETITIVE LANDSCAPE")

    add_h2(doc, "2.7 Competitive Landscape & Moat Assessment")
    render_md_section(doc, md_research, "7. COMPETITIVE LANDSCAPE", "8. MARKET OPPORTUNITY")

    add_h2(doc, "2.8 Market Opportunity (TAM / SAM / SOM)")
    render_md_section(doc, md_research, "8. MARKET OPPORTUNITY", "9. RISK ASSESSMENT")

    add_h2(doc, "2.9 Comprehensive Risk Assessment (11 Categorized Risks)")
    render_md_section(doc, md_research, "9. RISK ASSESSMENT", "10. DATA SOURCES")

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS")

    add_h2(doc, "3.1 Revenue Trajectory & Segment Mix (FY2023A–FY2031E)")
    add_body(doc,
        "Broadcom's top-line profile has undergone a structural step-change driven first by the November 2023 VMware acquisition (which expanded Infrastructure Software "
        "from $7.6B in FY2023A to $27.0B in FY2025A) and subsequently by the custom AI silicon inflection (which propelled AI semiconductor revenue from ~$3.8B in FY2023A "
        "to $12.2B in FY2024A, $20.0B in FY2025A, and $57.6B in FY2026E based on 9M actuals of $35.9B plus Q4 guidance of $21.7B). In our Base Case [ASSUMPTION], "
        "consolidated net revenue grows from **$63.9B in FY2025A** and **$105.9B in FY2026E (+65.7%)** to **$165.9B in FY2027E (+56.7%)** and **$277.8B by FY2031E** "
        "(21.3% 5-year CAGR from FY2026E), with growth decelerating smoothly toward +5.8% in FY2031E as hyperscaler AI deployments mature into steady-state refresh cycles."
    )
    add_body(doc,
        "**Segment Forecast Drivers [ASSUMPTION]:** (1) **AI Semiconductors** grows +95% in FY2027E to $112.3B (+29% above the Q4 FY2026 $86.8B exit run-rate, incorporating "
        "OpenAI 1.3 GW and Anthropic 3.5 GW ramps net of a conservative haircut for reported Google TPU 8i share shifting to MediaTek), +38% in FY2028E to $155.0B "
        "(anchored by $73.0B in unconditional FY2028 purchase commitments), then decelerating to +16% / +9% / +6% in FY2029E–FY2031E; (2) **Non-AI Semiconductors** recovers "
        "modestly at +5.0% to +3.0% annually ($16.6B to $20.2B), balancing cyclical broadband/storage recovery against partial Apple Wi-Fi insourcing; and (3) **Infrastructure "
        "Software** expands +14% in FY2027E to $36.2B and moderates to +6% by FY2031E ($50.1B) as Global-10,000 VCF conversions mature and VMware Private AI add-ons scale."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 5: Consolidated Net Revenue ($B) & YoY Growth Rate (FY2023A–FY2031E Base Case)",
              "Broadcom SEC Filings (FY23A–FY25A), Q4 FY26 Guidance & Analyst Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 6: Revenue Mix by Segment & AI Disaggregation (Stacked Area, FY2023A–FY2031E)",
              "Broadcom Revenue Model tab (FY25 10-K Note 17, Q3 FY26 10-Q & Analyst Model [ASSUMPTION]).")

    # Segment & Geography Revenue Table (FY23A, FY25A, LTM Q3, FY26E, FY27E, FY29E, FY31E)
    rev_cols = [2, 4, 5, 6, 7, 9, 11]
    rev_hdrs = ["Revenue Breakdown ($M)"] + [ws_rev.cell(5, c).value for c in rev_cols]
    rev_rows = [
        ["AI Semiconductors (XPUs + AI Ethernet)"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Non-AI Semiconductors"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Total Semiconductor Solutions"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["Infrastructure Software (VMware VCF, CA, Symantec)"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["Total Consolidated Net Revenue"] + [fmt_m(ws_rev.cell(14, c).value) for c in rev_cols],
        ["  AI Semiconductors % of Total"] + [fmt_p(ws_rev.cell(16, c).value) for c in rev_cols],
        ["  United States (Shipment Basis)"] + [fmt_m(ws_rev.cell(22, c).value) for c in rev_cols],
        ["  China incl. Hong Kong"] + [fmt_m(ws_rev.cell(23, c).value) for c in rev_cols],
        ["  Singapore"] + [fmt_m(ws_rev.cell(24, c).value) for c in rev_cols],
        ["  Taiwan (disclosed FY25+)"] + [fmt_m(ws_rev.cell(25, c).value) for c in rev_cols],
        ["  Other Foreign Countries"] + [fmt_m(ws_rev.cell(26, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, bold_rows={2, 3, 4}, highlight_rows={4},
                     source="Broadcom FY2025 10-K, Q3 FY2026 10-Q & Analyst Revenue Model tab [ASSUMPTION FY26E–FY31E].", font_size=7.8)

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 7: Revenue by Geography — Shipment/Delivery Basis (FY2023A–FY2031E)",
              "Broadcom FY2025 Form 10-K Note 17 & Analyst Model [ASSUMPTION] (Revenue Model tab).")

    add_h2(doc, "3.2 Margin Structure, GAAP vs. Non-GAAP Reconciliation & Operating Leverage")
    add_body(doc,
        "A critical analytical nuance in Broadcom's P&L is the divergence between **Cash / Non-GAAP Gross Margin** and **GAAP Operating Margin**, alongside the large "
        "impact of **Stock-Based Compensation ($7.6B in FY2025A; $8.5B LTM Q3 FY2026)** and **VMware acquisition intangible amortization ($8.1B in FY2025A; $8.0B LTM)**. "
        "As custom AI XPUs — which incorporate substantial third-party HBM3E/HBM4 memory pass-through costs — expand from 31% of FY2025 revenue to 68%+ by FY2027E, "
        "we explicitly model **Cash / Ex-Amortization Gross Margin compressing from 77.3% in FY2025A and 74.5% in FY2026E to 70.5% across FY2028E–FY2031E** [ASSUMPTION]. "
        "Yet **GAAP Gross Margin actually expands from 67.8% (FY2025A) to 70.0% (FY2031E)** because non-cash VMware intangible amortization tapers down from $7.9B in FY2026E "
        "to $1.8B by FY2031E as the $26.3B net intangible balance runs off."
    )
    add_body(doc,
        "Simultaneously, Broadcom's centralized engineering and lean Global-2000 direct sales structure drive extraordinary operating leverage: even as GAAP R&D dollars "
        "nearly double from $11.0B (FY2025A) to $25.6B (FY2031E), R&D intensity declines from 17.2% to 9.2% of revenue, lifting **GAAP Operating (EBIT) Margin from 39.9% "
        "in FY2025A (48.0% LTM; 53.9% in Q3 FY2026) to 54.3% in FY2027E and 57.3% by FY2031E** — with **SBC strictly retained as a real operating expense**. "
        "We model a normalized **17.5% cash/effective tax rate** starting FY2027E (above the 15% Pillar Two global minimum tax floor, eliminating reliance on historical RSU vesting tax windfalls)."
    )

    add_chart(doc, "chart_08_gross_margin_vs_cash_gm.png",
              "Figure 8: GAAP Gross Margin vs. Cash/Ex-Amortization Gross Margin (FY2023A–FY2031E)",
              "Broadcom Income Statement tab (SEC Filings & Analyst Model [ASSUMPTION]).")
    add_chart(doc, "chart_10_ebit_ebitda_margins.png",
              "Figure 9: Margin Trajectory — GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Margins",
              "Broadcom Income Statement tab (GAAP & Non-GAAP bases explicitly separated).")
    add_chart(doc, "chart_23_rd_and_opex_leverage.png",
              "Figure 10: Operating Leverage — R&D & SG&A Dollars ($B) vs. R&D Intensity (% of Revenue)",
              "Broadcom Income Statement tab (GAAP OpEx includes SBC).")
    add_chart(doc, "chart_24_gaap_to_nongaap_bridge.png",
              "Figure 11: Explicit Reconciliation — GAAP EBIT to Non-GAAP Adjusted EBITDA (FY2025A, LTM, FY2027E)",
              "Broadcom Income Statement tab (SBC retained as economic expense in DCF UFCF).")
    add_chart(doc, "chart_11_gaap_vs_nongaap_eps.png",
              "Figure 12: GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2023A–FY2031E)",
              "Broadcom SEC Filings (split-adjusted) & Analyst Model [ASSUMPTION].")

    add_h2(doc, "3.3 Free Cash Flow, Deleveraging & Capital Allocation")
    add_body(doc,
        "Broadcom converts GAAP earnings into cash at an institutional-leading clip due to its fabless manufacturing model (CapEx of just 1.0%–2.0% of revenue) and "
        "upfront multi-year software subscription billings. LTM Q3 FY2026 Levered Free Cash Flow reached **$39.4 billion** (44.2% FCF margin), up from $26.9B in FY2025A "
        "and $19.4B in FY2024A. In our Base Case [ASSUMPTION], Levered FCF expands to **$53.3B in FY2026E, $82.3B in FY2027E, and $147.7B by FY2031E** (50%–53% FCF margin). "
        "This cash engine supports scheduled debt reduction ($59.4B carrying debt at Q3 FY2026 declining toward ~$35B by FY2031E, transitioning Broadcom to a massive net-cash "
        "balance sheet), a progressive dividend policy (~35% of prior-year FCF, extending its 15-year raise streak), and ongoing share repurchases offsetting RSU dilution."
    )
    add_chart(doc, "chart_12_fcf_and_conversion.png",
              "Figure 13: Levered Free Cash Flow ($B) & FCF Margin Trajectory (FY2023A–FY2031E)",
              "Broadcom Cash Flow Statement tab (SEC Filings & Analyst Model [ASSUMPTION]).")
    add_chart(doc, "chart_13_deleveraging_and_cash.png",
              "Figure 14: Post-VMware Deleveraging — Gross Debt, Cash & Net Debt / GAAP EBITDA",
              "Broadcom Balance Sheet tab (Balance Check = $0.00 across all 10 periods).")
    add_chart(doc, "chart_14_capital_returns_dividends_buybacks.png",
              "Figure 15: Shareholder Capital Returns — Progressive Dividends & Share Repurchases ($B)",
              "Broadcom Cash Flow Statement tab (SEC Filings & Analyst Model [ASSUMPTION]).")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_body(doc,
        "Because Broadcom's valuation is acutely sensitive to multi-year hyperscaler XPU demand, gross-margin resilience, and VCF retention, we model three integrated "
        "operating cases governed by a single workbook selector (`Scenarios!Case` = `1` Bear / `2` Base / `3` Bull). **Bear Case (25% probability):** Reflects a broader "
        "Google TPU 8i share shift to MediaTek, hyperscaler AI capex digestion in FY2029 (-5% AI decline), cash gross-margin compression to 68.0%, and VCF churn slowing software "
        "growth to 3%–6%, yielding FY2031E revenue of **$159.6B** (8.6% CAGR), FY2031E FCF of **$78.8B**, Perpetuity DCF of **$158.00**, and Blended Target of **$219.47**. "
        "**Bull Case (25% probability):** Captures unconstrained multi-GW execution across all 6+ custom XPU partners (OpenAI 10 GW, Anthropic 3.5 GW, Google, Meta, Apple), "
        "stronger Ethernet attach keeping cash GM at 72.5%, and rapid VMware Private AI Cloud upsells, driving FY2031E revenue to **$360.1B** (27.7% CAGR), FY2031E FCF to "
        "**$200.4B**, Perpetuity DCF to **$433.08**, and Blended Target to **$415.07**."
    )
    add_chart(doc, "chart_16_scenario_revenue_comparison.png",
              "Figure 16: Bear / Base / Bull Consolidated Revenue Scenarios (FY2026E–FY2031E)",
              "Broadcom Scenarios tab (live Case=1/2/3 runs [ASSUMPTION]).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    add_h1(doc, "4. VALUATION ANALYSIS")

    add_h2(doc, "4.1 WACC Build & Discounted Cash Flow (DCF) Valuation")
    add_body(doc,
        f"We derive Broadcom's **Weighted Average Cost of Capital (WACC) of {wacc_v*100:.2f}%** on a strict **gross-capitalization basis (`E + D + P`)** using "
        "the November 27, 2026 10-year U.S. Treasury yield of **4.94%**, a Blume-adjusted forward equity beta of **1.30** (`0.67 × 1.45` raw 5-year beta `+ 0.33 × 1.00`, "
        "reflecting Broadcom's ~30%+ recurring Infrastructure Software ballast [ASSUMPTION]), and an institutional implied US Equity Risk Premium of **4.50%** (`Ke = 10.79%`). "
        "Pre-tax cost of debt is **5.65%** (4.94% 10Y UST + 71 bps A-/A3 10-year IG spread; Fitch affirmed `A-` Positive Oct 27, 2026), yielding **4.66%** after-tax at our "
        "normalized **17.50%** marginal tax rate. Weighted across **$1,542.6B** fully diluted market cap (`4,939.0M` TSM shares = `4,774.0M` basic + `165.0M` unvested RSUs at $0 strike) "
        "and **$59.4B** carrying gross debt (`96.29%` equity / `3.71%` debt / `0.00%` preferred), WACC equals **10.56%** (closely aligned with S&P Global's 12.26% raw-beta WACC)."
    )

    # WACC Summary Table
    w_hdrs = ["WACC Component", "Value", "Source / Basis"]
    w_rows = [
        ["Risk-Free Rate (10Y US Treasury Yield)", fmt_p(ws_wacc["C6"].value, 2), "FRED / US Treasury (Nov 27, 2026)"],
        ["Levered Equity Beta (Blume-Adjusted)", f"{ws_wacc['C7'].value:.2f}", "0.67 × 1.45 Raw 5Y Beta + 0.33 × 1.00 [ASSUMPTION]"],
        ["Equity Risk Premium (US Implied ERP)", fmt_p(ws_wacc["C8"].value, 2), "Institutional Implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fmt_p(ws_wacc["C9"].value, 2), "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd)", fmt_p(ws_wacc["C13"].value, 2), "4.94% UST + 71bps A-/A3 IG Spread"],
        ["Normalized Marginal / Cash Tax Rate", fmt_p(ws_wacc["C14"].value, 2), "Blended US / Pillar Two Floor [ASSUMPTION]"],
        ["After-Tax Cost of Debt", fmt_p(ws_wacc["C15"].value, 2), "Kd × (1 - Tax Rate)"],
        ["Gross-Cap Weights (Equity / Debt / Preferred)", f"{ws_wacc['C24'].value*100:.2f}% / {ws_wacc['C25'].value*100:.2f}% / 0.00%", "Gross Cap E+D+P = $1,602,066M (Sum = 100.00%)"],
        ["Weighted Average Cost of Capital (WACC)", fmt_p(ws_wacc["C30"].value, 2), "Single Source of Truth Linked to DCF!C21"],
    ]
    add_styled_table(doc, w_hdrs, w_rows, bold_rows={3, 6, 8}, highlight_rows={8},
                     source="Broadcom Analyst Financial Model (WACC tab; Gross-Capitalization E+D+P convention).", font_size=8.0)

    add_body(doc,
        "Discounting five explicit forward fiscal years (**FY2027E–FY2031E**, since FY2026 ended November 1, 2026) using the **mid-year convention** (`t - 0.5`: `0.5` to `4.5`) "
        "and applying a **3.25% perpetuity terminal growth rate** [ASSUMPTION] (strictly below the 3.50% nominal GDP ceiling and well below WACC, discounted consistently at mid-year "
        "`N - 0.5 = 4.5`) produces a PV of Explicit UFCFs of **$411.5B** and PV of Terminal Value of **$1,168.0B** (**Implied EV = $1,579.6B**). Subtracting Q3 FY2026 carrying "
        "gross debt (**-$59.4B**; ASC 842 operating lease liabilities excluded to prevent double-counting since rent is expensed in EBIT) and adding cash (**+$24.0B**) yields "
        f"**Implied Equity Value of $1,544.1B**, or **${perp_px:,.2f}/share** (`+0.1%` vs. `$312.34`)."
    )
    add_body(doc,
        "**TV % of EV Diagnostic & Exit Multiple Cross-Check:** PV of Terminal Value represents **73.9% of EV** — slightly above the 50%–70% mature-company diagnostic benchmark "
        "(`validate_dcf.py` informational note). Per institutional discipline, we do **not** manipulate WACC or terminal growth to force TV/EV under 70%; rather, 73.9% reflects "
        "Broadcom's rapid multi-year AI scale-up pushing FY2031E UFCF ($130.0B) to 1.73x FY2027E UFCF ($75.0B). Notably, our Perpetuity TV implies a conservative end-of-year "
        "exit multiple of just **11.8x FY2031E GAAP EBITDA**. Cross-checking with our **Exit Multiple Method** (`17.5x` FY2031E GAAP EBITDA, strictly discounted at end-of-year "
        f"`(1+WACC)^5.0`) yields **${em_px:,.2f}/share** (`+36.8%` upside)."
    )

    # 5-Year UFCF Table directly from DCF tab
    ufcf_hdrs = ["DCF Unlevered FCF Build ($M)"] + [ws_dcf.cell(25, c).value for c in range(3, 8)]
    ufcf_rows = [
        ["Consolidated Net Revenue"] + [fmt_m(ws_dcf.cell(26, c).value) for c in range(3, 8)],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(28, c).value) for c in range(3, 8)],
        ["Less: Cash Taxes on EBIT (17.5%)"] + [fmt_m(-float(ws_dcf.cell(30, c).value)) for c in range(3, 8)],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(3, 8)],
        ["Plus: D&A (Excl. SBC)"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(3, 8)],
        ["Less: Capital Expenditures"] + [fmt_m(-float(ws_dcf.cell(34, c).value)) for c in range(3, 8)],
        ["Less: Change in Net Working Capital (ΔNWC)"] + [fmt_m(-float(ws_dcf.cell(35, c).value)) for c in range(3, 8)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(36, c).value) for c in range(3, 8)],
        ["Mid-Year Discount Factor (10.56% WACC)"] + [f"{ws_dcf.cell(39, c).value:.4f}" for c in range(3, 8)],
        ["Present Value of Unlevered FCF"] + [fmt_m(ws_dcf.cell(40, c).value) for c in range(3, 8)],
    ]
    add_styled_table(doc, ufcf_hdrs, ufcf_rows, bold_rows={3, 7, 9}, highlight_rows={7, 9},
                     source="Broadcom Analyst Financial Model (DCF tab; live links to 3-statement model; SBC expensed).", font_size=8.0)

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 17: DCF Enterprise-to-Equity Value Bridge (Perpetuity Growth Method)",
              "Broadcom Analyst DCF Model (DCF tab; Q3 FY2026 10-Q Gross Debt $59.4B & Cash $24.0B).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18: DCF 5×5 Sensitivity Heatmap — Implied Share Price ($/sh) Across WACC & Terminal Growth (g)",
              "Broadcom Analyst DCF Model (DCF tab live SUMPRODUCT sensitivity grid; center cell = $312.64).")

    add_h2(doc, "4.2 Comparable Company Analysis")
    add_body(doc,
        "We evaluate Broadcom relative to 7 institutional semiconductor, AI networking, and enterprise infrastructure software peers (`NVDA`, `AMD`, `MRVL`, `QCOM`, `ANET`, "
        "`CSCO`, `ORCL`; market data as of November 27, 2026 via S&P Global Market Intelligence). At `$312.34`, Broadcom trades at **16.1x FY2027E GAAP EBITDA** (discount to "
        "the **18.8x** peer LTM median) and **17.5x FY2027E Non-GAAP EPS** (slight discount to the **18.6x** peer Forward P/E median), despite generating a **57.7% LTM GAAP "
        "EBITDA margin** (second only to NVIDIA's 67.2% and nearly double the 30.9% peer median). Applying peer median multiples to Broadcom's FY2027E metrics yields "
        "**$367.66/share** on EV/EBITDA (`18.8x × $98.2B` FY27E GAAP EBITDA) and **$332.06/share** on Forward P/E (`18.6x × $17.82` FY27E Non-GAAP EPS)."
    )

    # Comparable Companies Table (incl. Max / 75th / Median / 25th / Min + AVGO)
    comp_hdrs = ["Company", "Ticker", "MCap ($B)", "EV ($B)", "LTM Rev ($B)", "EBITDA %", "EV/Rev", "EV/EBITDA", "Fwd P/E", "3Y Rev G"]
    comp_rows = []
    for r in list(range(6, 13)) + list(range(14, 19)) + [20]:
        name = ws_comp.cell(r, 1).value
        tkr = ws_comp.cell(r, 2).value or ""
        comp_rows.append([
            name, tkr,
            f"${ws_comp.cell(r,4).value/1000:,.1f}", f"${ws_comp.cell(r,7).value/1000:,.1f}",
            f"${ws_comp.cell(r,8).value/1000:,.1f}", fmt_p(ws_comp.cell(r,10).value),
            fmt_x(ws_comp.cell(r,11).value), fmt_x(ws_comp.cell(r,12).value),
            fmt_x(ws_comp.cell(r,13).value), fmt_p(ws_comp.cell(r,14).value),
        ])
    add_styled_table(doc, comp_hdrs, comp_rows, bold_rows={9, 12}, highlight_rows={9, 12},
                     source="S&P Global Market Intelligence via StockAnalysis (Nov 27, 2026) & Analyst Model (Comparable Companies tab).", font_size=7.4)

    add_chart(doc, "chart_30_peer_growth_vs_multiple.png",
              "Figure 19: Comparable Companies — Forward P/E vs. 3-Year Revenue Growth Map",
              "S&P Global Market Intelligence / StockAnalysis (Nov 27, 2026) & Analyst Model.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 20: Peer Trading Multiples Comparison — EV/EBITDA & Forward P/E",
              "S&P Global Market Intelligence / StockAnalysis (Nov 27, 2026) & Analyst Model.")

    add_h2(doc, "4.3 Valuation Summary, Blended Target Price & Rating")
    add_body(doc,
        f"Synthesizing intrinsic and relative methodologies — weighting **50% Perpetuity DCF ($312.64)**, **30% Trading Comps EV/EBITDA ($367.66)**, and "
        f"**20% Trading Comps Forward P/E ($332.06)** (assigning 0% weight to Precedent M&A since a $1.49T franchise is not a takeover target, and 0% to Exit-Multiple DCF "
        f"as a cross-check) — produces a **Blended 12-Month Target Price of ${tgt_px:,.2f}** (unrounded `$333.03`), representing **{upside*100:+.1f}% price upside** and "
        f"**{tot_ret*100:+.1f}% total return**, squarely within our standardized **`{rating}`** band (`-10%` to `+15%`). Our probability-weighted scenario cross-check "
        f"(25% Bear `$219.47` / 50% Base `$333.00` / 25% Bull `$415.07`) yields **${prob_ev:,.2f}**, corroborating our target."
    )

    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd. Base", "Upside"]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            ws_val.cell(r, 1).value, fmt_px(ws_val.cell(r, 2).value), fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value), fmt_p(ws_val.cell(r, 5).value, 0),
            fmt_px(ws_val.cell(r, 6).value), fmt_p(ws_val.cell(r, 7).value),
        ])
    add_styled_table(doc, val_hdrs, val_rows, bold_rows={0, 1, 2, 5}, highlight_rows={5},
                     source="Broadcom Analyst Financial Model (Valuation Summary tab; Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%).", font_size=7.8)

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 21: Broadcom Inc. (AVGO) Valuation Football Field Summary",
              "Broadcom Valuation Summary tab (Current Price $312.34 vs. 12M Target Price $333.00).")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 22: Bear / Base / Bull Scenario Valuation & Probability-Weighted Expected Value",
              "Broadcom Valuation Summary & Scenarios tabs [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # APPENDICES (A: Extended Financial Tables, B: Data Sources, C: Disclosures)
    # =========================================================================
    add_h1(doc, "APPENDIX A: EXTENDED 3-STATEMENT MODEL TABLES (FY2023A–FY2031E)")

    # Extended Income Statement (FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY29E, FY31E -> 8 cols for clean width)
    ext_cols = [2, 3, 4, 5, 6, 7, 8, 11]
    is_hdrs = ["Income Statement ($M, ex. EPS)"] + [ws_is.cell(4, c).value for c in ext_cols]
    is_rows = [
        ["Total Net Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in ext_cols],
        ["Cost of Revenue (GAAP)"] + [fmt_m(ws_is.cell(10, c).value) for c in ext_cols],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["  GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(12, c).value) for c in ext_cols],
        ["  Cash / Ex-Amort Gross Margin (%)"] + [fmt_p(ws_is.cell(13, c).value) for c in ext_cols],
        ["Research & Development (incl. SBC)"] + [fmt_m(ws_is.cell(14, c).value) for c in ext_cols],
        ["SG&A (incl. SBC)"] + [fmt_m(ws_is.cell(15, c).value) for c in ext_cols],
        ["OpEx Intangible Amort. & Restr."] + [fmt_m(float(ws_is.cell(16, c).value)+float(ws_is.cell(17, c).value)) for c in ext_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(19, c).value) for c in ext_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(20, c).value) for c in ext_cols],
        ["Interest Expense"] + [fmt_m(-float(ws_is.cell(21, c).value)) for c in ext_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(23, c).value) for c in ext_cols],
        ["Income Tax Provision/(Benefit)"] + [fmt_m(ws_is.cell(24, c).value) for c in ext_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(27, c).value) for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(33, c).value) for c in ext_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(42, c).value) for c in ext_cols],
        ["Memo: Stock-Based Compensation"] + [fmt_m(ws_is.cell(39, c).value) for c in ext_cols],
        ["Memo: GAAP EBITDA"] + [fmt_m(ws_is.cell(37, c).value) for c in ext_cols],
        ["Memo: Non-GAAP Adjusted EBITDA"] + [fmt_m(ws_is.cell(40, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, bold_rows={0, 2, 8, 13, 14, 15, 17, 18}, highlight_rows={0, 8, 13},
                     source="Broadcom Income Statement tab (FY25 10-K, Q3 FY26 10-Q & Analyst Model [ASSUMPTION]).", font_size=7.2)

    # Extended Balance Sheet & Cash Flow Summary Table
    bs_hdrs = ["Balance Sheet & Cash Flow ($M)"] + [ws_bs.cell(4, c).value for c in ext_cols]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in ext_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in ext_cols],
        ["Goodwill & Net Intangibles"] + [fmt_m(float(ws_bs.cell(12, c).value)+float(ws_bs.cell(13, c).value)) for c in ext_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(15, c).value) for c in ext_cols],
        ["Total Gross Debt (ST + LT Carrying)"] + [fmt_m(ws_bs.cell(33, c).value) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(24, c).value) for c in ext_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(28, c).value) for c in ext_cols],
        ["Balance Check (Assets - Liab - Eq)"] + [fmt_m(ws_bs.cell(31, c).value) for c in ext_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(12, c).value) for c in ext_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(14, c).value) for c in ext_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(28, c).value) for c in ext_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(20, c).value) for c in ext_cols],
        ["Share Repurchases (incl. Tax Withh.)"] + [fmt_m(ws_cf.cell(21, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, bold_rows={3, 4, 6, 7, 8, 10}, highlight_rows={3, 7, 10},
                     source="Broadcom Balance Sheet & Cash Flow Statement tabs (Balance Check = $0 every period).", font_size=7.2)

    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    add_h1(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES")
    sources_list = [
        ("Broadcom Inc. FY2025 Form 10-K (Period Ended Nov 2, 2025; filed Dec 18, 2025)", "https://www.sec.gov/Archives/edgar/data/1730168/000173016825000121/avgo-20251102.htm"),
        ("Broadcom Inc. Q3 FY2026 Form 10-Q (Period Ended Aug 2, 2026; filed Sep 10, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000173016826000080/avgo-20260802.htm"),
        ("Broadcom Inc. 2026 Definitive Proxy Statement Form DEF 14A (filed Mar 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000119312526085691/d49254ddef14a.htm"),
        ("Broadcom Inc. Q3 FY2026 Earnings Release Form 8-K Ex. 99.1 (filed Sep 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000173016826000076/avgo-08022026x8kxex99.htm"),
        ("Broadcom Inc. Q2 FY2026 Earnings Release Form 8-K Ex. 99.1 (filed Jun 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000173016826000051/avgo-05032026x8kxex99.htm"),
        ("Broadcom Inc. Q1 FY2026 Earnings Release Form 8-K Ex. 99.1 (filed Mar 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000173016826000011/avgo-02012026x8kxex99.htm"),
        ("Broadcom Inc. Q4 & FY2025 Earnings Release Form 8-K Ex. 99.1 (filed Dec 11, 2025)", "https://www.sec.gov/Archives/edgar/data/1730168/000173016825000116/avgo-11022025x8kxex99.htm"),
        ("Broadcom Inc. Form 8-K — CFO Transition to Amie Thuener (filed Apr 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000119312526140574/d109450d8k.htm"),
        ("Broadcom Inc. Form 8-K — Google 2031 TPU LTA & Anthropic 3.5 GW Collaboration (filed Apr 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000119312526144028/d87999d8k.htm"),
        ("Broadcom Inc. Form 8-K — Apple 2031 Custom Silicon Collaboration (filed Jul 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000119312526295589/d84378d8k.htm"),
        ("Broadcom Inc. Form 8-K — SPV Residual Value Support Backstop (filed Oct 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1730168/000119312526434271/d148323d8k.htm"),
        ("OpenAI & Broadcom 10 GW Strategic Collaboration Release (Oct 13, 2025)", "https://investors.broadcom.com/news-releases/news-release-details/openai-and-broadcom-announce-strategic-collaboration-deploy-10"),
        ("Fitch Ratings — Affirms Broadcom at 'A-' on Backstop Agreement; Outlook Positive (Oct 27, 2026)", "https://www.fitchratings.com/research/corporate-finance/fitch-affirms-broadcom-at-a-on-backstop-agreement-outlook-positive-27-10-2026"),
        ("StockAnalysis / S&P Global Market Intelligence — AVGO & Peer Valuation Stats (Nov 27–28, 2026)", "https://stockanalysis.com/stocks/avgo/statistics/"),
        ("FRED — Market Yield on U.S. Treasury Securities at 10-Year Constant Maturity (4.94%, Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
    ]
    for idx, (label, url) in enumerate(sources_list, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(f"{idx}. {label}: ")
        r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(doc,
        "**INTERNAL DRAFT STATUS — NOT FOR EXTERNAL DISTRIBUTION:** This report and its accompanying financial model (`AVGO_Financial_Model_2026-11-28.xlsx`) "
        "are staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY**. Neither this document nor any attached model constitutes personalized investment advice, "
        "a recommendation, an offer, or a solicitation to buy, sell, or hold any security, financial instrument, or derivative."
    )
    add_body(doc,
        "**BASIS OF PREPARATION & ASSUMPTION TAGGING:** Historical financial figures are sourced exclusively from Broadcom Inc.'s public SEC filings (Forms 10-K, 10-Q, 8-K, "
        "and DEF 14A) and verified third-party market data providers (S&P Global Market Intelligence via StockAnalysis, FRED, and Fitch Ratings) as of November 27–28, 2026. "
        "All forward projections (FY2026E–FY2031E), scenario probabilities, WACC parameters, terminal growth assumptions, and target multiples represent explicit analyst "
        "estimates (`[ASSUMPTION]`) subject to significant operational, competitive, credit, and macroeconomic uncertainty. GAAP and Non-GAAP metrics are explicitly separated; "
        "Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow. Past performance is not indicative of future results."
    )
    add_body(doc,
        "**RATING SYSTEM DEFINITIONS:** Standardized 12-month expected total return thresholds: **Buy** (`>= +15.0%`), **Hold** (`-10.0%` to `+15.0%`), **Sell** (`<= -10.0%`). "
        "Target prices represent 12-month blended fundamental valuation estimates and are not guarantees of future trading prices."
    )
    add_body(doc,
        "**ANALYST REVIEW & SIGN-OFF BLOCK:**\n"
        "Lead Analyst: `[ANALYST NAME — REVIEW REQUIRED]`   |   Supervisory Analyst Review: `[SUPERVISORY REVIEW — PENDING]`   |   Draft Date: `November 28, 2026`"
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
