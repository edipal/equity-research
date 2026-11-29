#!/usr/bin/env python3
"""
Veeva Systems Inc. (NYSE: VEEV) — Task 5 Institutional Initiating Coverage Report Assembly (.docx)
Reads verified cached values directly from VEEV_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose cleanly into native Word styles, embeds all 18 300-DPI PNG charts (<= 6.0" width),
and includes clickable Data Sources hyperlinks and mandatory Disclosures & Important Disclaimers.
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

BASE_DIR    = Path("/home/antigravity/edipal/equity-research/research/companies/VEEV")
MODEL_PATH  = BASE_DIR / "models" / "VEEV_Financial_Model_2026-11-28.xlsx"
TASK1_PATH  = BASE_DIR / "reports" / "VEEV_Research_Document_2026-11-28.md"
TASK3_PATH  = BASE_DIR / "reports" / "VEEV_Valuation_Analysis_2026-11-28.md"
CHART_DIR   = BASE_DIR / "reports" / "charts"
OUT_DOCX    = BASE_DIR / "reports" / "VEEV_Initiation_Report_2026-11-28.docx"

NAVY_HEX   = "1F4E79"
BLUE_HEX   = "2E75B6"
LBLUE_HEX  = "D9E1F2"
TOTAL_HEX  = "BDD7EE"
PALE_HEX   = "F2F5F9"
DRAFT_HEX  = "FFC7CE"
RED_HEX    = "9C0006"

RGB_NAVY   = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE   = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK   = RGBColor(0x22, 0x22, 0x22)
RGB_GREY   = RGBColor(0x59, 0x59, 0x59)
RGB_RED    = RGBColor(0x9C, 0x00, 0x06)
RGB_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)

# ==============================================================================
# XML / STYLING HELPERS
# ==============================================================================
def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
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

def set_table_borders(table, color="BFBFBF", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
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

def add_formatted_runs(p, text: str, base_size=9.5, base_color=RGB_DARK):
    """Parse simple **bold** and *italic* and `code` inline markdown cleanly without leaving raw tokens."""
    # Remove backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^\*]+?\*)", text)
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

def add_section_banner(doc, title: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, NAVY_HEX)
    set_cell_margins(cell, top=70, bottom=70, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.color.rgb = RGB_WHITE
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(3)

def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(13); r.font.color.rgb = RGB_NAVY; r.bold = True
    return p

def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(11); r.font.color.rgb = RGB_BLUE; r.bold = True
    return p

def add_para(doc, text: str, size=9.5, space_after=4.5, italic=False, color=RGB_DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if italic:
        r = p.add_run(text.replace("**", "").replace("`", ""))
        r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(size); r.font.color.rgb = color
    else:
        add_formatted_runs(p, text, base_size=size, base_color=color)
    return p

def add_bullet(doc, text: str, bullet_char="• ", size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet_char)
    rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(size); rb.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=size)
    return p

def add_chart(doc, fname: str, fig_num: int, title: str, source: str, width_in: float = 5.9):
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(f"Figure {fig_num} — {title}")
    rc.bold = True; rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.color.rgb = RGB_NAVY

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
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = RGB_GREY

def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.2, title=None, source=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6); tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.bold = True; rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_bd = i in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (PALE_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_bd; r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.color.rgb = RGB_GREY
    return tbl

def render_md_section(doc, md_text: str):
    """Convert clean markdown prose (paragraphs, ### headings, bullets, pipe tables) into native Word styles."""
    lines = md_text.strip().splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h2(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = [[c.strip().replace("**", "").replace("`", "") for c in ln.strip("|").split("|")] for ln in tbl_lines]
            # Filter separator row (---)
            hdr = parsed[0]
            body = [r for r in parsed[1:] if not all(set(c.replace(":", "").replace("-", "").strip()) == set() for c in r)]
            ncols = len(hdr)
            cw = [6.9 / ncols] * ncols
            if ncols == 5:
                cw = [1.25, 1.35, 1.15, 1.55, 1.60]
            add_styled_table(doc, hdr, body, col_widths=cw, font_size=7.8)
            continue
        if line.startswith("* ") or line.startswith("- "):
            add_bullet(doc, line[2:].strip(), "• ")
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            m = re.match(r"^(\d+\.\s+)(.*)", line)
            add_bullet(doc, m.group(2).strip(), m.group(1))
            i += 1
            continue
        # Regular paragraph
        add_para(doc, line)
        i += 1

def extract_md_section(full_md: str, start_hdr: str, end_hdr: str | None) -> str:
    s_idx = full_md.find(start_hdr)
    if s_idx == -1:
        return ""
    s_idx += len(start_hdr)
    if end_hdr:
        e_idx = full_md.find(end_hdr, s_idx)
        return full_md[s_idx:e_idx].strip() if e_idx != -1 else full_md[s_idx:].strip()
    return full_md[s_idx:].strip()

# ==============================================================================
# MAIN REPORT ASSEMBLY
# ==============================================================================
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    task1_md = TASK1_PATH.read_text(encoding="utf-8")

    # Key cached valuation figures
    curr_px   = float(ws_dcf["C7"].value)
    tgt_px    = float(ws_val["C16"].value)
    blend_px  = float(ws_val["C12"].value)
    imp_ret   = float(ws_val["C17"].value)
    rating    = str(ws_val["C18"].value)
    dil_sh    = float(ws_dcf["C13"].value)
    dil_mc    = float(ws_dcf["C14"].value)
    curr_ev   = float(ws_dcf["C20"].value)
    cash_st   = float(ws_dcf["C18"].value)
    wacc_val  = float(ws_wacc["C30"].value)
    perp_px   = float(ws_dcf["C58"].value)
    mult_px   = float(ws_dcf["D58"].value)

    doc = Document()
    # Page setup: Letter, 0.75" left/right margins (7.0" usable width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | Veeva Systems Inc. (NYSE: VEEV) | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = RGB_GREY

        # Running Footer with dynamic Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = RGB_RED; fr1.bold = True
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = RGB_GREY
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = RGB_GREY
        add_field(r_np, "NUMPAGES")

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Draft Notice Banner
    dtbl = doc.add_table(rows=1, cols=1)
    dtbl.alignment = WD_TABLE_ALIGNMENT.CENTER; dtbl.autofit = False
    dc = dtbl.cell(0, 0); dc.width = Inches(7.0)
    set_cell_shading(dc, DRAFT_HEX); set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]; dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.bold = True; dr.font.name = "Calibri"; dr.font.size = Pt(8.5); dr.font.color.rgb = RGB_RED

    # Main Title Banner
    ttbl = doc.add_table(rows=1, cols=1)
    ttbl.alignment = WD_TABLE_ALIGNMENT.CENTER; ttbl.autofit = False
    tc = ttbl.cell(0, 0); tc.width = Inches(7.0)
    set_cell_shading(tc, NAVY_HEX); set_cell_margins(tc, top=80, bottom=80, left=100, right=100)
    tp = tc.paragraphs[0]
    tp.paragraph_format.space_before = Pt(0); tp.paragraph_format.space_after = Pt(2)
    tr1 = tp.add_run("INITIATING COVERAGE  |  Veeva Systems Inc. (NYSE: VEEV)")
    tr1.bold = True; tr1.font.name = "Calibri"; tr1.font.size = Pt(15); tr1.font.color.rgb = RGB_WHITE
    tp2 = tc.add_paragraph()
    tp2.paragraph_format.space_before = Pt(0); tp2.paragraph_format.space_after = Pt(0)
    tr2 = tp2.add_run("Healthcare Information Services / Life Sciences Vertical Cloud Software  |  Date: November 28, 2026  |  Currency: USD")
    tr2.italic = True; tr2.font.name = "Calibri"; tr2.font.size = Pt(8.8); tr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_before = Pt(0); sp0.paragraph_format.space_after = Pt(3)

    # Top 2-Column Block: Left = Rating Box + Analyst Review Block | Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER; top_tbl.autofit = False
    left_c = top_tbl.cell(0, 0); right_c = top_tbl.cell(0, 1)
    left_c.width = Inches(2.55); right_c.width = Inches(4.45)
    set_cell_shading(left_c, PALE_HEX); set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

    # Rating Box content inside Left cell
    lp0 = left_c.paragraphs[0]
    lp0.paragraph_format.space_before = Pt(0); lp0.paragraph_format.space_after = Pt(3)
    rr = lp0.add_run(f"RATING: {rating}")
    rr.bold = True; rr.font.name = "Calibri"; rr.font.size = Pt(13); rr.font.color.rgb = RGB_NAVY

    rating_lines = [
        ("Price (Nov 27, 2026):", f"${curr_px:.2f}"),
        ("12M Target Price:", f"${tgt_px:.2f} ({imp_ret:+.1%})"),
        ("52-Week Range:", "$148.05 – $325.99"),
        ("Basic Market Cap:", "$43.97B (161.8M sh)"),
        ("Diluted Mkt Cap (TSM):", f"${dil_mc/1000:.2f}B ({dil_sh:.1f}M sh)"),
        ("Cash & ST Investments:", f"${cash_st/1000:.2f}B ($0 Debt)"),
        ("Enterprise Value (TSM):", f"${curr_ev/1000:.2f}B"),
        ("FY End / Latest Qtr:", "Jan 31 / Q2 FY27"),
        ("Next Earnings:", "Dec 3, 2026 (Q3 FY27)"),
    ]
    for k, v in rating_lines:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(1.8)
        rk = p.add_run(f"{k} "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.color.rgb = RGB_DARK
        rv = p.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.color.rgb = RGB_NAVY

    # Analyst review placeholder block
    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(5); ap.paragraph_format.space_after = Pt(1)
    ar1 = ap.add_run("Prepared for Review By:\n"); ar1.bold = True; ar1.font.name = "Calibri"; ar1.font.size = Pt(7.8); ar1.font.color.rgb = RGB_GREY
    ar2 = ap.add_run("[ANALYST NAME — REVIEW REQUIRED]\nReview Date: [DATE]\nStatus: DRAFT — INTERNAL REVIEW")
    ar2.font.name = "Calibri"; ar2.font.size = Pt(7.6); ar2.font.color.rgb = RGB_RED; ar2.bold = True

    # Right cell: Figure 1
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_before = Pt(0); rp0.paragraph_format.space_after = Pt(1)
    rfr = rp0.add_run("Figure 1 — VEEV 24-Month Stock Price & Relative Performance")
    rfr.bold = True; rfr.font.name = "Calibri"; rfr.font.size = Pt(8.2); rfr.font.color.rgb = RGB_NAVY
    rp1 = right_c.add_paragraph(); rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_before = Pt(0); rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.65))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_before = Pt(0); rp2.paragraph_format.space_after = Pt(0)
    rfs = rp2.add_run("Source: Yahoo Finance / NYSE through Nov 27, 2026; internal draft model.")
    rfs.italic = True; rfs.font.name = "Calibri"; rfs.font.size = Pt(7.0); rfs.font.color.rgb = RGB_GREY

    sp1 = doc.add_paragraph(); sp1.paragraph_format.space_before = Pt(0); sp1.paragraph_format.space_after = Pt(2)

    # Page 1 Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER; hbar.autofit = False
    hc = hbar.cell(0, 0); hc.width = Inches(7.0)
    set_cell_shading(hc, LBLUE_HEX); set_cell_margins(hc, top=30, bottom=30, left=70, right=70)
    hp1 = hc.paragraphs[0]; hp1.paragraph_format.space_before = Pt(0); hp1.paragraph_format.space_after = Pt(0)
    hr1 = hp1.add_run("INITIATING COVERAGE — HOLD  |  ELITE VERTICAL CLOUD MOAT & $7.2B NET CASH, FULLY PRICED AT ~30x NTM EBITDA")
    hr1.bold = True; hr1.font.name = "Calibri"; hr1.font.size = Pt(8.8); hr1.font.color.rgb = RGB_NAVY

    # 4 Quantified Page-1 Bullets
    p1_bullets = [
        "**R&D/Quality Cloud & IQVIA Standardization Anchor Mid-Teens Compounding.** R&D and Quality subscriptions grew +20.9% YoY to $1,426.6M in FY26 (+19.2% in H1 FY27), surpassing Commercial to reach 54.2% of subscription revenue. Following the Aug 2025 zero-damages settlement, IQVIA's Oct 13, 2026 selection of Veeva CTMS, eTMF, Study Startup, and Site Connect converts a former rival into a premier CRO channel—driving our Base Case FY26A–FY31E revenue CAGR of 13.3% to $5,973.4M [ASSUMPTION], inline with management's $6.0B 2030 goal.",
        "**Vault CRM Retains 14 of Top 20 Biopharmas as Duopoly Emerges.** With the Salesforce MSA expired Sept 1, 2025 (wind-down through Sept 2030), Veeva secured global Vault CRM commitments from 14 of the top 20 biopharmas (Eli Lilly, Amgen, Biogen, Regeneron, UCB) and >190 live customers. Though Salesforce Agentforce Life Sciences won ~5–6 top-20 accounts (Takeda, Pfizer, Novartis, AstraZeneca, AbbVie), departing CRM clients largely keep PromoMats & R&D/Quality, and exiting Force.com expands GAAP gross margin +380 bps to 79.3% by FY31E [ASSUMPTION].",
        "**Rule of 60 Cash Engine, $7.24B Net Cash Hoard & $2.0B Buyback Pivot.** Veeva generated $1,415.2M CFO ($1,386.1M FCF, 43.4% margin) in FY26 and $1,665.5M LTM CFO through Q2 FY27, lifting cash & short-term investments to $7,242.9M ($42.47/diluted share) with zero debt. Management's Jan 2026 inaugural $2.0B buyback ($642.6M deployed through Q2 FY27) reinforces capital discipline alongside AI M&A ($90M Ostro deal) and Vault AI / Veeva Falcon launches.",
        "**Initiate at HOLD with $249.00 Target (-8.3%) — Await $230–$245 Entry Zone.** At $271.60 (9.9x NTM EV/Rev, 29.5x NTM EV/GAAP EBITDA, 26.7x NTM Non-GAAP P/E) in a 4.94% 10Y Treasury regime (WACC 9.35%), shares price in near-flawless 2030 execution. Blending Perpetuity DCF ($190.16, SBC expensed, 30%), Exit Multiple DCF ($290.09 at 25.0x FY31E EBITDA, 30%), NTM EV/EBITDA comps ($254.58, 25%), and Fwd P/E comps ($277.80, 15%) yields $249.00 (HOLD); probability-weighted Bear/Base/Bull EV ($252.10) confirms balanced risk/reward ahead of Dec 3 Q3 FY27 earnings.",
    ]
    for b in p1_bullets:
        bp = add_bullet(doc, b, "■ ", size=7.8)
        bp.paragraph_format.space_after = Pt(2.0)
        bp.paragraph_format.line_spacing = 1.05

    # Page 1 Financial & Valuation Summary Table (FY24A, FY25A, FY26A, FY27E, FY28E)
    p1_cols = [3, 4, 5, 7, 8]
    p1_hdrs = ["Summary Metrics ($M)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    def fmt_r(ws, row, cols, kind="curr"):
        out = []
        for c in cols:
            v = float(ws.cell(row, c).value)
            if kind == "curr": out.append(f"${v:,.1f}")
            elif kind == "pct": out.append(f"{v*100:.1f}%")
            elif kind == "px": out.append(f"${v:.2f}")
        return out
    def mult_r(ws, row, cols, num):
        return [f"{num / float(ws.cell(row, c).value):.1f}x" for c in cols]

    p1_rows = [
        ["Total Revenue ($M)"] + fmt_r(ws_is, 7, p1_cols, "curr"),
        ["  YoY Revenue Growth (%)"] + fmt_r(ws_is, 8, p1_cols, "pct"),
        ["GAAP Gross Margin (%)"] + fmt_r(ws_is, 13, p1_cols, "pct"),
        ["GAAP EBITDA ($M, SBC Exp.)"] + fmt_r(ws_is, 38, p1_cols, "curr"),
        ["Non-GAAP Operating Margin"] + fmt_r(ws_is, 44, p1_cols, "pct"),
        ["GAAP / Non-GAAP Diluted EPS"] + [f"${float(ws_is.cell(34,c).value):.2f} / ${float(ws_is.cell(46,c).value):.2f}" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + fmt_r(ws_cf, 30, p1_cols, "curr"),
        ["EV / Revenue (TSM EV)"] + mult_r(ws_is, 7, p1_cols, curr_ev),
        ["EV / GAAP EBITDA (TSM EV)"] + mult_r(ws_is, 38, p1_cols, curr_ev),
        ["P / E (Non-GAAP Diluted EPS)"] + mult_r(ws_is, 46, p1_cols, curr_px),
    ]
    p1_tbl = add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.45, 0.91, 0.91, 0.91, 0.91, 0.91],
                     bold_rows=[0, 3, 5, 6], highlight_rows=[0], font_size=7.4,
                     source="Veeva FY24 & FY26 10-K, Q2 FY27 10-Q; FY27E–FY28E internal draft estimates [ASSUMPTION]. GAAP & Non-GAAP separated.")
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=16, bottom=16, left=45, right=45)
    doc.paragraphs[-1].paragraph_format.space_after = Pt(0)
    doc.paragraphs[-1].paragraph_format.space_before = Pt(1)

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    r_toc = toc_p.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(10)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_para(doc, "Note: Right-click and select 'Update Field' in Microsoft Word (or view rendered PDF) for dynamically refreshed page numbers.", size=8.0, italic=True, color=RGB_GREY)

    toc_guide = [
        ("Page 1", "Initiating Coverage Tearsheet — Rating, Target Price, Figure 1 & Summary Financials"),
        ("Section 1", "Investment Thesis & Comprehensive Risk Assessment (11 Risks Across 4 Categories)"),
        ("Section 2", "Company 101 — Business Overview, History, Management & Governance, Products, GTM, Industry, Competition & $30B TAM"),
        ("Section 3", "Financial Analysis, 5-Year Projection Assumptions & Bear/Base/Bull Scenario Analysis"),
        ("Section 4", "Valuation Analysis — WACC, Dual DCF, Sensitivity Matrices, Comparable Companies & Football Field"),
        ("Appendix A", "Extended Financial Model Tables & Accounting Integrity Audit Summary"),
        ("Appendix B", "Data Sources & References (Primary SEC Filings, IR Releases & Market Data Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft & Analyst Review Notice)"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope & Deliverables"], [[a, b] for a, b in toc_guide],
                     col_widths=[1.4, 5.6], bold_rows=[], font_size=8.5)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT")
    add_h1(doc, "1.1 Investment Thesis Pillars")
    add_para(doc, "We initiate coverage of **Veeva Systems Inc. (NYSE: VEEV)** with a **HOLD** rating and a **12-month Target Price of $249.00** (-8.3% implied downside vs. $271.60 as of November 27, 2026). Our investment view reconciles two simultaneous truths: (1) Veeva possesses one of the widest structural moats in enterprise software (FDA GxP validation lock-in, unified Vault architecture, 14/20 top-biopharma Vault CRM retention, and a newly forged clinical partnership with IQVIA), and (2) at 29.5x NTM EV/GAAP EBITDA and 9.9x NTM EV/Revenue in a 4.94% 10-year Treasury yield environment, the equity already capitalizes management's $6.0B 2030 roadmap.")

    thesis_pillars = [
        ("Pillar 1 — R&D & Quality Cloud + IQVIA Standardization Anchor Multi-Year Growth.",
         "R&D and Quality subscription revenue reached $1,426.6M in FY2026 (+20.9% YoY) and $811.7M in H1 FY2027 (+19.2% YoY), overtaking Commercial Solutions in FY2025 to represent 54.2% of subscription revenue. Unlike Commercial CRM—where Salesforce presents a formidable challenger—no single vendor rivals Veeva's integrated Development Cloud (eTMF, CTMS, EDC, RIM, Safety) and Quality Cloud (QualityDocs, QMS, LIMS, Batch Release). On October 13, 2026, following their landmark August 2025 zero-damages settlement, IQVIA selected Veeva CTMS, eTMF, Study Startup, and Site Connect as enterprise standards across IQVIA's global clinical trials. We model R&D & Quality subscriptions compounding at a **16.5% 5-year CAGR** through FY2031E to **$3,063.8M** [ASSUMPTION]."),
        ("Pillar 2 — Vault CRM Secures ~70% Top-20 Share While Unlocking Structural Margin Expansion.",
         "Veeva's decision to exit the Salesforce Force.com platform (MSA expired September 1, 2025; wind-down through September 2030) has been validated by enterprise execution: 14 of the top 20 global biopharmas (including Eli Lilly, Amgen, Biogen, Regeneron, and UCB) have committed globally to Vault CRM alongside >190 live customers. Although Salesforce Agentforce Life Sciences has captured ~5–6 top-20 accounts (Takeda, Pfizer, Novartis, AstraZeneca, AbbVie), departing CRM clients largely retain Veeva PromoMats and R&D/Quality suites. Crucially, migrating customers onto proprietary Vault eliminates Salesforce platform royalties, driving **+230 bps of subscription gross margin expansion** (86.5% to 88.8%) and **+380 bps consolidated GAAP gross margin expansion** (75.5% to 79.3%) by FY2031E [ASSUMPTION]."),
        ("Pillar 3 — Vault AI & Veeva Falcon Expand TAM to $30B+ with Asymmetric Upside Optionality.",
         "Unveiled at Veeva's November 5, 2026 Investor Day, Vault AI (application-embedded GxP agents such as Agentic Call Report, PromoMats MLR Pre-Check, and Safety Intake) and Veeva Falcon (agentic labor for regulated knowledge workflows) expanded management's addressable market estimate to **$30 billion+**. Because management did not rely heavily on Falcon in its $6.0B 2030 baseline, successful consumption/agentic monetization represents our primary Bull Case catalyst ($6.93B FY31E revenue; $303.97 blended / $399.43 exit-multiple value [ASSUMPTION])."),
        ("Pillar 4 — Rule of 60 Cash Engine, $7.24B Cash Hoard & Disciplined Valuation Hurdle.",
         "Veeva generated $1,386.1M of levered FCF in FY2026 (43.4% margin; 59.7% Rule of 40) and held $7,242.9M of cash and short-term investments ($42.47/diluted share) with zero debt as of July 31, 2026—supporting its inaugural $2.0B share buyback ($642.6M deployed through Q2 FY27). Yet keeping SBC (~14% of revenue) as a real economic expense in GAAP UFCF at a 9.35% WACC yields $190.16 on Perpetuity DCF and $290.09 on 25.0x Exit Multiple DCF, blending with peer comps to **$249.00 (-8.3%, HOLD)**. Patient investors should wait for an entry window around **$230–$245/share** where expected 12-month returns cross our +15% Buy threshold."),
    ]
    for hdr, body in thesis_pillars:
        add_bullet(doc, f"**{hdr}** {body}", "■ ")

    add_h1(doc, "1.2 Comprehensive Investment Risk Assessment (11 Risks Across 4 Categories)")
    risks_md = extract_md_section(task1_md, "## 9. RISK ASSESSMENT", "## 10. DATA SOURCES")
    render_md_section(doc, risks_md)

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. COMPANY OVERVIEW (COMPANY 101)")

    add_h1(doc, "2.1 Company Overview")
    render_md_section(doc, extract_md_section(task1_md, "## 1. COMPANY OVERVIEW", "## 2. COMPANY HISTORY"))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", 3,
              "Revenue by Product Area & Delivery Model (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K (Note 15), Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")

    add_h1(doc, "2.2 Company History & Strategic Milestones")
    render_md_section(doc, extract_md_section(task1_md, "## 2. COMPANY HISTORY", "## 3. MANAGEMENT TEAM"))

    add_h1(doc, "2.3 Management Team & Corporate Governance")
    render_md_section(doc, extract_md_section(task1_md, "## 3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "## 4. PRODUCTS & SERVICES"))

    add_h1(doc, "2.4 Products, Platform Architecture & AI Strategy")
    render_md_section(doc, extract_md_section(task1_md, "## 4. PRODUCTS & SERVICES", "## 5. CUSTOMERS & GO-TO-MARKET"))
    add_chart(doc, "chart_05_subscription_crossover.png", 5,
              "Strategic Growth Mix Shift: R&D & Quality vs. Commercial Subscriptions",
              "Veeva FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")

    add_h1(doc, "2.5 Customers & Go-to-Market Model")
    render_md_section(doc, extract_md_section(task1_md, "## 5. CUSTOMERS & GO-TO-MARKET", "## 6. INDUSTRY OVERVIEW"))
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 4,
              "Revenue by Geographic Region (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K (Note 15), Q2 FY27 Form 10-Q (Note 14); Base Case [ASSUMPTION].")

    add_h1(doc, "2.6 Industry Overview & Regulatory Dynamics")
    render_md_section(doc, extract_md_section(task1_md, "## 6. INDUSTRY OVERVIEW", "## 7. COMPETITIVE LANDSCAPE"))

    add_h1(doc, "2.7 Competitive Landscape & Vault CRM vs. Salesforce Scorecard")
    render_md_section(doc, extract_md_section(task1_md, "## 7. COMPETITIVE LANDSCAPE", "## 8. MARKET OPPORTUNITY"))
    add_chart(doc, "chart_07_vault_crm_vs_salesforce.png", 7,
              "Top-20 Global Biopharma CRM Competitive Scorecard (As of Nov 2026)",
              "Veeva Press Releases (Sept 23 & Nov 4, 2026); Salesforce Newsroom (May 19, 2026); competitor split [ASSUMPTION].")

    add_h1(doc, "2.8 Market Opportunity ($30B+ TAM) & Bridge to $6.0B 2030 Goal")
    render_md_section(doc, extract_md_section(task1_md, "## 8. MARKET OPPORTUNITY (TAM)", "## 9. RISK ASSESSMENT"))
    add_chart(doc, "chart_06_tam_and_penetration.png", 6,
              "Veeva Expanded $30B+ TAM & Implied Market Penetration Runway",
              "Veeva 2026 Investor Day (Nov 5, 2026); sub-segment split & FY31E penetration [ASSUMPTION].")

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h1(doc, "3.1 Historical Financial Performance (FY2023A–LTM Q2 FY2027)")
    add_para(doc, "Veeva's historical financial performance demonstrates rare vertical software durability. Between FY2023A and FY2026A, total revenue grew from **$2,155.1M** to **$3,195.3M** (14.0% 3-year CAGR), recovering smoothly from the FY2024 Termination for Convenience (TFC) contract-standardization pause (+9.7%) to post consecutive +16.2% (FY2025A) and +16.3% (FY2026A) growth years. Top-line momentum accelerated further in H1 FY2027 (six months ended July 31, 2026), with revenue rising **+17.0% YoY to $1,810.9M** (Q2 FY2027 up **+17.6% YoY to $928.0M**), bringing LTM revenue to **$3,458.1M** (FY2026 Form 10-K; Q2 FY2027 Form 10-Q).")
    add_para(doc, "Profitability inflected even more sharply. GAAP gross margin expanded +380 bps from **71.7% in FY2023A** to **75.5% in FY2026A** (75.0% LTM Q2'27 due to higher Vault CRM migration services mix). GAAP operating income doubled from **$459.1M (21.3% margin)** in FY2023A to **$916.4M (28.7% margin)** in FY2026A and **$1,034.9M (29.9% margin)** LTM Q2'27—even after expensing **$472.7M** of stock-based compensation (14.8% of revenue) and a one-time **$30.6M** IQVIA litigation settlement legal fee in FY2026A. Excluding SBC, purchased intangible amortization ($14.1M), and the litigation fee, FY2026A Non-GAAP operating income reached **$1,433.8M (44.9% margin)** and Non-GAAP diluted EPS reached **$8.10** (vs. $5.44 GAAP diluted EPS).")

    add_chart(doc, "chart_02_revenue_and_growth.png", 2,
              "Total Revenue & YoY Growth Trajectory (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY23A..FY31E — 9 annual columns + LTM in Appendix)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Subscription Revenue"] + fmt_r(ws_is, 5, ann_cols, "curr"),
        ["Professional Services"] + fmt_r(ws_is, 6, ann_cols, "curr"),
        ["Total Revenue"] + fmt_r(ws_is, 7, ann_cols, "curr"),
        ["  YoY Growth (%)"] + ["N/A"] + fmt_r(ws_is, 8, ann_cols[1:], "pct"),
        ["Total Cost of Revenues"] + fmt_r(ws_is, 11, ann_cols, "curr"),
        ["Gross Profit (GAAP)"] + fmt_r(ws_is, 12, ann_cols, "curr"),
        ["  GAAP Gross Margin (%)"] + fmt_r(ws_is, 13, ann_cols, "pct"),
        ["Research & Development"] + fmt_r(ws_is, 16, ann_cols, "curr"),
        ["Sales & Marketing"] + fmt_r(ws_is, 17, ann_cols, "curr"),
        ["General & Administrative"] + fmt_r(ws_is, 18, ann_cols, "curr"),
        ["GAAP Operating Income (EBIT)"] + fmt_r(ws_is, 23, ann_cols, "curr"),
        ["  GAAP EBIT Margin (%)"] + fmt_r(ws_is, 24, ann_cols, "pct"),
        ["Other Income, Net (Interest)"] + fmt_r(ws_is, 25, ann_cols, "curr"),
        ["Income Tax Provision"] + fmt_r(ws_is, 27, ann_cols, "curr"),
        ["GAAP Net Income"] + fmt_r(ws_is, 29, ann_cols, "curr"),
        ["GAAP Diluted EPS ($)"] + fmt_r(ws_is, 34, ann_cols, "px"),
        ["Memo: GAAP EBITDA ($M)"] + fmt_r(ws_is, 38, ann_cols, "curr"),
        ["Memo: Stock-Based Comp ($M)"] + fmt_r(ws_is, 40, ann_cols, "curr"),
        ["Memo: Non-GAAP EBIT ($M)"] + fmt_r(ws_is, 43, ann_cols, "curr"),
        ["Memo: Non-GAAP EBIT Margin"] + fmt_r(ws_is, 44, ann_cols, "pct"),
        ["Memo: Non-GAAP Diluted EPS"] + fmt_r(ws_is, 46, ann_cols, "px"),
    ]
    add_styled_table(doc, ann_hdrs, is_rows, col_widths=[1.75] + [0.583]*9,
                     bold_rows=[2, 5, 10, 14, 15, 16, 18, 20], highlight_rows=[2, 10, 14], font_size=7.0,
                     title="Table 1 — Consolidated Income Statement (FY2023A–FY2031E, Base Case)",
                     source="Veeva FY24 & FY26 Form 10-K; Base Case draft model (Income Statement tab) [ASSUMPTION].")

    add_h1(doc, "3.2 Five-Year Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    assump_bullets = [
        "**Product-Line Revenue Drivers:** For FY2027E, we model total revenue of **$3,706.3M (+16.0% YoY)**—modestly above raised Q2 guidance ($3,682M–$3,687M) following management's November 5, 2026 Form 8-K pre-announcement that Q3 FY27 will meet or exceed guidance ($932M–$935M). Over FY2027E–FY2031E, **R&D and Quality Subscriptions** decelerate gradually from 18.8% to 14.5% (16.5% 5Y CAGR to $3,063.8M) supported by Vault EDC, Safety, LIMS, and IQVIA Clinical Operations pull-through. **Commercial Subscriptions** moderate from 12.5% to 8.5% (10.2% 5Y CAGR to $2,044.9M), reflecting gradual legacy CRM run-offs at ~5–6 Salesforce-aligned top-20 pharmas offset by Crossix, Compass, Ostro, and Vault CRM add-ons. Professional Services moderate from ~16%–18% in peak migration year FY27E toward 6%–9% by FY31E, lifting consolidated subscription mix from 84.0% to **85.5%**.",
        "**Gross Margin & Salesforce Platform Royalty Sunset:** Subscription GAAP gross margin expands **+230 bps** from 86.5% (FY26A) to **88.8% (FY31E)** as Vault CRM migrations progressively eliminate Salesforce Force.com hosting royalties. Combined with Professional Services gross margin stabilizing at 21.0%–22.5% and favorable subscription mix, consolidated GAAP gross margin expands +380 bps from 75.5% to **79.3%**.",
        "**Operating Leverage & Real SBC Discipline:** We model R&D moderating gradually from 24.0% (FY26A) to 21.8% (FY31E) as Vault AI infrastructure leverages a $6.0B revenue base; S&M improving from 13.4% to 12.2% via reference selling; and G&A falling from 9.4% (inflated by the $30.6M FY26 IQVIA settlement fee) to 7.9%. Crucially, we keep **SBC fully expensed** (moderating modestly from 14.8% to 12.2% of revenue), expanding GAAP EBIT margin from **28.7% (FY26A) to 37.4% (FY31E)** and Non-GAAP operating margin from **44.9% to 49.7%**.",
        "**Cash Flow, CapEx, Working Capital & Capital Return:** Capital expenditures remain asset-light at **0.9% of revenue** ($33M–$54M/yr). Deferred revenue (46.8%–47.5% of revenue on annual upfront billing) outpaces Accounts Receivable (38.8% gliding to 36.5%), generating modest positive working capital cash inflows ($60M–$93M/yr). Levered FCF expands from **$1,386.1M (FY26A)** to **$2,898.6M (FY31E, 48.5% margin)**, sustaining a ~60% Rule of 40 score. We model **$81.8M** actual H1 FY27 M&A (Ostro) and **$3.4B** of cumulative share repurchases across FY27E–FY31E ($800M/yr in FY27–FY28 completing the $2.0B program, $600M/yr thereafter), yet Cash & Short-Term Investments still more than double from **$6.56B (FY26A) to $14.15B (FY31E)**.",
    ]
    for b in assump_bullets:
        add_bullet(doc, b, "• ")

    add_chart(doc, "chart_10_gross_margin_expansion.png", 8,
              "GAAP Gross Margin Expansion Across Revenue Streams (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K; Base Case model projections [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_and_operating_leverage.png", 9,
              "Operating Expense Ratio & Stock-Based Compensation Discipline (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K; Base Case projections [ASSUMPTION].")
    add_chart(doc, "chart_12_gaap_vs_nongaap_margins.png", 10,
              "GAAP vs. Non-GAAP Operating Margin Bridge (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K Non-GAAP Reconciliations; Base Case projections [ASSUMPTION].")
    add_chart(doc, "chart_13_fcf_and_rule_of_40.png", 11,
              "Levered Free Cash Flow & Elite 'Rule of 60' Profile (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K; Base Case Cash Flow Statement projections [ASSUMPTION].")
    add_chart(doc, "chart_14_cash_hoard_and_buybacks.png", 12,
              "Fortress Balance Sheet: Cash & Short-Term Investments vs. Buybacks",
              "Veeva FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")
    add_chart(doc, "chart_15_eps_trajectory.png", 13,
              "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY23A–FY31E)",
              "Veeva FY24 & FY26 Form 10-K; Base Case Income Statement projections [ASSUMPTION].")

    # Cash Flow & Balance Sheet Highlight Table
    cfbs_rows = [
        ["Operating Cash Flow (CFO, $M)"] + fmt_r(ws_cf, 14, ann_cols, "curr"),
        ["Capital Expenditures ($M)"] + fmt_r(ws_cf, 16, ann_cols, "curr"),
        ["Levered Free Cash Flow ($M)"] + fmt_r(ws_cf, 30, ann_cols, "curr"),
        ["  Levered FCF Margin (%)"] + fmt_r(ws_cf, 31, ann_cols, "pct"),
        ["  Rule of 40 (Rev Gr + FCF %)"] + ["N/A"] + fmt_r(ws_cf, 33, ann_cols[1:], "pct"),
        ["Share Repurchases ($M)"] + fmt_r(ws_cf, 22, ann_cols, "curr"),
        ["Cash & ST Investments ($M)"] + fmt_r(ws_bs, 7, ann_cols, "curr"),
        ["Deferred Revenue ($M)"] + fmt_r(ws_bs, 22, ann_cols, "curr"),
        ["Total Financial Debt ($M)"] + fmt_r(ws_bs, 25, ann_cols, "curr"),
        ["Stockholders' Equity ($M)"] + fmt_r(ws_bs, 33, ann_cols, "curr"),
        ["Balance Sheet Check ($M)"] + fmt_r(ws_bs, 35, ann_cols, "curr"),
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + ann_hdrs[1:], cfbs_rows, col_widths=[1.75] + [0.583]*9,
                     bold_rows=[0, 2, 6, 9, 10], highlight_rows=[2, 6], font_size=7.0,
                     title="Table 2 — Cash Flow Statement & Balance Sheet Summary (FY2023A–FY2031E, Base Case)",
                     source="Veeva FY24 & FY26 Form 10-K; Base Case model (Cash Flow Statement & Balance Sheet tabs) [ASSUMPTION]. Balance check = $0.0 every period.")

    add_h1(doc, "3.3 Scenario Analysis (Bear / Base / Bull)")
    add_para(doc, "Our workbook's single `Case` selector (`Scenarios!C4`) drives all operating statements and valuation tabs simultaneously across three distinct operating paths:")
    add_bullet(doc, "**Bear Case (Case 1 — 20% Probability | $194.73 Blended / -28.3%):** Salesforce captures 7–8 top-20 pharma CRMs, compressing Commercial subscription growth to 3.5%–6.0% by FY28E–FY31E while elevated rates prolong emerging-biotech clinical delays (R&D slows to 9.5%). FY2031E revenue reaches **$4,894.5M** (8.9% 5Y CAGR), GAAP EBIT margin stalls at **32.1%**, and exit multiple compresses to 19.0x (Perp DCF $143.08; Exit Mult $184.19).", "• ")
    add_bullet(doc, "**Base Case (Case 2 — 55% Probability | $249.39 Blended / -8.2%):** Veeva retains 14+ top-20 Vault CRM accounts, IQVIA Clinical Ops ramps smoothly, and Vault AI supports steady net expansion. FY2031E revenue reaches **$5,973.4M** (13.3% 5Y CAGR, meeting management's ~$6B 2030 run-rate goal), GAAP EBIT margin expands to **37.4%**, and exit multiple is 25.0x (Perp DCF $190.16; Exit Mult $290.09).", "• ")
    add_bullet(doc, "**Bull Case (Case 3 — 25% Probability | $303.97 Blended / +11.9%; $399.43 Exit Mult):** Vault AI & Veeva Falcon agentic labor achieve rapid enterprise adoption alongside accelerated Medidata EDC and IQVIA Compass market share gains. FY2031E revenue climbs to **$6,933.2M** (16.8% 5Y CAGR), GAAP EBIT margin reaches **41.3%**, and exit multiple holds 29.0x (Perp DCF $242.45; Exit Mult $399.43).", "• ")

    sc_rows = [
        ["Bear Case (Case 1)", "20%", "8.9%", "32.1%", "$4,894.5", "$143.08", "$184.19", "$194.73", "$38.95"],
        ["Base Case (Case 2)", "55%", "13.3%", "37.4%", "$5,973.4", "$190.16", "$290.09", "$249.39", "$137.16"],
        ["Bull Case (Case 3)", "25%", "16.8%", "41.3%", "$6,933.2", "$242.45", "$399.43", "$303.97", "$75.99"],
        ["Probability-Weighted EV", "100%", "13.3%", "37.3%", "$5,996.4", "—", "—", "$252.10", "$252.10"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "5Y CAGR", "FY31 EBIT%", "FY31 Rev", "Perp DCF", "Exit DCF", "Blended", "Wtd. Val"],
                     sc_rows, col_widths=[1.45, 0.55, 0.70, 0.78, 0.78, 0.68, 0.68, 0.68, 0.70],
                     bold_rows=[1, 3], highlight_rows=[3], font_size=7.6,
                     title="Table 3 — Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value",
                     source="Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    add_chart(doc, "chart_16_scenario_comparison.png", 14,
              "Bear / Base / Bull Scenario Analysis — FY31E Scale & Implied Valuation",
              "Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

    add_h1(doc, "4.1 WACC Build & Enterprise-to-Equity Bridge")
    add_para(doc, "We derive a **9.35% WACC** strictly on a gross-capitalization (`E + D + P`) basis (`WACC` tab). Using the November 27, 2026 U.S. 10-year Treasury yield of **4.94%** (FRED `DGS10` / `^TNX`), Veeva's 5-year monthly equity beta of **0.881** (Yahoo Finance), a **5.00% institutional U.S. ERP** `[ASSUMPTION]`, and 0 bps small-cap premium produces a **9.35% Cost of Equity**. Because Veeva carries **$0.0M gross financial debt** and **$0.0M preferred stock** (ASC 842 operating lease liabilities of $151.7M are excluded from EV because lease rent is expensed inside UFCF), equity weight equals **100.00%** and WACC equals **9.35%**.")
    add_para(doc, "On a Treasury Stock Method (TSM) basis using Q2 FY2027 10-Q Note 10 disclosures (161.835M basic shares, 3.772M unvested RSUs at $0 strike, and 14.922M options at $181.57 WAEP -> 4.946M net TSM dilution at $271.60), fully diluted shares total **170.553M** ($46,322.3M diluted market cap). Deducting **$7,242.9M** of cash and short-term investments produces a current TSM Enterprise Value of **$39,079.3M**.")

    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury, Nov 27, 2026)", "4.94%", "FRED DGS10 / ^TNX"],
        ["Equity Beta (5Y Monthly)", "0.88", "Yahoo Finance (Nov 27, 2026)"],
        ["US Equity Risk Premium (ERP)", "5.00%", "Institutional US ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β × ERP)", "9.35%", "CAPM Cost of Equity"],
        ["Gross Capitalization: Equity / Debt / Preferred", "100.0% / 0.0% / 0.0%", "$46,322M E / $0M D / $0M P"],
        ["Weighted Average Cost of Capital (WACC)", "9.35%", "Single source linked to DCF!C21"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     col_widths=[3.2, 1.3, 2.5], bold_rows=[3, 5], highlight_rows=[5], font_size=8.0,
                     title="Table 4 — Gross-Capitalization WACC Build",
                     source="WACC tab of VEEV_Financial_Model_2026-11-28.xlsx; FRED / Yahoo Finance as of Nov 27, 2026.")

    add_h1(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis")
    add_para(doc, "Our explicit 5-year Base Case UFCF (`DCF` tab) retains Stock-Based Compensation as a real economic expense inside GAAP EBIT and discounts annual UFCFs via the mid-year convention (`t - 0.5`: 0.5 to 4.5), yielding **$5,383.9M** in PV of explicit UFCFs. We cross-check two terminal value methodologies:")
    add_bullet(doc, "**Method A — Perpetuity Growth (`g = 3.00%`, mid-year `t = 4.5` discounting):** Undiscounted TV of $29,595.4M discounts to **$19,805.1M** (78.6% of EV), implying EV of **$25,189.0M**, Equity Value of **$32,432.0M** (+$7,242.9M net cash), and **$190.16/share** (-30.0%). *TV Concentration Disclosure:* Terminal value exceeds the 50%–70% mature-company benchmark because Veeva is still compounding revenue at 11.4% in FY31E; consistent with modeling integrity, we retain fundamental assumptions without tuning WACC or `g` and treat Perpetuity DCF as a strict conservative lower-bound floor.", "• ")
    add_bullet(doc, "**Method B — Exit Multiple (`25.0x` FY31E GAAP EBITDA, strict end-of-year `t = 5.0` discounting):** Undiscounted TV of $57,599.2M ($2,304.0M FY31E GAAP EBITDA × 25.0x) discounts to **$36,849.1M**, implying EV of **$42,233.0M**, Equity Value of **$49,475.9M**, and **$290.09/share** (+6.8%). A 25.0x exit multiple embeds ~9.3 turns of compression vs. today's 34.3x LTM GAAP EV/EBITDA and sits well below the 31.9x NTM EV/EBITDA median of pure-play vertical SaaS peers.", "• ")

    # Compact DCF UFCF & Bridge Table
    dcf_cols = [3, 4, 5, 6, 7]
    dcf_rows = [
        ["Revenue ($M)"] + fmt_r(ws_dcf, 26, dcf_cols, "curr") + [f"${float(ws_dcf['H26'].value):,.1f}"],
        ["GAAP EBIT ($M, SBC Expensed)"] + fmt_r(ws_dcf, 28, dcf_cols, "curr") + [f"${float(ws_dcf['H28'].value):,.1f}"],
        ["NOPAT (23.5% Cash Tax Rate)"] + fmt_r(ws_dcf, 32, dcf_cols, "curr") + [f"${float(ws_dcf['H32'].value):,.1f}"],
        ["Plus: D&A ($M)"] + fmt_r(ws_dcf, 33, dcf_cols, "curr") + ["—"],
        ["Less: CapEx ($M)"] + fmt_r(ws_dcf, 34, dcf_cols, "curr") + ["—"],
        ["Plus/(Less): Δ Operating WC ($M)"] + fmt_r(ws_dcf, 35, dcf_cols, "curr") + ["—"],
        ["Unlevered Free Cash Flow (UFCF)"] + fmt_r(ws_dcf, 36, dcf_cols, "curr") + [f"${float(ws_dcf['H36'].value):,.1f}"],
        ["PV of Explicit UFCF (Mid-Year)"] + fmt_r(ws_dcf, 40, dcf_cols, "curr") + [f"${float(ws_dcf['H40'].value):,.1f}"],
        ["Memo: GAAP EBITDA ($M)"] + fmt_r(ws_dcf, 41, dcf_cols, "curr") + [f"${float(ws_dcf['H41'].value):,.1f}"],
    ]
    add_styled_table(doc, ["Base Case UFCF Build ($M)", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "5Y Sum"],
                     dcf_rows, col_widths=[2.2, 0.8, 0.8, 0.8, 0.8, 0.8, 0.8],
                     bold_rows=[1, 2, 6, 7], highlight_rows=[6, 7], font_size=7.6,
                     title="Table 5 — Explicit 5-Year Unlevered Free Cash Flow Schedule (Base Case, SBC Expensed)",
                     source="DCF tab of VEEV_Financial_Model_2026-11-28.xlsx [ASSUMPTION].")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 17,
              "DCF Sensitivity 2-Way Heatmaps — Perpetuity Growth (Left) & Exit Multiple (Right)",
              "Internal draft financial model (DCF tab live SUMPRODUCT sensitivity matrices) [ASSUMPTION].")

    add_h1(doc, "4.3 Comparable Company Analysis (`Comparable Companies` Tab)")
    add_para(doc, "We benchmark Veeva against 8 public peers—5 pure-play vertical SaaS category leaders (`BSY`, `TYL`, `GWRE`, `MANH`, `ADSK`) and 3 direct life sciences software/data peers (`CRM`, `IQV`, `CERT`). Veeva outperforms the 8-peer median on revenue growth (+16.0% vs. +10.9%), gross margin (75.0% vs. 63.3%), and GAAP EBITDA margin (31.1% vs. 24.6%) while carrying zero debt. Applying **27.3x NTM EV/GAAP EBITDA** (midpoint of 8-peer median 22.7x and pure-play Vertical SaaS median 31.9x) to Veeva's $1,324.9M NTM GAAP EBITDA plus $7,242.9M net cash implies **$254.58/share** ($218.68–$290.49). Applying the 8-peer median **27.4x Forward P/E** to $10.16 NTM Non-GAAP EPS implies **$277.80/share** ($179.53–$284.91).")

    comp_rows = []
    for r in range(5, 13):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            str(ws_comp.cell(r, 2).value)[:22],
            f"${float(ws_comp.cell(r, 7).value):,.0f}",
            f"{float(ws_comp.cell(r, 11).value)*100:.1f}%",
            f"{float(ws_comp.cell(r, 12).value)*100:.1f}%",
            f"{float(ws_comp.cell(r, 13).value)*100:.1f}%",
            f"{float(ws_comp.cell(r, 14).value):.1f}x",
            f"{float(ws_comp.cell(r, 15).value):.1f}x",
            f"{float(ws_comp.cell(r, 16).value):.1f}x",
        ])
    for r, lbl in [(14, "Maximum"), (15, "75th Percentile"), (16, "Median (All 8)"), (17, "25th Percentile"), (18, "Minimum"), (19, "Vert. SaaS Med. (5)"), (21, "VEEV (Subject)")]:
        comp_rows.append([
            "VEEV" if r == 21 else "",
            lbl,
            f"${float(ws_comp.cell(r, 7).value):,.0f}",
            f"{float(ws_comp.cell(r, 11).value)*100:.1f}%",
            f"{float(ws_comp.cell(r, 12).value)*100:.1f}%",
            f"{float(ws_comp.cell(r, 13).value)*100:.1f}%",
            f"{float(ws_comp.cell(r, 14).value):.1f}x",
            f"{float(ws_comp.cell(r, 15).value):.1f}x",
            f"{float(ws_comp.cell(r, 16).value):.1f}x",
        ])
    add_styled_table(doc, ["Ticker", "Company / Benchmark", "EV ($M)", "Rev Gr.", "GM %", "EBITDA %", "NTM EV/R", "NTM EV/E", "Fwd P/E"],
                     comp_rows, col_widths=[0.55, 1.55, 0.85, 0.65, 0.65, 0.70, 0.68, 0.70, 0.67],
                     bold_rows=[10, 13, 14], highlight_rows=[10, 14], font_size=7.4,
                     title="Table 6 — Public Comparable Companies & Statistical Benchmarks (As of Nov 27, 2026)",
                     source="Yahoo Finance / NYSE market data as of Nov 27, 2026; Comparable Companies tab of VEEV_Financial_Model_2026-11-28.xlsx.")

    add_chart(doc, "chart_20_peer_ev_ebitda_vs_growth.png", 15,
              "Relative Valuation Positioning: NTM EV/EBITDA vs. Revenue Growth",
              "Yahoo Finance / NYSE market data as of Nov 27, 2026; Comparable Companies tab.")
    add_chart(doc, "chart_21_peer_multiples_comparison.png", 16,
              "Trading Multiples Benchmark: VEEV vs. Vertical SaaS & Life Sciences Peers",
              "Yahoo Finance / NYSE market data as of Nov 27, 2026; Comparable Companies tab.")

    add_h1(doc, "4.4 Valuation Summary, Football Field & Target Price Reconciliation")
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            f"${float(ws_val.cell(r, 2).value):.2f}",
            f"${float(ws_val.cell(r, 3).value):.2f}",
            f"${float(ws_val.cell(r, 4).value):.2f}",
            f"{float(ws_val.cell(r, 5).value)*100:.0f}%",
            f"${float(ws_val.cell(r, 6).value):.2f}",
            f"{float(ws_val.cell(r, 7).value)*100:+.1f}%",
        ])
    add_styled_table(doc, ["Valuation Methodology", "Low", "Base", "High", "Wt.", "Wtd. Base", "Return"],
                     val_rows, col_widths=[2.95, 0.65, 0.70, 0.65, 0.50, 0.80, 0.75],
                     bold_rows=[0, 1, 2, 3, 6], highlight_rows=[6], font_size=7.8,
                     title="Table 7 — Multi-Methodology Valuation Summary (Rounded 12M Target: $249.00 | HOLD)",
                     source="Valuation Summary tab of VEEV_Financial_Model_2026-11-28.xlsx; Current price $271.60 as of Nov 27, 2026.")

    add_chart(doc, "chart_32_valuation_football_field.png", 18,
              "Veeva Systems (VEEV) — Valuation Football Field Summary ($249.00 Target vs. $271.60 Current)",
              "Valuation Summary tab of VEEV_Financial_Model_2026-11-28.xlsx; NYSE closing price as of Nov 27, 2026.")

    add_h1(doc, "4.5 Upcoming Catalysts & Triggers to Upgrade/Downgrade")
    render_md_section(doc, extract_md_section(TASK3_PATH.read_text(encoding="utf-8"), "## 6. KEY CATALYSTS & RISKS TO TARGET PRICE", None))

    # ==========================================================================
    # APPENDICES (A: MODEL AUDIT, B: DATA SOURCES HYPERLINKS, C: DISCLOSURES)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDICES, DATA SOURCES & MANDATORY DISCLOSURES")

    add_h1(doc, "Appendix A — Revenue Model Disaggregation & Automated Model QA Audit")
    rev_rows = [
        ["Sub. — Commercial Solutions"] + fmt_r(ws_rev, 6, ann_cols, "curr"),
        ["Sub. — R&D & Quality Solutions"] + fmt_r(ws_rev, 8, ann_cols, "curr"),
        ["Total Subscription Services"] + fmt_r(ws_rev, 10, ann_cols, "curr"),
        ["Prof. Services — Commercial"] + fmt_r(ws_rev, 13, ann_cols, "curr"),
        ["Prof. Services — R&D & Quality"] + fmt_r(ws_rev, 15, ann_cols, "curr"),
        ["Total Professional Services"] + fmt_r(ws_rev, 17, ann_cols, "curr"),
        ["Total Revenue ($M)"] + fmt_r(ws_rev, 20, ann_cols, "curr"),
        ["North America"] + fmt_r(ws_rev, 26, ann_cols, "curr"),
        ["Europe"] + fmt_r(ws_rev, 27, ann_cols, "curr"),
        ["Asia Pacific"] + fmt_r(ws_rev, 28, ann_cols, "curr"),
        ["Other International"] + fmt_r(ws_rev, 29, ann_cols, "curr"),
        ["Geo Reconciliation Check (= $0)"] + fmt_r(ws_rev, 31, ann_cols, "curr"),
    ]
    add_styled_table(doc, ["Revenue Disaggregation ($M)"] + ann_hdrs[1:], rev_rows, col_widths=[1.75] + [0.583]*9,
                     bold_rows=[2, 5, 6, 11], highlight_rows=[6], font_size=7.0,
                     title="Table 8 — Revenue Disaggregation by Product Area & Geography (FY2023A–FY2031E)",
                     source="Revenue Model tab of VEEV_Financial_Model_2026-11-28.xlsx; FY24 & FY26 10-K Note 15; Base Case [ASSUMPTION].")

    qa_rows = [
        ["scripts/recalc_xlsx.py (--in-place)", "PASS (Exit 0)", "1,494 live formulas; 0 formula errors; 0 uncached formulas; 0 What-If data tables"],
        ["validate_dcf.py (DCF Integrity)", "PASS (Exit 0)", "0 errors; 1 expected warning (78.6% TV/EV mature diagnostic — disclosed, not tuned)"],
        ["Balance Sheet Accounting Identity", "PASS (0.00)", "Assets - (Liabilities + Equity) = $0.00 across all 10 historical, LTM, and forecast periods"],
        ["Revenue Geography Reconciliation", "PASS (0.00)", "Geographic sum - Product area sum = $0.00 across all 10 periods"],
        ["Sensitivity Grid Center Verification", "PASS (Exact)", "Perp DCF center E69 = $190.16 (== C58); Exit Mult center E78 = $290.09 (== D58)"],
    ]
    add_styled_table(doc, ["Automated QA Check", "Status", "Verified Output"], qa_rows,
                     col_widths=[2.0, 1.1, 3.9], bold_rows=[0, 1], font_size=7.8,
                     title="Table 9 — Financial Model Automated Quality Assurance Log")

    add_h1(doc, "Appendix B — Data Sources & Primary References")
    sources_list = [
        ("SEC Form 10-K (FY2026, ended Jan 31, 2026; filed Mar 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1393052/000139305226000014/veev-20260131.htm"),
        ("SEC Form 10-Q (Q2 FY2027, ended Jul 31, 2026; filed Aug 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1393052/000139305226000036/veev-20260731.htm"),
        ("SEC Schedule 14A Proxy Statement (DEF 14A; filed May 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1393052/000114036126018796/ny20062821x1_def14a.htm"),
        ("SEC Form 8-K (2026 Investor Day & Q3 FY27 Guidance; filed Nov 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1393052/000139305226000039/veev-20261105.htm"),
        ("SEC Form 8-K (Executive Transition: Dan Rizzo / Thomas Schwenger; filed Aug 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1393052/000121390026092096/ea0302765-8k_veeva.htm"),
        ("SEC Form 8-K (IQVIA Settlement & Global Partnership; filed Aug 18, 2025)", "https://www.sec.gov/Archives/edgar/data/1393052/000139305225000058/veev-20250813.htm"),
        ("SEC Form 10-K (FY2024, ended Jan 31, 2024; filed Mar 25, 2024)", "https://www.sec.gov/Archives/edgar/data/1393052/000139305224000013/veev-20240131.htm"),
        ("Veeva Q2 FY2027 Earnings Release (Aug 26, 2026)", "https://ir.veeva.com/news/news-details/2026/Veeva-Announces-Fiscal-2027-Second-Quarter-Results/default.aspx"),
        ("Veeva Press Release — 14 of Top 20 Biopharmas Commit to Vault CRM (Sept 23, 2026)", "https://www.veeva.com/resources/vault-crm-extends-market-leadership-as-another-top-20-biopharma-chooses-veeva/"),
        ("Veeva & IQVIA — IQVIA Selects Veeva Clinical Operations Applications (Oct 13, 2026)", "https://www.veeva.com/resources/iqvia-selects-veeva-clinical-operations-applications/"),
        ("Salesforce Newsroom — Agentforce Life Sciences Used by >140 Organizations (May 19, 2026)", "https://www.salesforce.com/news/stories/agentforce-life-sciences-140-organizations/"),
        ("Federal Reserve Bank of St. Louis (FRED DGS10) — 10-Year US Treasury Yield (Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_para(doc, "Market Data Note: Historical share prices, betas, and peer comparables retrieved via Yahoo Finance / NYSE market feeds as of November 27, 2026 close.", size=8.2, italic=True, color=RGB_GREY)

    add_h1(doc, "Appendix C — Disclosures & Important Disclaimers (MANDATORY)")
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER; disc_tbl.autofit = False
    dsc = disc_tbl.cell(0, 0); dsc.width = Inches(7.0)
    set_cell_shading(dsc, PALE_HEX); set_cell_margins(dsc, top=80, bottom=80, left=100, right=100)
    disc_items = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions."),
        ("NOT INVESTMENT ADVICE: ", "This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security (including Veeva Systems Inc., NYSE: VEEV) or financial instrument."),
        ("DATA PROVENANCE & ASSUMPTIONS: ", "Historical financial figures are sourced directly from primary SEC filings cited herein (FY2024 Form 10-K, FY2026 Form 10-K, Q2 FY2027 Form 10-Q, 2026 DEF 14A, and Form 8-K filings). Forward projections, TAM sub-segment splits, WACC ERP inputs, and valuation scenario probabilities represent illustrative analyst assumptions ([ASSUMPTION]) subject to independent human verification. Any unavailable primary metric is explicitly marked [UNSOURCED]. GAAP and Non-GAAP figures are separated and reconciled throughout; Stock-Based Compensation is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow."),
        ("STANDARDIZED RATING DEFINITIONS: ", "Buy = 12-month expected total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Target prices and ratings are subject to material change upon Q3 FY2027 results (scheduled December 3, 2026), interest rate shifts, and competitive developments."),
        ("ANALYST REVIEW SIGN-OFF: ", "Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 28, 2026  |  Review Sign-Off Date: [DATE]"),
    ]
    for idx, (lead, body) in enumerate(disc_items):
        p = dsc.paragraphs[0] if idx == 0 else dsc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        r1 = p.add_run(lead); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.2); r1.font.color.rgb = RGB_RED if idx == 0 else RGB_NAVY
        r2 = p.add_run(body); r2.font.name = "Calibri"; r2.font.size = Pt(8.2); r2.font.color.rgb = RGB_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")

if __name__ == "__main__":
    build_report()
