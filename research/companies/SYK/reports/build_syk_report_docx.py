#!/usr/bin/env python3
"""
Stryker Corporation (NYSE: SYK) — Task 5 Institutional Initiation Report DOCX Assembler
Reads reconciled cached values from SYK_Financial_Model_2026-11-28.xlsx (data_only=True),
Task 1 Company Research Document verbatim, Task 3 Valuation Analysis, and Task 4 300 DPI PNG charts.
Outputs: research/companies/SYK/reports/SYK_Initiation_Report_2026-11-28.docx
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = Path("research/companies/SYK")
MODEL_PATH = BASE_DIR / "models/SYK_Financial_Model_2026-11-28.xlsx"
TASK1_MD = BASE_DIR / "reports/SYK_Research_Document_2026-11-28.md"
TASK3_MD = BASE_DIR / "reports/SYK_Valuation_Analysis_2026-11-28.md"
CHART_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/SYK_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
WARN_HEX = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x2E, 0x7D, 0x32)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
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
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rPr.extend([rFonts, color, u, sz])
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


def add_formatted_runs(p, text, font_size=9.5, color=RGB_DARK):
    """Parse inline **bold**, *italic*, and `code` cleanly — zero raw markdown tokens left."""
    # Strip backticks cleanly
    clean = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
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
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = color


def add_section_banner(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="3" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="3" w:color="{NAVY_HEX}"/>'
        f'</w:pBdr>'
    ))
    r = p.add_run("  " + title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    return p


def add_h2(doc, title):
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h3(doc, title):
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK
    return p


def add_body_p(doc, text, space_after=4, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text, bullet_char="• ", font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, filename, caption, source, width_in=5.95):
    img_path = CHART_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = RGB_NAVY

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
    rs.font.name = "Calibri"; rs.font.size = Pt(8); rs.font.italic = True; rs.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, highlight_rows=None, font_size=8.3, caption=None, source=None):
    highlight_rows = highlight_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, 45, 45, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE
        if col_widths:
            cell.width = Inches(col_widths[j])

    # Data rows
    for i, row in enumerate(rows):
        tr = tbl.rows[i + 1]
        tr._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row):
            cell = tr.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, 32, 32, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK
            if col_widths:
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(8); rs.font.italic = True; rs.font.color.rgb = RGB_GREY
    return tbl


def parse_markdown_sections(md_text):
    """Split a markdown document by level-2 headings (## N. TITLE) into dict[heading -> body]."""
    sections = {}
    cur = None
    buf = []
    for line in md_text.splitlines():
        m = re.match(r"^##\s+(.+)$", line)
        if m:
            if cur:
                sections[cur] = "\n".join(buf).strip()
            cur = m.group(1).strip()
            buf = []
        else:
            if cur is not None:
                buf.append(line)
    if cur:
        sections[cur] = "\n".join(buf).strip()
    return sections


def render_md_block(doc, md_body):
    """Convert markdown prose, ### subheadings, bullets, and markdown tables into clean native Word elements."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h3(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                data_rows = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        data_rows.append(cells)
                if data_rows:
                    add_styled_table(doc, hdrs, data_rows, right_align_from=len(hdrs), font_size=8.0)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet_p(doc, txt, bullet_char="• ")
            i += 1
            continue
        # Regular paragraph
        para_lines = [ln]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_lines.append(nxt)
            i += 1
        add_body_p(doc, " ".join(para_lines))


def fmt_curr(v):
    if v is None: return "—"
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(v):
    if v is None: return "—"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None: return "—"
    return f"${v:.2f}"


def fmt_mult(v):
    if v is None: return "—"
    return f"{v:.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rev_ws = wb["Revenue Model"]
    is_ws = wb["Income Statement"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    wacc_ws = wb["WACC"]
    dcf_ws = wb["DCF"]
    comps_ws = wb["Comparable Companies"]
    vs_ws = wb["Valuation Summary"]

    t1_sections = parse_markdown_sections(TASK1_MD.read_text(encoding="utf-8"))

    doc = Document()

    # Page setup: US Letter, 0.70" left/right margins (7.1" content width -> 6.0" charts sit with generous breathing room)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.70)
    sec.right_margin = Inches(0.70)
    sec.different_first_page_header_footer = False

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Running Header & Footer (Draft Notice + Page X of Y)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("STRYKER CORPORATION (NYSE: SYK)  |  INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
    rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = RGB_GREY

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)        |        Page ")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.5); rf1.font.color.rgb = RGB_GREY
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = RGB_GREY
    add_field(r_pg, "PAGE")
    rf2 = ftr.add_run(" of "); rf2.font.name = "Calibri"; rf2.font.size = Pt(7.5); rf2.font.color.rgb = RGB_GREY
    r_num = ftr.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = RGB_GREY
    add_field(r_num, "NUMPAGES")

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Draft Warning Banner
    p_warn = doc.add_paragraph()
    p_warn.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_warn.paragraph_format.space_before = Pt(0); p_warn.paragraph_format.space_after = Pt(4)
    p_warn._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{WARN_HEX}"/>'))
    rw = p_warn.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rw.font.name = "Calibri"; rw.font.size = Pt(8.5); rw.font.bold = True; rw.font.color.rgb = RGB_RED

    # Masthead Banner
    p_mast = doc.add_paragraph()
    p_mast.paragraph_format.space_before = Pt(0); p_mast.paragraph_format.space_after = Pt(6)
    p_mast._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
    rm1 = p_mast.add_run("  INITIATING COVERAGE   |   STRYKER CORPORATION (NYSE: SYK)\n")
    rm1.font.name = "Calibri"; rm1.font.size = Pt(14); rm1.font.bold = True; rm1.font.color.rgb = RGB_WHITE
    rm2 = p_mast.add_run("  Healthcare — Diversified MedTech & Orthopaedic Robotics   |   November 28, 2026   |   Currency: USD")
    rm2.font.name = "Calibri"; rm2.font.size = Pt(9); rm2.font.italic = True; rm2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = top_tbl.rows[0].cells
    c_left.width = Inches(2.55)
    c_right.width = Inches(4.55)
    shade_cell(c_left, ZEBRA_HEX)
    set_cell_margins(c_left, 60, 60, 80, 80)
    set_cell_margins(c_right, 20, 20, 40, 20)

    # Populate Left Rating Box
    p_r = c_left.paragraphs[0]
    p_r.paragraph_format.space_after = Pt(4)
    rr1 = p_r.add_run("RATING:  HOLD\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.bold = True; rr1.font.color.rgb = RGB_NAVY
    rr2 = p_r.add_run("12-Month Target Price: $361.00\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(10.5); rr2.font.bold = True; rr2.font.color.rgb = RGB_GREEN
    kv_lines = [
        ("Current Price (2026-11-27):", "$334.27"),
        ("Implied Capital Return:", "+8.0% (+9.0% Total)"),
        ("Indicated Dividend Yield:", "1.1% ($3.52/sh)"),
        ("52-Week Trading Range:", "$267.00 – $389.33"),
        ("Market Cap (Diluted):", "$128.6B (384.6M sh)"),
        ("Enterprise Value:", "$140.2B"),
        ("Net Debt (Q3 2026):", "$11.66B (1.6x EBITDA)"),
        ("Bear / Base / Bull:", "$278 / $361 / $431"),
        ("WACC / Term. g / Exit:", "8.35% / 3.00% / 16.5x"),
    ]
    for k, v in kv_lines:
        pk = c_left.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(0.8)
        rk = pk.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.font.bold = True
        rv = pk.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.8)

    pa = c_left.add_paragraph()
    pa.paragraph_format.space_before = Pt(3); pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nDate: Nov 28, 2026 | DRAFT — INTERNAL REVIEW ONLY")
    ra.font.name = "Calibri"; ra.font.size = Pt(7.2); ra.font.italic = True; ra.font.color.rgb = RGB_GREY

    # Populate Right Figure 1 Stock Chart
    pr_cap = c_right.paragraphs[0]
    pr_cap.paragraph_format.space_after = Pt(1)
    rrc = pr_cap.add_run("Figure 1 - Stryker (SYK) 2-Year Stock Performance vs. S&P 500 & IHI")
    rrc.font.name = "Calibri"; rrc.font.size = Pt(8.2); rrc.font.bold = True; rrc.font.color.rgb = RGB_NAVY
    pr_img = c_right.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
    pr_src = c_right.add_paragraph()
    pr_src.paragraph_format.space_after = Pt(0)
    rrs = pr_src.add_run("Source: Yahoo Finance daily close (Nov 29, 2024 – Nov 27, 2026); internal draft target.")
    rrs.font.name = "Calibri"; rrs.font.size = Pt(7.2); rrs.font.italic = True; rrs.font.color.rgb = RGB_GREY

    # Headline Bar
    p_hd = add_section_banner(doc, "INITIATING COVERAGE — HOLD ($361 TARGET) | ELITE MEDTECH MOAT FAIRLY PRICED AMID 2026 OVERHANGS")
    p_hd.paragraph_format.space_before = Pt(4); p_hd.paragraph_format.space_after = Pt(3)

    # 4 Quantified Square Bullets
    p1_bullets = [
        "**Initiating at HOLD with a $361.00 12-Month Target Price (+8.0% Capital Upside; +9.0% Total Return).** We initiate coverage of Stryker (SYK) following its ~10% post-Q3 2026 pullback to $334.27 (20.5x FY27E Adj. P/E; 18.9x LTM Adj. EV/EBITDA). Our 50/50 blend of Intrinsic DCF ($352.84 Perpetuity at 8.35% WACC / 3.00% g; $390.68 Exit Mult at 16.5x FY31E EBITDA) and Relative Comps ($347.96 at 17.5x NTM Adj. EBITDA; $358.30 at 22.0x NTM Adj. P/E) supports $361/sh, below our +15% Buy hurdle in a 4.94% 10Y Treasury regime. We view ~$310–$315/sh as a compelling Buy entry zone.",
        "**MedSurg & Ortho Tech Strength Offsets Near-Term Joint & Vascular Friction.** In Q3 2026, MedSurg & Neurotechnology grew +9.1% organically (Endoscopy +13.9%, Medical +9.7%) and recast Ortho Tech (Mako 4, Mako RPS handheld robotics, ortho instruments) surged +15.8%. Conversely, U.S. Hips fell -0.6% and U.S. Knees slowed to +1.3% (~2.5% market growth on payer prior-auth friction), while Peripheral Vascular (Inari Medical) took a $293M goodwill impairment due to supply constraints — prompting lower FY26 organic growth guidance (6.5%–7.0%) and Adj. EPS ($14.80–$14.90).",
        "**Portfolio Upgrade & Soft-Tissue Robotics Optionality Support 2027+ Re-Acceleration.** Stryker divested sluggish $707M Spinal Implants (Apr 2025), launched Mako 4 and ASC-targeted Mako RPS (Jul 2026), acquired AVS's IVL platform ($705M incl. milestones, May 2026), and forged an Oct 2026 CMR Surgical alliance (~$400M preferred equity, exclusive U.S. Versius Plus distribution, 100% buyout option). We model 7.7% FY26E–31E revenue CAGR ($26.9B to $38.9B) and +290 bps Adj. OPM expansion (26.5% to 29.4%) [ASSUMPTION].",
        "**Durable FCF, $3.0B Buyback & Leadership Continuity Anchor Downside.** Stryker generated $4.57B LTM Levered FCF (17.4% margin), repurchased $1.0B in Q3 2026, and authorized $3.0B more in Oct 2026 at 1.6x net leverage. Incoming CEO Spencer Stiles (27-year veteran; effective Jan 1, 2027, with Kevin Lobo remaining Executive Chair) provides continuity, though investors await clean FY27 guidance before re-rating shares.",
    ]
    for b in p1_bullets:
        bp = add_bullet_p(doc, b, bullet_char="■ ", font_size=8.0)
        bp.paragraph_format.space_after = Pt(2)
        bp.paragraph_format.line_spacing = 1.05

    # Page 1 Financial & Valuation Summary Table (FY24A - FY28E)
    p1_cols = ["C", "D", "F", "G", "H"]
    p1_hdrs = ["Key Metric ($M, except EPS & Multiples)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    ev_curr = float(dcf_ws["C19"].value)
    px_curr = float(dcf_ws["C8"].value)
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_curr(is_ws[f"{c}6"].value) for c in p1_cols],
        ["Net Sales YoY Growth (%)"] + [fmt_pct(is_ws[f"{c}7"].value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(is_ws[f"{c}10"].value) for c in p1_cols],
        ["GAAP Operating Margin (%)"] + [fmt_pct(is_ws[f"{c}17"].value) for c in p1_cols],
        ["Non-GAAP Adj. Operating Margin (%)"] + [fmt_pct(is_ws[f"{c}39"].value) for c in p1_cols],
        ["Non-GAAP Adj. EBITDA ($M)"] + [fmt_curr(is_ws[f"{c}42"].value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(is_ws[f"{c}28"].value) for c in p1_cols],
        ["Non-GAAP Adj. Diluted EPS ($/sh)"] + [fmt_eps(is_ws[f"{c}41"].value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_curr(cf_ws[f"{c}31"].value) for c in p1_cols],
        ["P / Adj. Diluted EPS (x)"] + [fmt_mult(px_curr / float(is_ws[f"{c}41"].value)) for c in p1_cols],
        ["EV / Net Sales (x)"] + [fmt_mult(ev_curr / float(is_ws[f"{c}6"].value)) for c in p1_cols],
        ["EV / Adj. EBITDA (x)"] + [fmt_mult(ev_curr / float(is_ws[f"{c}42"].value)) for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[2.85, 0.85, 0.85, 0.85, 0.85, 0.85],
        right_align_from=1, highlight_rows={0, 7, 8}, font_size=7.3,
        source="Stryker FY2025 10-K (Feb 11, 2026), Q3 2026 10-Q (Oct 30, 2026), internal draft model [ASSUMPTION]. GAAP & Non-GAAP separated."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, 16, 16, 45, 45)

    doc.add_page_break()

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    add_section_banner(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "(Table of Contents fields update automatically upon opening in Microsoft Word or LibreOffice export.)", space_after=8, font_size=8.5)

    toc_preview = [
        ["Section", "Primary Focus & Embedded Visuals"],
        ["Page 1: Initiating Coverage Tearsheet", "HOLD Rating, $361 Target, Figure 1 Stock Chart, 4 Thesis Bullets, Summary Financials"],
        ["Section 1: Investment Thesis & Key Risks", "4 Core Thesis Pillars, Disconfirming Evidence, 11 Categorized Risks, Figure 5 & Figure 8"],
        ["Section 2: Company Overview & History (Company 101)", "Business Model, Recast Segments, M&A Playbook (2013–2026), Figures 6 & 7"],
        ["Section 3: Management Team & Corporate Governance", "Executive Bios (Lobo, Stiles, Wells, Pierce), Jan 2027 CEO Succession, Board & Ownership"],
        ["Section 4: Products, Customers & Go-to-Market", "MedSurg & Neurotech, Ortho Tech / Mako 4 & RPS, CMR Versius Alliance, ASC Strategy"],
        ["Section 5: Industry Overview, Competitive Landscape & TAM", "$125B TAM Sizing, Peer Matrix vs. ZBH/JNJ/MDT/BSX/ISRG/PEN, Moat & Vulnerabilities"],
        ["Section 6: Financial Analysis, Projections & Scenarios", "FY23A–FY31E IS/CF/BS, GAAP vs. Non-GAAP, Deleveraging, Bear/Base/Bull, Figures 2–4 & 9–16"],
        ["Section 7: Valuation Analysis & Catalysts", "Gross-Debt WACC (8.35%), 5Y DCF, 5x5 Sensitivity Heatmap, Comps, Football Field, Figures 17–21"],
        ["Appendix A: Extended Financial Statements", "Full Projected Income Statement, Cash Flow Statement & Balance Sheet (FY23A–FY31E)"],
        ["Appendix B: Data Sources & References", "Primary SEC EDGAR Filings (Clickable Hyperlinks), Company IR, Market & Industry Data"],
        ["Appendix C: Disclosures & Important Disclaimers", "Mandatory Draft Notice, Non-Advice Disclaimer, Assumption Policy & Analyst Sign-Off"],
    ]
    add_styled_table(doc, toc_preview[0], toc_preview[1:], col_widths=[2.6, 4.5], right_align_from=2, font_size=8.5)
    doc.add_page_break()

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # ==========================================================================
    add_section_banner(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT")
    add_h2(doc, "1.1 Core Investment Thesis — Why HOLD at $334.27 (Target $361.00)")
    add_body_p(doc,
        "Stryker Corporation represents a gold-standard MedTech franchise whose long-term compounding power is temporarily colliding with "
        "elevated interest rates and a cluster of 2026 execution headwinds. Over the past four years (FY2021–FY2025), Stryker compounded revenue at "
        "10.1% annually to $25.1B while expanding Adjusted operating margins to 26.3% and generating $4.28B in Levered Free Cash Flow (FY2025 10-K). "
        "Yet in 2026, three discrete issues — a March 11 global cybersecurity incident (~$375M Q1 revenue disruption), Peripheral Vascular (Inari Medical) "
        "supply constraints culminating in a $293M Q3 goodwill impairment, and a Q3 deceleration in U.S./European hip and knee volumes (~2.5% estimated market growth) "
        "— forced management to cut full-year 2026 organic growth guidance from 8.3%–9.3% to 6.5%–7.0% and Adjusted EPS from $14.95–$15.10 to $14.80–$14.90."
    )
    add_body_p(doc,
        "Our institutional thesis rests on four quantifiable pillars balanced against honest appraisal of near-term disconfirming evidence:"
    )
    thesis_pillars = [
        "**Pillar 1 — Mako SmartRobotics & Turnkey ASC Bundling Sustain Structural Share Gains:** With 3,000+ Mako systems installed across 45+ countries and over 2.5M cumulative robotic procedures, Stryker commands an estimated ~60%+ share of robotic-assisted joint arthroplasty [ASSUMPTION]. The Q1 2026 creation of the Ortho Tech franchise (combining Mako with orthopaedic power tools) delivered +15.8% YoY growth in Q3 2026, powered by Mako 4 upgrades and the July 2026 full commercial release of Mako RPS (handheld robotics built specifically for space-constrained ASCs). Because Stryker is the sole MedTech vendor capable of outfitting an entire greenfield ASC via Flex Financial, it captures durable implant pull-through even when broader joint volumes soften.",
        "**Pillar 2 — MedSurg & Neurotechnology Provides a Resilient High-Single-Digit Growth Engine:** Representing 54.9% of 9M 2026 recast net sales ($10.50B), MedSurg & Neurotechnology grew +9.1% organically in Q3 2026 (Endoscopy +13.9%, Medical +9.7%, Vascular +8.0%, Instruments +5.1%). Secular hospital labor shortages (driving ProCuity smart beds and Vocera/care.ai workflow adoption), the LIFEPAK 35 EMS refresh cycle, 1788 fluorescence visualization, and non-elective stroke/neurosurgical volume insulate consolidated earnings from elective orthopaedic pauses.",
        "**Pillar 3 — Disciplined Portfolio Rotation & Capital-Efficient Soft-Tissue Robotics Entry:** Management upgraded Stryker's structural growth algorithm by divesting its sluggish $707M Spinal Implants business to VB Spine (April 2025), adding next-generation intravascular lithotripsy via Amplitude Vascular Systems ($705M total incl. milestones, May 2026), and structuring a capital-efficient ~$400M preferred equity + exclusive U.S. distribution + 100% buyout option alliance with UK-based CMR Surgical (October 2026). Rather than absorbing immediate operating dilution from a multi-billion soft-tissue robotics buyout, Stryker can validate Versius Plus U.S. commercial traction through its existing Endoscopy and ASC sales channel before exercising its option.",
        "**Pillar 4 — Margin Expansion & Cash Deployment Provide Valuation Support, But Rate Regime Caps Upside:** We forecast Adjusted operating margins expanding +290 bps from 26.5% in FY2026E to 29.4% by FY2031E (GAAP operating margin rising from 20.0% to 27.5% as cyber/impairment charges fade and amortization steps down), lifting Levered FCF from $4.81B to $8.96B [ASSUMPTION]. Combined with $1.0B of Q3 2026 buybacks and a $3.0B fresh authorization, downside is well-anchored near ~$278–$310/sh. However, with 10Y Treasury yields at 4.94% (WACC = 8.35%), our $361 target offers +8.0% upside — warranting a disciplined HOLD until either shares retrace toward ~$310–$315 or H1 2027 confirms hip/knee and Inari re-acceleration.",
    ]
    for p_txt in thesis_pillars:
        add_bullet_p(doc, p_txt)

    add_chart(doc, "chart_05_q3_2026_franchise_divergence.png",
              "Figure 5 - Q3 2026 & 9M 2026 Franchise Growth Divergence (MedSurg & Ortho Tech Strength vs. Joint Slowdown)",
              "Stryker Q3 2026 Form 10-Q (filed Oct 30, 2026) & Q3 2026 Earnings Release.")

    add_h2(doc, "1.2 Comprehensive Risk Assessment (11 Risks Across 4 Categories)")
    if "9. RISK ASSESSMENT" in t1_sections:
        render_md_block(doc, t1_sections["9. RISK ASSESSMENT"])

    doc.add_page_break()

    # ==========================================================================
    # SECTIONS 2–5: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    add_section_banner(doc, "2. COMPANY OVERVIEW & HISTORY (COMPANY 101)")
    add_h2(doc, "2.1 Company Overview & Business Model")
    if "1. COMPANY OVERVIEW" in t1_sections:
        render_md_block(doc, t1_sections["1. COMPANY OVERVIEW"])
    add_chart(doc, "chart_06_segment_mix_evolution.png",
              "Figure 6 - Segment Revenue Mix Evolution (Recast Q1 2026 Structure: MedSurg & Neurotech vs. Orthopaedics)",
              "Stryker FY2025 Form 10-K, Q3 2026 Form 10-Q, Revenue Model tab [ASSUMPTION].")

    add_h2(doc, "2.2 Company History & Strategic Transformation")
    if "2. COMPANY HISTORY" in t1_sections:
        render_md_block(doc, t1_sections["2. COMPANY HISTORY"])
    add_chart(doc, "chart_07_strategic_ma_history.png",
              "Figure 7 - Stryker Landmark Platform Acquisitions & Strategic Alliances (2013–2026)",
              "Stryker SEC Form 10-K filings (2013–2025) & Q3 2026 Form 10-Q Notes 7 & 12.")

    add_section_banner(doc, "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE")
    if "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE" in t1_sections:
        render_md_block(doc, t1_sections["3. MANAGEMENT TEAM & CORPORATE GOVERNANCE"])

    add_section_banner(doc, "4. PRODUCTS, CUSTOMERS & GO-TO-MARKET STRATEGY")
    add_h2(doc, "4.1 Products & Services Portfolio")
    if "4. PRODUCTS & SERVICES" in t1_sections:
        render_md_block(doc, t1_sections["4. PRODUCTS & SERVICES"])
    add_h2(doc, "4.2 Customers & Go-to-Market Execution")
    if "5. CUSTOMERS & GO-TO-MARKET STRATEGY" in t1_sections:
        render_md_block(doc, t1_sections["5. CUSTOMERS & GO-TO-MARKET STRATEGY"])

    add_section_banner(doc, "5. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY")
    add_h2(doc, "5.1 Medical Technology Industry Dynamics")
    if "6. INDUSTRY OVERVIEW" in t1_sections:
        render_md_block(doc, t1_sections["6. INDUSTRY OVERVIEW"])
    add_h2(doc, "5.2 Competitive Landscape & Economic Moat")
    if "7. COMPETITIVE LANDSCAPE" in t1_sections:
        render_md_block(doc, t1_sections["7. COMPETITIVE LANDSCAPE"])
    add_h2(doc, "5.3 Total Addressable Market (TAM / SAM / SOM)")
    if "8. MARKET OPPORTUNITY (TAM / SAM / SOM)" in t1_sections:
        render_md_block(doc, t1_sections["8. MARKET OPPORTUNITY (TAM / SAM / SOM)"])
    add_chart(doc, "chart_08_tam_and_penetration.png",
              "Figure 8 - Stryker Addressable Market Sizing (~$125B Total TAM) & Current Penetration Runway",
              "Gabelli Funds MedTech Report (Apr 2025), Stryker Q3 2026 10-Q, internal TAM estimates [ASSUMPTION].")

    doc.add_page_break()

    # ==========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # ==========================================================================
    add_section_banner(doc, "6. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS")

    add_h2(doc, "6.1 Historical Financial Performance (FY2023A–LTM Q3 2026A)")
    add_body_p(doc,
        "Stryker delivered standout historical top-line and cash-flow compounding from FY2023A through LTM Q3 2026A. Consolidated net sales expanded "
        "from $20,498M in FY2023A to $22,595M in FY2024A (+10.2%) and $25,116M in FY2025A (+11.2% reported; +10.3% organic), reaching $26,300M on an LTM "
        "basis through Q3 2026 (FY2025 10-K; Q3 2026 10-Q). GAAP Gross Margin improved from 63.7% in FY2023A to 64.0% in FY2025A and 65.3% LTM Q3 2026A "
        "(aided by a $158M GAAP reversal of 2025 tariffs in 9M 2026 alongside product mix and pricing gains). Crucially, we maintain strict separation between "
        "GAAP and Non-GAAP profitability: GAAP Operating Margin stood at 19.5% ($4,889M) in FY2025A and 20.7% ($5,433M) LTM Q3 2026A — approximately 570–680 bps "
        "below Non-GAAP Adjusted Operating Margin of 26.3% ($6,603M) in FY2025A and 26.4% ($6,948M) LTM Q3 2026A — driven primarily by purchased intangible "
        "amortization ($732M FY25A; $719M LTM), goodwill/asset impairments ($977M FY24A Spinal Implants; $293M Q3 26 Peripheral Vascular), and acquisition/structural "
        "optimization charges. Operating cash flow scaled strongly from $3,711M in FY2023A to $5,044M in FY2025A and $5,446M LTM Q3 2026A, yielding $4,573M "
        "of Levered Free Cash Flow (17.4% FCF margin; 83% conversion of LTM Adjusted Net Earnings)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Stryker Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2031E)",
              "Stryker FY2025 Form 10-K, Q3 2026 Form 10-Q, Income Statement tab [ASSUMPTION].")

    add_h2(doc, "6.2 Revenue Model & Segment / Geographic Projection Assumptions [ASSUMPTION]")
    add_body_p(doc,
        "Our Base Case financial model mirrors Stryker's Q1 2026 recast reporting structure across both segments (MedSurg & Neurotechnology and Orthopaedics) "
        "and four geographic regions (United States, EMEA, APAC, Other Countries). For FY2026E, we forecast consolidated net sales of $26,878M (+7.0% reported, "
        "incorporating Q3 2026 guidance of 6.5%–7.0% organic growth plus modest FX tailwinds, implying Q4 2026E revenue of $7,749M, +8.1% YoY). Over the 5-year "
        "DCF explicit window (FY2026E–FY2031E), we project a 7.7% consolidated revenue CAGR to $38,891M [ASSUMPTION]:"
    )
    rev_bullets = [
        "**MedSurg & Neurotechnology (8.3% FY26E–31E CAGR, $14.9B to $22.3B):** Led by Vascular (+11.1% CAGR as Inari supply normalizes and AVS IVL launches in ~2028E), Endoscopy (+8.5% CAGR via 1788 fluorescence, Sports Medicine, and exclusive U.S. CMR Versius Plus agency revenues beginning 2027E), Instruments (+7.4% CAGR via Sonopet 3, OptaBlate BVN, NICO), and Medical (+6.9% CAGR via LIFEPAK 35 and ProCuity/Vocera).",
        "**Orthopaedics (6.8% FY26E–31E CAGR, $11.9B to $16.6B):** Led by Ortho Tech (+9.2% CAGR on Mako 4 upgrades and ASC Mako RPS rollout) and Trauma & Extremities (+7.7% CAGR via Pangea plating, Perform shoulder, ZuriMED, and foot & ankle). Knees (+5.3% CAGR) and Hips (+4.6% CAGR) recover gradually from 2026's payer-driven soft patch as robotic penetration exceeds 65% of Stryker's U.S. knees, while divested Spinal Implants winds down to $0 by FY2027E.",
        "**Geographic Mix Shift:** International revenue grows ~150–200 bps faster than U.S. revenue as Mako, Inari, and Wright Medical scale across Europe and Japan, lifting International share from 24.3% in FY2025A to 26.8% by FY2031E (U.S. 73.2%).",
    ]
    for rb in rev_bullets:
        add_bullet_p(doc, rb)

    # Revenue by Segment Summary Table
    rev_cols = ["B", "C", "D", "F", "G", "H", "K"]
    rev_hdrs = ["Segment / Franchise ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY31E"]
    rev_tbl_rows = []
    for r_idx, lbl in [
        (7, "Instruments (incl. Neuro Cranial)"),
        (8, "Endoscopy"),
        (9, "Medical"),
        (10, "Vascular (Neuro + Inari/AVS)"),
        (11, "**Total MedSurg & Neurotechnology**"),
        (14, "Trauma and Extremities"),
        (15, "Ortho Tech (Mako + Ortho Inst.)"),
        (16, "Knees"),
        (17, "Hips"),
        (18, "Spinal Implants (Divested)"),
        (19, "**Total Orthopaedics**"),
        (21, "**Consolidated Net Sales**"),
        (28, "United States"),
        (32, "Total International"),
    ]:
        rev_tbl_rows.append([lbl] + [fmt_curr(rev_ws[f"{c}{r_idx}"].value) for c in rev_cols])
    add_styled_table(
        doc, rev_hdrs, rev_tbl_rows, col_widths=[2.20, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        right_align_from=1, highlight_rows={4, 10, 11}, font_size=7.8,
        caption="Table 1 - Revenue Disaggregation by Recast Franchise & Geography (FY2023A–FY2031E)",
        source="Stryker FY2025 10-K Note 14 (recast per Q3 2026 10-Q Note 1), Revenue Model tab [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Product Franchise (Recast Q1 2026 Structure, FY2023A–FY2031E)",
              "Stryker FY2025 10-K Note 14, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Consolidated Net Sales by Geographic Region (FY2023A–FY2031E)",
              "Stryker FY2025 10-K Note 14, Q3 2026 10-Q Note 10, Revenue Model tab [ASSUMPTION].")

    add_h2(doc, "6.3 Margin Bridge, Operating Leverage, Cash Flow & Deleveraging")
    add_body_p(doc,
        "In our Base Case, GAAP Gross Margin improves +120 bps from 65.4% in FY2026E to 66.6% in FY2031E as manufacturing efficiency, cementless/robotic "
        "mix, and Vascular recovery outweigh gradual MedSurg mix dilution. We model disciplined RD&E investment at 6.3%–6.6% of sales ($1.77B in FY2026E rising "
        "to $2.45B in FY2031E), while GAAP SG&A leverages -370 bps from 35.1% in FY2026E (elevated by cyber remediation and restructuring) to 31.4% by FY2031E. "
        "As purchased intangible amortization steps down from $710M (2.6% of sales) to $545M (1.4% of sales) and no recurring goodwill impairments are assumed "
        "post-2026, GAAP Operating Margin expands +750 bps from 20.0% to 27.5% — narrowing the GAAP-to-Non-GAAP spread dramatically — while Non-GAAP Adjusted "
        "Operating Margin expands ~40–60 bps/year from 26.5% in FY2026E to 29.4% in FY2031E. Adjusted Diluted EPS compounds at 11.4% annually from $14.82 in "
        "FY2026E (aligned with $14.80–$14.90 guidance) to $16.29 in FY2027E (matching consensus) and $25.45 by FY2031E [ASSUMPTION]."
    )

    add_chart(doc, "chart_09_margins_gaap_vs_nongaap.png",
              "Figure 9 - Gross, Operating & EBITDA Margin Profile: GAAP vs. Non-GAAP Reconciliation (FY2023A–FY2031E)",
              "Stryker FY2025 10-K, Q4 2025 & Q3 2026 Earnings Releases, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_gaap_vs_adjusted.png",
              "Figure 10 - GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2023A–FY2031E)",
              "Stryker FY2025 10-K, Q3 2026 Earnings Release, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_leverage.png",
              "Figure 11 - Operating Expense Leverage: SG&A, RD&E & Intangible Amortization (% of Sales)",
              "Stryker FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")

    add_body_p(doc,
        "Free Cash Flow generation is a cornerstone of the Stryker investment case. With CapEx modeled at 3.0%–3.2% of revenue ($860M–$1,167M/yr) and working "
        "capital days gradually normalizing (DIO improving from 212d post-cyber build to 193d; DSO 57.5d to 55.0d), Levered Free Cash Flow expands from $4,812M "
        "(17.9% margin) in FY2026E to $8,959M (23.0% margin) in FY2031E — generating $36.8B of cumulative FCF over FY2027E–FY2031E [ASSUMPTION]. Even after "
        "funding $400M for CMR Surgical preferred equity (Q4 2026E), $500M/yr in bolt-on M&A, $1.5B/yr in share repurchases (utilizing the $3.0B October 2026 "
        "authorization), and ~6.2% annual dividend growth, Stryker steadily retires maturing senior notes and transitions from 1.76x Net Debt/EBITDA at Q3 2026 "
        "to a net cash position by FY2030E — creating substantial balance-sheet dry powder should management elect to exercise its CMR Surgical acquisition option."
    )

    add_chart(doc, "chart_12_free_cash_flow.png",
              "Figure 12 - Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY2023A–FY2031E)",
              "Stryker FY2025 10-K, Q3 2026 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_deleveraging.png",
              "Figure 13 - Post-Inari Balance Sheet Deleveraging & Cash Accumulation (FY2023A–FY2031E)",
              "Stryker FY2025 10-K, Q3 2026 10-Q Note 8, Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_schedule.png",
              "Figure 14 - Senior Unsecured Notes & Short-Term Debt Maturity Profile (As of September 30, 2026)",
              "Stryker Q3 2026 Form 10-Q Note 8 (Total Debt $14,930M; weighted avg coupon 3.49%).")
    add_chart(doc, "chart_15_working_capital_cycle.png",
              "Figure 15 - Working Capital Cycle: DIO, DSO, DPO & Cash Conversion Cycle (FY2023A–FY2031E)",
              "Stryker FY2025 10-K, Q3 2026 10-Q, Balance Sheet tab [ASSUMPTION].")

    add_h2(doc, "6.4 Bear / Base / Bull Scenario Analysis")
    scen_tbl = [
        ["Bear Case (Case = 1)", "20%", "5.0%", "$34,035", "22.8%", "$6,342", "$232.00", "$256.46", "$278.26", "-16.8%"],
        ["**Base Case (Case = 2)**", "60%", "7.7%", "$38,891", "27.5%", "$8,772", "$352.84", "$390.68", "$360.55", "+7.9%"],
        ["Bull Case (Case = 3)", "20%", "9.5%", "$42,483", "30.5%", "$10,745", "$453.88", "$520.49", "$431.33", "+29.0%"],
        ["**Probability-Weighted EV**", "100%", "7.5%", "$38,640", "27.2%", "$8,681", "—", "—", "$358.25", "+7.2%"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "Rev CAGR", "FY31 Rev", "FY31 OPM", "FY31 UFCF", "Perp DCF", "Exit DCF", "Blended Tgt", "vs. Curr"],
        scen_tbl, col_widths=[1.45, 0.45, 0.62, 0.68, 0.62, 0.68, 0.65, 0.65, 0.70, 0.60],
        right_align_from=1, highlight_rows={1, 3}, font_size=7.6,
        caption="Table 2 - Bear / Base / Bull Scenario Operating & Valuation Summary (Live Model Evaluated Across Case = 1, 2, 3)",
        source="Stryker internal draft financial model (Scenarios, DCF & Valuation Summary tabs) [ASSUMPTION]."
    )
    add_chart(doc, "chart_16_scenario_comparison.png",
              "Figure 16 - Bear / Base / Bull Scenario Comparison (Probability-Weighted Expected Value: $358.25/sh)",
              "Stryker internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    doc.add_page_break()

    # ==========================================================================
    # SECTION 7: VALUATION ANALYSIS
    # ==========================================================================
    add_section_banner(doc, "7. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

    add_h2(doc, "7.1 Weighted Average Cost of Capital (WACC = 8.35%) & DCF Methodology")
    add_body_p(doc,
        "We value Stryker using a 50/50 blend of Intrinsic Discounted Cash Flow (30% Perpetuity Growth, 20% Terminal Exit EV/EBITDA Multiple) and Relative "
        "Comparable Company Multiples (25% NTM EV/Adjusted EBITDA, 25% NTM Adjusted P/E). Consistent with institutional practice, our WACC uses 3-tranche "
        "gross capitalization weights (E + D + P, excluding ASC 842 operating lease liabilities since lease rent is expensed in EBIT/UFCF), mid-year "
        "discounting for explicit FY2027E–FY2031E UFCFs (t = 0.5..4.5) and Perpetuity Terminal Value (N - 0.5 = 4.5), strict end-of-year discounting for "
        "Exit Multiple Terminal Value (N = 5.0), Treasury Stock Method diluted shares (384.59M), and Stock-Based Compensation retained as a real economic expense."
    )

    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX 2026-11-27)", "4.94%", "Yahoo Finance spot close (4.936%)"],
        ["Equity Beta (5Y Monthly vs. S&P 500)", "0.774", "Yahoo Finance (defensive MedTech profile)"],
        ["Equity Risk Premium (ERP)", "5.00%", "[ASSUMPTION] Institutional US ERP in ~5% Rf regime"],
        ["**Cost of Equity (Ke = Rf + Beta × ERP)**", "**8.81%**", "Equity weight: 89.59% ($128,558M Market Cap)"],
        ["Pre-Tax Marginal Cost of Debt (Kd)", "5.65%", "4.94% UST + ~71 bps A-/Baa1 credit spread"],
        ["Marginal Corporate Tax Rate", "23.00%", "21% Federal + ~2% net state (FY2025 10-K Note 11)"],
        ["**After-Tax Cost of Debt (Kd × (1 - t))**", "**4.35%**", "Gross Debt weight: 10.41% ($14,930M Q3 2026 Debt)"],
        ["Preferred Stock Cost / Weight", "0.00% / 0.0%", "$0 Preferred Stock (Q3 2026 10-Q)"],
        ["**Weighted Average Cost of Capital (WACC)**", "**8.35%**", "89.59% × 8.81% + 10.41% × 4.35% (Gross Cap Weights)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source & Methodology"], wacc_rows,
        col_widths=[2.90, 1.00, 3.20], right_align_from=1, highlight_rows={3, 6, 8}, font_size=8.2,
        caption="Table 3 - Gross-Capitalization WACC Build (WACC Tab)",
        source="Yahoo Finance (2026-11-27), Stryker Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."
    )

    # DCF UFCF & Bridge Table
    dcf_cols = ["C", "D", "E", "F", "G"]
    ufcf_rows = [
        ["Net Sales ($M)"] + [fmt_curr(dcf_ws[f"{c}31"].value) for c in dcf_cols],
        ["GAAP EBIT ($M) [SBC Expensed]"] + [fmt_curr(dcf_ws[f"{c}33"].value) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT"] + [fmt_curr(dcf_ws[f"{c}35"].value) for c in dcf_cols],
        ["**NOPAT ($M)**"] + [fmt_curr(dcf_ws[f"{c}36"].value) for c in dcf_cols],
        ["Plus: D&A (PP&E + Intangibles)"] + [fmt_curr(dcf_ws[f"{c}37"].value) for c in dcf_cols],
        ["Less: Capital Expenditures"] + [fmt_curr(dcf_ws[f"{c}38"].value) for c in dcf_cols],
        ["Less: Change in NOWC"] + [fmt_curr(dcf_ws[f"{c}39"].value) for c in dcf_cols],
        ["**Unlevered Free Cash Flow (UFCF)**"] + [fmt_curr(dcf_ws[f"{c}40"].value) for c in dcf_cols],
        ["Mid-Year Discount Factor (8.35%)"] + [f"{dcf_ws[f'{c}43'].value:.4f}" for c in dcf_cols],
        ["**PV of Explicit UFCF ($M)**"] + [fmt_curr(dcf_ws[f"{c}44"].value) for c in dcf_cols],
    ]
    add_styled_table(
        doc, ["Explicit 5Y UFCF Forecast ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], ufcf_rows,
        col_widths=[2.60, 0.90, 0.90, 0.90, 0.90, 0.90], right_align_from=1, highlight_rows={3, 7, 9}, font_size=8.0,
        caption="Table 4 - Base Case 5-Year Unlevered Free Cash Flow Schedule (Linked Live to 3-Statement Model)",
        source="Internal draft financial model (DCF tab; 5Y PV of Explicit UFCF = $29,531M) [ASSUMPTION]."
    )

    add_body_p(doc,
        "Under our Primary Perpetuity Growth DCF (WACC 8.35%, g 3.00%, mid-year TV discounted at t = 4.5), PV of Explicit UFCF ($29,531M) plus PV of "
        "Terminal Value ($117,826M) yields Implied Enterprise Value of $147,357M. Deducting Q3 2026 Net Debt of $11,659M ($14,930M gross debt less $3,271M cash) "
        "produces Implied Equity Value of $135,698M, or $352.84/sh (+5.6% upside) across 384.59M TSM diluted shares. Terminal Value equals 80.0% of EV — "
        "above the 50%–70% mature-company diagnostic band. We explicitly disclose this concentration without tuning WACC or g: it reflects a durable 7.7% "
        "MedTech compounder modeled over a 5-year explicit horizon, and our Perpetuity TV implies a conservative 14.1x Terminal Exit EV/FY31E EBITDA "
        "(well below Stryker's current 18.9x LTM multiple and the 16.3x peer median). Cross-checking via our Exit Multiple DCF (16.5x FY31E GAAP EBITDA of "
        "$11,978M, strictly discounted at end-of-year Year 5.0) implies $390.68/sh (+16.9% upside)."
    )

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 18 (Chart 29) - Base Case DCF Enterprise-to-Equity Value Bridge (Perpetuity Growth Method)",
              "Internal draft DCF model (DCF tab; WACC 8.35%, g 3.00%, 384.59M TSM diluted shares) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 17 (Core Chart 28) - DCF Sensitivity Heatmap: Implied Share Price ($/sh; WACC vs. Terminal Growth g)",
              "Internal draft DCF model (DCF tab live SUMPRODUCT 5x5 sensitivity grid; Base center = $352.84) [ASSUMPTION].")

    add_h2(doc, "7.2 Comparable Public Companies Analysis")
    comp_rows = []
    for r in list(range(6, 14)) + [14, 15, 16, 17, 18, 20]:
        nm = str(comps_ws.cell(r, 1).value)
        tk = str(comps_ws.cell(r, 2).value or "")
        px = comps_ws.cell(r, 3).value
        mc = comps_ws.cell(r, 4).value
        ev = comps_ws.cell(r, 7).value
        em = comps_ws.cell(r, 11).value
        evr = comps_ws.cell(r, 12).value
        eveb = comps_ws.cell(r, 13).value
        pe = comps_ws.cell(r, 14).value
        comp_rows.append([
            nm, tk,
            fmt_eps(px) if isinstance(px, (int, float)) else "—",
            f"${mc/1000:.1f}B" if isinstance(mc, (int, float)) else "—",
            f"${ev/1000:.1f}B" if isinstance(ev, (int, float)) else "—",
            fmt_pct(em) if isinstance(em, (int, float)) else "—",
            fmt_mult(evr) if isinstance(evr, (int, float)) else "—",
            fmt_mult(eveb) if isinstance(eveb, (int, float)) else "—",
            fmt_mult(pe) if isinstance(pe, (int, float)) else "—",
        ])
    add_styled_table(
        doc,
        ["Company / Statistic", "Ticker", "Price", "Mkt Cap", "EV", "EBITDA %", "EV/Rev", "EV/EBITDA", "NTM P/E"],
        comp_rows, col_widths=[2.05, 0.55, 0.65, 0.70, 0.70, 0.65, 0.58, 0.65, 0.57],
        right_align_from=2, highlight_rows={10, 13}, font_size=7.6,
        caption="Table 5 - Large-Cap MedTech & Surgical Robotics Comparable Companies (Close November 27, 2026)",
        source="Yahoo Finance market data (close Nov 27, 2026); Comparable Companies tab."
    )

    add_chart(doc, "chart_30_peer_multiples_comparison.png",
              "Figure 19 (Chart 30) - Large-Cap MedTech Peer Trading Multiples (EV/LTM EBITDA & NTM P/E)",
              "Yahoo Finance market data (close Nov 27, 2026); Comparable Companies tab.")
    add_chart(doc, "chart_31_peer_margin_vs_multiple_scatter.png",
              "Figure 20 (Chart 31) - MedTech Peer Positioning: EBITDA Margin vs. EV/EBITDA Multiple",
              "Yahoo Finance market data (close Nov 27, 2026); Comparable Companies tab.")

    add_h2(doc, "7.3 Valuation Summary, Football Field & Catalysts")
    vs_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        vs_rows.append([
            str(vs_ws.cell(r, 1).value),
            fmt_eps(vs_ws.cell(r, 2).value),
            fmt_eps(vs_ws.cell(r, 3).value),
            fmt_eps(vs_ws.cell(r, 4).value),
            fmt_pct(vs_ws.cell(r, 5).value),
            fmt_eps(vs_ws.cell(r, 6).value),
            f"{vs_ws.cell(r, 7).value*100:+.1f}%",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low", "Base", "High", "Weight", "Weighted", "Return"],
        vs_rows, col_widths=[2.85, 0.68, 0.68, 0.68, 0.65, 0.78, 0.78],
        right_align_from=1, highlight_rows={6}, font_size=8.0,
        caption="Table 6 - Multi-Methodology Valuation Summary & 12-Month Target Price Reconciliation",
        source="Internal draft financial model (Valuation Summary tab; Rounded 12M Target = $361.00 -> HOLD) [ASSUMPTION]."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 21 (Core Chart 32) - Stryker Corporation Valuation Football Field (*Reference Only, 0% Weight)",
              "Internal draft model (Valuation Summary tab); Yahoo Finance 52-week range (Nov 27, 2026) [ASSUMPTION].")

    add_h3(doc, "Key Catalysts Over the Next 12–18 Months")
    for c_txt in [
        "**Q4 2026 Earnings & Initial FY2027 Guidance (Late January 2027):** First full-year outlook under incoming CEO Spencer Stiles; re-accelerating organic growth toward 7.5%–8.5% with >=26.7% Adjusted operating margin is the primary catalyst for multiple expansion.",
        "**CMR Surgical Alliance Close & U.S. Versius Plus Launch (Q4 2026 – H1 2027):** Closing the $400M preferred equity investment and commencing exclusive U.S. soft-tissue surgical robotics placements leverages Stryker's Endoscopy & ASC commercial channel.",
        "**Mako RPS Handheld Robotics Ramp (H1–H2 2027):** Accelerating ASC knee/hip penetration following the July 2026 commercial launch.",
        "**Inari Medical Supply Normalization & $3.0B Share Buyback Execution (2027):** Restoring double-digit Vascular organic growth while retiring ~1% of diluted shares annually.",
    ]:
        add_bullet_p(doc, c_txt)

    doc.add_page_break()

    # ==========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (IS, CF, BS)
    # ==========================================================================
    add_section_banner(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY2023A–FY2031E)")
    ext_cols = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]
    ext_hdrs = ["Line Item ($M)", "FY23A", "FY24A", "FY25A", "LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    w_ext = [1.80] + [0.53] * 10

    # A.1 Income Statement
    is_rows = []
    for r_idx, lbl, is_p in [
        (6, "**Net Sales**", False), (8, "Cost of Sales", False), (9, "**Gross Profit**", False),
        (10, "GAAP Gross Margin %", True), (11, "RD&E Expenses", False), (12, "SG&A Expenses", False),
        (13, "Intangible Amortization", False), (14, "Goodwill & Other Imp.", False),
        (16, "**GAAP Operating Income**", False), (17, "GAAP OPM %", True),
        (18, "Interest Expense", False), (19, "Other Income, Net", False), (21, "Income Taxes", False),
        (23, "**GAAP Net Earnings**", False), (28, "GAAP Diluted EPS ($)", "eps"),
        (38, "**Adj. Operating Income**", False), (39, "Adj. OPM %", True), (41, "**Adj. Diluted EPS ($)**", "eps"),
    ]:
        vals = [fmt_pct(is_ws[f"{c}{r_idx}"].value) if is_p is True else (fmt_eps(is_ws[f"{c}{r_idx}"].value) if is_p == "eps" else fmt_curr(is_ws[f"{c}{r_idx}"].value)) for c in ext_cols]
        is_rows.append([lbl] + vals)
    add_styled_table(doc, ext_hdrs, is_rows, col_widths=w_ext, right_align_from=1, highlight_rows={0, 8, 13, 15, 17}, font_size=6.8,
                     caption="Table A.1 - Consolidated Income Statement & Non-GAAP Memo (FY2023A–FY2031E)",
                     source="Stryker FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")

    # A.2 Cash Flow & Balance Sheet Highlights
    cfbs_rows = []
    for ws_src, r_idx, lbl, fmt_k in [
        (cf_ws, 21, "**Operating Cash Flow (CFO)**", "c"),
        (cf_ws, 24, "Capital Expenditures (CapEx)", "c"),
        (cf_ws, 31, "**Levered Free Cash Flow**", "c"),
        (cf_ws, 32, "Levered FCF Margin %", "p"),
        (cf_ws, 25, "Acquisitions, Net", "c"),
        (cf_ws, 38, "Dividends Paid", "c"),
        (cf_ws, 39, "Share Repurchases", "c"),
        (bs_ws, 6,  "**Cash & Equivalents**", "c"),
        (bs_ws, 18, "**Total Assets**", "c"),
        (bs_ws, 47, "**Total Gross Debt**", "c"),
        (bs_ws, 35, "**Total Shareholders' Equity**", "c"),
        (bs_ws, 48, "Net Debt / (Net Cash)", "c"),
        (bs_ws, 49, "Net Debt / GAAP EBITDA (x)", "m"),
        (bs_ws, 37, "Balance Sheet Check (=0.00)", "eps"),
    ]:
        vals = []
        for c in ext_cols:
            v = ws_src[f"{c}{r_idx}"].value
            vals.append(fmt_pct(v) if fmt_k == "p" else (fmt_mult(v) if fmt_k == "m" else (f"{v:.2f}" if fmt_k == "eps" else fmt_curr(v))))
        cfbs_rows.append([lbl] + vals)
    add_styled_table(doc, ext_hdrs, cfbs_rows, col_widths=w_ext, right_align_from=1, highlight_rows={0, 2, 8, 10, 13}, font_size=6.8,
                     caption="Table A.2 - Cash Flow Statement & Balance Sheet Highlights (FY2023A–FY2031E)",
                     source="Stryker FY2025 10-K, Q3 2026 10-Q, Cash Flow Statement & Balance Sheet tabs [ASSUMPTION].")

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # ==========================================================================
    add_section_banner(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    refs = [
        ("Stryker Corporation FY2025 Form 10-K (filed February 11, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000031076426000010/syk-20251231.htm"),
        ("Stryker Corporation Q3 2026 Form 10-Q (period ended September 30, 2026; filed October 30, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000031076426000061/syk-20260930.htm"),
        ("Stryker Corporation 2026 Definitive Proxy Statement — DEF 14A (filed March 23, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000031076426000013/syk-20260323.htm"),
        ("Stryker Corporation Q3 2026 Earnings Release — Form 8-K Ex. 99.1 (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000031076426000059/sykex991earningsq32026.htm"),
        ("Stryker Corporation Q4 / FY2025 Earnings Release — Form 8-K Ex. 99.1 (filed January 29, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000031076426000006/sykex991earningsq42025.htm"),
        ("Stryker Form 8-K: CEO Succession — Spencer Stiles & Kevin Lobo (filed October 6, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000119312526414956/d84795d8k.htm"),
        ("Stryker Form 8-K: Board Expansion — James E. Davis (filed November 9, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000119312526453635/d101928d8k.htm"),
        ("Stryker Form 8-K: Global Cybersecurity Incident (filed March 11, 2026)", "https://www.sec.gov/Archives/edgar/data/310764/000119312526102460/d76279d8k.htm"),
        ("SEC EDGAR CompanyFacts XBRL API — CIK 0000310764 (accessed November 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000310764.json"),
        ("Stryker & CMR Surgical Strategic Alliance Press Release (October 12, 2026)", "https://investors.stryker.com/press-releases/news-details/2026/Stryker-and-CMR-Surgical-announce-strategic-alliance-to-advance-robotic-assisted-surgery/default.aspx"),
        ("Stryker Mako RPS Handheld Robotics Full Market Release (July 16, 2026)", "https://www.stryker.com/us/en/about/news/2026/stryker-expands-mako-robotics-portfolio.html"),
        ("Stryker Executive Leadership Biographies (accessed November 28, 2026)", "https://www.stryker.com/us/en/about/our-management.html"),
        ("Gabelli Funds — Orthopedics Market 2025 Update (April 1, 2025)", "https://gabelli.com/research/orthopedics-market-2025-update/"),
        ("Yahoo Finance Market Data (SYK, ZBH, MDT, BSX, BDX, ABT, JNJ, EW, ISRG, ^TNX, ^GSPC, IHI; close November 27, 2026)", "https://finance.yahoo.com/quote/SYK/"),
    ]
    for idx, (label, url) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r_num = p.add_run(f"{idx}. ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.8); r_num.font.bold = True
        add_hyperlink(p, label, url)

    # ==========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_banner(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions.",
        "**Not Investment Advice:** Nothing contained in this draft constitutes personalized investment advice, legal or tax advice, or an offer or solicitation to buy, sell, or hold any security or financial instrument. Any investment decision carries risk of loss, including loss of principal.",
        "**Data Sources, GAAP vs. Non-GAAP & Assumption Policy:** Historical financial data is extracted from primary SEC filings (Stryker Corporation FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, and Forms 8-K) and verified market feeds as of November 27, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout. Forward financial projections, TAM estimates, WACC parameters, and target valuation multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to independent verification. No material non-public information (MNPI) was used in the preparation of this draft.",
        "**Rating System Definitions:** Standardized 12-month expected capital return thresholds: BUY (>= +15.0% expected return), HOLD (-10.0% to +15.0% expected return), SELL (<= -10.0% expected return).",
        "**Internal Review Sign-Off Block:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 28, 2026.",
    ]
    for d_txt in disclaimers:
        add_body_p(doc, d_txt, space_after=4, font_size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
