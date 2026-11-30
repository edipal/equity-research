#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional Equity Research Initiation Report Assembler (.docx)
Synopsys, Inc. (NASDAQ: SNPS) — As of November 28, 2026

Reads reconciled cached values from SNPS_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 Company 101 research prose verbatim (parsed into clean native Word styles),
embeds all 20 300-DPI charts (<= 6.0" wide) inline, adds Word XML TOC/Page Numbers/Hyperlinks,
and appends mandatory Appendices A, B, and C (Disclosures & Important Disclaimers).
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

MODEL_PATH = Path("research/companies/SNPS/models/SNPS_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/SNPS/reports/SNPS_Research_Document_2026-11-28.md")
VALUATION_MD = Path("research/companies/SNPS/reports/SNPS_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/SNPS/reports/charts")
OUT_DOCX = Path("research/companies/SNPS/reports/SNPS_Initiation_Report_2026-11-28.docx")

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FB"
DRAFT_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)


def set_cell_shading(cell, hex_color):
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


def add_field(run, field_instruction: str) -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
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


def add_rich_paragraph(doc, text, space_after=5, font_size=9.5, left_indent=0.0):
    """Render text with inline **bold** and *italic* cleanly without leaking raw markdown tokens."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    # Remove any backticks so zero markdown leaks
    clean = text.replace("`", "")
    # Split on **bold**
    tokens = re.split(r"(\*\*.*?\*\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB
        else:
            # Handle *italic* inside non-bold spans
            sub_toks = re.split(r"(\*[^\*]+\*)", tok)
            for st in sub_toks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(st)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = DARK_RGB
    return p


def add_section_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.2))
        run.bold = True
    if level == 1:
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.2, right_align_from=1):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]
    trPr = hdr_tr._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_tr.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, 50, 50, 60, 60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, row_vals in enumerate(rows):
        tr = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_b = is_hi or (i in bold_rows)
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = tr.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, 42, 42, 60, 60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname, caption, source, width_inches=5.85):
    img_path = CHARTS_DIR / fname
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GRAY_RGB


def parse_md_sections(md_path):
    """Split a markdown file by '## ' headings into {heading_title: body_text}."""
    txt = md_path.read_text(encoding="utf-8")
    parts = re.split(r"^##\s+", txt, flags=re.MULTILINE)
    out = {}
    for part in parts[1:]:
        lines = part.splitlines()
        title = lines[0].strip()
        body = "\n".join(lines[1:]).strip()
        out[title] = body
    return out


def render_md_body(doc, body_text, base_level=2):
    """Convert clean markdown prose, ### headings, bullet lists, and pipe tables into native Word elements."""
    lines = body_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line.startswith("==="):
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=min(base_level, 3))
            i += 1
            continue
        if line.startswith("|"):
            # Collect pipe table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                parse_row = lambda s: [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in s.strip("|").split("|")]
                hdrs = parse_row(tbl_lines[0])
                data_rows = []
                for tl in tbl_lines[2:]:
                    if set(tl.replace("|", "").replace("-", "").replace(":", "").strip()) == set():
                        continue
                    rvals = parse_row(tl)
                    if len(rvals) == len(hdrs):
                        data_rows.append(rvals)
                if data_rows:
                    add_styled_table(doc, hdrs, data_rows, font_size=8.0, right_align_from=1)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            content = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            p = add_rich_paragraph(doc, "• " + content, space_after=3.5, font_size=9.2, left_indent=0.18)
            i += 1
            continue
        if line.startswith("> "):
            add_rich_paragraph(doc, line[2:].strip(), space_after=5, font_size=9.0, left_indent=0.22)
            i += 1
            continue
        # Regular paragraph
        add_rich_paragraph(doc, line, space_after=5, font_size=9.5)
        i += 1


def fmt_m(v):
    return f"${v:,.1f}" if isinstance(v, (int, float)) else "-"


def fmt_p(v):
    return f"{v*100:.1f}%" if isinstance(v, (int, float)) else "-"


def fmt_eps(v):
    return f"${v:.2f}" if isinstance(v, (int, float)) else "-"


def fmt_x(v):
    return f"{v:.1f}x" if isinstance(v, (int, float)) else "NM"


def assemble_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_secs = parse_md_sections(RESEARCH_MD)

    doc = Document()

    # Page setup: Standard Letter, 0.75" left/right margins -> 7.0" usable width (charts capped <= 6.0"!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("SYNOPSYS, INC. (NASDAQ: SNPS) — INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GRAY_RGB

        # Running footer (Pages 2+)
        ftr = section.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.font.color.rgb = GRAY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        r2 = ftr.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(8.0); r2.font.color.rgb = GRAY_RGB
        r_num = ftr.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(8.0); r_num.font.color.rgb = GRAY_RGB
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp_ftr = section.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  November 28, 2026")
        fr.font.name = "Calibri"; fr.font.size = Pt(7.8); fr.font.color.rgb = RED_RGB; fr.bold = True

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.cell(0, 0)
    set_cell_shading(bc, DRAFT_HEX)
    set_cell_margins(bc, 40, 40, 80, 80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.color.rgb = RED_RGB

    # Masthead Header Box
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, NAVY_HEX)
    set_cell_margins(c_left, 75, 75, 100, 80); set_cell_margins(c_right, 75, 75, 80, 100)
    c_left.width = Inches(4.5); c_right.width = Inches(2.5)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE\n")
    rl1.bold = True; rl1.font.size = Pt(9.5); rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Synopsys, Inc. (NASDAQ: SNPS)\n")
    rl2.bold = True; rl2.font.size = Pt(17); rl2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rl3 = pl.add_run("Silicon-to-Systems AI Tollbooth at a 31% Discount to Cadence; Initiate Buy")
    rl3.italic = True; rl3.font.size = Pt(9.5); rl3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(1)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.bold = True; rr1.font.size = Pt(15); rr1.font.color.rgb = RGBColor(0x92, 0xD0, 0x50)
    rr2 = pr.add_run(f"12M Target Price: ${ws_val['F10'].value:.2f} (+{ws_val['C15'].value*100:.1f}%)\n")
    rr2.bold = True; rr2.font.size = Pt(10.5); rr2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr3 = pr.add_run(f"Current Price: ${ws_dcf['C7'].value:.2f} (Nov 27, 2026)\nDate: November 28, 2026\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]")
    rr3.font.size = Pt(8.2); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Key Market & Valuation Snapshot Strip
    snap_headers = ["Sector / Industry", "52-Week Range", "Diluted MCap", "Enterprise Value", "FY27E EV/EBITDA", "FY27E Non-GAAP P/E", "WACC / Term g"]
    snap_vals = [[
        "IT / EDA & Simulation",
        "$362.55 – $539.48",
        f"${ws_dcf['C12'].value/1000:.1f}B",
        f"${ws_dcf['C18'].value/1000:.1f}B",
        fmt_x(ws_comps["M19"].value),
        fmt_x(ws_comps["N19"].value),
        f"{ws_wacc['C28'].value*100:.2f}% / {ws_dcf['C20'].value*100:.2f}%",
    ]]
    add_styled_table(doc, snap_headers, snap_vals, font_size=7.8, right_align_from=1)

    # 4 Quantified Square Bullets
    bullets = [
        ("■ Initiate Buy with $499.00 12M Target (+18.8%): ",
         "We initiate coverage of Synopsys (SNPS) at Buy. At $420.07 (21.7x FY27E GAAP EBITDA; 21.3x FY27E Non-GAAP EPS of $19.73), SNPS trades at a ~31% discount to EDA duopoly peer Cadence (31.9x EV/EBITDA; 30.9x Fwd P/E) despite commanding #1 market share in digital EDA, #1 high-speed Interface IP, and #1 multiphysics simulation post the July 2025 $34.9B Ansys acquisition."),
        ("■ Silicon-to-Systems AI & 3D-IC Tollbooth Validated by NVIDIA, AWS & OpenAI: ",
         "Multi-die 2nm/3D-IC AI accelerators make simultaneous EDA + Ansys electrothermal/structural signoff non-optional. Strategic validation accelerated across FY2026 via NVIDIA's $2.0B equity investment ($414.79/sh) + CUDA/Omniverse alliance, AWS's >$1.0B multi-year custom silicon IP deal ('Factory 2' license-plus-royalty), and OpenAI's GPT-Synopsys revenue-sharing partnership."),
        ("■ Rapid Deleveraging & Design IP Inflection Clear Temporary Overhangs: ",
         "Synopsys repaid $3.46B of term loans in 9M FY26A, cutting net debt to $6.43B (1.5x FY27E EBITDA) and tracking toward net-cash neutrality by FY28E–FY29E via $3.8B+ FY27E levered FCF. Simultaneously, Design IP rebounded +10.8% YoY in Q3 FY26A (26.5% adj. margin) following the $443M Processor IP divestiture to GlobalFoundries, while China revenue share fell from 16.1% (FY24A) to 9.9% (9M FY26A)."),
        ("■ Disciplined Valuation Accounting for SBC, Amortization & 4.94% Rates: ",
         "Our $499.00 target blends 30% Perpetuity DCF ($419.38 at 9.42% WACC, 3.25% g, SBC fully expensed), 30% Exit Multiple DCF ($588.48 at 21.5x FY31E GAAP EBITDA, EOY discounted), 25% Comps EV/EBITDA ($479.24 at 24.5x), and 15% Comps Fwd P/E ($512.88 at 26.0x). Bear/Base/Bull targets ($353 / $499 / $633) offer an attractive 3.2:1 upside/downside skew ahead of Dec 2026 Q4/FY26 earnings."),
    ]
    for lead, body in bullets:
        add_rich_paragraph(doc, f"**{lead}**{body}", space_after=1.5, font_size=7.6)

    # Figure 1 Stock Chart on Page 1 (sized cleanly so entire Tear Sheet + Financial Summary fit on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Synopsys (SNPS) 24-Month Share Price Performance vs. S&P 500, PHLX Semi (SOX) & Cadence (CDNS)",
              "Yahoo Finance daily closing prices through November 27, 2026; Synopsys SEC filings.", width_inches=3.45)

    # Page 1 Financial Summary Table (FY24A - FY28E)
    p1_hdrs = ["Financial Summary ($M, except EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cols_p1 = [3, 4, 5, 6, 7]
    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in cols_p1],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in cols_p1],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(19, c).value) for c in cols_p1],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(38, c).value) for c in cols_p1],
        ["Non-GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(42, c).value) for c in cols_p1],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(32, c).value) for c in cols_p1],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(44, c).value) for c in cols_p1],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(32, c).value) for c in cols_p1],
        ["Net Debt / (Net Cash) ($M)"] + [fmt_m(ws_bs.cell(39, c).value) for c in cols_p1],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 4, 6, 7}, highlight_rows={6}, font_size=7.0, right_align_from=1)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_rich_paragraph(doc, "*Note: Table of Contents fields are populated automatically upon rendering in LibreOffice / Microsoft Word. All historical financials are sourced from audited SEC Form 10-K (FY2025) and Form 10-Q (Q3 FY2026) filings; all forward projections are explicitly tagged [ASSUMPTION].*", space_after=6, font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_rich_paragraph(doc,
        "We initiate coverage of **Synopsys, Inc. (NASDAQ: SNPS)** with a **Buy** rating and a **12-month Target Price of $499.00** (+18.8% upside vs. $420.07 on November 27, 2026). Synopsys represents one of the highest-quality secular compounding franchises in global technology—a mission-critical R&D tollbooth atop the semiconductor and physical systems engineering value chain. Following its landmark July 2025 $34.9 billion acquisition of ANSYS, Inc. and strategic divestitures of lower-margin Software Integrity (Black Duck), Optical Solutions, and ARC Processor IP, Synopsys enters FY2027 as the undisputed pure-play leader in silicon-to-systems design software.")

    add_section_heading(doc, "1.1 Four Core Investment Pillars", level=2)
    pillars = [
        ("1. Unmatched Silicon-to-Systems Moat Across AI & 3D-IC Complexity: ",
         "Advanced AI accelerators (NVIDIA Blackwell/Rubin, AWS Trainium, Google TPU, AMD MI400) at 2nm GAA and multi-die 2.5D/3D chiplet packaging cannot tape out without tightly coupled digital EDA (Fusion Compiler, PrimeTime, 3DIC Compiler) and multiphysics electrothermal/power-integrity signoff (Ansys RedHawk-SC, HFSS, Fluent). This technical convergence turns Ansys from a bolt-on acquisition into a structural moat amplifier. Multi-year RPO backlog stands at **$10.9 billion** as of July 31, 2026, providing exceptional multi-year revenue visibility."),
        ("2. Transformative AI Ecosystem Validation (NVIDIA, AWS, OpenAI): ",
         "Rather than being disrupted by generative AI, Synopsys is monetizing AI directly at the center of the engineering stack. In December 2025, **NVIDIA invested $2.0 billion in SNPS equity at $414.79/share** to co-accelerate EDA and Ansys physics solvers on CUDA GPUs and Omniverse digital twins. At its September 30, 2026 Investor Day, Synopsys announced a **>$1.0 billion multi-year custom silicon IP pact with AWS** (Nitro, Graviton, Trainium) and a **revenue-sharing partnership with OpenAI to co-develop 'GPT-Synopsys'**—creating incremental compute, AI-tier, and royalty monetization layers."),
        ("3. Rapid Deleveraging & FCF Inflection Removing Balance-Sheet Overhang: ",
         "Peak acquisition debt ($13.48B at FY25A) drove an immediate valuation multiple de-rating. However, management already retired **$3.46 billion of term loans in 9M FY2026A**, leaving $10.04B in fixed-rate senior notes (5.09% weighted-average coupon) against $3.61B cash ($6.43B net debt as of Q3 FY26A). With our Base Case projecting **$2.72B FY26E and $3.80B FY27E levered FCF**, Synopsys can retire its $1.0B April 2027 and $1.0B April 2028 maturities organically—reaching near-net-cash neutrality by **FY2028E** while resuming $1.0B+ annual buybacks."),
        ("4. Design IP Inflection & Attractive ~31% Relative Valuation Discount to Cadence: ",
         "After declining -8.1% in FY25A and weighing on investor sentiment in H1 FY26, Design IP rebounded **+10.8% YoY in Q3 FY26A** ($473.8M; 26.5% adj. margin), divested lower-margin Processor IP to GlobalFoundries ($443.3M cash), and pivoted to a higher-margin 'Factory 2' license-plus-royalty model. Trading at **21.7x FY27E GAAP EBITDA** and **21.3x FY27E Non-GAAP EPS** vs. Cadence at **31.9x / 30.9x**, even partial multiple convergence combined with 12%+ organic revenue compounding drives compelling 12-month and multi-year returns."),
    ]
    for p_lead, p_body in pillars:
        add_rich_paragraph(doc, f"**{p_lead}**{p_body}", space_after=5)

    add_section_heading(doc, "1.2 Balanced Risk Assessment (11 Risks Across 4 Categories)", level=2)
    render_md_body(doc, res_secs.get("9. RISK ASSESSMENT", ""), base_level=3)

    # =========================================================================
    # SECTION 2: COMPANY 101 (TASK 1 PROSE VERBATIM + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & COMPETITION", level=1)

    c101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", None),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Transformation", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Products & Services Portfolio",
         ("chart_05_revenue_recognition_mix.png", "Figure 5 — Revenue Mix by Recognition Type (Time-Based vs. Upfront vs. Maintenance & Service)", "FY2025 10-K, Q3 FY2026 10-Q, Revenue Model tab [ASSUMPTION].")),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers & Go-to-Market Strategy",
         ("chart_06_segment_margins_comparison.png", "Figure 6 — Segment Adjusted Operating Margin Divergence & Q3 FY26 Design IP Inflection", "FY2025 10-K Note 18 & Q3 FY2026 10-Q Note 17.")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Secular Trends", None),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", None),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & TAM Expansion",
         ("chart_15_tam_expansion_chart.png", "Figure 12 — Silicon-to-Systems Total Addressable Market (TAM) Expansion [ASSUMPTION]", "Synopsys-Ansys Transaction Presentation, 2026 Investor Day, Analyst TAM estimates [ASSUMPTION].")),
    ]
    for md_key, heading_txt, chart_spec in c101_map:
        add_section_heading(doc, heading_txt, level=2)
        render_md_body(doc, res_secs.get(md_key, ""), base_level=3)
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & Post-Ansys Transition (FY2023A–Q3 FY2026A)", level=2)
    add_rich_paragraph(doc,
        "Synopsys delivered durable double-digit standalone growth prior to the Ansys acquisition, expanding revenue +15.2% in FY2024A to $6,127.4 million and +15.1% in FY2025A to $7,054.2 million (incorporating ~3.5 months of Ansys following the July 17, 2025 close). Through the first nine months of FY2026A (ended July 31, 2026), consolidated revenue jumped **+49.2% YoY to $7,161.6 million** ($2,476.8 million in Q3 FY2026A, +42.4% YoY), putting LTM revenue at $9,416.5 million and tracking cleanly toward raised FY2026E guidance of $9.69B–$9.74B ($9,715.0 million midpoint in our model). Critically, GAAP profitability in FY2025A–FY2026E reflects massive non-cash purchase-accounting charges from the $34.9B Ansys deal: **acquired intangible amortization surged from $124.2 million in FY2024A to $504.4 million in FY2025A and $1,210.3 million in 9M FY2026A** (~$1,612.1 million full-year FY2026E), alongside $236.3 million of 9M FY2026A integration restructuring charges. Consequently, while FY2026E GAAP operating margin compresses to ~11.5%, underlying Non-GAAP operating margin expands toward **~40.4%–41.5%** and GAAP EBITDA margin (keeping $955M of SBC fully expensed) reaches **30.3%**.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)",
              "FY2025 10-K, Q3 FY2026 10-Q, Income Statement tab [ASSUMPTION] for FY26E–FY31E.")

    add_section_heading(doc, "3.2 Granular Revenue Forecast & Projection Assumptions [ASSUMPTION]", level=2)
    add_rich_paragraph(doc,
        "Our Base Case (`Case = 2` in `SNPS_Financial_Model_2026-11-28.xlsx`) projects consolidated revenue compounding at a **12.1% 5-year CAGR** from $9,715.0 million in FY2026E to **$17,191.7 million in FY2031E** (and 12.7% FY2026E–FY2030E CAGR, prudently ~230 bps conservative relative to management's ~15% Investor Day aspiration). Segment and geographic drivers are built bottom-up:")
    add_rich_paragraph(doc,
        "• **Core EDA ($4,860M FY26E → $8,017M FY31E; 10.5% 5Y CAGR) [ASSUMPTION]:** Modeled at 12.5% YoY growth in FY27E tapering gradually to 8.5% by FY31E, underpinned by 2nm GAA/A16 design complexity, ZeBu/HAPS AI hardware emulation cycles, and Synopsys.ai / GPT-Synopsys monetization uplift.", left_indent=0.18)
    add_rich_paragraph(doc,
        "• **Ansys Simulation & Analysis ($2,985M FY26E → $5,500M FY31E; 13.0% 5Y CAGR) [ASSUMPTION]:** Modeled at 15.5% in FY27E tapering to 10.5% by FY31E, incorporating ~$250M–$400M of phased cross-sell synergies in 3D-IC electrothermal signoff and CUDA GPU-accelerated solvers (conservative vs. management's >$1B long-term synergy goal).", left_indent=0.18)
    add_rich_paragraph(doc,
        "• **Design IP ($1,825M FY26E → $3,620M FY31E; 14.7% 5Y CAGR) [ASSUMPTION]:** Following FY25–H1 FY26 reset and Processor IP divestiture, growth re-accelerates to 17.5% in FY27E (anchored by the >$1B AWS Factory 2 deal, PCIe 6/7, HBM4, and UCIe chiplet interconnects) tapering to 11.5% by FY31E.", left_indent=0.18)
    add_rich_paragraph(doc,
        "• **Geographic Mix Shift [ASSUMPTION]:** Anchored to 9M FY26A actuals (U.S. 43.6%, Europe 17.0%, Korea 11.7%, China 9.9%, Other 17.9%), we conservatively model **China share drifting further down from 9.8% (FY26E) to 8.5% (FY31E)** to reflect persistent BIS export-control friction, offset by U.S. AI hyperscalers (44.5%) and European industrial/automotive simulation (18.0%).", left_indent=0.18)

    # Revenue Disaggregation Table from Excel (FY24A-FY31E)
    cols_f = [3, 4, 5, 6, 7, 8, 9, 10]  # FY24A..FY31E
    yr_hdrs = [ws_rev.cell(4, c).value for c in cols_f]
    rev_tbl_rows = [
        ["Core EDA"] + [fmt_m(ws_rev.cell(6, c).value) for c in cols_f],
        ["Ansys Simulation & Analysis"] + [fmt_m(ws_rev.cell(8, c).value) for c in cols_f],
        ["Other Design Automation"] + [fmt_m(ws_rev.cell(10, c).value) for c in cols_f],
        ["Total Design Automation"] + [fmt_m(ws_rev.cell(12, c).value) for c in cols_f],
        ["Design IP Segment"] + [fmt_m(ws_rev.cell(15, c).value) for c in cols_f],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(18, c).value) for c in cols_f],
        ["  YoY Growth (%)"] + [fmt_p(ws_rev.cell(19, c).value) for c in cols_f],
        ["United States"] + [fmt_m(ws_rev.cell(22, c).value) for c in cols_f],
        ["Europe"] + [fmt_m(ws_rev.cell(23, c).value) for c in cols_f],
        ["Korea"] + [fmt_m(ws_rev.cell(24, c).value) for c in cols_f],
        ["China"] + [fmt_m(ws_rev.cell(25, c).value) for c in cols_f],
        ["Other (incl. Taiwan & Japan)"] + [fmt_m(ws_rev.cell(26, c).value) for c in cols_f],
    ]
    add_styled_table(doc, ["Revenue Breakdown ($M)"] + yr_hdrs, rev_tbl_rows, bold_rows={3, 4, 5, 6}, highlight_rows={5}, font_size=7.4, right_align_from=1)

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue by Product Group (Stacked Area, FY2023A–FY2031E)",
              "FY2025 10-K Table 55, Q3 FY2026 10-Q Table 20, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Revenue by Geography & China Mix De-Risking (FY2023A–FY2031E)",
              "FY2025 10-K Note 18, Q3 FY2026 10-Q Note 17, Revenue Model tab [ASSUMPTION].")

    add_section_heading(doc, "3.3 Margin Trajectory, Operating Leverage & GAAP vs. Non-GAAP Bridge", level=2)
    add_rich_paragraph(doc,
        "A central analytical requirement in modeling Synopsys is separating **GAAP** and **Non-GAAP** profitability cleanly without distorting intrinsic cash flow. In our Base Case [ASSUMPTION]: (1) **COGS ex-amortization** scales from 16.6% of revenue in FY26E to 14.5% by FY31E (lifting ex-amortization gross margin from 83.4% to 85.5%), while **GAAP gross margin** expands +760 bps from 73.2% to 80.8% as fixed Ansys COGS intangible amortization ($991M → $810M) declines as a percentage of growing revenue; (2) **R&D** scales from 29.8% to 25.2%, **S&M** from 15.8% to 13.1%, and **G&A** from 7.2% to 5.3% via $400M Ansys cost synergies and zero restructuring post-FY26E; (3) **Stock-Based Compensation** declines gradually from 9.8% of revenue in FY26E to 7.7% by FY31E and remains **fully expensed in GAAP EBIT, GAAP EBITDA, and DCF UFCF**. On management's Non-GAAP basis, operating margin expands from 40.4% (FY26E) to **44.0% in FY27E** (matching Investor Day guidance) and **48.5% in FY30E / 49.6% in FY31E** (prudently trailing management's 50% FY30 goal by ~150 bps).")

    add_chart(doc, "chart_10_gross_margin_evolution.png",
              "Figure 7 — GAAP vs. Ex-Amortization Gross Margin Trajectory (FY2023A–FY2031E)",
              "FY2025 10-K, Q3 FY2026 10-Q, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_nongaap_margins.png",
              "Figure 8 — GAAP EBIT, GAAP EBITDA (SBC Expensed) & Non-GAAP Operating Margin Bridge",
              "Income Statement tab (GAAP & Non-GAAP reconciled explicitly) [ASSUMPTION].")
    add_chart(doc, "chart_23_opex_leverage_intensity.png",
              "Figure 13 — Operating Expense Leverage & SBC Intensity (% of Revenue, FY2023A–FY2031E)",
              "Income Statement tab [ASSUMPTION].")

    add_section_heading(doc, "3.4 Cash Flow Generation, Rapid Deleveraging & Capital Allocation", level=2)
    add_rich_paragraph(doc,
        "Synopsys's software subscription and annual maintenance model generates prodigious cash flow with minimal capital intensity (**CapEx ~2.0%–2.3% of revenue**, ~$225M in FY26E rising to ~$344M in FY31E) and structural negative working capital inflows from upfront customer billings (Current Deferred Revenue modeled at ~24% of revenue, DSO 52 days, AP/Accrued 15% of revenue). Accounting for Ansys deferred tax liability unwind (-$250M/yr non-cash) and multi-year contract asset growth (+$280M/yr), **Levered Free Cash Flow expands from $2,715.9 million in FY26E (28.0% margin) to $3,797.5 million in FY27E (34.2% margin) and $7,525.5 million by FY31E (43.8% margin)**. This cash generation easily retires the $1.0B April 2027, $1.0B April 2028, and $2.0B April 2030 senior notes from organic cash flow without refinancing—flipping Synopsys from **$6.43B net debt (Q3 FY26A) to near-net-cash neutrality by FY2028E ($0.26B net debt) and $3.54B net cash in FY2029E**, while funding **$7.5B in cumulative FY27E–FY31E share repurchases** ($1.0B → $2.0B/yr).")

    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png",
              "Figure 9 — Operating Cash Flow & Levered Free Cash Flow Expansion (FY2023A–FY2031E)",
              "Cash Flow Statement tab (FY23A–FY25A 10-K; FY26E–FY31E Analyst Model [ASSUMPTION]).")
    add_chart(doc, "chart_13_deleveraging_trajectory.png",
              "Figure 10 — Post-Ansys Deleveraging & Path to Net Cash by FY2029E",
              "Balance Sheet tab & Q3 FY2026 Form 10-Q Debt Schedule (Tables 38–39) [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_and_amort_schedule.png",
              "Figure 14 — Senior Notes Maturity Wall ($10.0B) & Intangible Amortization Schedule ($11.46B)",
              "Q3 FY2026 Form 10-Q Note 6 (Table 26) & Note 10 (Tables 38–39), filed August 26, 2026.")

    add_section_heading(doc, "3.5 Bear / Base / Bull Scenario Analysis (`Scenarios` Tab)", level=2)
    add_rich_paragraph(doc,
        "A single workbook-wide `Case` selector (`Scenarios!B4`, `1=Bear / 2=Base / 3=Bull`) drives all operating statements and DCF cash flows simultaneously:")
    scen_tbl = [
        ["Bear Case (Case = 1)", "20%", "7.8%", "$14,139M", "44.5%", "2.75% / 18.0x", "$353.33 (-15.9%)"],
        ["Base Case (Case = 2)", "60%", "12.1%", "$17,192M", "49.6%", "3.25% / 21.5x", "$499.10 (+18.8%)"],
        ["Bull Case (Case = 3)", "20%", "15.2%", "$19,716M", "52.6%", "3.50% / 25.0x", "$632.72 (+50.6%)"],
        ["Prob-Weighted Expected Value", "100%", "—", "—", "—", "—", "$496.67 (+18.2%)"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "FY26-31 Rev CAGR", "FY31E Revenue", "FY31E NG OpM", "Term g / Exit", "Blended 12M Target"],
                     scen_tbl, bold_rows={1, 3}, highlight_rows={1, 3}, font_size=8.0, right_align_from=1)
    add_chart(doc, "chart_14_bear_base_bull_revenue.png",
              "Figure 11 — Bear / Base / Bull Consolidated Revenue Scenarios (FY2026E–FY2031E)",
              "Scenarios tab verified against live Case 1/2/3 toggle [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "4.1 Gross-Capitalization WACC Build (9.42%)", level=2)
    add_rich_paragraph(doc,
        "We derive a **9.42% WACC** using strict gross-capitalization weights (`E + D + P`, excluding ASC 842 operating leases because lease rent is expensed in UFCF and excluding immaterial negative NCI). Our 10.07% CAPM cost of equity anchors on the live **4.94%** 10-year U.S. Treasury yield (`^TNX`, Nov 27, 2026), a **1.14** 5-year monthly Blume-adjusted beta (raw 1.206 vs. S&P 500 across 60 months), and a **4.50%** U.S. equity risk premium `[ASSUMPTION]`. Pre-tax cost of debt reflects the exact **5.22%** weighted-average effective yield on Synopsys's $10.0B Senior Notes (4.12% after-tax at 21.0% federal statutory rate).")

    wacc_tbl = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX Nov 27, 2026)", "4.94%", "Live Yahoo Finance close (4.936%)"],
        ["Blume-Adjusted 5Y Monthly Beta (Raw 1.206)", "1.14", "0.67 × 1.206 + 0.33 × 1.00 (n=60 months vs. S&P 500)"],
        ["US Institutional Equity Risk Premium (ERP)", "4.50%", "[ASSUMPTION] ~9.44% expected market return"],
        ["Cost of Equity (CAPM: Ke = Rf + Beta × ERP)", "10.07%", "Equity weight 89.14% ($82,373.4M diluted MCap)"],
        ["Pre-Tax Cost of Debt (Weighted-Avg Senior Notes)", "5.22%", "Q3 FY26 10-Q Table 38 ($10.0B fixed-rate notes)"],
        ["After-Tax Cost of Debt (21.0% Statutory Tax Rate)", "4.12%", "Debt weight 10.86% ($10,037.4M carrying gross debt)"],
        ["Weighted Average Cost of Capital (WACC)", "9.42%", "Gross-Cap Weights E+D+P = $92,410.8M (Sum = 100.00%)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_tbl, bold_rows={3, 5, 6}, highlight_rows={6}, font_size=8.2, right_align_from=1)

    add_section_heading(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivities", level=2)
    add_rich_paragraph(doc,
        "Explicit 5-year Unlevered Free Cash Flows (**FY2027E–FY2031E**) are linked live from the 3-statement model with **Stock-Based Compensation fully expensed** inside GAAP EBIT ($2,323M → $5,883M) and discounted on a **mid-year basis** (`t = 0.5..4.5`). Under the **Perpetuity Growth Method** (`g = 3.25%`, discounted at mid-year `t = 4.5`), PV of explicit UFCFs is **$19,102.0M** and PV of Terminal Value is **$69,564.8M (78.5% of EV)**, yielding an Enterprise Value of **$88,666.8M**, Equity Value of **$82,237.1M** (after deducting $10,037.4M gross debt and adding $3,607.7M cash), and an implied value of **$419.38/share** (on 196.094M TSM diluted shares: 191.605M basic + 4.318M unvested RSUs + 0.171M ITM option net shares). We explicitly disclose that TV % of EV (`78.5%`) exceeds the 50%–70% mature-company diagnostic benchmark without tuning WACC or `g`: in a 4.94% rate environment, a 5-year perpetuity formula values Synopsys at just **13.9x FY31E GAAP EBITDA**, reflecting strict intrinsic conservatism. Cross-checking via our **Exit Multiple Method** (`21.5x` FY31E GAAP EBITDA of `$7,495.6M`, discounted strictly at end-of-year `t = 5.0`) yields an Enterprise Value of **$121,827.4M** and **$588.48/share (+40.1%)**.")

    # Explicit 5Y UFCF Table
    ufcf_hdrs = ["DCF Explicit UFCF Build ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total"]
    ufcf_rows = []
    for lbl, r_idx, is_pct in [
        ("Revenue", 25, False),
        ("GAAP EBIT (SBC Expensed)", 27, False),
        ("Less: Cash Taxes on EBIT (18.0%)", 29, False),
        ("NOPAT", 30, False),
        ("Plus: Total D&A", 31, False),
        ("Less: Capital Expenditures", 32, False),
        ("Less: Δ Operating NWC (+ Inflow)", 33, False),
        ("Unlevered Free Cash Flow (UFCF)", 34, False),
        ("  UFCF Margin (%)", 35, True),
        ("Present Value of Explicit UFCF", 39, False),
    ]:
        vals = [fmt_p(ws_dcf.cell(r_idx, c).value) if is_pct else fmt_m(ws_dcf.cell(r_idx, c).value) for c in range(3, 8)]
        tot = "—" if is_pct else fmt_m(ws_dcf.cell(r_idx, 8).value)
        ufcf_rows.append([lbl] + vals + [tot])
    add_styled_table(doc, ufcf_hdrs, ufcf_rows, bold_rows={0, 3, 7, 9}, highlight_rows={7, 9}, font_size=7.8, right_align_from=1)

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 16 — Perpetuity Growth DCF Enterprise-to-Equity Value Bridge ($419.38/sh)",
              "DCF tab Equity Bridge (Q3 FY26A Gross Debt $10.04B, Cash $3.61B; WACC 9.42%, g 3.25%).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 15 — Perpetuity Growth DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)",
              "DCF tab live SUMPRODUCT 5×5 sensitivity matrix (float formatted; Center = $419.38).", width_inches=5.3)

    # Exit Multiple 5x5 Sensitivity Table from Excel
    em_hdrs = ["Exit Mult DCF: WACC \\ Mult"] + [fmt_x(ws_dcf.cell(80, c).value) for c in range(3, 8)]
    em_rows = []
    for r in range(81, 86):
        em_rows.append([f"{ws_dcf.cell(r, 2).value*100:.2f}%"] + [fmt_eps(ws_dcf.cell(r, c).value) for c in range(3, 8)])
    add_styled_table(doc, em_hdrs, em_rows, bold_rows={2}, highlight_rows={2}, font_size=8.0, right_align_from=1)

    add_section_heading(doc, "4.3 Comparable Company Analysis & Precedent M&A Cross-Check", level=2)
    add_rich_paragraph(doc,
        "We compare Synopsys against **7 public EDA, semiconductor IP, and mission-critical engineering/simulation peers** (`CDNS`, `PTC`, `ADSK`, `BSY`, `DSY.PA`, `KEYS`, `ARM`). Synopsys generates a **36.9% FY27E GAAP EBITDA margin** (well above the 29.6% peer median) and 14.3% NTM revenue growth, yet trades at just **21.7x EV/NTM EBITDA** and **21.3x Forward P/E**—a ~31% discount to direct EDA duopoly peer **Cadence (`CDNS`: 31.9x EV/EBITDA, 30.9x Fwd P/E)**. Applying disciplined target multiples of **24.5x FY27E GAAP EBITDA** (midway between the 20.3x peer median and 28.7x 75th percentile; still 23% below CDNS) and **26.0x FY27E Non-GAAP EPS** (16% below CDNS) implies **$479.24/sh** and **$512.88/sh**, respectively. Precedent M&A multiples (Synopsys/Ansys ~27x–30x EBITDA; Siemens/Altair ~35x+) imply $489.69–$635.99/sh (`25x–32x` band) and are assigned **0% weight** strictly as a takeover-scarcity cross-check.")

    # Comparable Companies Table (All 7 peers + Mandatory Max/75th/Median/25th/Min + SNPS!)
    c_hdrs = ["Company", "Ticker", "MCap ($M)", "EV ($M)", "NTM Rev", "NTM Gr.", "EBITDA %", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    c_rows = []
    for r in list(range(5, 12)) + list(range(13, 18)) + [19]:
        c_rows.append([
            str(ws_comps.cell(r, 1).value),
            str(ws_comps.cell(r, 2).value),
            fmt_m(ws_comps.cell(r, 4).value),
            fmt_m(ws_comps.cell(r, 6).value),
            fmt_m(ws_comps.cell(r, 8).value),
            fmt_p(ws_comps.cell(r, 9).value),
            fmt_p(ws_comps.cell(r, 11).value),
            fmt_x(ws_comps.cell(r, 12).value),
            fmt_x(ws_comps.cell(r, 13).value),
            fmt_x(ws_comps.cell(r, 14).value),
        ])
    add_styled_table(doc, c_hdrs, c_rows, bold_rows={7, 8, 9, 10, 11, 12}, highlight_rows={9, 12}, font_size=7.2, right_align_from=2)

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 17 — Peer Benchmarking: NTM Revenue Growth vs. EV / NTM EBITDA",
              "Comparable Companies tab (Yahoo Finance close Nov 27, 2026; ARM 104.2x omitted from scale).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 18 — Peer Trading Multiples: SNPS Trades at ~31% Discount to Cadence (CDNS)",
              "Comparable Companies tab (Yahoo Finance close Nov 27, 2026 & SNPS FY27E Model).")

    add_section_heading(doc, "4.4 Valuation Reconciliation, Football Field & Catalysts", level=2)
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base"]
    val_rows = []
    for r in range(5, 11):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_eps(ws_val.cell(r, 2).value),
            fmt_eps(ws_val.cell(r, 3).value),
            fmt_eps(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value),
            fmt_eps(ws_val.cell(r, 6).value),
        ])
    add_styled_table(doc, val_hdrs, val_rows, bold_rows={5}, highlight_rows={5}, font_size=8.0, right_align_from=1)

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 — Valuation Football Field: Blended 12-Month Target Price $499.00 (+18.8%)",
              "Valuation Summary tab (*Precedent M&A assigned 0% weight; cross-check only).")
    add_chart(doc, "chart_33_scenario_target_prices.png",
              "Figure 20 — Risk/Reward Asymmetry: Bear ($353) / Base ($499) / Bull ($633) vs. Spot ($420.07)",
              "Valuation Summary tab (Verified live against Scenarios!Case 1/2/3).")

    add_rich_paragraph(doc,
        "**Key 12-Month Catalysts:** (1) **Early December 2026 Q4/FY2026 Earnings Release** confirming raised FY26E guidance ($9.69B–$9.74B rev, $2.6B FCF), Design IP ex-Processor IP growth inflection, and formal FY27E guidance (~$11.15B rev, ~44% Non-GAAP op margin); (2) **April 1, 2027 $1.0B Senior Notes Cash Retirement** cutting gross debt to $9.0B and net leverage below 1.0x GAAP EBITDA; (3) **NVIDIA GTC (March 2027) & H2 FY27 Joint Product Milestones** showcasing CUDA-accelerated Ansys solvers, AWS Factory 2 IP royalties, and OpenAI GPT-Synopsys commercial pilots; and (4) **Execution of the $1.0B Share Repurchase Authorization**.")

    # =========================================================================
    # APPENDIX A: EXTENDED 3-STATEMENT MODEL TABLES (FY2023A–FY2031E)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A — EXTENDED FINANCIAL MODEL SUMMARY (FY2023A–FY2031E)", level=1)
    cols_all = list(range(2, 11))
    all_yrs = [ws_is.cell(4, c).value for c in cols_all]

    add_section_heading(doc, "A.1 Consolidated Income Statement & Non-GAAP Reconciliation ($M, except EPS)", level=2)
    is_app_rows = []
    for lbl, r_idx, kind in [
        ("Total Revenue", 5, "m"), ("  YoY Growth %", 6, "p"),
        ("Total Cost of Revenue", 9, "m"), ("GAAP Gross Profit", 10, "m"), ("  GAAP Gross Margin %", 11, "p"),
        ("R&D Expense", 13, "m"), ("S&M Expense", 14, "m"), ("G&A Expense", 15, "m"),
        ("Intangibles Amort. (OpEx)", 16, "m"), ("Restructuring Charges", 17, "m"),
        ("GAAP Operating Income (EBIT)", 19, "m"), ("  GAAP EBIT Margin %", 20, "p"),
        ("Interest & Other, Net", None, "io"), ("Income Tax Provision", 24, "m"),
        ("GAAP Net Income (Synopsys)", 28, "m"), ("GAAP Diluted EPS ($)", 32, "e"),
        ("GAAP EBITDA (SBC Expensed)", 38, "m"), ("  GAAP EBITDA Margin %", 39, "p"),
        ("Stock-Based Comp. (Memo)", 40, "m"), ("Non-GAAP Operating Income", 41, "m"),
        ("  Non-GAAP Op. Margin %", 42, "p"), ("Non-GAAP Diluted EPS ($)", 44, "e"),
    ]:
        row = [lbl]
        for c in cols_all:
            if kind == "io":
                v = (ws_is.cell(21, c).value or 0) + (ws_is.cell(22, c).value or 0)
                row.append(fmt_m(v))
            else:
                v = ws_is.cell(r_idx, c).value
                row.append(fmt_m(v) if kind == "m" else (fmt_p(v) if kind == "p" else fmt_eps(v)))
        is_app_rows.append(row)
    add_styled_table(doc, ["Income Statement ($M)"] + all_yrs, is_app_rows, bold_rows={0, 3, 10, 14, 15, 16, 19, 21}, highlight_rows={10, 16, 21}, font_size=6.8, right_align_from=1)

    add_section_heading(doc, "A.2 Cash Flow Statement & Balance Sheet Summary ($M)", level=2)
    cfbs_rows = []
    for lbl, ws_src, r_idx in [
        ("Operating Cash Flow (CFO)", ws_cf, 13),
        ("Capital Expenditures (CapEx)", ws_cf, 17),
        ("Levered Free Cash Flow (FCF)", ws_cf, 32),
        ("Net Debt Issuance / (Repayment)", ws_cf, 23),
        ("Share Repurchases", ws_cf, 26),
        ("Cash & Short-Term Investments", ws_bs, 7),
        ("Total Assets", ws_bs, 17),
        ("Total Gross Debt (excl. Op Leases)", ws_bs, 38),
        ("Total Liabilities", ws_bs, 28),
        ("Total Stockholders' Equity", ws_bs, 34),
        ("Net Debt / (Net Cash)", ws_bs, 39),
        ("Balance Sheet Check (= 0.00)", ws_bs, 36),
    ]:
        cfbs_rows.append([lbl] + [fmt_m(ws_src.cell(r_idx, c).value) for c in cols_all])
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + all_yrs, cfbs_rows, bold_rows={0, 2, 6, 7, 9, 10, 11}, highlight_rows={2, 10, 11}, font_size=6.8, right_align_from=1)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX B — DATA SOURCES & PRIMARY REFERENCES", level=1)
    add_rich_paragraph(doc, "All quantitative figures in this draft report and companion Excel model are sourced from audited SEC filings, official company disclosures, and verified market data providers as of November 28, 2026.", space_after=6)

    sources_list = [
        ("Synopsys FY2025 Form 10-K (Fiscal Year Ended Oct 31, 2025; filed Dec 22, 2025)",
         "https://www.sec.gov/Archives/edgar/data/883241/000088324125000028/snps-20251031.htm"),
        ("Synopsys Q3 FY2026 Form 10-Q (Three & Nine Months Ended Jul 31, 2026; filed Aug 26, 2026)",
         "https://www.sec.gov/Archives/edgar/data/883241/000088324126000025/snps-20260731.htm"),
        ("Synopsys 2026 Definitive Proxy Statement — DEF 14A (filed Feb 19, 2026)",
         "https://www.sec.gov/Archives/edgar/data/883241/000088324126000007/snps-20260219.htm"),
        ("Synopsys Form 8-K — Q3 FY2026 Earnings Release & Raised Guidance (filed Aug 26, 2026)",
         "https://www.sec.gov/Archives/edgar/data/883241/000119312526368620/d157153d8k.htm"),
        ("Synopsys Form 8-K — NVIDIA $2.0B Strategic Partnership & Private Placement (filed Dec 1, 2025)",
         "https://www.sec.gov/Archives/edgar/data/883241/000119312525303209/d36680d8k.htm"),
        ("Synopsys Form 8-K — Ansys Acquisition Completion (filed Jul 17, 2025)",
         "https://www.sec.gov/Archives/edgar/data/883241/000114036125026139/ef20051970_8k.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — CIK 0000883241 (accessed Nov 28, 2026)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000883241.json"),
        ("Synopsys Q3 FY2026 Investor Relations Press Release (Aug 26, 2026)",
         "https://investor.synopsys.com/news/news-details/2026/Synopsys-Posts-Financial-Results-for-Third-Quarter-Fiscal-Year-2026/default.aspx"),
        ("Synopsys Q3 FY2026 Financial Supplement PDF (Aug 26, 2026)",
         "https://s201.q4cdn.com/778493406/files/doc_earnings/2026/q3/supplemental-info/Synopsys-Q3-FY2026-Financial-Supplement-Updated.pdf"),
        ("Synopsys 2026 Investor Day Coverage — FY2027 Guidance, AWS >$1B Deal & OpenAI Partnership (Sep 30, 2026)",
         "https://finance.biggo.com/news/0489ec00-9784-4a4a-9224-18303ae7e5cc"),
        ("NVIDIA & Synopsys Strategic Partnership Press Release (Dec 1, 2025)",
         "https://nvidianews.nvidia.com/news/nvidia-and-synopsys-announce-strategic-partnership-to-revolutionize-engineering-and-design"),
        ("S&P Global Ratings Credit Research Update on Synopsys, Inc. (Jul 23, 2026)",
         "https://www.spglobal.com/ratings/en/regulatory/article/-/view/type/HTML/id/3599529"),
        ("U.S. BIS China EDA Export Controls Analysis — Kirkland & Ellis (Jun 30, 2025)",
         "https://www.kirkland.com/publications/kirkland-alert/2025/06/bis-takes-aim-at-chinese-semiconductor"),
        ("Yahoo Finance Market Data (SNPS, CDNS, ARM, PTC, ADSK, BSY, DSY.PA, KEYS, ^TNX, ^GSPC, ^SOX as of Nov 27, 2026)",
         "https://finance.yahoo.com/quote/SNPS"),
    ]
    for title, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.left_indent = Inches(0.18)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0)
        add_hyperlink(p, title, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        ("Draft Status & Internal Review Only: ",
         "This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared solely for internal equity research workflow review and has not been approved by a supervisory analyst or compliance officer for external publication, client distribution, or trade execution."),
        ("No Investment Advice or Solicitation: ",
         "Nothing contained in this draft report, its companion financial model (SNPS_Financial_Model_2026-11-28.xlsx), or any accompanying charts constitutes personalized investment advice, a recommendation, an offer, or a solicitation to buy, sell, or hold any security, including Synopsys, Inc. (NASDAQ: SNPS) or any peer company mentioned herein. Investors should conduct their own independent due diligence and consult qualified financial advisors."),
        ("Forward-Looking Estimates, Assumptions & GAAP/Non-GAAP Separation: ",
         "Historical financial data is extracted from audited SEC filings (FY2025 Form 10-K, Q3 FY2026 Form 10-Q, 2026 DEF 14A). All forward projections, TAM estimates, WACC inputs, and applied peer multiples are explicitly tagged [ASSUMPTION] and remain subject to substantial operational, macroeconomic, interest-rate, and geopolitical uncertainty. GAAP and Non-GAAP figures are separated and reconciled explicitly; Stock-Based Compensation is treated as a real economic expense in all GAAP EBITDA and DCF valuation cash flows."),
        ("Rating Scale Definition: ",
         "This draft applies a standardized three-tier rating framework based on 12-month expected total return: Buy (>= +15.0%), Hold (-10.0% to +15.0%), and Sell (<= -10.0%)."),
    ]
    for d_lead, d_body in disclaimers:
        add_rich_paragraph(doc, f"**{d_lead}**{d_body}", space_after=5, font_size=8.8)

    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Human Sign-Off"],
        ["Supervisory Analyst / Compliance Review", "[SUPERVISORY REVIEW — PENDING]", "Draft Stage"],
        ["Report Draft Date / Market Data Cut-Off", "November 28, 2026 / Nov 27, 2026 Close", "Verified Timeliness"],
    ]
    add_styled_table(doc, ["Review Sign-Off Field", "Status / Placeholder", "Control Gate"], signoff_rows, bold_rows={0}, font_size=8.5, right_align_from=2)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional initiation report: {OUT_DOCX}")


if __name__ == "__main__":
    assemble_report()
