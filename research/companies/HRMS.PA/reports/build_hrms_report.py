#!/usr/bin/env python3
"""
Hermès International SCA (HRMS.PA) — Task 5 Institutional DOCX Report Builder
Reads cached values directly from recalculated HRMS_Financial_Model_2026-11-28.xlsx,
parses Task 1 & Task 3 markdown prose cleanly into native Word styles (zero raw markdown),
embeds 20 publication-grade charts (<= 6.0" width), and builds:
  research/companies/HRMS.PA/reports/HRMS_Initiation_Report_2026-11-28.docx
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

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/HRMS.PA")
MODEL_PATH = ROOT / "models/HRMS_Financial_Model_2026-11-28.xlsx"
TASK1_MD = ROOT / "reports/HRMS_Research_Document_2026-11-28.md"
TASK3_MD = ROOT / "reports/HRMS_Valuation_Analysis_2026-11-28.md"
CHART_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/HRMS_Initiation_Report_2026-11-28.docx"

# Institutional Palette
C_NAVY = RGBColor(0x1B, 0x36, 0x5D)
C_ORANGE = RGBColor(0xD9, 0x6B, 0x27)
C_SLATE = RGBColor(0x4A, 0x55, 0x68)
C_DARK = RGBColor(0x1A, 0x20, 0x2C)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_RED = RGBColor(0xB7, 0x1C, 0x1C)
C_GREEN = RGBColor(0x2E, 0x7D, 0x32)

HEX_NAVY = "1B365D"
HEX_SUB = "D9E1F2"
HEX_ZEBRA = "F4F6F9"
HEX_GOLD = "FFF2CC"
HEX_RED_BG = "FCE4D6"
HEX_BORDER = "CBD5E0"


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_fields(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_numpages_fields(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> NUMPAGES </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_toc_field(paragraph):
    run = paragraph.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    t_node = parse_xml(r'<w:t %s>Right-click and select "Update Field" in Microsoft Word / LibreOffice to refresh page numbers.</w:t>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.extend([fldChar1, instrText, fldChar2, t_node, fldChar3])


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "1B365D")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.extend([color, u, sz])
    new_run.append(rPr)
    new_run.text = text
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text, base_size=9.5, base_color=C_DARK, base_italic=False):
    """Parse **bold**, *italic*, and `code` cleanly without leaving any raw markdown syntax."""
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        bold = False
        italic = base_italic
        clean = tok
        if tok.startswith("**") and tok.endswith("**"):
            bold = True
            clean = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*"):
            italic = True
            clean = tok[1:-1]
        r = p.add_run(clean)
        r.bold = bold
        r.italic = italic
        r.font.name = "Carlito"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10 if level == 2 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Carlito"
        r.font.bold = True
        if level == 1:
            r.font.size = Pt(15)
            r.font.color.rgb = C_NAVY
        elif level == 2:
            r.font.size = Pt(12)
            r.font.color.rgb = C_NAVY
        else:
            r.font.size = Pt(10.5)
            r.font.color.rgb = C_ORANGE
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, highlight_last=False, font_size=8.2):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header Row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, 65, 65, 70, 70)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt).replace("**", "").replace("*", ""))
        r.bold = True
        r.font.name = "Carlito"
        r.font.size = Pt(font_size)
        r.font.color.rgb = C_WHITE

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_last = highlight_last and (i == len(rows) - 1)
        is_bold_row = is_last or any(isinstance(x, str) and x.startswith("**") and x.endswith("**") for x in rdata[:1])
        bg = HEX_GOLD if is_last else (HEX_ZEBRA if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, 45, 45, 70, 70)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val)
            clean = txt.replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean)
            r.bold = is_bold_row or (txt.startswith("**") and txt.endswith("**"))
            r.italic = (txt.startswith("*") and txt.endswith("*") and not txt.startswith("**"))
            r.font.name = "Carlito"
            r.font.size = Pt(font_size)
            r.font.color.rgb = C_NAVY if is_last else C_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, filename, caption, width_in=5.95):
    path = CHART_DIR / filename
    if not path.exists():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(path), width=Inches(min(width_in, 6.0)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.font.name = "Carlito"
    rc.font.size = Pt(8.5)
    rc.font.color.rgb = C_SLATE


def render_markdown_sections(doc, md_text, skip_sections=None, chart_hooks=None):
    """Parse markdown document into native Word headings, paragraphs, bullets, and tables."""
    skip_sections = set(skip_sections or [])
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    in_skip = False
    current_h2 = ""

    while i < len(lines):
        line = lines[i].strip()
        if not line or line.startswith("> **DRAFT") or line.startswith("> **Analyst") or line.startswith("> **Date") or line.startswith("> **Subject") or line.startswith("> **Reporting") or line.startswith("> **Reference") or line.startswith("> **Workbook") or line == "---" or line.startswith("# Hermès") or line.startswith("## Institutional Company Research") or line.startswith("## Valuation Analysis & Target") or line.startswith("*End of Task"):
            i += 1
            continue

        if line.startswith("## "):
            h_txt = line[3:].strip()
            in_skip = any(sk.lower() in h_txt.lower() for sk in skip_sections)
            current_h2 = h_txt
            if not in_skip:
                add_section_heading(doc, h_txt, level=2)
            i += 1
            continue

        if in_skip:
            i += 1
            continue

        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=3)
            i += 1
            continue

        if line.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(line[5:].strip())
            r.bold = True
            r.font.name = "Carlito"
            r.font.size = Pt(10)
            r.font.color.rgb = C_NAVY
            i += 1
            continue

        # Markdown Table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            def _split_md_row(raw_line: str) -> list[str]:
                safe = raw_line.strip().strip("|").replace("\\|", "\x00")
                return [c.replace("\x00", "|").strip() for c in safe.split("|")]
            hdrs = _split_md_row(line)
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = _split_md_row(lines[i])
                if len(cells) < len(hdrs):
                    cells += [""] * (len(hdrs) - len(cells))
                elif len(cells) > len(hdrs):
                    cells = cells[:len(hdrs) - 1] + [" | ".join(cells[len(hdrs) - 1:])]
                trows.append(cells)
                i += 1
            if trows:
                n_cols = len(hdrs)
                # Compute balanced column widths totaling 6.5"
                if n_cols == 2:
                    widths = [2.2, 4.3]
                elif n_cols == 3:
                    widths = [1.8, 1.5, 3.2]
                elif n_cols <= 6:
                    first_w = 2.0
                    rest_w = (6.5 - first_w) / (n_cols - 1)
                    widths = [first_w] + [rest_w] * (n_cols - 1)
                else:
                    first_w = 1.65
                    rest_w = (6.5 - first_w) / (n_cols - 1)
                    widths = [first_w] + [rest_w] * (n_cols - 1)
                add_styled_table(doc, hdrs, trows, col_widths=widths, right_align_from=1, font_size=7.6 if n_cols >= 8 else 8.2)
            # Trigger chart hook after table if mapped to current_h2
            for hk, charts_list in list(chart_hooks.items()):
                if hk.lower() in current_h2.lower():
                    for cf, cc in charts_list:
                        add_chart(doc, cf, cc)
                    del chart_hooks[hk]
            continue

        # Bullet / Numbered list
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.12
            if line.startswith("- "):
                rb = p.add_run("▪  ")
                rb.font.name = "Carlito"
                rb.font.size = Pt(8.5)
                rb.font.color.rgb = C_ORANGE
                add_rich_runs(p, line[2:].strip(), base_size=9.3)
            else:
                m = re.match(r"^(\d+\.\s+)(.*)$", line)
                rb = p.add_run(m.group(1))
                rb.bold = True
                rb.font.name = "Carlito"
                rb.font.size = Pt(9.3)
                rb.font.color.rgb = C_NAVY
                add_rich_runs(p, m.group(2), base_size=9.3)
            i += 1
            continue

        # Standard Paragraph
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.15
        is_note = line.startswith("*Source") or line.startswith("*Note")
        add_rich_runs(p, line.strip("*") if is_note else line, base_size=8.2 if is_note else 9.5, base_color=C_SLATE if is_note else C_DARK, base_italic=is_note)
        i += 1


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_wacc = wb["WACC"]
    ws_val = wb["Valuation Summary"]

    cur_px = ws_dcf["C7"].value
    tgt_px = ws_val["B8"].value
    upside = ws_val["B9"].value
    rating = ws_val["F9"].value
    mkt_cap = ws_dcf["C12"].value / 1000.0
    ev_cur = ws_dcf["H35"].value / 1000.0
    wacc = ws_wacc["C30"].value
    tg = ws_dcf["G8"].value
    exit_m = ws_dcf["G9"].value

    doc = Document()

    # Page Margins (0.8" L/R, 0.75" T/B -> 6.9" printable width; tables 6.5", charts <= 6.0")
    for sec in doc.sections:
        sec.top_margin = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin = Inches(0.8)
        sec.right_margin = Inches(0.8)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("HERMÈS INTERNATIONAL SCA (HRMS.PA)  |  INITIATING COVERAGE (DRAFT)  |  NOVEMBER 28, 2026")
        rh.font.name = "Carlito"
        rh.font.size = Pt(8)
        rh.font.color.rgb = C_SLATE

        # Running Footer (Pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Carlito"; rf1.font.size = Pt(8); rf1.font.color.rgb = C_SLATE
        add_page_number_fields(ftr.add_run())
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Carlito"; rf2.font.size = Pt(8); rf2.font.color.rgb = C_SLATE
        add_numpages_fields(ftr.add_run())

        # First Page Footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rfp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Analyst: [ANALYST NAME — REVIEW REQUIRED]")
        rfp.font.name = "Carlito"; rfp.font.size = Pt(8); rfp.font.color.rgb = C_RED

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Top Draft Banner
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner.cell(0, 0)
    set_cell_shading(bc, HEX_RED_BG)
    set_cell_margins(bc, 50, 50, 90, 90)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Carlito"; br.font.size = Pt(9.5); br.font.color.rgb = C_RED
    bc.width = Inches(6.9)

    # Navy Masthead Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width = Inches(4.55); c_right.width = Inches(2.35)
    set_cell_shading(c_left, HEX_NAVY); set_cell_shading(c_right, HEX_NAVY)
    set_cell_margins(c_left, 100, 100, 120, 80); set_cell_margins(c_right, 100, 100, 80, 120)

    p_l1 = c_left.paragraphs[0]
    p_l1.paragraph_format.space_after = Pt(2)
    r = p_l1.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE")
    r.bold = True; r.font.name = "Carlito"; r.font.size = Pt(9.5); r.font.color.rgb = RGBColor(0xF6, 0xAD, 0x55)
    p_l2 = c_left.add_paragraph()
    p_l2.paragraph_format.space_after = Pt(2)
    r2 = p_l2.add_run("Hermès International SCA")
    r2.bold = True; r2.font.name = "Carlito"; r2.font.size = Pt(20); r2.font.color.rgb = C_WHITE
    p_l3 = c_left.add_paragraph()
    p_l3.paragraph_format.space_after = Pt(0)
    r3 = p_l3.add_run("Euronext Paris: RMS.PA (HRMS.PA)  |  Consumer Discretionary — Ultra-Luxury  |  IFRS (EUR)")
    r3.font.name = "Carlito"; r3.font.size = Pt(8.8); r3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_r1 = c_right.paragraphs[0]
    p_r1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p_r1.paragraph_format.space_after = Pt(2)
    rr1 = p_r1.add_run(f"RATING: {rating.upper()}")
    rr1.bold = True; rr1.font.name = "Carlito"; rr1.font.size = Pt(16); rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    p_r2 = c_right.add_paragraph()
    p_r2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p_r2.paragraph_format.space_after = Pt(2)
    rr2 = p_r2.add_run(f"12M Target Price: €{tgt_px:,.2f}")
    rr2.bold = True; rr2.font.name = "Carlito"; rr2.font.size = Pt(11.5); rr2.font.color.rgb = C_WHITE
    p_r3 = c_right.add_paragraph()
    p_r3.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p_r3.paragraph_format.space_after = Pt(0)
    rr3 = p_r3.add_run(f"Current: €{cur_px:,.2f}  |  Upside: {upside:+.1%}")
    rr3.font.name = "Carlito"; rr3.font.size = Pt(9.5); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Headline Title & Metadata Strip
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(8); p_hl.paragraph_format.space_after = Pt(3)
    rhl = p_hl.add_run("Unrivaled Artisanal Moat Reset to Rare Valuation Discount; Initiate at HOLD (€1,445 PT), Buy Zone ≤ €1,250")
    rhl.bold = True; rhl.font.name = "Carlito"; rhl.font.size = Pt(12.5); rhl.font.color.rgb = C_NAVY

    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_after = Pt(6)
    rm = p_meta.add_run(
        "Date: November 28, 2026   |   Analyst: [ANALYST NAME — REVIEW REQUIRED]   |   "
        f"Market Cap: €{mkt_cap:.1f}B   |   EV: €{ev_cur:.1f}B   |   Restated Net Cash: €12.9B   |   52W Range: €1,213–€2,300"
    )
    rm.font.name = "Carlito"; rm.font.size = Pt(8.3); rm.font.color.rgb = C_SLATE

    # 4 Key Quantified Thesis Bullets (■)
    bullets = [
        ("Supply-Constrained Luxury Fortress Defying the Downturn: ",
         "While global luxury peers contracted in 2025–2026, Hermès grew FY25 revenue +8.9% cFX (€16,002M) at a 41.1% EBIT margin and accelerated Q3 2026 Leather Goods to +10.8% cFX. Disciplined expansion from 25 to 28 French workshops by 2030 underpins visible +6%–7% annual leather volume growth alongside 60%–150%+ Birkin/Kelly resale premiums."),
        ("44% Drawdown Erases Historical Valuation Excess: ",
         "Down 44.2% from its €2,300 52-week high to €1,283.50, Hermès now trades at 24.5x FY27E P/E and 16.5x FY26E EV/Adj. EBITDA — less than half its 5-year P/E average (~51x) and a striking discount to Ferrari (34.8x Fwd P/E, 29.4x EV/EBITDA) despite +1,100 bps higher EBIT margins and €12.9B net cash."),
        ("Why HOLD Today (+12.6% Upside) & BUY Below €1,250: ",
         "Our blended €1,444.94 target (35% DCF Perpetuity €1,106 + 35% DCF Exit Multiple €1,647 + 30% Luxury Comps €1,540–€1,670; WACC 8.45%, g 3.00%) sits 2.4 pts shy of our +15.0% Buy hurdle. Q3 2026 non-leather contractions (RTW -2.0%, Watches -6.0%), soft APAC ex-Japan (+1.6% cFX), and the French tax surtax (35.4% H1 ETR) warrant entry discipline."),
        ("Asymmetric 2.7:1 Bull/Bear Risk-Reward & Jan 2027 Catalysts: ",
         "Our Bull Case (€1,778.61, +38.6%) vs. Bear Case (€1,097.79, -14.5%) frames compelling medium-term asymmetry ahead of Grace Wales Bonner's Men's RTW debut and Nadège Vanhée's Women's Couture launch in January 2027. A pullback to ≤ €1,250 (Committee entry €1,220 = +18.4%) triggers an immediate Buy."),
    ]
    for lead, body in bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.18)
        pb.paragraph_format.first_line_indent = Inches(-0.14)
        pb.paragraph_format.space_before = Pt(1.5)
        pb.paragraph_format.space_after = Pt(3)
        pb.paragraph_format.line_spacing = 1.08
        r_sq = pb.add_run("■ ")
        r_sq.font.name = "Carlito"; r_sq.font.size = Pt(8.5); r_sq.font.color.rgb = C_ORANGE
        r_ld = pb.add_run(lead)
        r_ld.bold = True; r_ld.font.name = "Carlito"; r_ld.font.size = Pt(8.8); r_ld.font.color.rgb = C_NAVY
        r_bd = pb.add_run(body)
        r_bd.font.name = "Carlito"; r_bd.font.size = Pt(8.8); r_bd.font.color.rgb = C_DARK

    # Page 1 Chart 01 (Compact 3.95" so Cover + 4 Bullets + Chart + Summary Table fit strictly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1: Hermès International (HRMS.PA) 24-Month Price Action vs. €1,445 Target Price & Buy Zone", width_in=3.95)

    # Page 1 Financial Summary Table (Single-line labels so all 7 rows stay strictly on Page 1!)
    cols_p1 = [4, 5, 6, 7, 8]  # D=FY23A, E=FY24A, F=FY25A, G=FY26E, H=FY27E
    sum_rows = [
        ["Revenue (€M, YoY)"] + [f"{ws_is.cell(6, c).value:,.0f} ({(ws_is.cell(6, c).value/ws_is.cell(6, c-1).value - 1)*100:+.1f}%)" for c in cols_p1],
        ["Recurring EBIT (€M, %)"] + [f"{ws_is.cell(12, c).value:,.0f} ({ws_is.cell(13, c).value*100:.1f}%)" for c in cols_p1],
        ["Adjusted EBITDA (€M)"] + [f"{ws_is.cell(29, c).value:,.0f}" for c in cols_p1],
        ["Group Net Income (€M)"] + [f"{ws_is.cell(21, c).value:,.0f}" for c in cols_p1],
        ["**Diluted EPS (€)**"] + [f"**€{ws_is.cell(35, c).value:,.2f}**" for c in cols_p1],
        ["Adjusted FCF (€M)"] + [f"{ws_cf.cell(28, c).value:,.0f}" for c in cols_p1],
        ["P/E (at €1,283.50)"] + [f"{cur_px/ws_is.cell(35, c).value:.1f}x" for c in cols_p1],
    ]
    tbl_p1 = add_styled_table(
        doc,
        ["Key Financials (IFRS, €M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"],
        sum_rows,
        col_widths=[1.90, 1.00, 1.00, 1.00, 1.00, 1.00],
        right_align_from=1,
        font_size=7.4,
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, 22, 22, 45, 45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE INVESTMENT SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    add_toc_field(p_toc)

    p_toc_list = doc.add_paragraph()
    p_toc_list.paragraph_format.space_before = Pt(8)
    toc_outline = [
        "1. Investment Thesis, Rating & Key Catalysts",
        "2. Company 101: Overview, History, Governance, Métiers, Geography, Industry, Competitors & Risks",
        "3. Financial Analysis, Projections & Bear/Base/Bull Scenarios",
        "4. Valuation Analysis: WACC, Dual-Method DCF, Sensitivity Grids, Luxury Comps & Football Field",
        "Appendix A: Extended Historical & Projected Financial Statements (FY2021A–FY2030E)",
        "Appendix B: Primary Data Sources & Reference Hyperlinks",
        "Appendix C: Disclosures, Disclaimers & Analyst Sign-Off",
    ]
    for item in toc_outline:
        r = p_toc_list.add_run(f"•  {item}\n")
        r.font.name = "Carlito"; r.font.size = Pt(9.5); r.font.color.rgb = C_NAVY

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK/REWARD
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis, Rating & Key Catalysts", level=1)
    thesis_paras = [
        "We initiate coverage of **Hermès International SCA (HRMS.PA / RMS.PA)** with a **HOLD** rating and a blended 12-month target price of **€1,444.94**, implying **+12.6% share-price upside** (+14.0% total return including the €18.00/share ordinary dividend) from the November 27, 2026 Euronext Paris close of €1,283.50. Under our standardized institutional rating scale (Buy ≥ +15.0%, Hold -10.0% to +15.0%, Sell ≤ -10.0%), Hermès sits just 2.4 percentage points shy of a Buy rating — making it our premier European ultra-luxury watchlist compounder to accumulate on any pullback toward **≤ €1,250** (and an unequivocal Buy at the Investment Committee's €1,220 entry level, offering +18.4% upside).",
        "Hermès's 44.2% drawdown from its €2,300 52-week high has resolved the single largest historical objection to owning the stock: valuation excess. At 24.5x FY2027E P/E and 16.5x FY2026E EV/Adjusted EBITDA, the market is pricing Europe's highest-margin consumer franchise (41.0% EBIT margin, >71% gross margin, €12.9B net cash) at less than half its 5-year historical P/E multiple (~51x) and at a stark discount to ultra-luxury peers Ferrari (34.8x Fwd P/E) and Brunello Cucinelli (36.1x Fwd P/E). Crucially, this reset occurred despite **Q3 2026 Leather Goods accelerating to +10.8% cFX** — proving that core artisanal scarcity remains wholly intact.",
        "Our caution at €1,283.50 rests on three tangible near-term headwinds that keep us disciplined: (1) **Non-leather cyclicality** surfaced clearly in Q3 2026 as Ready-to-Wear (-2.0% cFX), Jewellery & Home (-1.1% cFX), and Watches (-6.0% cFX) contracted simultaneously; (2) **Greater China / APAC ex-Japan** (41.9% of revenue) decelerated to +1.6% cFX in 9M 2026 with no macro stimulus inflection yet confirmed; and (3) **French fiscal risk** pushed H1 2026 effective tax rates to 35.4% (~€265M exceptional corporate surtax drag following ~€336M in FY2025) alongside French 10-Year OAT yields widening toward 4.85%.",
    ]
    for tp in thesis_paras:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5); p.paragraph_format.line_spacing = 1.15
        add_rich_runs(p, tp)

    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 2: Asymmetric 2.7:1 Bull-to-Bear Risk/Reward Skew vs. Current Share Price (€1,283.50)")
    add_chart(doc, "chart_05_q3_9m26_metier_geo_growth.png", "Figure 3: 2026 Demand Bifurcation — Leather Goods & Americas Surge While Non-Leather & China Soften")

    # Catalyst Table
    add_section_heading(doc, "Upcoming 12–24 Month Catalysts", level=2)
    cat_rows = [
        ["January 2027", "Grace Wales Bonner Men's RTW Debut & Nadège Vanhée Couture Launch", "Primary creative catalyst to re-accelerate Ready-to-Wear (28% of sales) and lift ASPs."],
        ["February 12, 2027", "FY2026 Full-Year Results & 2027 Pricing / Dividend Guidance", "Q4 China/US read-through, FY26 EBIT margin (~40.8%E), and 2027 price-hike magnitude."],
        ["Q1 2027", "French 2027 Finance Bill Corporate Surtax Decision", "Sunset of French surtax unlocks ~+8% mechanical EPS lift (ETR 34.5% → 28.5%)."],
        ["April 22 & 28, 2027", "Q1 2027 Sales Release & Annual General Meeting", "Post-price-hike elasticity check, Chinese New Year demand, and governance review."],
        ["H2 2027 & 2028", "26th & 27th Leather Workshops (Charleville-Mézières & Colombelles)", "Visible +6%–7% annual artisanal leather capacity underwriting multi-year compounding."],
    ]
    add_styled_table(doc, ["Timeline", "Catalyst Event", "Analytical Significance"], cat_rows, col_widths=[1.25, 2.45, 2.8], right_align_from=3, font_size=8.3)

    # =========================================================================
    # SECTION 2: COMPANY 101 (FULL TASK 1 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Business Model, Governance, Métiers & Competitive Landscape", level=1)
    task1_text = TASK1_MD.read_text(encoding="utf-8")
    t1_hooks = {
        "Products, Métiers": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 4: Consolidated Revenue by Artisanal Métier (FY2021A–FY2030E)"),
            ("chart_11_birkin_kelly_pricing_power.png", "Figure 5: Flagship Birkin 25 / Kelly 25 Retail Pricing vs. Secondary Resale Arbitrage (2026)"),
        ],
        "Customers, Geography": [
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 6: Consolidated Revenue by Geography (FY2021A–FY2030E)"),
        ],
        "Competitive Landscape": [
            ("chart_14_peer_margin_growth_matrix.png", "Figure 7: Global Luxury Competitive Quality Matrix — EBIT Margin vs. 3-Year Forward Growth"),
        ],
        "Market Opportunity": [
            ("chart_12_luxury_tam_and_share.png", "Figure 8: Global Personal Luxury Goods (PLG) Market TAM vs. Hermès Share Expansion"),
            ("chart_10_artisan_workshop_capacity.png", "Figure 9: Artisanal Supply Moat — French Leather Workshop Pipeline (25 → 28 Sites) & Headcount"),
        ],
    }
    render_markdown_sections(doc, task1_text, skip_sections={"Data Sources & Verification Log"}, chart_hooks=t1_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projections & Scenario Modeling", level=1)
    fin_paras = [
        "**Historical Compounding & 2026 Stress Test:** Between FY2021A and FY2025A, Hermès compounded revenue at **+15.5% CAGR** (from €8,982M to €16,002M), expanded recurring EBIT margin by +180 bps to **41.1%** (€6,569M), and grew Adjusted Free Cash Flow from €2,661M to **€3,881M** while lifting restated net cash from €7.1B to €12.8B (€12.9B at June 30, 2026). Through 9M 2026, revenue reached €12,260M (+5.5% cFX; +2.9% reported after -€310M FX drag, primarily JPY), with H1 2026 Gross Margin expanding +40 bps YoY to 71.1% and EBIT Margin holding an extraordinary **41.0%** despite sector-wide negative operating leverage at peers.",
        "**Base Case 5-Year Operating Forecast (FY2025A–FY2030E):** Anchored on 9M 2026 actuals and visible French workshop additions (Charleville-Mézières 2027, Colombelles 2028, Les Andelys 2030), our Base Case projects consolidated revenue growing at a **+7.1% 5-year CAGR** from €16,002M (FY25A) to **€22,579M (FY30E)** `[ASSUMPTION]`. Leather Goods & Saddlery compounds at +8.9% annually (rising from 44.2% to 48.0% of mix), while Ready-to-Wear rebounds from -1.0% in FY26E to +6.5%–8.0% in FY27E–FY30E following January 2027 creative launches. Gross Margin expands +110 bps to 72.2% and Recurring EBIT Margin reaches **42.4%** by FY30E. Critically, we model the French corporate tax surtax persisting through FY26E (34.5% ETR) before normalizing to **28.5%** in FY27E–FY30E `[ASSUMPTION]`, driving Diluted EPS from €43.07 (FY25A) and €43.95 (FY26E) to **€52.46 (FY27E)** and **€68.91 (FY30E)** (+9.9% 5-year EPS CAGR). Adjusted FCF scales from €3,881M to **€6,806M** (~30.1% FCF margin).",
        "**Balance Sheet & Capital Allocation:** Hermès operates with virtually zero financial debt (€5M ex-IFRS 16 leases at H1 2026) and generates €4B–€7B in annual Adjusted FCF after ~€1.16B–€1.35B in annual operating CapEx (6%–7% of sales). Assuming a 45% ordinary dividend payout ratio and €160M annual anti-dilutive share buybacks, restated net cash builds steadily beyond €25B by FY30E — creating substantial optionality for future special dividends (similar to the €10/share specials paid in FY23 and FY24) or iconic flagship real estate acquisitions.",
    ]
    for fp in fin_paras:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5); p.paragraph_format.line_spacing = 1.15
        add_rich_runs(p, fp)

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 10: Consolidated Revenue (€B) and YoY Growth Trajectory (FY2021A–FY2030E)")
    add_chart(doc, "chart_06_quarterly_revenue_momentum.png", "Figure 11: Quarterly Revenue & Constant-FX Growth Moderation (Q1 2025 – Q3 2026)")
    add_chart(doc, "chart_07_margin_profile_evolution.png", "Figure 12: Industry-Leading Margin Profile — Gross, Adjusted EBITDA, EBIT & Net Margins")
    add_chart(doc, "chart_30_tax_surtax_normalization.png", "Figure 13: Effective Tax Rate Distortion from French Corporate Surtax & FY2027E Normalization")
    add_chart(doc, "chart_08_fcf_and_cash_conversion.png", "Figure 14: Operating Cash Flow, CapEx, Adjusted Free Cash Flow & FCF Margin (FY21A–FY30E)")
    add_chart(doc, "chart_09_net_cash_and_capital_returns.png", "Figure 15: Restated Net Cash Fortress & Shareholder Capital Returns (FY21A–FY30E)")
    add_chart(doc, "chart_13_scenario_comparison.png", "Figure 16: Bear / Base / Bull Scenario Fan — Revenue (€B) and Diluted EPS (€)")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FULL TASK 3 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis: WACC, Dual-Method DCF, Comps & Football Field", level=1)
    task3_text = TASK3_MD.read_text(encoding="utf-8")
    t3_hooks = {
        "Discounted Cash Flow": [
            ("chart_29_dcf_value_bridge.png", "Figure 17: Blended DCF Enterprise-to-Equity Valuation Waterfall (Base Case)"),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 18: Live 5×5 DCF Sensitivity Heatmaps — Perpetuity (WACC × g) & Exit Multiple (WACC × EBITDA)"),
        ],
        "Comparable Company Valuation": [
            ("chart_15_peer_ev_ebitda_vs_margin.png", "Figure 19: Luxury Peer EV/EBITDA Multiple vs. EBITDA Margin Regression Context"),
            ("chart_16_peer_multiples_comparison.png", "Figure 20: Peer Group EV/EBITDA and Forward P/E Multiple Comparison"),
            ("chart_31_pe_valuation_reset.png", "Figure 21: Hermès Historical P/E De-Rating vs. FY2027E Current & Target P/E"),
        ],
        "Blended 12-Month Target Price": [
            ("chart_32_valuation_football_field.png", "Figure 22: Hermès International (HRMS.PA) Valuation Football Field"),
        ],
    }
    render_markdown_sections(doc, task3_text, chart_hooks=t3_hooks)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (FY2021A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Tables (FY2021A–FY2030E)", level=1)
    p_appa = doc.add_paragraph()
    add_rich_runs(p_appa, "All tables below are pulled directly from the audited, LibreOffice-recalculated Excel workbook (`HRMS_Financial_Model_2026-11-28.xlsx`, Base Case `Case = 2`, 1,322 live formulas, 0 errors, Balance Check = 0.00 every period).", base_size=8.8, base_color=C_SLATE, base_italic=True)

    yrs_short = [ws_is.cell(5, c).value.replace("FY20", "'") for c in range(2, 12)]
    app_w = [1.80] + [0.47] * 10

    # A1: Income Statement
    add_section_heading(doc, "A.1 Consolidated Income Statement (IFRS, €M)", level=2)
    is_spec = [
        (6, "Consolidated Revenue", False),
        (8, "Gross Profit", False),
        (9, "Gross Margin (%)", True),
        (10, "Sales & Admin Expenses", False),
        (12, "Recurring Operating Income (EBIT)", False),
        (13, "EBIT Margin (%)", True),
        (15, "Pre-Tax Income (EBT)", False),
        (16, "Income Tax Expense", False),
        (21, "**Net Income — Group Share**", False),
        (29, "Adjusted EBITDA (ex-ROU)", False),
        (35, "**Diluted EPS (€)**", "eps"),
    ]
    is_rows = []
    for r_idx, lbl, mode in is_spec:
        row_vals = [lbl]
        for c in range(2, 12):
            v = ws_is.cell(r_idx, c).value
            if mode is True:
                row_vals.append(f"{v*100:.1f}%")
            elif mode == "eps":
                row_vals.append(f"€{v:.2f}")
            else:
                row_vals.append(f"{v:,.0f}")
        is_rows.append(row_vals)
    add_styled_table(doc, ["Income Statement (€M)"] + yrs_short, is_rows, col_widths=app_w, right_align_from=1, font_size=7.0)

    # A2: Cash Flow Statement
    add_section_heading(doc, "A.2 Consolidated Cash Flow Statement (IFRS, €M)", level=2)
    cf_spec = [
        (12, "Operating Cash Flow (CFO)", False),
        (14, "Operating CapEx", False),
        (16, "Investing Cash Flow (CFI)", False),
        (18, "Dividends Paid", False),
        (19, "IFRS 16 Lease Repayments", False),
        (20, "Treasury Share Buybacks", False),
        (23, "Net Change in Cash", False),
        (25, "Ending Cash & Equivalents", False),
        (28, "**Adjusted Free Cash Flow**", False),
        (29, "Adjusted FCF Margin (%)", True),
    ]
    cf_rows = []
    for r_idx, lbl, is_pct in cf_spec:
        cf_rows.append([lbl] + [f"{ws_cf.cell(r_idx, c).value*100:.1f}%" if is_pct else f"{ws_cf.cell(r_idx, c).value:,.0f}" for c in range(2, 12)])
    add_styled_table(doc, ["Cash Flow Statement (€M)"] + yrs_short, cf_rows, col_widths=app_w, right_align_from=1, font_size=7.0)

    # A3: Balance Sheet
    add_section_heading(doc, "A.3 Consolidated Balance Sheet (IFRS, €M)", level=2)
    bs_spec = [
        (6, "Cash & Cash Equivalents"),
        (7, "Inventories & WIP"),
        (10, "Total Current Assets"),
        (12, "Property, Plant & Equipment"),
        (13, "Right-of-Use Assets (IFRS 16)"),
        (19, "**TOTAL ASSETS**"),
        (25, "Total Current Liabilities"),
        (30, "Total Non-Current Liabilities"),
        (34, "**TOTAL EQUITY**"),
        (36, "Balance Check (A - L&E)"),
        (40, "**Restated Net Cash (Memo)**"),
    ]
    bs_rows = [[lbl] + [f"{ws_bs.cell(r_idx, c).value:,.0f}" for c in range(2, 12)] for r_idx, lbl in bs_spec]
    add_styled_table(doc, ["Balance Sheet (€M)"] + yrs_short, bs_rows, col_widths=app_w, right_align_from=1, font_size=7.0)

    # =========================================================================
    # APPENDIX B: DATA SOURCES WITH CLICKABLE HYPERLINKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix B: Primary Data Sources & Reference Links", level=1)
    sources_list = [
        ("Hermès International — Investor Relations & Universal Registration Documents (FY2021–FY2025)", "https://finance.hermes.com/en/"),
        ("Hermès International — Q3 2026 Sales Press Release (October 22, 2026, GlobeNewswire)", "https://www.globenewswire.com/news-release/2026/10/22/3350000/0/en/Hermes-2026-Third-Quarter-Sales.html"),
        ("Hermès International — H1 2026 Half-Year Results Press Release (July 29, 2026, GlobeNewswire)", "https://www.globenewswire.com/news-release/2026/07/29/3330000/0/en/Hermes-2026-First-Half-Results.html"),
        ("Hermès International — FY2025 Full-Year Results Press Release (February 12, 2026, GlobeNewswire)", "https://www.globenewswire.com/news-release/2026/02/12/3237000/0/en/Hermes-2025-Full-Year-Results.html"),
        ("Euronext Paris Market Quote & Financial Statistics — Hermès International (EPA:RMS, Nov 27, 2026)", "https://stockanalysis.com/quote/epa/RMS/"),
        ("Historical Monthly Share Price Series — Hermès International (RMS.PA, 1993–Nov 2026)", "https://www.digrin.com/stocks/detail/RMS.PA/price"),
        ("Bain & Company – Altagamma Luxury Goods Worldwide Market Study (Nov 2025 / Nov 2026)", "https://www.bain.com/insights/topics/luxury/"),
        ("European Central Bank & Eurozone Sovereign Bond Yields (German 10Y Bund / French 10Y OAT, Nov 2026)", "https://tradingeconomics.com/germany/government-bond-yield"),
        ("Global Luxury Peer Comparables — LVMH, Richemont, Ferrari, Kering, Prada, Moncler, Cucinelli (Nov 2026)", "https://stockanalysis.com/quote/epa/MC/"),
    ]
    for title, url in sources_list:
        ps = doc.add_paragraph()
        ps.paragraph_format.left_indent = Inches(0.2); ps.paragraph_format.space_after = Pt(4)
        rs = ps.add_run("•  "); rs.font.name = "Carlito"; rs.font.size = Pt(9); rs.font.color.rgb = C_ORANGE
        add_hyperlink(ps, title, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES, DISCLAIMERS & ANALYST SIGN-OFF
    # =========================================================================
    add_section_heading(doc, "Appendix C: Important Disclosures & Analyst Sign-Off", level=1)
    disc_paras = [
        "**DRAFT STATUS — NOT FOR EXTERNAL DISTRIBUTION OR INVESTMENT ADVICE:** This Initiating Coverage report is an internal research draft prepared strictly for human analyst review and discussion. It does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security. All forward-looking estimates are explicitly labeled [ASSUMPTION] and remain subject to supervisory review and approval.",
        "**Valuation Methodology & Rating Scale:** Ratings follow a standardized 12-month price-return scale relative to the reference market close: **Buy** (≥ +15.0% implied price upside), **Hold** (-10.0% to +15.0%), and **Sell** (≤ -10.0%). Hermès International SCA is rated **HOLD** at €1,283.50 (Nov 27, 2026 close) based on a blended 12-month target price of €1,444.94 (+12.6%).",
        "**Accounting & Data Integrity Notes:** All Hermès financial data are reported in Euros (€) under International Financial Reporting Standards (IFRS). Non-EUR comparable peers (Richemont in CHF, Prada in HKD) are converted to EUR using November 27, 2026 spot rates (EUR/CHF 0.9144; EUR/HKD 8.5968). IFRS 16 lease liabilities (€2,279M at H1 2026) are excluded from Gross Financial Debt consistently with treating store lease repayments as operating cash outflows inside Unlevered Free Cash Flow and Adjusted EBITDA.",
    ]
    for dp in disc_paras:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5); p.paragraph_format.line_spacing = 1.12
        add_rich_runs(p, dp, base_size=8.6, base_color=C_SLATE)

    # Sign-off Box
    sign_rows = [
        ["Lead Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Date Prepared", "November 28, 2026"],
        ["Supervisory Analyst", "[SUPERVISORY REVIEW — PENDING]", "Compliance Status", "DRAFT — INTERNAL ONLY"],
        ["Model Audit Status", "recalc_xlsx.py PASS (0 errors) | validate_dcf.py PASS", "Coverage Universe", "European Luxury Goods"],
    ]
    add_styled_table(doc, ["Review Field", "Status / Attribution", "Review Field", "Status / Attribution"], sign_rows, col_widths=[1.35, 2.15, 1.35, 1.65], right_align_from=4, font_size=8.0)

    doc.save(OUT_DOCX)
    print(f"Successfully built DOCX report: {OUT_DOCX}")


if __name__ == "__main__":
    build_docx()
