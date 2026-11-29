#!/usr/bin/env python3
"""
Task 5 — Programmatic Institutional Initiation Report Assembler (.docx)
Intuit Inc. (NASDAQ: INTU) as of November 28, 2026.

Reads:
  - Task 1 prose: INTU_Research_Document_2026-11-28.md
  - Task 2 & 3 recalculated workbook: INTU_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Task 3 valuation prose: INTU_Valuation_Analysis_2026-11-28.md
  - Task 4 300 DPI PNG charts: reports/charts/*.png

Outputs:
  - research/companies/INTU/reports/INTU_Initiation_Report_2026-11-28.docx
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/INTU")
MODEL_PATH = BASE_DIR / "models" / "INTU_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE_DIR / "reports" / "INTU_Research_Document_2026-11-28.md"
TASK3_PATH = BASE_DIR / "reports" / "INTU_Valuation_Analysis_2026-11-28.md"
CHART_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "INTU_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
BANNER_RED_HEX = "8B0000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x1B, 0x6B, 0x3A)
RGB_RED = RGBColor(0x8B, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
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


def set_box_borders(table, color=NAVY_HEX):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9E1F2"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text, base_size=9.5, base_color=RGB_DARK):
    """Convert inline **bold** and *italic* and `code` cleanly without leaving any markdown tokens."""
    # Remove backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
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
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.bold = True
        r.font.color.rgb = RGB_NAVY
    else:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.bold = True
        r.font.color.rgb = RGB_NAVY
    return p


def add_body_p(doc, text, space_after=5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers, rows, col_aligns=None, highlight_rows=None, font_size=8.2, title=None, source=None):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(7)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.bold = True
        rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        al = col_aligns[j] if col_aligns else (WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT)
        p.alignment = al
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE

    hl_set = set(highlight_rows or [])
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in hl_set
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            al = col_aligns[j] if col_aligns else (WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT)
            p.alignment = al
            sval = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(sval)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            if is_hl or (j == 0 and str(val).startswith("**")):
                r.bold = True
            r.font.color.rgb = RGB_DARK

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.italic = True
        rs.font.color.rgb = RGB_GRAY
    return tbl


def add_chart(doc, img_name, fig_num, caption_title, source, width_inches=5.9):
    img_path = CHART_DIR / img_name
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(7)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(f"Figure {fig_num} - {caption_title}")
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = RGB_NAVY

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
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = RGB_GRAY


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_p(v):
    return "—" if v is None else f"{float(v)*100:.1f}%"


def fmt_px(v):
    return "—" if v is None else f"${float(v):,.2f}"


def fmt_x(v):
    return "—" if v is None else f"{float(v):.1f}x"


def parse_md_sections(md_text):
    """Split markdown into dict of {section_heading: body_lines}."""
    sections = {}
    curr = "_PREAMBLE"
    sections[curr] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_lines(doc, lines):
    """Render markdown paragraphs, subheadings (###), bullet lists, and tables cleanly into DOCX."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hl = [idx for idx, r in enumerate(trows) if any("Total" in c or "Blended" in c or "Median" in c or "Intuit" in c for c in r[:1])]
            add_styled_table(doc, hdrs, trows, highlight_rows=hl, font_size=8.0)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            cleaned = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(3.5)
            p.paragraph_format.line_spacing = 1.10
            br = p.add_run("▪ ")
            br.font.name = "Calibri"
            br.font.size = Pt(8.5)
            br.font.color.rgb = RGB_NAVY
            add_formatted_runs(p, cleaned, base_size=9.2)
            i += 1
            continue
        # Italic source caption line
        if ln.startswith("*Source:") and ln.endswith("*"):
            ps = doc.add_paragraph()
            ps.paragraph_format.space_before = Pt(0)
            ps.paragraph_format.space_after = Pt(5)
            rs = ps.add_run(ln.strip("*"))
            rs.font.name = "Calibri"
            rs.font.size = Pt(8.0)
            rs.italic = True
            rs.font.color.rgb = RGB_GRAY
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, ln, space_after=4.5, size=9.4)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    t1_secs = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = Document()
    # Configure Page Margins (0.75" L/R -> 7.0" usable width, so 6.0" charts fit with ample breathing room!)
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
        hr = hp.add_run("INTUIT INC. (NASDAQ: INTU)  |  INITIATING COVERAGE (DRAFT)  |  NOVEMBER 28, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = RGB_GRAY

        # Running Footer with Draft Banner + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = RGB_RED
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"
        fr_pg.font.size = Pt(8.0)
        add_field(fr_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr_num = fp.add_run()
        fr_num.font.name = "Calibri"
        fr_num.font.size = Pt(8.0)
        add_field(fr_num, "NUMPAGES")

    # Set Normal style to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(b_tbl)
    c_draft = b_tbl.cell(0, 0)
    set_cell_shading(c_draft, BANNER_RED_HEX)
    set_cell_margins(c_draft, top=35, bottom=35, left=80, right=80)
    p0 = c_draft.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.bold = True
    r0.font.color.rgb = RGB_WHITE

    c_main = b_tbl.cell(1, 0)
    set_cell_shading(c_main, NAVY_HEX)
    set_cell_margins(c_main, top=70, bottom=70, left=100, right=100)
    p1 = c_main.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   ")
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(13)
    r1a.bold = True
    r1a.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r1b = p1.add_run("INTUIT INC. (NASDAQ: INTU)   |   November 28, 2026")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(13)
    r1b.bold = True
    r1b.font.color.rgb = RGB_WHITE

    # Spacer
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(3)
    sp.paragraph_format.space_after = Pt(3)

    # Two-Column Top Tearsheet Grid: Left = Rating Box + Analyst Review Block; Right = Figure 1 Stock Chart
    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C16"].value)
    upside = float(ws_val["C17"].value)
    tot_ret = float(ws_val["C19"].value)
    rating = str(ws_val["C20"].value)
    mkt_cap_dil = float(ws_dcf["C12"].value) / 1000.0
    corp_ev = float(ws_dcf["C18"].value) / 1000.0

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    set_no_borders(top_tbl)
    top_tbl._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    top_tbl.columns[0].width = Inches(3.05)
    top_tbl.columns[1].width = Inches(3.95)
    top_tbl.cell(0, 0).width = Inches(3.05)
    top_tbl.cell(0, 1).width = Inches(3.95)

    # Left Cell: Rating & Market Box
    lc = top_tbl.cell(0, 0)
    set_cell_margins(lc, top=15, bottom=15, left=10, right=65)
    rbox = lc.add_table(rows=10, cols=2)
    rbox.autofit = False
    set_box_borders(rbox, NAVY_HEX)
    rbox._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    rbox_data = [
        ("Rating", f"{rating} (12M)"),
        ("Price (Nov 27, 2026)", f"${curr_px:.2f}"),
        ("12M Target Price", f"${tgt_px:.2f} ({upside*100:+.1f}%)"),
        ("12M Total Return", f"{tot_ret*100:+.1f}% (2.0% Yld)"),
        ("52-Week Range", "$250.56 – $671.73"),
        ("Diluted Market Cap", f"${mkt_cap_dil:.1f}B ($71.8B Basic)"),
        ("Corporate EV", f"${corp_ev:.1f}B (Ex-Cust.)"),
        ("Analyst Review", "[ANALYST — REVIEW]"),
        ("Review Date", "Nov 28, 2026"),
        ("Status", "DRAFT — INTERNAL"),
    ]
    for idx, (k, v) in enumerate(rbox_data):
        c_k, c_v = rbox.cell(idx, 0), rbox.cell(idx, 1)
        c_k.width = Inches(1.38)
        c_v.width = Inches(1.52)
        if idx == 0:
            set_cell_shading(c_k, TOTAL_HEX)
            set_cell_shading(c_v, TOTAL_HEX)
        elif idx >= 7:
            set_cell_shading(c_k, ZEBRA_HEX)
            set_cell_shading(c_v, ZEBRA_HEX)
        set_cell_margins(c_k, top=22, bottom=22, left=40, right=20)
        set_cell_margins(c_v, top=22, bottom=22, left=20, right=40)
        pk, pv = c_k.paragraphs[0], c_v.paragraphs[0]
        pk.paragraph_format.space_after = Pt(0)
        pv.paragraph_format.space_after = Pt(0)
        pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rk = pk.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.6)
        rk.bold = True
        rk.font.color.rgb = RGB_NAVY if idx < 7 else RGB_GRAY
        rv = pv.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.5 if idx < 7 else 7.0)
        rv.bold = idx in (0, 2, 3)
        rv.font.color.rgb = RGB_GREEN if idx in (0, 2, 3) else RGB_DARK

    # Right Cell: Figure 1 Stock Chart
    rc = top_tbl.cell(0, 1)
    set_cell_margins(rc, top=10, bottom=10, left=50, right=5)
    p_cap1 = rc.paragraphs[0]
    p_cap1.paragraph_format.space_after = Pt(2)
    r_cap1 = p_cap1.add_run("Figure 1 - Intuit (INTU) 24-Month Stock Price Performance vs. S&P 500 & IGV")
    r_cap1.font.name = "Calibri"
    r_cap1.font.size = Pt(7.9)
    r_cap1.bold = True
    r_cap1.font.color.rgb = RGB_NAVY
    p_img1 = rc.add_paragraph()
    p_img1.paragraph_format.space_after = Pt(1)
    p_img1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
    p_src1 = rc.add_paragraph()
    p_src1.paragraph_format.space_after = Pt(0)
    r_src1 = p_src1.add_run("Source: Yahoo Finance daily closing prices as of November 27, 2026.")
    r_src1.font.name = "Calibri"
    r_src1.font.size = Pt(7.0)
    r_src1.italic = True
    r_src1.font.color.rgb = RGB_GRAY

    # Headline Section Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(bar_tbl)
    bc = bar_tbl.cell(0, 0)
    set_cell_shading(bc, SUB_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=75, right=75)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — BUY | CORE GBS COMPOUNDING & MAILCHIMP EXIT MISPRICED AT 12x SBC-INCLUSIVE EARNINGS")
    br.font.name = "Calibri"
    br.font.size = Pt(9.0)
    br.bold = True
    br.font.color.rgb = RGB_NAVY

    # 4 Quantified Thesis Bullets (■)
    p1_bullets = [
        "**Initiate with BUY and $408 12M Target Price (+50.0% price upside; +52.1% total return).** Following a 56.2% YTD selloff driven by elevated 10Y Treasury yields (4.94%), sector-wide AI-disruption fears, and Q1 FY2027's Credit Karma guidance cut, INTU trades at 9.8x post-divestiture FY2027E GAAP EV/EBITDA and 12.3x FY2027E SBC-inclusive Non-GAAP P/E ($22.12 EPS [ASSUMPTION]). At $271.94, the market prices INTU below our Bear Case DCF ($284.90), creating an asymmetric entry into a 31%+ GAAP EBIT margin franchise.",
        "**Global Business Solutions (GBS) System-of-Record Moat Remains Intact.** Excluding Mailchimp, GBS grew +18.4% in FY2026 to $11,592M and +15.3% in Q1 FY2027 to $3,083M, powered by +20% Online Ecosystem growth (QBO Accounting +18.9%, Online Services +20.7%) and +39% mid-market growth as Intuit Enterprise Suite (IES) neared $150M ARR. Unlike per-seat SaaS peers vulnerable to AI headcount compression, QuickBooks monetizes per entity, ledger tier, payment volume, and payroll.",
        "**Mailchimp Divestiture ($3.68B) & SBC Governance Reform Unlock Capital Returns.** On Nov 19, 2026, Intuit agreed to sell stagnant Mailchimp (-1.2% YoY) to Bending Spoons for $3.68B ($3.31B cash + $368M stock), earmarking cash proceeds for FY2027 share repurchases (~$7.2B total FY27E buybacks [ASSUMPTION]). Simultaneously, Intuit adopted SBC-inclusive Non-GAAP reporting in FY2027, cut Q1 FY27 SBC by 8.8% YoY, and expanded Q1 FY27 GAAP operating margin by +619 bps YoY to 19.9%.",
        "**Key Risks Balanced Honestly.** Credit Karma's FY27 guidance cut (11%–13% down to 3%–7%) validates genuine AI-search top-of-funnel risk on consumer lead-gen, while TurboTax DIY federal units slipped -2% YoY in FY26 to 39.0M (though TurboTax Live surged +37% to 53% of revenue and IRS Direct File shut down in 2026). Even under Bear Case stagnation (+3.9% Core CAGR, 30% EBIT margin), our Perpetuity DCF ($285/sh) underpins downside support.",
    ]
    for btxt in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.04
        p.paragraph_format.left_indent = Inches(0.15)
        p.paragraph_format.first_line_indent = Inches(-0.15)
        sq = p.add_run("■ ")
        sq.font.name = "Calibri"
        sq.font.size = Pt(8.2)
        sq.font.color.rgb = RGB_NAVY
        add_formatted_runs(p, btxt, base_size=8.1)

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A–FY28E, live from Excel!)
    p1_cols = [2, 3, 4, 6, 7]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Key Financials ($M, except per share)", "FY2024A", "FY2025A", "FY2026A", "FY2027E*", "FY2028E*"]
    ev_curr = float(ws_dcf["C18"].value)
    p1_rows = [
        ["Total Net Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  Core Revenue Ex-Mailchimp ($M) / YoY %"] + [f"{fmt_m(ws_rev.cell(26, c).value)} ({'—' if c==2 else fmt_p(ws_rev.cell(27, c).value)})" for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(13, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M) / Margin"] + [f"{fmt_m(ws_is.cell(20, c).value)} ({fmt_p(ws_is.cell(21, c).value)})" for c in p1_cols],
        ["GAAP EBITDA (SBC-Inclusive, $M)"] + [fmt_m(ws_is.cell(38, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS (SBC-Incl., $)"] + [fmt_px(ws_is.cell(45, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(27, c).value) for c in p1_cols],
        ["Implied P/E (Non-GAAP SBC-Incl.)"] + [fmt_x(curr_px / float(ws_is.cell(45, c).value)) for c in p1_cols],
        ["Implied EV / GAAP EBITDA (Corp. EV)"] + [fmt_x(ev_curr / float(ws_is.cell(38, c).value)) for c in p1_cols],
    ]
    p1_t = add_styled_table(
        doc, p1_hdrs, p1_rows, highlight_rows=[0, 3, 5], font_size=7.4,
        source="Intuit FY2026 10-K, Nov 19, 2026 Recast 8-K, Q1 FY27 10-Q, & internal draft model (*Base Case [ASSUMPTION]; Mailchimp exits mid-FY27E; FY26 FCF incl. $1.28B OBBBA tax windfall)."
    )
    for row in p1_t.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(10)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    toc_outline = [
        ("Section 1", "Investment Thesis & Balanced Risk Assessment"),
        ("Section 2", "Company Overview (Company 101): Business, History, Management, Products, GTM & TAM"),
        ("Section 3", "Industry Overview & Competitive Landscape"),
        ("Section 4", "Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios"),
        ("Section 5", "Valuation Analysis: WACC, DCF, Sensitivities, Comparable Companies & Football Field"),
        ("Appendix A", "Extended Financial Statements & Q1 FY2027 Recast Bridge"),
        ("Appendix B", "Data Sources & References (Primary SEC Filings & Market Data)"),
        ("Appendix C", "Disclosures & Important Disclaimers (MANDATORY REVIEW NOTICE)"),
    ]
    add_styled_table(
        doc, ["Report Section", "Contents & Scope"], toc_outline,
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=9.0, title="Initiation Coverage Report Roadmap (Draft for Analyst Review)",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_section_heading(doc, "Investment Thesis: Four Quantified Pillars Driving Re-Rating Toward $408", level=2)

    thesis_paras = [
        "**Pillar 1 — Global Business Solutions (GBS) Is a Wide-Moat System of Record Mispriced as Vulnerable Seat-Based SaaS.** Intuit's core GBS segment (recast ex-Mailchimp) generated $11,592M in FY2026 (+18.4% YoY; 77.0% segment margin) and $3,083M in Q1 FY2027 (+15.3% YoY), led by +19.6% Online Ecosystem growth ($2,433M: QuickBooks Online Accounting +18.9% and Online Services +20.7%). Crucially, QuickBooks monetizes per business entity, subscription tier, payment volume, and payroll run—not merely per back-office employee seat—meaning agentic AI automation (Intuit Assist & seven domain agents in Intuit Enterprise Suite) expands ARPU (+15% Online Ecosystem ARPC growth in FY2026) rather than cannibalizing licenses. Mid-market revenue grew +39% YoY in FY2026 with Intuit Enterprise Suite nearing $150M ARR, opening a ~$90B mid-market ERP frontier against higher-cost Oracle NetSuite and Sage Intacct.",
        "**Pillar 2 — Decisive Mailchimp Divestiture ($3.68B) Removes Growth Drag and Funds Accretive Buybacks.** Intuit's November 19, 2026 agreement to sell Mailchimp to Bending Spoons for $3.68B ($3.31B cash + $368M equity, expected close early CY2027) draws a clean line under management's 2021 $12.0B M&A misstep. Removing Mailchimp (-1.2% YoY in FY2026, 47.5% segment margin vs. 77.0% GBS / 73.5% Consumer) immediately lifts consolidated structural revenue growth and margin mix. Deploying ~$3.20B of net cash proceeds into INTU share repurchases—on top of ~$4.0B in organic FY2027E buybacks [ASSUMPTION]—at ~12x forward SBC-inclusive earnings retires ~23M shares in FY2027E, compounding EPS power to $25.88 in FY2028E and $39.90 by FY2031E [ASSUMPTION].",
        "**Pillar 3 — Structural GAAP Margin Inflection & Best-in-Class SBC Governance.** Following Q4 FY2026's $293M organizational restructuring ('reset to reaccelerate'), Intuit delivered a breakout +619 bps YoY GAAP operating margin expansion in Q1 FY2027 (19.9% vs. 13.7%; GAAP EBIT +62.5% YoY to $868M) as R&D fell 6.5% YoY, G&A fell 9.5% YoY, and GAAP SBC declined 8.8% YoY ($495M vs. $543M). Equally significant, Intuit discontinued excluding SBC from Non-GAAP operating income and EPS starting in FY2027—setting a gold standard for software earnings quality while guiding FY2027 GAAP operating income up +26%–27% ($7.41B–$7.49B pre-divestiture).",
        "**Pillar 4 — TurboTax Live Mix Shift & 2026 Regulatory Victories Protect Cash-Cow Consumer Tax.** Despite DIY federal unit attrition (-2% YoY to 39.0M in FY2026), TurboTax Live grew +37% YoY to reach 53% of total TurboTax revenue ($5.30B), capturing share from higher-cost CPA firms and H&R Block in the ~$25B+ assisted tax category. Meanwhile, two long-standing regulatory overhangs cleared in 2026: the IRS permanently shut down IRS Direct File, and the U.S. Fifth Circuit vacated the FTC's administrative order in March 2026.",
    ]
    for tp in thesis_paras:
        add_body_p(doc, tp, space_after=5)

    add_section_heading(doc, "Balanced Risk Assessment (10 Key Risks Across 4 Categories)", level=2)
    render_md_lines(doc, t1_secs.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Prose Verbatim + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)
    render_md_lines(doc, t1_secs.get("1. COMPANY OVERVIEW", []))

    add_section_heading(doc, "2.1 Company History & Strategic Evolution", level=2)
    render_md_lines(doc, t1_secs.get("2. COMPANY HISTORY & STRATEGIC EVOLUTION", []))

    add_section_heading(doc, "2.2 Management Team & Corporate Governance", level=2)
    render_md_lines(doc, t1_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_section_heading(doc, "2.3 Products & Services", level=2)
    render_md_lines(doc, t1_secs.get("4. PRODUCTS & SERVICES", []))
    add_chart(doc, "chart_05_gbs_online_vs_desktop.png", 2, "Global Business Solutions Cloud Transformation: Online Ecosystem vs. Desktop (FY24A–FY31E)", "Intuit Nov 19, 2026 Recast 8-K, Q1 FY27 10-Q, and Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_06_consumer_segment_breakdown.png", 3, "Consumer Segment Franchise Mix: TurboTax, Credit Karma & ProTax (FY24A–FY31E)", "Intuit FY2026 Form 10-K, Q1 FY27 10-Q, and Base Case Model [ASSUMPTION].")

    add_section_heading(doc, "2.4 Customers & Go-to-Market Strategy", level=2)
    render_md_lines(doc, t1_secs.get("5. CUSTOMERS & GO-TO-MARKET", []))

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)
    add_section_heading(doc, "3.1 Industry Overview & Regulatory Inflection", level=2)
    render_md_lines(doc, t1_secs.get("6. INDUSTRY OVERVIEW", []))

    add_section_heading(doc, "3.2 Competitive Landscape & Moat Assessment", level=2)
    render_md_lines(doc, t1_secs.get("7. COMPETITIVE LANDSCAPE", []))

    add_section_heading(doc, "3.3 Market Opportunity (TAM & Realistic SAM)", level=2)
    render_md_lines(doc, t1_secs.get("8. MARKET OPPORTUNITY (TAM)", []))
    add_chart(doc, "chart_07_tam_penetration_breakdown.png", 4, "Intuit Addressable Market: Investor Day TAM ($328B) vs. Analyst SAM ($115B) & Penetration", "Intuit Investor Day (Sep 17, 2026), Constellation Research (Oct 2026), and internal SAM estimates [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_section_heading(doc, "4.1 Historical Performance & Revenue Model Projections (FY24A–FY31E)", level=2)
    add_body_p(doc, "Intuit compounded consolidated net revenue from $12,726M in FY2022 to $21,448M in FY2026 (+14.0% 4-year CAGR) and $21,917M LTM through Q1 FY2027. On our recast 3-segment basis reflecting the November 19, 2026 Mailchimp divestiture agreement (closing expected early CY2027), our Base Case projects **Core Intuit (ex-Mailchimp) revenue growing at an 8.2% 5-year CAGR** from $20,176M in FY2026A to **$29,936M in FY2031E** [ASSUMPTION]. In FY2027E, Mailchimp contributes $630M (~6 months pre-close) before dropping to $0 in FY2028E–FY2031E, yielding consolidated FY2027E revenue of $22,631M (consistent with management's $23.08B–$23.37B pre-divestiture guidance adjusted for H2 Mailchimp).")

    add_chart(doc, "chart_02_revenue_trajectory_growth.png", 5, "Consolidated vs. Core Ex-Mailchimp Revenue Trajectory & Growth (FY24A–FY31E)", "Intuit FY2026 10-K, Recast 8-K, and internal Base Case Model [ASSUMPTION].")

    # Table: Revenue Model Summary (Segment & Geography)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    ann_hdrs = ["Revenue Line Item ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_tbl_rows = [
        ["QBO Accounting"] + [fmt_m(ws_rev.cell(6, c).value) for c in ann_cols],
        ["Online Services (ex-Mailchimp)"] + [fmt_m(ws_rev.cell(8, c).value) for c in ann_cols],
        ["Total Online Ecosystem"] + [fmt_m(ws_rev.cell(10, c).value) for c in ann_cols],
        ["Total Desktop Ecosystem"] + [fmt_m(ws_rev.cell(14, c).value) for c in ann_cols],
        ["**Total Global Business Solutions**"] + [fmt_m(ws_rev.cell(15, c).value) for c in ann_cols],
        ["TurboTax (DIY & Live)"] + [fmt_m(ws_rev.cell(18, c).value) for c in ann_cols],
        ["Credit Karma"] + [fmt_m(ws_rev.cell(20, c).value) for c in ann_cols],
        ["ProTax"] + [fmt_m(ws_rev.cell(22, c).value) for c in ann_cols],
        ["**Total Consumer Segment**"] + [fmt_m(ws_rev.cell(23, c).value) for c in ann_cols],
        ["**Core Intuit (Ex-Mailchimp)**"] + [fmt_m(ws_rev.cell(26, c).value) for c in ann_cols],
        ["Mailchimp (Divested Early CY27)"] + [fmt_m(ws_rev.cell(28, c).value) for c in ann_cols],
        ["**Total Consolidated Revenue**"] + [fmt_m(ws_rev.cell(30, c).value) for c in ann_cols],
        ["  United States (~91%–92%)"] + [fmt_m(ws_rev.cell(41, c).value) for c in ann_cols],
        ["  International (~8%–9%)"] + [fmt_m(ws_rev.cell(42, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdrs, rev_tbl_rows, highlight_rows=[4, 8, 9, 11], font_size=7.4,
        title="Table 1 - Revenue Model by Segment, Product & Geography (FY24A–FY31E, Base Case)",
        source="Intuit Nov 19, 2026 Recast 8-K, FY2026 10-K Note 14, and INTU_Financial_Model_2026-11-28.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", 6, "Revenue Mix by Product/Segment Stacked Area (FY24A–FY31E)", "Intuit Recast 8-K (Nov 19, 2026) and Base Case Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 7, "Revenue by Geography: U.S. vs. International Stacked Bar (FY24A–FY31E)", "Intuit FY2026 10-K Note 14 (~8% International) and Base Case Revenue Model [ASSUMPTION].")

    add_section_heading(doc, "4.2 Profitability, Margin Leverage & Income Statement Projections", level=2)
    add_body_p(doc, "Following Q4 FY2026's $293M restructuring and Intuit's decision to embed SBC inside Non-GAAP reporting starting in FY2027, we model measured, high-quality operating leverage: GAAP Gross Margin expands from 80.2% (FY26A) to 81.7% (FY31E) via AI fulfillment automation and acquired-intangible amortization runoff post-Mailchimp, while Selling & Marketing declines from 25.8% to 23.1% and G&A from 7.6% to 6.6% [ASSUMPTION]. GAAP EBIT margin expands from 27.4% (FY26A) to 31.3% (FY27E) and **37.0% by FY2031E**—keeping SBC strictly as a real operating expense (trending from 9.6% of revenue in FY26A down to 7.0% by FY31E). Note that FY2027E GAAP Net Income includes an estimated $1,027M non-operating pre-tax book gain on Mailchimp closing (per Q1 FY27 10-Q Note 14), which is cleanly stripped out of Non-GAAP EPS ($22.12 in FY27E, growing to $39.90 in FY31E) and excluded from DCF UFCF.")

    is_tbl_rows = [
        ["**Total Net Revenue**"] + [fmt_m(ws_is.cell(6, c).value) for c in ann_cols],
        ["Total Cost of Revenue"] + [fmt_m(ws_is.cell(11, c).value) for c in ann_cols],
        ["**Gross Profit**"] + [fmt_m(ws_is.cell(12, c).value) for c in ann_cols],
        ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(13, c).value) for c in ann_cols],
        ["Selling & Marketing"] + [fmt_m(ws_is.cell(14, c).value) for c in ann_cols],
        ["Research & Development"] + [fmt_m(ws_is.cell(15, c).value) for c in ann_cols],
        ["General & Administrative"] + [fmt_m(ws_is.cell(16, c).value) for c in ann_cols],
        ["Other Acq. Intang. Amort. & Restr."] + [fmt_m((ws_is.cell(17, c).value or 0) + (ws_is.cell(18, c).value or 0)) for c in ann_cols],
        ["**GAAP Operating Income (EBIT)**"] + [fmt_m(ws_is.cell(20, c).value) for c in ann_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in ann_cols],
        ["**GAAP Net Income**"] + [fmt_m(ws_is.cell(28, c).value) for c in ann_cols],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{float(ws_is.cell(31, c).value):.1f}" for c in ann_cols],
        ["**GAAP Diluted EPS ($)**"] + [fmt_px(ws_is.cell(33, c).value) for c in ann_cols],
        ["Memo: GAAP EBITDA (SBC-Incl.)"] + [fmt_m(ws_is.cell(38, c).value) for c in ann_cols],
        ["Memo: SBC Expense (In GAAP OpEx)"] + [fmt_m(ws_is.cell(40, c).value) for c in ann_cols],
        ["Memo: Non-GAAP EBIT (SBC-Incl.)"] + [fmt_m(ws_is.cell(42, c).value) for c in ann_cols],
        ["**Memo: Non-GAAP EPS (SBC-Incl.)**"] + [fmt_px(ws_is.cell(45, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdrs, is_tbl_rows, highlight_rows=[0, 2, 8, 10, 12, 16], font_size=7.3,
        title="Table 2 - Consolidated Income Statement & Non-GAAP Reconciliation (FY24A–FY31E, Base Case)",
        source="Intuit FY2026 10-K, Q1 FY27 10-Q, and INTU_Financial_Model_2026-11-28.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_08_margin_progression.png", 8, "Profitability Expansion: Gross, GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA Margins (FY24A–FY31E)", "Intuit FY2026 10-K, Q1 FY27 Earnings Release, and Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_09_opex_leverage_profile.png", 9, "Operating Expense Leverage (% of Revenue) Post-Restructuring (FY24A–FY31E)", "Intuit FY2026 10-K and Base Case Income Statement [ASSUMPTION].")

    add_section_heading(doc, "4.3 Cash Flow Quality, OBBBA Normalization, Balance Sheet & Capital Allocation", level=2)
    add_body_p(doc, "A critical institutional distinction in analyzing Intuit's cash flows is normalizing FY2026A's extraordinary $8,838M CFO ($8,617M Levered FCF; 40.2% FCF margin), which benefited from a one-time **$1,279M deferred-tax cash benefit** following immediate domestic R&D expensing under the July 2025 One Big Beautiful Bill Act (OBBBA) (FY2026 10-K, Item 7). Setting projected deferred-tax windfalls to $0, Levered FCF normalizes to **$7,521M in FY2027E** (33.2% margin) before compounding to **$11,175M by FY2031E** (37.3% margin), with Economic FCF less SBC expanding from $5,620M (FY27E) to $9,080M (FY31E) [ASSUMPTION]. On the Balance Sheet, **$5,749M of Funds Receivable and Held for Customers** at October 31, 2026 is matched 1:1 by Customer Funds Payable and strictly excluded from Corporate Liquidity ($5,321M cash + ST investments vs. $6,922M carrying / $6,970M principal gross debt). Every Balance Sheet period balances to an exact **$0.00** difference.")

    cf_tbl_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in ann_cols],
        ["Depreciation & Intangible Amortization"] + [fmt_m((ws_cf.cell(7, c).value or 0)+(ws_cf.cell(8, c).value or 0)) for c in ann_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in ann_cols],
        ["Deferred Taxes, Non-Cash & ΔNWC"] + [fmt_m((ws_cf.cell(10, c).value or 0)+(ws_cf.cell(11, c).value or 0)+(ws_cf.cell(18, c).value or 0)) for c in ann_cols],
        ["**Cash Flow from Operations (CFO)**"] + [fmt_m(ws_cf.cell(19, c).value) for c in ann_cols],
        ["Capital Expenditures (PP&E & Soft.)"] + [fmt_m(ws_cf.cell(22, c).value) for c in ann_cols],
        ["Net Cash Mailchimp Divestiture Proceeds"] + [fmt_m(ws_cf.cell(24, c).value) for c in ann_cols],
        ["**Levered Free Cash Flow (CFO - CapEx)**"] + [fmt_m(ws_cf.cell(27, c).value) for c in ann_cols],
        ["  Economic FCF Less SBC"] + [fmt_m(ws_cf.cell(29, c).value) for c in ann_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(34, c).value) for c in ann_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(35, c).value) for c in ann_cols],
        ["**Ending Corporate Cash & Equivalents**"] + [fmt_m(ws_cf.cell(43, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdrs, cf_tbl_rows, highlight_rows=[4, 7, 11], font_size=7.4,
        title="Table 3 - Cash Flow Statement & Capital Allocation Summary (FY24A–FY31E, Base Case)",
        source="Intuit FY2026 10-K, Q1 FY27 10-Q, and INTU_Financial_Model_2026-11-28.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_10_sbc_discipline_and_fcf.png", 10, "Free Cash Flow Quality: Levered FCF, FCF ex-SBC & SBC Discipline (FY24A–FY31E)", "Intuit FY2026 10-K and Base Case Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_11_capital_allocation_returns.png", 11, "Shareholder Capital Return & Diluted Share Count Reduction (FY24A–FY31E)", "Intuit FY2026 10-K, Mailchimp Sale 8-K, and Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_12_balance_sheet_debt_maturity.png", 12, "Senior Notes Maturity Wall ($6,970M) & Pro-Forma Corporate Liquidity (Excl. Customer Funds)", "Intuit Q1 FY2027 Form 10-Q Note 6 (Oct 31, 2026) & Mailchimp Sale 8-K.")

    add_section_heading(doc, "4.4 Scenario Analysis (Bear / Base / Bull — Single Workbook Case Selector)", level=2)
    add_body_p(doc, "Our workbook's `Scenarios` tab controls all operating and terminal assumptions through a single `Case` switch (`1 = Bear`, `2 = Base`, `3 = Bull`). In the **Bear Case (25% probability)**, AI-discovery headwinds push Credit Karma growth flat-to-negative (`-1%` to `+1.5%`), DIY tax attrition holds TurboTax to `+1%`, QBO slows into high-single digits, and GAAP EBIT margins stall near `30.3%`—yet Perpetuity DCF still lands at **$284.90/share** (Blended `$298`), highlighting downside support near current levels. In the **Bull Case (20% probability)**, IES mid-market ERP wins accelerate QBO/Online Services (`+13%–21%`), rate relief revives Credit Karma (`+7%–12%`), and GAAP EBIT margin reaches `42.5%`, lifting Perpetuity DCF to **$578.73/share** (Blended `$523`).")

    scen_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "+3.9%", "$24,484", "$7,427 (30.3%)", "$26.58", "$5,949", "$284.90", "$297.88"],
        ["**Base Case (Case = 2)**", "**55%**", "**+8.2%**", "**$29,936**", "**$11,067 (37.0%)**", "**$39.90**", "**$8,850**", "**$428.41**", "**$408.48**"],
        ["Bull Case (Case = 3)", "20%", "+10.9%", "$33,898", "$14,404 (42.5%)", "$52.00", "$11,517", "$578.73", "$523.37"],
        ["**Probability-Weighted EV**", "**100%**", "—", "—", "—", "—", "—", "**$422.60**", "**$403.81**"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "Core 5Y CAGR", "FY31E Rev", "FY31E EBIT (%)", "FY31E NG EPS", "FY31E UFCF", "Perp. DCF", "Blended Tgt"],
        scen_tbl_rows, highlight_rows=[1, 3], font_size=7.4,
        title="Table 4 - Bear / Base / Bull Scenario Output & Probability-Weighted Cross-Check [ASSUMPTION]",
        source="INTU_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs, recalculated via LibreOffice)."
    )
    add_chart(doc, "chart_13_scenario_comparison_rev_ebit.png", 13, "Bear / Base / Bull Scenario Scale & Implied Share Price Comparison", "INTU_Financial_Model_2026-11-28.xlsx Scenarios tab [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (WACC, DCF, Sensitivities, Comps, Football Field)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "5.1 WACC Build & Intrinsic DCF Valuation", level=2)
    add_body_p(doc, "We compute a gross-capitalization (`E + D + P`) WACC of **9.46%**, combining a 9.94% CAPM Cost of Equity (`4.94%` spot 10-Year U.S. Treasury yield + `1.00` 60-month OLS beta × `5.00%` ERP) weighted at 91.56% with a 4.27% after-tax Cost of Debt (`5.62%` June 2026 10-year Senior Notes effective yield × `(1 - 24.0% tax rate)`) weighted at 8.44%. Explicit FY2027E–FY2031E UFCFs (strictly retaining SBC as a real operating expense) are discounted mid-year (`0.5..4.5`), Perpetuity Terminal Value (`g = 2.50%`) is discounted consistently at mid-year `4.5`, and Exit Multiple Terminal Value (`13.0x FY31E GAAP EBITDA`) is discounted strictly end-of-year (`5.0`).")

    wacc_rows = [
        ["Risk-Free Rate (Rf — 10Y Treasury ^TNX, Nov 27, 2026)", "4.94%", "Cost of Equity (Ke = Rf + Beta × ERP)", f"{float(ws_wacc['C9'].value)*100:.2f}%"],
        ["Equity Beta (60M OLS vs. S&P 500)", "1.00", "Pre-Tax / After-Tax Cost of Debt (t=24%)", f"5.62% / {float(ws_wacc['C14'].value)*100:.2f}%"],
        ["Equity Risk Premium (ERP [ASSUMPTION])", "5.00%", "Gross Cap Weights (E / D / P)", f"{float(ws_wacc['C22'].value)*100:.2f}% / {float(ws_wacc['C23'].value)*100:.2f}% / 0.00%"],
        ["**Diluted Market Cap (E) / Gross Debt (D)**", "**$75,097M / $6,922M**", "**Weighted Average Cost of Capital (WACC)**", f"**{float(ws_wacc['C30'].value)*100:.2f}%**"],
    ]
    add_styled_table(
        doc, ["Input Parameter", "Value", "Derived Component", "Output"], wacc_rows,
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT],
        highlight_rows=[3], font_size=8.0,
        title="Table 5 - Gross-Capitalization WACC Build (WACC Tab)",
        source="Yahoo Finance (^TNX Nov 27, 2026), Intuit FY2026 10-K Note 7, Q1 FY27 10-Q Note B, & WACC tab."
    )

    # DCF UFCF & Bridge Table
    dcf_bridge_rows = [
        ["Sum of PV of Explicit UFCFs (FY27E–FY31E, Mid-Year)", fmt_m(ws_dcf["B46"].value), fmt_m(ws_dcf["C46"].value)],
        ["Undiscounted Terminal Value (g=2.50% vs. 13.0x EBITDA)", fmt_m(ws_dcf["B47"].value), fmt_m(ws_dcf["C47"].value)],
        ["PV of Terminal Value (Mid-Yr 4.5 vs. Strict EOY 5.0)", fmt_m(ws_dcf["B49"].value), fmt_m(ws_dcf["C49"].value)],
        ["**Implied Enterprise Value (EV)**", fmt_m(ws_dcf["B50"].value), fmt_m(ws_dcf["C50"].value)],
        ["  Terminal Value % of EV (Diagnostic — Disclosed, Not Tuned)", fmt_p(ws_dcf["B51"].value), fmt_p(ws_dcf["C51"].value)],
        ["Less: Total Gross Debt (Excl. Operating Leases)", fmt_m(ws_dcf["B52"].value), fmt_m(ws_dcf["C52"].value)],
        ["Plus: Corporate Cash & ST Investments (Excl. $5,749M Cust. Funds)", fmt_m(ws_dcf["B55"].value), fmt_m(ws_dcf["C55"].value)],
        ["Plus: LT Strategic Investments ($371M) + Net Mailchimp Proceeds ($3,568M)", fmt_m(ws_dcf["B56"].value), fmt_m(ws_dcf["C56"].value)],
        ["**Implied Equity Value ($M)**", fmt_m(ws_dcf["B57"].value), fmt_m(ws_dcf["C57"].value)],
        ["Divided by: Fully Diluted Shares (264.02M Basic + 12.14M RSUs + 0 Opts)", f"{float(ws_dcf['B58'].value):.2f}M", f"{float(ws_dcf['C58'].value):.2f}M"],
        ["**Implied Intrinsic Share Price ($ / Share)**", fmt_px(ws_dcf["B59"].value), fmt_px(ws_dcf["C59"].value)],
        ["**Implied Upside vs. $271.94 Close**", f"+{float(ws_dcf['B60'].value)*100:.1f}%", f"+{float(ws_dcf['C60'].value)*100:.1f}%"],
    ]
    add_styled_table(
        doc, ["DCF Valuation Bridge ($M, except per share)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)"],
        dcf_bridge_rows, highlight_rows=[3, 8, 10, 11], font_size=8.0,
        title="Table 6 - Base Case DCF Enterprise-to-Equity Valuation Bridge (DCF Tab)",
        source="INTU_Financial_Model_2026-11-28.xlsx (DCF tab); TV % of EV = 74.8% (implied exit 11.2x FY31E GAAP EBITDA)."
    )

    add_chart(doc, "chart_16_dcf_ufcf_pv_bridge.png", 14, "Base Case DCF Enterprise-to-Equity Value Bridge ($B)", "INTU_Financial_Model_2026-11-28.xlsx (DCF tab) [ASSUMPTION].")

    # 5x5 Sensitivity Matrix Table + Heatmap
    sens_hdrs = ["WACC \\ Terminal g"] + [f"{float(ws_dcf.cell(66, c).value)*100:.2f}%" for c in range(2, 7)]
    sens_rows = []
    for r in range(67, 72):
        sens_rows.append([f"{float(ws_dcf.cell(r, 1).value)*100:.2f}%"] + [fmt_px(ws_dcf.cell(r, c).value) for c in range(2, 7)])
    add_styled_table(
        doc, sens_hdrs, sens_rows, highlight_rows=[2], font_size=8.2,
        title="Table 7 - Live 5×5 DCF Sensitivity Matrix: Implied Share Price (WACC vs. Terminal Growth Rate)",
        source="INTU_Financial_Model_2026-11-28.xlsx (DCF live SUMPRODUCT sensitivity grid; center cell = $428.41)."
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 15, "DCF 2-Way Sensitivity Heatmap: WACC vs. Terminal Growth Rate (Base = $428.41)", "INTU_Financial_Model_2026-11-28.xlsx (DCF tab, float-annotated heatmap).")

    add_section_heading(doc, "5.2 Comparable Companies Analysis (8 Public Peers)", level=2)
    add_body_p(doc, "Intuit's valuation dislocation stands out starkly across our 8-company peer set spanning payroll/SMB services (`ADP`, `PAYX`), consumer tax (`HRB`), mid-market ERP (`ORCL`), and large-cap/SMB SaaS (`ADBE`, `WDAY`, `HUBS`, `BILL`). Trading at **9.8x post-divestiture FY2027E GAAP EV/EBITDA** (9.3x pre-divestiture) and **12.3x FY2027E SBC-inclusive Non-GAAP P/E**, Intuit sits at a 41% discount to the 16.5x peer median EV/EBITDA despite boasting a 32.2% LTM EBITDA margin (470 bps above the 27.5% peer median) and industry-leading core SMB durability. Applying a conservative **13.5x NTM EV/EBITDA** (`11.5x–15.5x`) yields **$390.96/share**, while **15.0x SBC-inclusive Forward P/E** (`12.5x–18.0x`) yields **$331.78/share** [ASSUMPTION].")

    comp_hdrs = ["Company", "Ticker", "Mkt Cap", "EV ($M)", "NTM Rev", "NTM Gr.", "EBITDA Mgn", "NTM EV/Rev", "NTM EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 14)) + [14, 15, 16, 17, 18, 20]:
        nm = str(ws_comp.cell(r, 1).value)
        tk = str(ws_comp.cell(r, 2).value or "")
        mc = fmt_m(ws_comp.cell(r, 4).value) if ws_comp.cell(r, 4).value else "—"
        evv = fmt_m(ws_comp.cell(r, 7).value) if ws_comp.cell(r, 7).value else "—"
        nrev = fmt_m(ws_comp.cell(r, 9).value) if ws_comp.cell(r, 9).value else "—"
        ngr = fmt_p(ws_comp.cell(r, 10).value) if ws_comp.cell(r, 10).value is not None else "—"
        emg = fmt_p(ws_comp.cell(r, 13).value) if ws_comp.cell(r, 13).value is not None else "—"
        evr = fmt_x(ws_comp.cell(r, 15).value) if ws_comp.cell(r, 15).value is not None else "—"
        eveb = fmt_x(ws_comp.cell(r, 16).value) if ws_comp.cell(r, 16).value is not None else "—"
        fpe = fmt_x(ws_comp.cell(r, 17).value) if ws_comp.cell(r, 17).value is not None else "—"
        comp_rows.append([nm, tk, mc, evv, nrev, ngr, emg, evr, eveb, fpe])
    add_styled_table(
        doc, comp_hdrs, comp_rows, highlight_rows=[10, 13], font_size=7.2,
        title="Table 8 - Public Comparable Companies Valuation & Statistical Summary (As of Nov 27, 2026)",
        source="Yahoo Finance market data (Nov 27, 2026) and INTU_Financial_Model_2026-11-28.xlsx (Comparable Companies tab)."
    )

    add_chart(doc, "chart_14_peer_comps_ev_ebitda_vs_growth.png", 16, "Peer Valuation vs. Profitability: NTM EV/EBITDA vs. EBITDA Margin", "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab.")
    add_chart(doc, "chart_15_peer_comps_forward_pe_margins.png", 17, "Forward P/E Comparison: INTU (SBC-Inclusive) vs. Public Peers", "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab.")

    add_section_heading(doc, "5.3 Blended Valuation Reconciliation, Football Field & Catalysts", level=2)
    val_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Upside (Mid)"]
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_px(ws_val.cell(r, 2).value),
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value),
            fmt_px(ws_val.cell(r, 6).value),
            fmt_p(ws_val.cell(r, 7).value) if r != 11 else "—",
        ])
    add_styled_table(
        doc, val_hdrs, val_rows, highlight_rows=[6], font_size=7.8,
        title="Table 9 - Blended 12-Month Target Price Reconciliation (60% DCF / 40% Comps; Precedent M&A 0% Weight)",
        source="INTU_Financial_Model_2026-11-28.xlsx (Valuation Summary tab); Blended $408.48 rounded to $408.00 -> BUY."
    )
    add_chart(doc, "chart_32_valuation_football_field.png", 18, "Intuit Inc. (INTU) Valuation Football Field Summary ($ / Share)", "INTU_Financial_Model_2026-11-28.xlsx (Valuation Summary tab) & Yahoo Finance 52W range.")

    add_body_p(doc, "**Upcoming 12-Month Catalysts:** (1) Early CY2027 Mailchimp divestiture closing ($3.68B) and immediate deployment of $3.31B cash into share buybacks alongside clean ex-Mailchimp FY2027 guidance; (2) Q2 FY2027 earnings on February 25, 2027 verifying Credit Karma floor and sustained >15% GBS growth; (3) Q3 FY2027 peak tax-season print (May 2027) demonstrating TurboTax Live share capture post-IRS Direct File shutdown; and (4) FY2027 full-year print and clean FY2028 double-digit growth guidance (August 2027).")

    # =========================================================================
    # APPENDIX A: EXTENDED BALANCE SHEET & Q1 FY2027 BRIDGE
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: BALANCE SHEET HIGHLIGHTS & Q1 FY2027 RECAST SUMMARY", level=1)

    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_hdrs = ["Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q1 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Corporate Cash & Equiv."] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Short-Term Corp. Inv."] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Notes Rec. (QB Capital)"] + [fmt_m(ws_bs.cell(9, c).value) for c in bs_cols],
        ["Funds Held for Customers"] + [fmt_m(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Goodwill & Acq. Intang."] + [fmt_m((ws_bs.cell(18, c).value or 0)+(ws_bs.cell(19, c).value or 0)) for c in bs_cols],
        ["**Total Assets**"] + [fmt_m(ws_bs.cell(22, c).value) for c in bs_cols],
        ["Total Gross Debt (ST+LT)"] + [fmt_m((ws_bs.cell(25, c).value or 0)+(ws_bs.cell(34, c).value or 0)) for c in bs_cols],
        ["Funds Payable to Cust."] + [fmt_m(ws_bs.cell(31, c).value) for c in bs_cols],
        ["**Total Liabilities**"] + [fmt_m(ws_bs.cell(39, c).value) for c in bs_cols],
        ["**Total Stockholders' Equity**"] + [fmt_m(ws_bs.cell(45, c).value) for c in bs_cols],
        ["**Balance Check (A - L - E)**"] + [f"${float(ws_bs.cell(47, c).value or 0):.2f}" for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, highlight_rows=[5, 8, 9, 10], font_size=7.0,
        title="Table A1 - Consolidated Balance Sheet Summary (FY24A–FY31E; Zero-Error Balance Check)",
        source="Intuit FY2026 10-K, Q1 FY2027 10-Q (Oct 31, 2026), and INTU_Financial_Model_2026-11-28.xlsx."
    )

    q1_rows = [
        ["Global Business Solutions (ex-Mailchimp)", "$2,674", "$3,083", "+15.3%", "$2,105", "$2,353", "76.3%"],
        ["Consumer (TurboTax + Credit Karma + ProTax)", "$894", "$958", "+7.2%", "$584", "$628", "65.6%"],
        ["Mailchimp (Pending Sale to Bending Spoons)", "$317", "$313", "-1.3%", "$139", "$202", "64.5%"],
        ["**Total Consolidated / GAAP Operating Income**", "**$3,885**", "**$4,354**", "**+12.1%**", "**$534**", "**$868**", "**19.9% (+619 bps)**"],
    ]
    add_styled_table(
        doc, ["Segment ($M)", "Q1 FY26A Rev", "Q1 FY27A Rev", "YoY %", "Q1 FY26A OpInc", "Q1 FY27A OpInc", "Q1 FY27A Margin"],
        q1_rows, highlight_rows=[3], font_size=7.8,
        title="Table A2 - Q1 FY2027 (Ended October 31, 2026) Recast Segment Performance",
        source="Intuit Q1 FY2027 Form 10-Q (filed November 19, 2026). Consolidated OpInc includes unallocated corporate items & SBC ($495M vs. $543M prior year)."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks!)
    # =========================================================================
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("Intuit Inc. 2027 Definitive Proxy Statement (Form DEF 14A)", "Filed November 25, 2026", "https://www.sec.gov/Archives/edgar/data/896878/000089687826000053/intu-20261125.htm"),
        ("Intuit Inc. Q1 FY2027 Form 10-Q (Period Ended October 31, 2026)", "Filed November 19, 2026", "https://www.sec.gov/Archives/edgar/data/896878/000089687826000045/intu-20261031.htm"),
        ("Intuit Inc. Form 8-K — Mailchimp Equity & Asset Purchase Agreement (Bending Spoons, $3.68B)", "Filed November 19, 2026", "https://www.sec.gov/Archives/edgar/data/896878/000119312526468834/d182669d8k.htm"),
        ("Intuit Inc. Form 8-K — Recast FY2024–FY2026 Segment Financials (3-Segment Structure)", "Filed November 19, 2026", "https://www.sec.gov/Archives/edgar/data/896878/000089687826000047/intu-20261119_d2.htm"),
        ("Intuit Inc. Form 8-K Ex. 99.1 — Q1 FY2027 Earnings Release & Revised FY2027 Guidance", "Filed November 19, 2026", "https://www.sec.gov/Archives/edgar/data/896878/000089687826000043/fy27q1earningspressrelease.htm"),
        ("Intuit Inc. FY2026 Annual Report (Form 10-K, Year Ended July 31, 2026)", "Filed September 9, 2026", "https://www.sec.gov/Archives/edgar/data/896878/000089687826000037/intu-20260731.htm"),
        ("Intuit Inc. FY2027 Investor Day Press Release & TAM Presentation", "September 17, 2026", "https://investors.intuit.com/news-events/press-releases/detail/1323/intuit-hosts-investor-day-reaffirms-first-quarter-and-fiscal-2027-guidance"),
        ("Intuit Q1 FY2027 Earnings Conference Call Transcript (The Motley Fool)", "November 20, 2026", "https://www.fool.com/earnings/call-transcripts/2026/11/20/intuit-intu-q1-2027-earnings-call-transcript/"),
        ("Constellation Research — Intuit Expands Industry Roster for Intuit Enterprise Suite", "October 26, 2026", "https://www.constellationr.com/insights/news/intuit-expands-industry-roster-intuit-enterprise-suite-steps-midmarket-game"),
        ("Forbes — Intuit Wins Big In FTC Fight Over TurboTax Ads (Fifth Circuit Ruling & IRS Direct File)", "March 27, 2026", "https://www.forbes.com/sites/kellyphillipserb/2026/03/27/intuit-wins-big-in-ftc-fight-over-turbotax-free-ads/"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0000896878)", "Retrieved November 28, 2026", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000896878.json"),
    ]
    for title_s, dt_s, url_s in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(8.8)
        add_hyperlink(p, title_s, url_s)
        r_d = p.add_run(f" ({dt_s})")
        r_d.font.name = "Calibri"
        r_d.font.size = Pt(8.5)
        r_d.font.color.rgb = RGB_GRAY

    add_body_p(doc, "• Market prices, 10-Year Treasury yield (^TNX), S&P 500 (^GSPC), IGV ETF, and peer consensus multiples sourced from Yahoo Finance as of market close November 27, 2026.", space_after=6, size=8.5)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_paras = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research initiation draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions prior to full human supervisory verification.",
        "**Not Investment Advice:** This draft report is prepared solely for internal informational and analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or investment strategy. Past performance is not indicative of future results.",
        "**Data, Assumption & GAAP Reconciliation Notice:** All historical financial figures are sourced from primary SEC EDGAR filings cited in Appendix B (including Intuit's FY2026 Form 10-K, Q1 FY2027 Form 10-Q, November 19, 2026 Form 8-K filings, and November 25, 2026 Form DEF 14A). All forward projections, scenario parameters, SAM estimates, and target multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human analyst review and modification. Any metric not disclosed in primary filings is explicitly marked [UNSOURCED]. Stock-Based Compensation (SBC) is strictly treated as a real economic operating expense in GAAP EBIT, GAAP EBITDA, DCF Unlevered Free Cash Flow, and Intuit's recast FY2027 Non-GAAP metrics. Pass-through Funds Held for Customers ($5,749M at October 31, 2026) are strictly excluded from Corporate Cash in the Enterprise Value bridge.",
        "**Model QA Verification:** The companion workbook (INTU_Financial_Model_2026-11-28.xlsx, 9 tabs, 1,373 live formulas) passed LibreOffice formula recalculation (scripts/recalc_xlsx.py: status 'success', 0 formula errors, 0 uncached formulas) and automated DCF structural validation (validate_dcf.py: status 'PASS', 0 errors, 1 diagnostic warning disclosing 74.8% terminal value proportion of EV without parameter tuning).",
    ]
    for dp in disc_paras:
        add_body_p(doc, dp, space_after=4.5, size=8.6)

    # Analyst Sign-Off Block
    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING REVIEW"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Date: November 28, 2026"],
    ]
    add_styled_table(
        doc, ["Review Role", "Sign-Off Placeholder", "Review Status / Date"], sign_rows,
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT],
        font_size=8.5, title="Internal Draft Sign-Off Block",
    )

    doc.save(OUT_DOCX)
    print(f"Saved DOCX initiation report to {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
