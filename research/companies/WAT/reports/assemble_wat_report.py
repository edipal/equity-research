#!/usr/bin/env python3
"""
Waters Corporation (NYSE: WAT) — Task 5 Institutional Initiating Coverage Report Assembler
Produces: research/companies/WAT/reports/WAT_Initiation_Report_2026-11-30.docx

Reads audited cached values directly from WAT_Financial_Model_2026-11-30.xlsx (data_only=True),
cleanly converts Task 1 & Task 3 prose into native Word styles (ZERO raw markdown tokens),
embeds all 22 300-DPI PNG charts (width <= 6.0"), builds clickable hyperlinks in Appendix B,
and includes mandatory Appendix C Disclosures & Important Disclaimers.
"""

from pathlib import Path
import json
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("research/companies/WAT")
MODEL_PATH = ROOT / "models/WAT_Financial_Model_2026-11-30.xlsx"
RES_MD = ROOT / "reports/WAT_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports/WAT_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/WAT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
HDR_HEX = "D9E1F2"
ALT_HEX = "F4F7FA"
TOT_HEX = "BDD7EE"
WARN_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
BLUE_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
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


def add_field(run, instr: str):
    fld_b = OxmlElement("w:fldChar")
    fld_b.set(qn("w:fldCharType"), "begin")
    t = OxmlElement("w:instrText")
    t.set(qn("xml:space"), "preserve")
    t.text = f" {instr} "
    fld_s = OxmlElement("w:fldChar")
    fld_s.set(qn("w:fldCharType"), "separate")
    fld_e = OxmlElement("w:fldChar")
    fld_e.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_b, t, fld_s, fld_e])


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def clean_md(text: str) -> str:
    """Strip escaped dollar signs, markdown backticks, and inline links cleanly."""
    s = text.replace(r"\$", "$").replace("$R_f$", "Rf").replace(r"$\beta$", "Beta").replace("$\beta$", "Beta").replace("\\beta", "Beta").replace("$ERP$", "ERP").replace("$SRP$", "SRP").replace("$K_e$", "Ke").replace("$K_d$", "Kd").replace("$K_d(1-t)$", "Kd(1-t)").replace("$t$", "t").replace("$E$", "E").replace("$D$", "D").replace("$P$", "P").replace("$g$", "g")
    s = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", s)
    s = s.replace("`", "").replace("$\\beta$", "Beta").replace("\\beta", "Beta")
    return s.strip()


def add_rich_paragraph(doc, text: str, space_after: float = 5.0, font_size: float = 9.5, left_indent: float = 0.0, bold_prefix: str = ""):
    """Parse **bold** and *italic* cleanly into native Word runs with ZERO raw markdown tokens."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.bold = True
        rp.font.name = "Calibri"
        rp.font.size = Pt(font_size)
        rp.font.color.rgb = NAVY_RGB

    s = clean_md(text)
    # Tokenize **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", s)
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
            r = p.add_run(tok.replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB
    return p


def add_h1(doc, title: str):
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    # Bottom navy rule
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, title: str):
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = BLUE_RGB
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHART_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {clean_md(source).replace('**' , '').replace('*', '')}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = GREY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2, caption: str = "", source: str = ""):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        r = pc.add_run(caption)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, 30, 30, 50, 50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md(h).replace("**", "").replace("*", ""))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = highlight_rows and (i in highlight_rows)
        bg = TOT_HEX if is_hi else (ALT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, 24, 24, 50, 50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt_clean = clean_md(str(val)).replace("**", "").replace("*", "")
            r = p.add_run(txt_clean)
            r.bold = bool(is_hi or ("**" in str(val)))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2); ps.paragraph_format.space_after = Pt(6)
        r = ps.add_run(f"Source: {clean_md(source).replace('**' , '').replace('*', '')}")
        r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = GREY_RGB
    return tbl


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse top-level ## headings from Task 1 Research Document into section -> lines."""
    sections = {}
    curr = "HEADER"
    sections[curr] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_lines(doc, lines: list[str], inline_charts: dict[int, tuple] | None = None):
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly into Word with zero raw syntax."""
    i = 0
    para_count = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln.startswith("===") or ln.startswith("---"):
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, clean_md(ln[4:]))
            i += 1
            continue
        # Markdown table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hi = {len(trows) - 1} if trows and ("Total" in trows[-1][0] or "Blended" in trows[-1][0] or "Waters" in trows[-1][0]) else None
            add_styled_table(doc, hdrs, trows, highlight_rows=hi, font_size=8.0)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            m = re.match(r"^(\d+\.\s+|- )", ln)
            body = ln[m.end():]
            prefix = "▪  " if ln.startswith("- ") else m.group(1)
            add_rich_paragraph(doc, body, space_after=3.5, font_size=9.3, left_indent=0.2, bold_prefix=prefix)
            i += 1
            continue
        # Skip standalone italic source lines right after tables (already cleanly formatted)
        if ln.startswith("*Source:") and ln.endswith("*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(5)
            r = p.add_run(clean_md(ln[1:-1]))
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Normal paragraph
        add_rich_paragraph(doc, ln, space_after=5.0, font_size=9.5)
        para_count += 1
        if inline_charts and para_count in inline_charts:
            fn, cap, src = inline_charts[para_count]
            add_chart(doc, fn, cap, src)
        i += 1


def fmt_m(v):
    if v is None: return "—"
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v):
    if v is None: return "—"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None: return "—"
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_rev = wb["Revenue Model"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(ROOT / "data/audited_model_summary.json") as f:
        SUM = json.load(f)
    BASE, BEAR, BULL = SUM["base"], SUM["bear"], SUM["bull"]

    doc = Document()

    # Configure page setup (Letter, 0.75" margins -> 7.0" text width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("WATERS CORPORATION (NYSE: WAT) | INITIATING COVERAGE — DRAFT FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = GREY_RGB

        # Footer with DRAFT banner + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Report Date: 2026-11-30  |  Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, WARN_HEX)
    set_cell_margins(bc, 40, 40, 80, 80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.color.rgb = RED_RGB

    # Masthead Header Box (Left: Title & Ticker | Right: Rating & Target Box)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    c_left.width = Inches(4.7); c_right.width = Inches(2.3)
    shade_cell(c_left, NAVY_HEX); shade_cell(c_right, BLUE_HEX)
    set_cell_margins(c_left, 80, 80, 110, 80); set_cell_margins(c_right, 80, 80, 90, 90)

    pl1 = c_left.paragraphs[0]
    pl1.paragraph_format.space_before = Pt(0); pl1.paragraph_format.space_after = Pt(2)
    r = pl1.add_run("INITIATING COVERAGE  |  LIFE SCIENCES TOOLS & DIAGNOSTICS")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pl2 = c_left.add_paragraph()
    pl2.paragraph_format.space_before = Pt(0); pl2.paragraph_format.space_after = Pt(2)
    r = pl2.add_run("Waters Corporation (NYSE: WAT)")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(17); r.font.color.rgb = WHITE_RGB

    pl3 = c_left.add_paragraph()
    pl3.paragraph_format.space_before = Pt(0); pl3.paragraph_format.space_after = Pt(0)
    r = pl3.add_run("Post-BDS Scale & Execution Priced In; Initiate at Hold\nReport Date: November 30, 2026 | Market Close: November 27, 2026 | [ANALYST NAME — REVIEW REQUIRED]")
    r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_before = Pt(0); pr1.paragraph_format.space_after = Pt(2)
    r = pr1.add_run("RATING: HOLD")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(14); r.font.color.rgb = WHITE_RGB

    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_before = Pt(0); pr2.paragraph_format.space_after = Pt(0)
    r = pr2.add_run("12M Target Price: $425.00\nCurrent Price: $460.88\nImplied Return: -7.8%\n52W Range: $282.77 – $483.33")
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = WHITE_RGB

    # Key Market Snapshot Strip (1 row, 6 cells)
    snap_tbl = doc.add_table(rows=2, cols=6)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl)
    snap_h = ["Market Cap", "Enterprise Value", "Net Debt (Q3 26)", "Diluted Shares", "FY27E EV/EBITDA", "FY27E Adj. P/E"]
    snap_v = ["$45.6B", "$50.1B", "$4.54B (1.9x)", "98.93M (TSM)", "21.1x", "28.2x"]
    for j in range(6):
        c0, c1 = snap_tbl.rows[0].cells[j], snap_tbl.rows[1].cells[j]
        shade_cell(c0, HDR_HEX); shade_cell(c1, "FFFFFF")
        set_cell_margins(c0, 30, 30, 40, 40); set_cell_margins(c1, 35, 35, 40, 40)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(snap_h[j]); r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(7.8); r0.font.color.rgb = NAVY_RGB
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(snap_v[j]); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.8); r1.font.color.rgb = DARK_RGB

    # 4 Quantified Square Bullets (■)
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(4); p_sp.paragraph_format.space_after = Pt(2)
    bullets_p1 = [
        ("Transformational Scale & ~70% Recurring Mix Post-BDS: ",
         "Following the February 9, 2026 closing of the $16.9B BD Biosciences & Diagnostic Solutions Reverse Morris Trust combination, Waters more than doubled revenue from $3.17B (FY25A) to $6.49B (FY26E owned-period) and $7.25B (FY27E full-year), lifting recurring consumables and service mix from 57.5% to ~69.0% while doubling TAM to ~$41B+."),
        ("Top-Decile Execution & Synergies Two Years Ahead of Plan: ",
         "Legacy Waters organic revenue surged +10% constant currency in Q3 2026 (+12% chemistry, +10% LC-MS instruments, >20% China recovery), fueled by GLP-1 QA/QC, PFAS testing, India generics, and pharma reshoring. Waters already achieved its $200M run-rate cost synergy target (>2 years early), returning Q3 Adjusted Operating Margin to 30.1% (with SBC strictly expensed)."),
        ("Cash Flow Inflection & Rapid Deleveraging Ahead: ",
         "Temporary Q3 integration costs ($81M), SAP ERP receivable timing ($240M), and 160-day inventory levels weighed on 9M 2026A FCF ($165M), but normalization unlocks a sharp Levered FCF inflection to $1.62B (FY27E) and $2.47B (FY30E), cutting Net Debt/EBITDA from 2.2x to <1.0x by year-end FY27E."),
        ("Full Valuation in a 4.94% 10Y Treasury Regime Warrants Hold: ",
         "Trading at $460.88 (+63% off its 52-week low, 21.1x FY27E Adj. EBITDA, 28.2x FY27E Adj. P/E), shares already reflect near-flawless 2027 execution. Our 50/50 blended DCF (WACC 9.46%, g 2.75% -> $258.83 PGR; 21.5x Exit -> $455.41) and Trading Comps ($493.27 EV/EBITDA; $440.78 P/E) derive a $425.00 12M Target (-7.8%; Bear $282 / Base $425 / Bull $558)."),
    ]
    for pref, body in bullets_p1:
        add_rich_paragraph(doc, body, space_after=2.0, font_size=7.9, left_indent=0.10, bold_prefix="■  " + pref)

    # Figure 1 Stock Chart compact on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Waters Corporation (NYSE: WAT) 24-Month Stock Price Performance vs. S&P 500",
              "yfinance daily closes through 2026-11-27; Target Price per WAT Financial Model (2026-11-30).", width_in=4.15)

    # Page 1 Financial Summary Table (FY24A - FY28E directly from audited Excel!)
    p1_cols = [5, 6, 8, 9, 10]  # FY24A(5), FY25A(6), FY26E(8), FY27E(9), FY28E(10)
    p1_hdr = ["Financial Summary ($M, ex-EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["YoY Revenue Growth %"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Operating Income"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["Adjusted Operating Income"] + [fmt_m(ws_is.cell(40, c).value) for c in p1_cols],
        ["Adjusted Operating Margin %"] + [fmt_pct(ws_is.cell(41, c).value) for c in p1_cols],
        ["Adjusted EBITDA (SBC Exp.)"] + [fmt_m(ws_is.cell(42, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(29, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(24, c).value) for c in p1_cols],
        ["Net Debt / Adjusted EBITDA"] + [f"{ws_bs.cell(52, c).value:.2f}x" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdr, p1_rows, col_widths=[2.45, 0.91, 0.91, 0.91, 0.91, 0.91], highlight_rows={0, 3, 7, 8}, font_size=7.6,
                     caption="Table 1 — Waters Corporation Headline Financial Summary (FY2024A–FY2028E)",
                     source="Waters FY25 10-K, Q3 2026 10-Q, and WAT_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rt = p_toc_note.add_run("Contents update automatically upon LibreOffice / Word field refresh.")
    rt.italic = True; rt.font.name = "Calibri"; rt.font.size = Pt(8.5); rt.font.color.rgb = GREY_RGB
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    # Add a clean static executive navigation guide right below the dynamic TOC field
    toc_guide = [
        ["Section 1", "Investment Thesis, Strategic Pillars & Risk Matrix", "Core Hold call, falsifiable pillars, catalysts, 12 risks"],
        ["Section 2", "Company 101: Overview, History, Management & Products", "Post-BDS 4-division structure, bios, Empower moat, MOBILion"],
        ["Section 3", "Industry Landscape, Competition & $41B+ TAM", "Biopharma QA/QC super-cycle, GLP-1/PFAS, 8-peer analysis"],
        ["Section 4", "Financial Analysis, Projections & Bear/Base/Bull Scenarios", "FY21A–FY30E model, purchase accounting bridge, FCF inflection"],
        ["Section 5", "Valuation Analysis: WACC, DCF, Comps & Football Field", "9.46% WACC, PGR vs Exit DCF, 5×5 sensitivities, $425 PT"],
        ["Appendix A", "Extended Financial Statements (IS, CF, BS)", "Full FY21A–FY30E audited tables from Excel model"],
        ["Appendix B", "Data Sources & Primary Filing References", "Clickable SEC EDGAR hyperlinks & market data log"],
        ["Appendix C", "Disclosures & Important Disclaimers (Mandatory)", "Draft notice, non-advice disclaimer, analyst sign-off"],
    ]
    add_styled_table(doc, ["Section", "Report Chapter", "Coverage Scope"], toc_guide, font_size=8.3,
                     caption="Report Navigation Guide")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis, Catalysts & Key Risks")
    add_h2(doc, "Core Investment Thesis — Elite Execution & Widened Moat, Fully Priced at $460.88")
    add_rich_paragraph(doc,
        "We initiate coverage of Waters Corporation (NYSE: WAT) with a Hold rating and a 12-month Price Target of $425.00 (-7.8% implied return vs. the November 27, 2026 closing price of $460.88). Over the past five years under President & CEO Dr. Udit Batra and CFO Amol Chaubal, Waters has executed one of the most impressive operational turnarounds in the Life Sciences Tools sector—revitalizing its core liquid chromatography and mass spectrometry R&D pipeline, expanding into biophysical characterization via Wyatt Technology ($1.28B, May 2023), and executing the landmark $16.9B Reverse Morris Trust combination with Becton, Dickinson and Company's Biosciences and Diagnostic Solutions businesses (closed February 9, 2026). Together with the November 2, 2026 $108M tuck-in acquisition of MOBILion Systems (SLIM high-resolution ion mobility for proteomics), Waters now commands a ~$7.25B (FY27E) platform with ~69%–72% recurring consumables and service revenue, category leadership across four regulated testing franchises, and industry-leading 30%+ Adjusted Operating Margins (with Stock-Based Compensation strictly expensed).")
    add_rich_paragraph(doc,
        "Despite our high conviction in Waters' widened competitive moat and accelerating operational momentum—evidenced by Q3 2026 legacy organic growth of +10% constant currency and achievement of its $200M run-rate cost synergy target more than two years ahead of schedule—valuation discipline keeps us sidelined at Hold. Following a +63% rally from its 52-week low of $282.77 to $460.88 (95% of its $483.33 52-week high), Waters trades at 21.1x FY2027E Adjusted EBITDA ($2,370.7M) and 28.2x FY2027E Adjusted Diluted EPS ($16.33) in a 4.94% US 10-Year Treasury environment (WACC = 9.46%). Strict Perpetuity Growth DCF values shares at $258.83 (-43.8%), while Exit Multiple DCF ($455.41 at 21.5x FY30E EBITDA) and peer-benchmarked Trading Comps ($493.27 EV/EBITDA; $440.78 P/E) blend to our $425.00 target. With Bear Case downside of -38.8% ($282.00) outweighing Bull Case upside of +21.1% ($558.00), we await either a market pullback toward <=$370 or tangible proof that combined organic growth can sustain >=8% with clean 95%+ FCF conversion.")

    # Five Thesis Pillars Table
    pillars_rows = [
        ["1. Biopharma QA/QC Replacement & Secular Tailwinds", "Legacy ASD grew +9% CC in Q3 2026 (+12% chemistry, +10% instruments) led by 7–10 yr LC-MS replacement, GLP-1 peptide testing, PFAS mandates, India generics, and pharma reshoring orders."],
        ["2. Post-BDS ~70% Recurring Mix & Doubled TAM", "BDS combination lifts recurring consumables/reagents/service from 57.5% (FY25A) to ~69.0% (FY26E) and ~71.6% (FY30E) while expanding TAM from ~$20B to ~$41B+."],
        ["3. Accelerated Cost & Revenue Synergy Delivery", "$200M run-rate cost synergies achieved >2 years ahead of plan ($75M FY26, +$125M carryover FY27), underwriting +110 bps FY27E Adj. EBIT margin expansion (28.2% -> 29.3%); $50M FY26 + $60M FY27 rev. synergies."],
        ["4. Working Capital Release & Rapid Deleveraging", "Normalizing DIO (160d -> 122d) and completing SAP ERP migration unlock Levered FCF scaling from $967M (FY26E) to $1,617M (FY27E) and $2,474M (FY30E), cutting Net Leverage <1.0x in FY27E."],
        ["5. Rate-Adjusted Valuation Discipline", "At 28.2x FY27E Adj. EPS and 9.46% WACC (4.94% 10Y UST), near-term synergy upside is already embedded in the $460.88 share price, supporting Hold at $425.00."],
    ]
    add_styled_table(doc, ["Investment Pillar", "Quantified Evidence & Analytical Rationale"], pillars_rows,
                     col_widths=[2.3, 4.7], font_size=8.3, caption="Table 2 — Five Core Investment Thesis Pillars")

    # =========================================================================
    # SECTION 2 & 3: COMPANY 101 & INDUSTRY / COMPETITIVE LANDSCAPE (FROM TASK 1)
    # =========================================================================
    res_sections = parse_md_sections(RES_MD.read_text(encoding="utf-8"))

    doc.add_page_break()
    add_h1(doc, "2. Company 101: Business Overview, History, Management & Products")

    add_h2(doc, "2.1 Company Overview & Post-BDS Four-Division Architecture")
    render_md_lines(doc, res_sections.get("1. COMPANY OVERVIEW", []), inline_charts={
        2: ("chart_05_recurring_vs_instruments_mix.png",
            "Figure 5 — Razor-and-Blade Mix Shift: Recurring Revenue Reaches ~70%+ Post-BDS",
            "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Revenue Model` tab) [ASSUMPTION]."),
    })
    add_chart(doc, "chart_08_segment_operating_margins.png",
              "Figure 8 — Post-Merger Reportable Segment Profitability (Q3 & 9M 2026A)",
              "Waters Q3 2026 Form 10-Q Note 13 / Tables 62 & 64 (filed 2026-11-10).")

    add_h2(doc, "2.2 Company History & Strategic M&A Evolution")
    render_md_lines(doc, res_sections.get("2. COMPANY HISTORY", []))
    add_chart(doc, "chart_06_company_milestones_timeline.png",
              "Figure 6 — Waters Corporation 68-Year Strategic Transformation (1958–2026)",
              "Waters FY2025 10-K, Q3 2026 10-Q, and Corporate History.")

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_lines(doc, res_sections.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_h2(doc, "2.4 Products, Informatics & Services Portfolio")
    render_md_lines(doc, res_sections.get("4. PRODUCTS & SERVICES", []))

    add_h2(doc, "2.5 Customers & Go-to-Market Execution")
    render_md_lines(doc, res_sections.get("5. CUSTOMERS & GO-TO-MARKET", []))
    add_chart(doc, "chart_07_end_market_mix_evolution.png",
              "Figure 7 — End-Market Diversification: Adding a ~32% Clinical Diagnostics Pillar",
              "Waters FY2025 10-K (p. 47) & Analyst Post-BDS End-Market Estimates [ASSUMPTION].")

    doc.add_page_break()
    add_h1(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity")
    add_h2(doc, "3.1 Industry Overview & Secular Tailwinds")
    render_md_lines(doc, res_sections.get("6. INDUSTRY OVERVIEW", []))

    add_h2(doc, "3.2 Competitive Landscape & Wide Moat Assessment")
    render_md_lines(doc, res_sections.get("7. COMPETITIVE LANDSCAPE", []))
    add_chart(doc, "chart_18_peer_margin_benchmarking.png",
              "Figure 14 — Life Sciences Tools Peer Profitability Benchmarking (WAT Leads EBITDA Margin)",
              "yfinance LTM Peer Data (2026-11-27) & WAT FY2027E Adjusted Model (SBC Expensed) [ASSUMPTION].")

    add_h2(doc, "3.3 Market Opportunity ($41B+ Combined TAM)")
    render_md_lines(doc, res_sections.get("8. MARKET OPPORTUNITY (TAM)", []))
    add_chart(doc, "chart_15_tam_market_opportunity.png",
              "Figure 13 — Combined $41B+ Total Addressable Market Expansion (2026E vs. 2030E)",
              "Waters S-4 Registration Statement (2025-12-19), FY25 10-K, and Analyst Market Sizing [ASSUMPTION].")

    add_h2(doc, "3.4 Comprehensive Risk Assessment (12 Risks Across Four Categories)")
    render_md_lines(doc, res_sections.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM TASK 2 MODEL)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Financial Analysis, Projections & Scenario Modeling")

    add_h2(doc, "4.1 Revenue Model & Segment / Geographic Trajectory (FY2021A–FY2030E)")
    add_rich_paragraph(doc,
        "Waters' revenue profile undergoes a structural step-change in FY2026E following the February 9, 2026 BDS closing. Standalone Waters revenue compounded from $2,785.9M in FY2021A to $3,165.3M in FY2025A (+7.0% YoY in FY2025A after flat 2023–2024 China-depressed results). In FY2026E, our Base Case models consolidated revenue of $6,488.8M (+105.0% YoY)—aligned directly to the midpoint of management's raised FY2026 guidance ($6,479M–$6,497M), comprising $3,438.8M of organic Waters revenue (+8.6% reported) and $3,050.0M of acquired BDS revenue across ~10.7 months of ownership [ASSUMPTION]. In FY2027E (first full 12-month combined year), full-year BDS annualization (~$307M Jan 1–Feb 8 pre-close stub) plus ~6.4% combined organic growth (7.5% ASD, 6.2% MSD, 12.0% Waters Clinical, ~5.5% BDS ex-annualization, and $60M incremental revenue synergies) lifts total revenue +11.7% to $7,248.9M, followed by steady 6.0%–6.7% annual compounding to $8,722.7M by FY2030E (7.7% FY26E–FY30E CAGR) [ASSUMPTION].")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2030E)",
              "Waters FY21–FY25 10-Ks, Q3 2026 10-Q, and Analyst Model (FY26E–FY30E [ASSUMPTION]).")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue by Operating Division / Segment (FY2021A–FY2030E)",
              "Waters 10-K/10-Q ASC 280 Segment Disclosures & Analyst Model [ASSUMPTION].")

    # Segment & Geography Projection Table (FY24A - FY30E)
    seg_cols = [5, 6, 8, 9, 10, 11, 12]
    seg_hdr = ["Revenue Disaggregation ($M)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    seg_rows = [
        ["Analytical Sciences (ASD)"] + [fmt_m(ws_rev.cell(6, c).value) for c in seg_cols],
        ["Materials Sciences (MSD / TA)"] + [fmt_m(ws_rev.cell(7, c).value) for c in seg_cols],
        ["Biosciences (WBD, ex-BD)"] + [fmt_m(ws_rev.cell(9, c).value) for c in seg_cols],
        ["Advanced Diagnostics (ADx)"] + [fmt_m(ws_rev.cell(12, c).value) for c in seg_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(13, c).value) for c in seg_cols],
        ["Americas (US + Other)"] + [fmt_m(ws_rev.cell(31, c).value) for c in seg_cols],
        ["Europe"] + [fmt_m(ws_rev.cell(32, c).value) for c in seg_cols],
        ["Asia (China + Asia Other)"] + [fmt_m(ws_rev.cell(35, c).value) for c in seg_cols],
        ["Recurring Revenue % (Cons. + Svc.)"] + [fmt_pct(ws_rev.cell(26, c).value) for c in seg_cols],
    ]
    add_styled_table(doc, seg_hdr, seg_rows, highlight_rows={4, 8}, font_size=8.0,
                     caption="Table 3 — Consolidated Revenue Disaggregation by Segment, Geography & Recurring Mix",
                     source="Waters FY25 10-K, Q3 2026 10-Q, and WAT_Financial_Model_2026-11-30.xlsx (`Revenue Model` tab) [ASSUMPTION].")

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Consolidated Revenue by Geography (FY2021A–FY2030E)",
              "Waters FY21–FY25 10-Ks, Q3 2026 10-Q Table 59, and Analyst Model [ASSUMPTION].")

    add_h2(doc, "4.2 Profitability, Purchase Accounting Bridge & Margin Expansion")
    add_rich_paragraph(doc,
        "A rigorous analysis of Waters' post-merger P&L requires explicitly separating statutory US GAAP profitability from underlying Adjusted operating performance—while strictly keeping Stock-Based Compensation ($54.1M FY25A; $90.8M FY26E -> $113.4M FY30E) expensed in both measures. In FY2026E, statutory GAAP Operating Income drops temporarily to $295.8M (4.6% margin) and GAAP Diluted EPS to $1.18 solely due to $1,534.0M of purchase accounting and integration items: $874.0M of non-cash purchased intangibles amortization (part of the $954M total Note 5 amortization schedule), $333.0M of non-cash acquired inventory and fixed-asset fair value step-up in COGS (100% recognized in 9M 2026A per Note 3), $245.0M of BDS integration/deal/SAP ERP costs in SG&A, and $82.0M of restructuring charges. As inventory step-ups roll off to $0 in FY2027E, integration costs taper to $0 by FY2029E, and annual purchased intangibles amortization steps down from $998M (FY27E) to $746M (FY30E), GAAP Operating Margin rebounds sharply by +1,940 bps to 23.9% ($2,088.9M) and GAAP Diluted EPS compounds to $17.79 by FY2030E [ASSUMPTION].")
    add_rich_paragraph(doc,
        "On an Adjusted Non-GAAP basis (with SBC strictly expensed), Waters reached its $200M annual run-rate cost synergy target more than two years ahead of plan ($75M realized in FY26E, +$125M incremental carryover in FY27E). Consequently, Adjusted Operating Margin expands +110 bps from 28.2% ($1,829.8M) in FY2026E to 29.3% ($2,123.9M) in FY2027E (matching CFO Amol Chaubal's 29.2% starting framework), and progresses steadily to 32.5% ($2,834.9M) by FY2030E on recurring consumables mix shift, procurement savings, and 120–150+ bps BDS pricing realization. Adjusted Diluted EPS grows +13.3% CAGR from $14.64 in FY2026E (guidance midpoint $14.65) to $16.33 in FY2027E and $24.16 by FY2030E [ASSUMPTION].")

    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 9 — GAAP vs. Adjusted Gross Margin Trajectory (FY2021A–FY2030E)",
              "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 10 — GAAP vs. Adjusted Operating & EBITDA Margins (FY2021A–FY2030E)",
              "Waters 10-Ks, Q3 2026 Ex-99.1, and Analyst Model (`Income Statement` tab) [ASSUMPTION].")

    add_h2(doc, "4.3 Cash Flow Inflection, Working Capital Normalization & Deleveraging")
    add_rich_paragraph(doc,
        "Because $826M–$1,078M/yr of BDS intangibles amortization and $333M of FY26E inventory step-up are 100% non-cash charges, Waters' underlying cash generation is dramatically stronger than headline GAAP Net Income implies. While 9M 2026A GAAP Operating Cash Flow ($315.0M) and Levered FCF ($165.0M) were temporarily depressed by $81M of Q3 integration cash outlays, $240M of SAP ERP receivable timing, and post-merger inventory elevation to 160 days (vs. 110 days legacy Waters), Q4 normalization lifts full-year FY2026E Levered FCF to $966.8M (14.9% margin). Beginning in FY2027E, as integration cash costs fade and inventory days normalize gradually from 152d (FY26E) toward 122d (FY30E) while CapEx holds disciplined at 2.9%–3.3% of revenue, Levered FCF inflects sharply to $1,616.7M in FY2027E (22.3% margin) and $2,474.0M by FY2030E (28.4% margin) [ASSUMPTION].")
    add_rich_paragraph(doc,
        "This $9.26B of cumulative 5-year Levered FCF (FY26E–FY30E) enables rapid post-merger balance sheet repair alongside disciplined shareholder returns. Following the March 23, 2026 issuance of $3.5B staggered investment-grade Senior Notes (4.321%–5.245% due 2027–2036), Waters ended Q3 2026 with $5,133.0M Gross Debt ($4,540.0M Net Debt, ~2.2x EBITDA; comfortably within its 4.25x post-merger / 3.50x standard leverage covenant). Our Base Case retires the revolver, the $650M September 2027 Notes, and the $425M February 2028 SpinCo Term Loan directly out of cash flow—reducing Net Debt/Adjusted EBITDA from 1.87x at FY26E to 0.95x by FY27E and turning Net Cash (-0.29x) by FY29E—allowing Waters to resume meaningful share repurchases ($450M in FY28E, $750M in FY29E, $950M in FY30E under its $1.0B authorization) [ASSUMPTION].")

    add_chart(doc, "chart_12_free_cash_flow_conversion.png",
              "Figure 11 — Cash Flow Inflection: CFO, Levered FCF & FCF Margin (FY2021A–FY2030E)",
              "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Cash Flow Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_23_rd_and_capex_intensity.png",
              "Figure 15 — Sustained Innovation & Low Capital Intensity: R&D and CapEx (FY2021A–FY2030E)",
              "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_dio_dso.png",
              "Figure 16 — Post-BDS Working Capital Normalization: DIO & DSO Trajectory",
              "Waters 10-Ks, Q3 2026 10-Q & Call, and Analyst Model (`Balance Sheet` tab) [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_and_deleveraging.png",
              "Figure 17 — Staggered Investment-Grade Debt Maturity Ladder & Rapid Deleveraging",
              "Waters Q3 2026 10-Q Note 6, FY25 10-K Note 8, and Analyst Model [ASSUMPTION].")

    add_h2(doc, "4.4 Bear / Base / Bull Scenario Analysis (Live Case Selector)")
    add_rich_paragraph(doc,
        "Our workbook integrates a single dynamic Case switch (Scenarios!C4: 1=Bear, 2=Base, 3=Bull) that updates all three statements and valuation outputs simultaneously with zero balance-sheet discrepancies across all three cases:")
    scen_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "4.7%", "$7,707.7M", "27.9%", "$13.60", "$17.58", "$282.00", "-38.8% (Sell)"],
        ["Base Case (Case = 2)", "50%", "7.7%", "$8,722.7M", "32.5%", "$16.33", "$24.16", "$425.00", "-7.8% (Hold)"],
        ["Bull Case (Case = 3)", "25%", "9.9%", "$9,570.0M", "35.8%", "$18.50", "$29.90", "$558.00", "+21.1% (Buy)"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "FY26–30 CAGR", "FY30E Rev", "FY30E Adj EBIT%", "FY27E Adj EPS", "FY30E Adj EPS", "Implied PT", "Return / Rating"],
                     scen_tbl_rows, highlight_rows={1}, font_size=7.9,
                     caption="Table 4 — Bear / Base / Bull Scenario Financial & Valuation Summary",
                     source="WAT_Financial_Model_2026-11-30.xlsx (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")
    add_chart(doc, "chart_14_scenario_revenue_ebitda.png",
              "Figure 12 — Bear / Base / Bull Scenario Projections (FY2026E–FY2030E)",
              "Analyst Model (`Scenarios` tab — Live Case Switch 1=Bear, 2=Base, 3=Bull) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (FROM TASK 3)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "5. Valuation Analysis: WACC, DCF, Trading Comps & Price Target")

    val_sections = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))
    add_h2(doc, "5.1 Gross-Capitalization WACC Build (9.46%)")
    render_md_lines(doc, val_sections.get("3. WACC BUILD (GROSS-CAPITALIZATION WEIGHTS)", []))

    add_h2(doc, "5.2 Discounted Cash Flow (DCF) Analysis & Sensitivity Matrices")
    render_md_lines(doc, val_sections.get("4. DISCOUNTED CASH FLOW (DCF) ANALYSIS", []))
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18 — DCF Sensitivity Matrix: Perpetuity Growth ($/share, EOY t = 5.0)",
              "Analyst Model (`DCF` tab, Live SUMPRODUCT Sensitivity Grid; Base Center = $258.83) [ASSUMPTION].", width_in=5.6)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 19 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Method: $455.41/sh)",
              "Analyst Model (`DCF` tab; 98.931M TSM Diluted Shares; PGR Equity Value = $25.62B / $258.83/sh) [ASSUMPTION].")

    add_h2(doc, "5.3 Comparable Company Analysis (8 Life Sciences Tools Peers)")
    render_md_lines(doc, val_sections.get("5. COMPARABLE COMPANY ANALYSIS (LIFE SCIENCES TOOLS PEERS)", []))
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 20 — Relative Valuation Regression: EBITDA Margin vs. EV/EBITDA Multiple",
              "yfinance Peer Data (2026-11-27) & Analyst Model (`Comparable Companies` tab) [ASSUMPTION].")
    add_chart(doc, "chart_31_peer_valuation_multiples.png",
              "Figure 21 — Life Sciences Tools Trading Multiples Benchmarking (as of 2026-11-27)",
              "yfinance Market Close 2026-11-27 & Analyst Model (`Comparable Companies` tab) [ASSUMPTION].")

    add_h2(doc, "5.4 Blended 12-Month Price Target ($425.00), Football Field & Rating Triggers")
    render_md_lines(doc, val_sections.get("6. BLENDED VALUATION RECONCILIATION & SCENARIO CROSS-CHECK", []))
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 — Waters Corporation (WAT) Valuation Football Field",
              "Analyst Model (`Valuation Summary` tab; white dots = Base midpoint per method; 2026-11-27 close) [ASSUMPTION].")
    render_md_lines(doc, val_sections.get("7. KEY CATALYSTS & RATING TRIGGERS (NEXT 12 MONTHS)", []))

    # =========================================================================
    # APPENDIX A: EXTENDED AUDITED 3-STATEMENT MODEL TABLES
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Model Tables (FY2022A–FY2030E)")

    ext_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]  # FY22A..FY25A, FY26E..FY30E (9 cols cleanly fit 7.0" width!)
    ext_hdr = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    # Income Statement
    is_ext_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in ext_cols],
        ["Cost of Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in ext_cols],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(9, c).value) for c in ext_cols],
        ["Gross Margin % (GAAP)"] + [fmt_pct(ws_is.cell(10, c).value) for c in ext_cols],
        ["SG&A Expenses (incl. SBC)"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["R&D Expenses"] + [fmt_m(ws_is.cell(12, c).value) for c in ext_cols],
        ["Purchased Intangibles Amort."] + [fmt_m(ws_is.cell(13, c).value) for c in ext_cols],
        ["Restructuring & Litigation"] + [fmt_m(ws_is.cell(14, c).value) for c in ext_cols],
        ["GAAP Operating Income"] + [fmt_m(ws_is.cell(16, c).value) for c in ext_cols],
        ["Interest Expense"] + [fmt_m(ws_is.cell(18, c).value) for c in ext_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(21, c).value) for c in ext_cols],
        ["Income Tax Expense / (Ben.)"] + [fmt_m(ws_is.cell(22, c).value) for c in ext_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(24, c).value) for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(29, c).value) for c in ext_cols],
        ["Adjusted Operating Income"] + [fmt_m(ws_is.cell(40, c).value) for c in ext_cols],
        ["Adjusted EBIT Margin %"] + [fmt_pct(ws_is.cell(41, c).value) for c in ext_cols],
        ["Adjusted EBITDA (SBC Exp.)"] + [fmt_m(ws_is.cell(42, c).value) for c in ext_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ["Income Statement ($M, ex-EPS)"] + ext_hdr, is_ext_rows,
                     highlight_rows={0, 8, 12, 14, 17}, font_size=7.2,
                     caption="Table A1 — Consolidated Income Statement (Statutory US GAAP & Explicit Non-GAAP Memo)",
                     source="Waters 10-Ks, Q3 2026 10-Q, and WAT_Financial_Model_2026-11-30.xlsx (`Income Statement` tab).")

    # Cash Flow Statement
    cf_ext_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in ext_cols],
        ["Depreciation"] + [fmt_m(ws_cf.cell(7, c).value) for c in ext_cols],
        ["Amortization of Intangibles"] + [fmt_m(ws_cf.cell(8, c).value) for c in ext_cols],
        ["Acq. Inventory Step-Up"] + [fmt_m(ws_cf.cell(9, c).value) for c in ext_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(10, c).value) for c in ext_cols],
        ["Deferred Income Taxes"] + [fmt_m(ws_cf.cell(11, c).value) for c in ext_cols],
        ["Working Capital & Other"] + [fmt_m(sum(ws_cf.cell(r, c).value or 0 for r in range(12, 18))) for c in ext_cols],
        ["Cash Flow from Operations"] + [fmt_m(ws_cf.cell(18, c).value) for c in ext_cols],
        ["Capital Expenditures & SW"] + [fmt_m(ws_cf.cell(20, c).value) for c in ext_cols],
        ["Acquisitions, Net of Cash"] + [fmt_m(ws_cf.cell(21, c).value) for c in ext_cols],
        ["Cash Flow from Investing"] + [fmt_m(ws_cf.cell(23, c).value) for c in ext_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(24, c).value) for c in ext_cols],
        ["Net Debt Issuance / (Repay)"] + [fmt_m(ws_cf.cell(27, c).value) for c in ext_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(28, c).value) for c in ext_cols],
        ["Cash Flow from Financing"] + [fmt_m(ws_cf.cell(31, c).value) for c in ext_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(35, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ["Cash Flow Statement ($M)"] + ext_hdr, cf_ext_rows,
                     highlight_rows={7, 11, 15}, font_size=7.2,
                     caption="Table A2 — Consolidated Statement of Cash Flows & Levered FCF",
                     source="Waters 10-Ks, Q3 2026 10-Q, and WAT_Financial_Model_2026-11-30.xlsx (`Cash Flow Statement` tab).")

    # Balance Sheet
    bs_ext_rows = [
        ["Cash & ST Investments"] + [fmt_m((ws_bs.cell(7, c).value or 0) + (ws_bs.cell(8, c).value or 0)) for c in ext_cols],
        ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(9, c).value) for c in ext_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(10, c).value) for c in ext_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(12, c).value) for c in ext_cols],
        ["PP&E, Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in ext_cols],
        ["Intangible Assets, Net"] + [fmt_m(ws_bs.cell(14, c).value) for c in ext_cols],
        ["Goodwill"] + [fmt_m(ws_bs.cell(15, c).value) for c in ext_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in ext_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(26, c).value) for c in ext_cols],
        ["Total Gross Debt (ST + LT)"] + [fmt_m(ws_bs.cell(34, c).value) for c in ext_cols],
        ["Long-Term Deferred Tax Liab."] + [fmt_m(ws_bs.cell(28, c).value) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(31, c).value) for c in ext_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(42, c).value) for c in ext_cols],
        ["Net Debt (Gross Debt - Cash)"] + [fmt_m(ws_bs.cell(35, c).value) for c in ext_cols],
        ["Balance Check (Assets - L&E)"] + [fmt_m(ws_bs.cell(44, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ["Balance Sheet ($M)"] + ext_hdr, bs_ext_rows,
                     highlight_rows={7, 9, 12, 13, 14}, font_size=7.2,
                     caption="Table A3 — Consolidated Balance Sheet Highlights (Balance Check = 0.00 Every Period)",
                     source="Waters 10-Ks, Q3 2026 10-Q, and WAT_Financial_Model_2026-11-30.xlsx (`Balance Sheet` tab).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix B: Data Sources & Primary Filing References")
    sources_list = [
        ("Waters Corporation Q3 2026 Form 10-Q (Period Ended October 3, 2026; filed November 10, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312526455594/d56471d10q.htm"),
        ("Waters Corporation Q3 2026 Earnings Release (Form 8-K, Exhibit 99.1; filed November 3, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312526444400/d22941dex991.htm"),
        ("Waters Corporation FY2025 Form 10-K (Year Ended December 31, 2025; filed February 23, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312526062604/d778470d10k.htm"),
        ("Waters Corporation 2026 Definitive Proxy Statement (Form DEF 14A; filed April 9, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312526149657/d71187ddef14a.htm"),
        ("Waters Corporation Form 8-K — BD Biosciences & Diagnostic Solutions RMT Closing & Financing (filed February 9, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312526042819/d23927d8k.htm"),
        ("Waters Corporation Form S-4/A Registration Statement — BDS Combination (filed December 19, 2025)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312525327048/d933855ds4a.htm"),
        ("Waters Corporation FY2023 Form 10-K (FY2021–FY2023 Historical Disaggregation; filed February 27, 2024)",
         "https://www.sec.gov/Archives/edgar/data/1000697/000119312524047491/d691142d10k.htm"),
        ("SEC EDGAR XBRL Company Facts API — Waters Corporation (CIK 0001000697; accessed November 30, 2026)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001000697.json"),
        ("Waters Corporation Investor Relations — Q3 2026 Earnings Call & MOBILion Systems Press Release (November 3, 2026)",
         "https://ir.waters.com"),
    ]
    for idx, (label, url) in enumerate(sources_list, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.left_indent = Inches(0.18)
        r_num = p.add_run(f"{idx}. {label}: ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(9.0); r_num.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    add_rich_paragraph(doc,
        "Market Data Provenance: All equity share prices, 52-week trading ranges, US 10-Year Treasury yields (^TNX = 4.94%), S&P 500 benchmark series (^GSPC), and comparable company fundamentals (A, TMO, DHR, MTD, BRKR, RVTY, BIO, ILMN) were retrieved via yfinance as of market close Friday, November 27, 2026, and cross-checked deterministically against primary SEC filings.",
        space_after=8.0, font_size=9.0)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    d_box = doc.add_table(rows=1, cols=1)
    d_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = d_box.rows[0].cells[0]
    shade_cell(dc, WARN_HEX)
    set_cell_margins(dc, 70, 70, 100, 100)
    dp = dc.paragraphs[0]
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run(
        "IMPORTANT DRAFT STATUS NOTICE: This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). "
        "It has not been approved by supervisory research review and must not be distributed externally, published, or relied upon as personalized investment advice, "
        "an offer to sell, or a solicitation of an offer to buy any security."
    )
    dr.bold = True; dr.font.name = "Calibri"; dr.font.size = Pt(8.8); dr.font.color.rgb = RED_RGB

    disclaimers = [
        ("Methodology & Forward Estimates Disclosure: ",
         "Historical financial statements (FY2021A–FY2025A and 9M 2026A / Q3 2026A) are extracted directly from Waters Corporation's primary SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A). All forward-looking financial projections (FY2026E–FY2030E), TAM market-share estimates, synergy phase-in schedules, WACC parameters, and target valuation multiples represent explicit analyst assumptions tagged [ASSUMPTION] and are subject to substantial operational, integration, macroeconomic, and market risks."),
        ("GAAP vs. Non-GAAP Separation: ",
         "Statutory US GAAP financial statements serve as the primary basis of the financial model. Non-GAAP Adjusted Operating Income, Adjusted EBITDA, and Adjusted Diluted EPS are presented strictly as supplemental reconciliations excluding non-cash acquisition purchase accounting amortization ($826M–$1,078M/yr), acquisition inventory fair value step-up ($333M in FY26E), and restructuring/integration/ERP charges. Stock-Based Compensation remains strictly expensed in both GAAP and Non-GAAP metrics as well as DCF Unlevered Free Cash Flow."),
        ("Standardized Rating Definitions: ",
         "Buy = expected 12-month total return >= +15.0%; Hold = expected 12-month total return between -10.0% and +15.0%; Sell = expected 12-month total return <= -10.0%. Ratings reflect risk-adjusted expected returns relative to the current share price as of the stated market data date (2026-11-27)."),
        ("Conflicts & Independence: ",
         "This internal draft was prepared solely for research evaluation. No analyst certifications, personal holdings disclosures, or investment banking conflict checks have been executed pending formal supervisory sign-off."),
    ]
    for pref, body in disclaimers:
        add_rich_paragraph(doc, body, space_after=4.5, font_size=8.6, bold_prefix=pref)

    # Mandatory Review Sign-Off Table
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: Pending Human Analyst Sign-Off"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]", "Status: Draft Only — Do Not Distribute Externally"],
        ["Report & Valuation Dates", "Report: 2026-11-30 | Market Close: 2026-11-27", "Model Verified: recalc_xlsx + validate_dcf + verify_coverage"],
    ]
    add_styled_table(doc, ["Review Gate", "Reviewer / Reference", "Sign-Off Status"], sign_rows,
                     col_widths=[1.8, 2.7, 2.5], font_size=8.3, caption="Internal Review & Approval Sign-Off Block")

    doc.save(OUT_DOCX)
    print(f"Saved institutional initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
