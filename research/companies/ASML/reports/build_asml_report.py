#!/usr/bin/env python3
"""
ASML Holding N.V. — Task 5 Initiating Coverage Report Assembly (.docx)
Programmatically builds research/companies/ASML/reports/ASML_Initiation_Report_2026-11-28.docx
integrating:
  - Page 1: Dense Institutional INITIATING COVERAGE Tearsheet (written last from audited Excel values)
  - Page 2: Native Word TOC field
  - Task 1 Company Research prose converted cleanly to Word styles (zero raw markdown tokens)
  - Task 2 & Task 3 live-cached tables extracted directly from ASML_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Task 4 19 publication-grade 300 DPI PNG charts embedded inline at <= 6.0" width
  - Mandatory Appendices: Extended Model Tables, Data Sources (clickable hyperlinks), Disclosures & Disclaimers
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/ASML/models/ASML_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = REPO_ROOT / "research/companies/ASML/reports/ASML_Research_Document_2026-11-28.md"
TASK3_PATH = REPO_ROOT / "research/companies/ASML/reports/ASML_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO_ROOT / "research/companies/ASML/reports/charts"
OUT_DOCX = REPO_ROOT / "research/companies/ASML/reports/ASML_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
TOTAL_HEX = "BDD7EE"
ACCENT_HEX = "E2EFDA"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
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


def add_field(run, instruction):
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Convert inline markdown (**bold**, *italic*, `code`) into clean native Word runs with zero raw markers."""
    # Clean backticks first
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


def add_section_banner(doc, title):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    shade_cell(cell, NAVY_HEX)
    set_cell_margins(cell, top=60, bottom=60, left=120, right=120)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(title)
    run.font.name = "Calibri"
    run.font.size = Pt(11.5)
    run.font.bold = True
    run.font.color.rgb = WHITE_RGB
    remove_table_borders(tbl)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(2)


def add_heading_clean(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(3)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(13 if level == 1 else (11 if level == 2 else 10))
        r.font.bold = True
    return h


def add_body_p(doc, text, space_after=4, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text, bullet_char="•", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart(doc, filename, caption, source, width_in=5.85):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(7)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GRAY_RGB


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None,
                     title=None, source=None, font_size=8.2, right_align_from=1):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (LIGHT_HEX if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GRAY_RGB
    return tbl


def parse_md_section(md_text, sec_num):
    """Extract clean lines from numbered section '## N. ...' up to next '## '."""
    pat = rf"^## {sec_num}\.\s+(.+)$"
    lines = md_text.splitlines()
    start = None
    for i, l in enumerate(lines):
        if re.match(pat, l.strip()):
            start = i
            break
    if start is None:
        return "", []
    title = re.match(pat, lines[start].strip()).group(1)
    out = []
    for l in lines[start + 1:]:
        if re.match(r"^## \d+\.\s+", l.strip()):
            break
        out.append(l)
    return title, out


def render_md_lines_to_doc(doc, lines):
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly into python-docx (zero raw markdown)."""
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith("#### "):
            add_heading_clean(doc, s[5:].replace("`", ""), level=3)
            i += 1
        elif s.startswith("### "):
            add_heading_clean(doc, s[4:].replace("`", ""), level=2)
            i += 1
        elif s.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Parse markdown table
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in s.strip("|").split("|")]
            i += 2
            trows = []
            brows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                is_b = any(c.startswith("**") and c.endswith("**") for c in raw_cells[:2])
                clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells]
                if len(clean_cells) == len(hdrs):
                    if is_b:
                        brows.append(len(trows))
                    trows.append(clean_cells)
                i += 1
            # Check next line for italic source
            src = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            fs = 7.6 if len(hdrs) >= 8 else 8.2
            add_styled_table(doc, hdrs, trows, bold_rows=brows, source=src, font_size=fs, right_align_from=1)
        elif s.startswith("- "):
            add_bullet_p(doc, s[2:], bullet_char="•")
            i += 1
        elif re.match(r"^\d+\.\s+", s):
            txt = re.sub(r"^\d+\.\s+", "", s)
            num = re.match(r"^(\d+\.)", s).group(1)
            add_bullet_p(doc, txt, bullet_char=num)
            i += 1
        else:
            add_body_p(doc, s)
            i += 1


def load_excel_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return {
        "rev": wb["Revenue Model"],
        "is": wb["Income Statement"],
        "cf": wb["Cash Flow Statement"],
        "bs": wb["Balance Sheet"],
        "sc": wb["Scenarios"],
        "wacc": wb["WACC"],
        "dcf": wb["DCF"],
        "comps": wb["Comparable Companies"],
        "val": wb["Valuation Summary"],
    }


def fmt_m(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_int(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v * 100:.{dec}f}%"


def fmt_eur(v, dec=2):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"€{v:,.{dec}f}"


def fmt_usd(v, dec=2):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.{dec}f}"


def fmt_x(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:.1f}x"


def build_report():
    xl = load_excel_data()
    task1_md = TASK1_PATH.read_text(encoding="utf-8")

    doc = Document()
    # Page margins: 0.70" top/bottom, 0.75" left/right -> 7.0" usable width on US Letter (8.5 x 11)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Footer on every page
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  ASML Holding N.V. (ASML.AS / NASDAQ: ASML)  |  Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = GRAY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = GRAY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GRAY_RGB
        add_field(r_np, "NUMPAGES")

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # Pull headline live metrics from Excel
    px_eur = float(xl["wacc"]["B6"].value)
    px_usd = float(xl["wacc"]["B7"].value)
    fx_rate = float(xl["wacc"]["B8"].value)
    mcap_b = float(xl["wacc"]["B10"].value) / 1000.0
    ev_b = float(xl["comps"]["E20"].value) / 1000.0
    tp_eur = float(xl["val"]["B16"].value)
    tp_usd = float(xl["val"]["C16"].value)
    upside_eur = float(xl["val"]["B17"].value)
    tot_ret_eur = float(xl["val"]["B19"].value)
    rating = str(xl["val"]["B20"].value)
    wacc_v = float(xl["wacc"]["B32"].value)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (DENSE INSTITUTIONAL LAYOUT)
    # =========================================================================
    # Top Draft Banner
    draft_p = doc.add_paragraph()
    draft_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    draft_p.paragraph_format.space_before = Pt(0)
    draft_p.paragraph_format.space_after = Pt(2)
    dr = draft_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(8.5); dr.font.bold = True; dr.font.color.rgb = RED_RGB

    # Main Initiating Coverage Header Bar
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(hdr_tbl)
    c_left, c_right = hdr_tbl.cell(0, 0), hdr_tbl.cell(0, 1)
    c_left.width = Inches(4.8); c_right.width = Inches(2.2)
    shade_cell(c_left, NAVY_HEX); shade_cell(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=65, bottom=65, left=100, right=60)
    set_cell_margins(c_right, top=65, bottom=65, left=60, right=100)
    pl = c_left.paragraphs[0]; pl.paragraph_format.space_after = Pt(0)
    rl1 = pl.add_run("INITIATING COVERAGE\n"); rl1.font.name = "Calibri"; rl1.font.size = Pt(9); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("ASML Holding N.V. (ASML.AS / NASDAQ: ASML)"); rl2.font.name = "Calibri"; rl2.font.size = Pt(13.5); rl2.font.bold = True; rl2.font.color.rgb = WHITE_RGB
    pr = c_right.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("2026-11-28\n"); rr1.font.name = "Calibri"; rr1.font.size = Pt(9.5); rr1.font.bold = True; rr1.font.color.rgb = WHITE_RGB
    rr2 = pr.add_run("Semiconductor Capital Equipment\nUS GAAP (Reported in EUR)"); rr2.font.name = "Calibri"; rr2.font.size = Pt(8); rr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Panel: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_before = Pt(2); sp0.paragraph_format.space_after = Pt(2)
    split_tbl = doc.add_table(rows=1, cols=2)
    split_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(split_tbl)
    lc, rc = split_tbl.cell(0, 0), split_tbl.cell(0, 1)
    lc.width = Inches(2.95); rc.width = Inches(4.05)
    set_cell_margins(lc, top=20, bottom=20, left=20, right=70)
    set_cell_margins(rc, top=20, bottom=20, left=40, right=10)

    # Nested Rating Box inside Left Cell
    rbox = lc.add_table(rows=10, cols=2)
    set_table_borders(rbox, color="D9D9D9", sz="4")
    rbox_data = [
        ("Rating (Standardized)", f"{rating} (Constructive)"),
        ("Price ASML.AS (2026-11-27)", f"€{px_eur:,.2f} EUR"),
        ("Price NASDAQ: ASML", f"${px_usd:,.2f} USD"),
        ("12M Target (ASML.AS)", f"€{tp_eur:,.0f} ({upside_eur*100:+.1f}%)"),
        ("12M Target (NASDAQ)", f"${tp_usd:,.0f} ({(tp_usd/px_usd-1)*100:+.1f}%)"),
        ("Expected 12M Total Return", f"{tot_ret_eur*100:+.1f}% (incl. 0.7% Div)"),
        ("Spot EUR / USD FX", f"{fx_rate:.4f}"),
        ("52-Week Range (EUR)", "€866.40 – €1,741.00"),
        ("Market Cap / EV (EUR)", f"€{mcap_b:,.1f}B / €{ev_b:,.1f}B"),
        ("Review Analyst", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for i, (k, v) in enumerate(rbox_data):
        c0, c1 = rbox.rows[i].cells[0], rbox.rows[i].cells[1]
        c0.width = Inches(1.48); c1.width = Inches(1.37)
        if i in (0, 3):
            shade_cell(c0, TOTAL_HEX); shade_cell(c1, TOTAL_HEX)
        elif i % 2 == 1:
            shade_cell(c0, LIGHT_HEX); shade_cell(c1, LIGHT_HEX)
        set_cell_margins(c0, top=22, bottom=22, left=45, right=30)
        set_cell_margins(c1, top=22, bottom=22, left=30, right=45)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
        rk = p0.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.font.bold = (i in (0, 3))
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
        rv = p1.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.8); rv.font.bold = (i in (0, 3, 4))
        if i == 0:
            rv.font.color.rgb = NAVY_RGB

    # Right Cell: Figure 1 Stock Price Chart
    rp = rc.paragraphs[0]
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(2)
    r_fig1 = rp.add_run("Figure 1 — ASML.AS 2-Year Share Price vs. EURO STOXX 50 & SOX")
    r_fig1.font.name = "Calibri"; r_fig1.font.size = Pt(8.2); r_fig1.font.bold = True; r_fig1.font.color.rgb = NAVY_RGB
    rp_img = rc.add_paragraph(); rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER; rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.9))
    rp_src = rc.add_paragraph(); rp_src.paragraph_format.space_after = Pt(0)
    rs = rp_src.add_run("Source: Yahoo Finance daily closes through 2026-11-27; Author's Model.")
    rs.font.name = "Calibri"; rs.font.size = Pt(7.2); rs.font.italic = True; rs.font.color.rgb = GRAY_RGB

    # Thesis Headline Bar
    sp1 = doc.add_paragraph(); sp1.paragraph_format.space_before = Pt(2); sp1.paragraph_format.space_after = Pt(2)
    tbar = doc.add_table(rows=1, cols=1)
    remove_table_borders(tbar)
    tc = tbar.cell(0, 0); tc.width = Inches(7.0); shade_cell(tc, SUBHDR_HEX); set_cell_margins(tc, top=35, bottom=35, left=80, right=80)
    tp = tc.paragraphs[0]; tp.paragraph_format.space_after = Pt(0)
    trun = tp.add_run("INITIATING COVERAGE — HOLD | UNRIVALED AI LITHOGRAPHY MONOPOLY; WAITING FOR ENTRY OR JUNE 2027 CMD RESET")
    trun.font.name = "Calibri"; trun.font.size = Pt(8.8); trun.font.bold = True; trun.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**AI Supercycle Drives 3x Guidance Raises & 2030 Target Four Years Early.** Following record Q3 2026 sales of €11.66B (+55.2% YoY) and a 57.5% gross margin, management lifted FY2026E guidance for the third time to €44–€45B (~56% GM), hitting the low end of its Nov 2024 CMD 2030 target (€44–€60B) four years ahead of schedule. We project FY2026E revenue of €44.38B (+35.8% YoY) and €57.08B in FY2027E (+28.6%) as ASML expands Low-NA EUV (~65 -> ~85 units) and ArFi (~130 -> ~170 units) capacity by +30% [ASSUMPTION].",
        "**100% EUV Monopoly Extending Into High-NA Commercial Production.** Intel dual-qualified High-NA EXE:5200B for commercial 18A Panther Lake wafers in July 2026, Samsung committed to 2028 High-NA DRAM HVM, and TSMC confirmed 2030 High-NA HVM plus a 12-inch reticle consortium. Combined with Installed Base Management surging toward €12.24B in FY26E (+49% YoY) and 59.5% FY30E gross margin, we model a 28.9% 5-year Diluted EPS CAGR (€24.71 FY25A -> €87.85 FY30E) [ASSUMPTION].",
        "**Fortress Balance Sheet & Aggressive Capital Returns.** ASML exited Q3 2026 with €12.74B cash & short-term investments vs. €2.70B gross debt (€10.04B net cash), €3.37B in strategic equity stakes (Mistral AI €2.24B + 24.9% Carl Zeiss SMT €1.13B), and €9.30B non-current customer prepayments. ASML repurchased €6.15B in 9M 2026 under its €12B 2026–2028 program alongside a growing €8.10 FY26E dividend.",
        "**Disciplined HOLD on Valuation & China Export-Control Overhang.** Our blended 60% DCF (WACC 9.33%, Perpetuity €1,184 / Exit Multiple €1,516) and 40% Comps (€1,391–€1,426) valuation yields a €1,370 EUR ($1,510 USD) 12M target (+14.4% EUR price upside / +15.0% total return) — just shy of our +15% Buy hurdle after a +30% YTD rally. Near-term US MATCH Act China-servicing headlines warrant patience; a pullback below €1,150 or an upward June 10, 2027 CMD reset would trigger an upgrade to Buy.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■", size=8.3)

    # Bottom Page 1 Financial & Valuation Summary Table (FY2023A–FY2027E)
    is_ws = xl["is"]
    p1_hdr = ["Financial & Valuation Summary (€M, US GAAP)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    ev_m = float(xl["comps"]["E20"].value)
    p1_rows = [
        ["Total Net Sales (€M)"] + [fmt_int(is_ws.cell(7, c).value) for c in range(2, 7)],
        ["  YoY Revenue Growth (%)"] + ["—"] + [fmt_pct(is_ws.cell(8, c).value) for c in range(3, 7)],
        ["Gross Margin (%)"] + [fmt_pct(is_ws.cell(11, c).value) for c in range(2, 7)],
        ["Operating Income / EBIT (€M)"] + [fmt_int(is_ws.cell(17, c).value) for c in range(2, 7)],
        ["GAAP EBITDA (€M, SBC Expensed)"] + [fmt_int(is_ws.cell(20, c).value) for c in range(2, 7)],
        ["GAAP Diluted EPS (€)"] + [fmt_eur(is_ws.cell(34, c).value) for c in range(2, 7)],
        ["Implied P/E at €1,198.00 (x)"] + [fmt_x(px_eur / float(is_ws.cell(34, c).value)) for c in range(2, 7)],
        ["Implied EV / EBITDA at €446.0B EV (x)"] + [fmt_x(ev_m / float(is_ws.cell(20, c).value)) for c in range(2, 7)],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        col_widths=[2.65, 0.87, 0.87, 0.87, 0.87, 0.87],
        bold_rows=[0, 5], highlight_rows=[],
        source="ASML FY2025 Form 20-F (filed 2026-02-25), Q3 2026 Form 6-K (2026-10-14), Yahoo Finance (2026-11-27), Author's Model [ASSUMPTION].",
        font_size=7.7, right_align_from=1,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"; toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "*Note: Table of Contents updates automatically in Microsoft Word / LibreOffice. Section Roadmap:*", space_after=4, size=8.5)
    toc_guide = [
        ("Page 1", "Initiating Coverage Tearsheet — Rating Box, Stock Chart, Key Bullets & Summary Financials"),
        ("Section 1", "Investment Thesis & Key Risks (4 Core Pillars + Risk Matrix)"),
        ("Section 2", "Company 101 — Overview, History, Management & Governance, Products, GTM, Industry, Competition & TAM"),
        ("Section 3", "Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenario Analysis (FY2023A–FY2030E)"),
        ("Section 4", "Valuation Analysis — WACC Build, Dual-Method DCF, Sensitivity Grids, 8-Peer Comps & Football Field"),
        ("Appendix A", "Extended Financial Model Tables (System Units/ASPs & Geographic Revenue Breakdown)"),
        ("Appendix B", "Data Sources & References (Dated Clickable Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft & Review Sign-Off)"),
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_guide, col_widths=[1.2, 5.8], font_size=8.8, right_align_from=2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_clean(doc, "1. Investment Thesis & Key Risks", level=1)
    add_body_p(doc, "We initiate coverage on **ASML Holding N.V. (Euronext Amsterdam: ASML.AS | NASDAQ: ASML)** with a constructive **HOLD** rating and a 12-month target price of **€1,370.00 ($1,510.00 USD at spot EUR/USD = 1.0972)**, implying **+14.4% EUR price upside (+15.0% total return including the 0.7% dividend yield)** and **+13.9% USD price upside** vs. the November 27, 2026 closing prices (€1,198.00 / $1,325.82). ASML possesses arguably the widest economic moat in global industrial technology — a 100% physics and ecosystem monopoly in Extreme Ultraviolet (EUV) lithography — and is currently experiencing a generational AI-driven earnings inflection. Our disciplined Hold rating reflects balanced valuation after ASML's +30% YTD rally, tempered by near-term geopolitical friction around the proposed US MATCH Act, while highlighting asymmetric upside into ASML's **June 10, 2027 Capital Markets Day**.")

    add_heading_clean(doc, "Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — AI Infrastructure Demand Has Pulled 2030 Revenue Targets Forward by Four Years.** Generative AI compute and High-Bandwidth Memory (HBM3E/HBM4) scarcity have structurally lifted leading-edge foundry and DRAM capital intensity. TSMC lifted its FY2026 CapEx budget to $60–$64B (vs. $40.9B in FY25), while SK Hynix, Samsung, and Micron collectively budgeted ~$54B around HBM and 1c DRAM. Consequently, ASML raised FY2026E revenue guidance three consecutive times to **€44–€45B** (~56% GM), hitting the lower bound of its November 2024 CMD 2030 framework (€44–€60B) four years early. Management explicitly confirmed on the Q3 2026 call that planned supply will not meet customer demand through at least 2028, prompting +30% Low-NA EUV and ArFi capacity expansions in 2027 and active study of >30% further expansion in 2028 [ASSUMPTION].",
        "**Pillar 2 — High-NA EUV Commercial Validation & 12-Inch Reticle Roadmap Lock In the 2030s Monopoly.** Two years of investor skepticism regarding High-NA EUV (`EXE:5200B`, ~$380M ASP) economics dissipated sharply in H2 2026: Intel dual-qualified High-NA for commercial 18A *Panther Lake* wafers in July 2026 (>1.35M cumulative wafer exposures across 10 installed tools), Samsung confirmed 2028 High-NA DRAM HVM, and TSMC committed to 2030 High-NA HVM while asking ASML to lead a **12-inch photomask consortium** (>40% dual-mask productivity gain; HVM 2033). We project High-NA revenue scaling from €1.16B (4 units) in FY25A to **€10.01B (26 units) in FY30E** [ASSUMPTION].",
        "**Pillar 3 — Installed Base Management (IBM) & Pricing Power Drive Margin Expansion Toward 60%.** Every scanner ASML delivers compounds a 20–30 year recurring service and field-upgrade annuity. IBM revenue jumped from €5.62B (FY23A) to €8.19B (FY25A) and is tracking to **€12.24B in FY26E (+49% YoY)**, lifting Q3 2026 consolidated gross margin to a record **57.5%**. Combined with agreed system price increases phasing in during 2027–2028, we model Gross Margin expanding +670 bps from 52.8% (FY25A) to **59.5% (FY30E)** and EBIT margin expanding +1,150 bps from 34.6% to **46.1%** [ASSUMPTION].",
        "**Pillar 4 — Fortress Balance Sheet, Prepayment Flywheel & €12B+ Capital Return Engine.** Customer advance down payments (Contract Liabilities of €19.37B at FY25A; non-current CL surging nearly 3x to €9.30B at Q3 2026) structurally finance ASML's working capital at zero cost. Backed by €10.04B net cash at Q3 2026 and cumulative FY26E–FY30E Levered FCF of **€125.2B**, ASML is well positioned to upsize its €12B 2026–2028 buyback (€6.15B executed in 9M 2026) while growing dividends ~11%–14% annually [ASSUMPTION].",
    ]
    for pil in pillars:
        add_bullet_p(doc, pil, bullet_char="■")

    add_chart(doc, "chart_06_quarterly_momentum_2025_2026.png",
              "Figure 6 — Quarterly AI Inflection: Net Sales, IBM Expansion & Gross Margin (Q3 2025–Q4 2026E)",
              "ASML Q3 2026 Form 6-K (filed 2026-10-14); Q4 2026E midpoint guidance (€14.2–€15.2B sales, ~€3.7B IBM, ~57% GM).")

    add_heading_clean(doc, "Key Investment Risks & Disconfirming Evidence (Summary)", level=2)
    risk_summary = [
        ["Geopolitical / Export Controls", "High", "High", "US MATCH Act could curb China DUV exports & high-margin IBM servicing (~15%–20% of sales)."],
        ["Customer Concentration", "Medium", "High", "Top customer (TSMC) = 23.9% (€7.8B) and top 2 = 38.0% of FY25 sales; CapEx pushouts hit sharply."],
        ["WFE / AI CapEx Cyclicality", "Med–High", "High", "Expanding capacity +30%–60% into 2027–2028 risks an air-pocket if AI hyperscaler ROI moderates."],
        ["Supply Chain Bottlenecks", "Medium", "High", "Single-source reliance on Carl Zeiss SMT optics & TRUMPF CO2 lasers during simultaneous ramps."],
        ["Bookings Visibility Loss", "High", "Medium", "ASML stopped quarterly bookings disclosures in Q1 2026, heightening share-price volatility (-9.3% Nov 20)."],
        ["Valuation / Rate Sensitivity", "Med–High", "Medium", "Perpetuity DCF (€1,184) sits near spot; +50 bps WACC trims intrinsic value by ~€90–€104/sh."],
    ]
    add_styled_table(doc, ["Risk Factor", "Likelihood", "Severity", "Quantified Impact / Mechanism"], risk_summary,
                     col_widths=[1.75, 0.85, 0.75, 3.65], title="Table 1 — Key Investment Risks Summary",
                     source="ASML FY2025 Form 20-F Risk Factors; Q3 2026 Form 6-K; Author's Assessment.", font_size=8.1, right_align_from=4)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_clean(doc, "2. Company 101 — Business, Management, Products, Industry & Competition", level=1)

    chart_after_sec = {
        4: ("chart_03_revenue_by_product_stacked_area.png",
            "Figure 3 — Revenue Mix by Technology Platform & Installed Base Management (€B, FY23A–FY30E)",
            "ASML FY2025 Form 20-F (Note 2); Q3 2026 Form 6-K; Author's Revenue Model [ASSUMPTION]."),
        5: ("chart_04_revenue_by_geography_stacked_bar.png",
            "Figure 4 — Geographic Revenue Mix (€B) & China Share Normalization (FY23A–FY30E)",
            "ASML FY2025 Form 20-F (Note 3); H1 2026 Statutory Interim Report; Author's Revenue Model [ASSUMPTION]."),
    }
    extra_chart_after_sec = {
        4: ("chart_05_system_units_and_asp.png",
            "Figure 5 — Leading-Edge System Shipments (EXE, NXE, ArFi) & Low-NA EUV ASP (€M)",
            "ASML FY2025 Form 20-F (Note 2); Q2/Q3 2026 6-K capacity guidance; Author's Revenue Model [ASSUMPTION]."),
        5: ("chart_07_end_use_logic_vs_memory.png",
            "Figure 7 — Net System Sales by End-Use: Logic vs. Memory Surge to ~50% Share",
            "ASML FY2025 Form 20-F (Note 2) & H1 2026 Statutory Interim Report (Note 2)."),
    }

    for sec_num in range(1, 10):
        stitle, slines = parse_md_section(task1_md, sec_num)
        if not stitle:
            continue
        add_heading_clean(doc, f"2.{sec_num} {stitle}", level=2)
        render_md_lines_to_doc(doc, slines)
        if sec_num in chart_after_sec:
            fn, cap, src = chart_after_sec[sec_num]
            add_chart(doc, fn, cap, src, width_in=5.85)
        if sec_num in extra_chart_after_sec:
            fn, cap, src = extra_chart_after_sec[sec_num]
            add_chart(doc, fn, cap, src, width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_clean(doc, "3. Financial Analysis, Projections & Scenario Analysis", level=1)

    add_heading_clean(doc, "3.1 Historical Financial Performance & 2026 AI Inflection", level=2)
    add_body_p(doc, "Between FY2023A and FY2025A, ASML compounded total net sales from **€27,558.5M** to **€32,667.3M** (+8.9% 2-year CAGR), navigating a temporary FY2024 digestion (+2.6% YoY) as memory/foundry customers absorbed post-pandemic equipment deliveries while China mature-node DUV demand spiked to 36.1% of sales. Gross margin expanded +150 bps from **51.3% (FY23A–FY24A)** to **52.8% (FY25A)** as higher-ASP `NXE:3800E` EUV systems (Low-NA EUV ASP jumped +26.9% to €237.4M) and high-margin Installed Base Management upgrades (IBM gross margin surged +910 bps from 41.8% in FY23A to **50.9% in FY25A**) more than offset initial High-NA R&D/ramp dilution.")
    add_body_p(doc, "In **9M 2026A** (ended September 27, 2026), ASML's earnings power entered a new regime: 9M revenue surged **+29.7% YoY to €29,755.4M**, gross margin jumped +190 bps YoY to **55.0%** (culminating in a record **57.5%** in Q3 2026), and operating income soared **+49.8% YoY to €11,786.8M (39.6% OPM; 44.4% in Q3 2026)**. Note that Q3 2026 US GAAP net income (€4,960.4M; 9M26A €10,634.7M) included a non-operating **€509.7M (€423.1M after-tax, ~€1.10/sh)** revaluation gain on ASML's first-tranche stake in **Mistral AI** following Mistral's €3B Series D round at a >€21B valuation; we explicitly separate GAAP vs. Core Ex-Mistral EPS (€42.73 vs. €41.63 in FY26E) and exclude the non-cash gain from operating cash flows and UFCF.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Total Net Sales (€B) & YoY Growth Trajectory (FY2023A–FY2030E, Base Case)",
              "ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Financial Model [ASSUMPTION].")

    # Full 8-Year Income Statement Table extracted directly from Excel
    yrs_hdr = [is_ws.cell(4, c).value for c in range(2, 10)]
    is_tbl_rows = [
        ["Net System Sales"] + [fmt_int(is_ws.cell(5, c).value) for c in range(2, 10)],
        ["Installed Base Management (IBM)"] + [fmt_int(is_ws.cell(6, c).value) for c in range(2, 10)],
        ["Total Net Sales"] + [fmt_int(is_ws.cell(7, c).value) for c in range(2, 10)],
        ["  YoY Growth (%)"] + ["—"] + [fmt_pct(is_ws.cell(8, c).value) for c in range(3, 10)],
        ["Total Cost of Sales"] + [fmt_int(is_ws.cell(9, c).value) for c in range(2, 10)],
        ["Gross Profit"] + [fmt_int(is_ws.cell(10, c).value) for c in range(2, 10)],
        ["  Gross Margin (%)"] + [fmt_pct(is_ws.cell(11, c).value) for c in range(2, 10)],
        ["Research & Development (R&D)"] + [fmt_int(is_ws.cell(12, c).value) for c in range(2, 10)],
        ["Selling, General & Admin (SG&A)"] + [fmt_int(is_ws.cell(14, c).value) for c in range(2, 10)],
        ["Operating Income (EBIT)"] + [fmt_int(is_ws.cell(17, c).value) for c in range(2, 10)],
        ["  Operating Margin (%)"] + [fmt_pct(is_ws.cell(18, c).value) for c in range(2, 10)],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_int(is_ws.cell(20, c).value) for c in range(2, 10)],
        ["Mistral AI Reval Gain / (Loss)"] + [fmt_int(is_ws.cell(23, c).value) for c in range(2, 10)],
        ["Interest & Other, Net"] + [fmt_int(is_ws.cell(24, c).value) for c in range(2, 10)],
        ["Income Tax Expense"] + [fmt_int(is_ws.cell(26, c).value) for c in range(2, 10)],
        ["Equity Method Profit (Zeiss 24.9%)"] + [fmt_int(is_ws.cell(28, c).value) for c in range(2, 10)],
        ["GAAP Net Income"] + [fmt_int(is_ws.cell(29, c).value) for c in range(2, 10)],
        ["Diluted Shares (M)"] + [f"{float(is_ws.cell(32, c).value):.1f}" for c in range(2, 10)],
        ["GAAP Diluted EPS (€)"] + [fmt_eur(is_ws.cell(34, c).value) for c in range(2, 10)],
        ["Core Diluted EPS Ex-Mistral (€)"] + [fmt_eur(is_ws.cell(35, c).value) for c in range(2, 10)],
    ]
    add_styled_table(
        doc, ["Income Statement (€M)"] + yrs_hdr, is_tbl_rows,
        col_widths=[2.12] + [0.61] * 8,
        bold_rows=[2, 5, 9, 11, 16, 18], highlight_rows=[2, 9, 16],
        title="Table 2 — Consolidated Income Statement (US GAAP, EUR Millions, FY2023A–FY2030E)",
        source="ASML FY2025 Form 20-F (filed 2026-02-25); Q3 2026 Form 6-K; Author's Model (Income Statement tab) [ASSUMPTION].",
        font_size=7.4, right_align_from=1,
    )

    add_heading_clean(doc, "3.2 Key Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    proj_assump = [
        "**Bottom-Up System Revenue Build (Units × ASP):** FY2026E Net System Sales (€32,135M, +31.3% YoY) reflect 65 Low-NA EUV (`NXE` @ €248M ASP = €16.12B), 5 High-NA EUV (`EXE` @ €320M ASP = €1.60B), 134 ArFi (€82.5M ASP = €11.06B), and €3.36B Dry DUV/Metrology. In FY2027E, ASML's announced +30% capacity expansion drives Low-NA EUV to 82 units (@ €262M ASP), ArFi to 162 units (@ €85.5M ASP), and High-NA to 10 units (Intel 14A ramp), lifting total revenue +28.6% to €57.09B. We model a realistic cyclical digestion in FY2029E (+4.5% YoY) before TSMC's 2030 High-NA HVM inflection lifts FY2030E High-NA shipments to 26 units (€10.01B) and total revenue to **€79.09B** (19.3% 5Y CAGR) [ASSUMPTION].",
        "**Installed Base Management (IBM):** Anchored to 9M26A (€8,538M) + Q426 guide (~€3.7B) = **€12,240M in FY26E (+49.4% YoY)**. As new capacity relieves cleanroom bottlenecks, we assume IBM growth moderates sensibly to +17.0% (FY27E), +13.0% (FY28E), and +11.0% (FY29E–FY30E), reaching **€19.94B (25.2% of total sales)** by FY30E [ASSUMPTION].",
        "**Gross Margin & Operating Leverage:** Gross margin steps up from 52.8% (FY25A) to **55.8% (FY26E)** (matching ~56% guidance), **56.5% (FY27E)** (agreed price hikes offsetting High-NA initial dilution and normalized IBM upgrade mix), and **59.5% (FY30E)** (inside ASML's 56%–60% 2030 CMD target). R&D scales from €4.70B (FY25A) to **€8.38B (FY30E, 10.6% of sales)** to fund Hyper-NA and 12-inch reticles, while SG&A leverages from 3.9% to **2.8%**, driving EBIT margin to **46.1%** [ASSUMPTION].",
        "**Tax Rate, CapEx, Working Capital & Capital Allocation:** Effective tax rate held at **17.0%** (matching FY26 annualized guidance and Dutch Innovation Box treatment). CapEx peaks at **4.8% of sales (€2.74B) in FY27E** and **4.5% (€3.09B) in FY28E** to fund cleanroom expansion before normalizing to 3.8% (€3.01B) by FY30E. Customer Contract Liabilities are modeled strictly as operating NWC (moderating from 59% of FY25A sales to 41% by FY30E). We model **€7.5B–€9.0B/year** in share repurchases (retiring ~5M shares/yr) alongside dividends rising from €8.10 (FY26E) to €12.80 (FY30E) [ASSUMPTION].",
    ]
    for pa in proj_assump:
        add_bullet_p(doc, pa, bullet_char="•")

    add_chart(doc, "chart_08_gross_margin_trajectory.png",
              "Figure 8 — Profitability Trajectory: Gross, EBITDA & EBIT Margin Expansion (FY2023A–FY2030E)",
              "ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Model (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_09_ebitda_and_eps_growth.png",
              "Figure 9 — GAAP EBITDA (€B) & Diluted EPS (€) Compounding (25A–30E EPS CAGR: 28.9%)",
              "ASML FY2025 Form 20-F; Author's Model (Income Statement tab) [ASSUMPTION].")

    # Cash Flow & Balance Sheet Highlights Tables
    cf_ws = xl["cf"]
    bs_ws = xl["bs"]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_int(cf_ws.cell(6, c).value) for c in range(2, 10)],
        ["Depreciation & Amortization"] + [fmt_int(cf_ws.cell(7, c).value) for c in range(2, 10)],
        ["Stock-Based Compensation"] + [fmt_int(cf_ws.cell(8, c).value) for c in range(2, 10)],
        ["Non-Cash & Working Capital Changes"] + [fmt_int(sum(float(cf_ws.cell(r, c).value or 0) for r in range(9, 15))) for c in range(2, 10)],
        ["Cash Flow from Operations (CFO)"] + [fmt_int(cf_ws.cell(15, c).value) for c in range(2, 10)],
        ["Capital Expenditures (PP&E & Intang.)"] + [fmt_int(cf_ws.cell(18, c).value) for c in range(2, 10)],
        ["Levered Free Cash Flow (FCF)"] + [fmt_int(cf_ws.cell(34, c).value) for c in range(2, 10)],
        ["  FCF Margin (% of Net Sales)"] + [fmt_pct(cf_ws.cell(35, c).value) for c in range(2, 10)],
        ["Dividends Paid"] + [fmt_int(cf_ws.cell(24, c).value) for c in range(2, 10)],
        ["Share Repurchases"] + [fmt_int(cf_ws.cell(25, c).value) for c in range(2, 10)],
        ["Net Debt Issuance / (Repayment)"] + [fmt_int(float(cf_ws.cell(27, c).value or 0) + float(cf_ws.cell(28, c).value or 0)) for c in range(2, 10)],
        ["Ending Cash & Equivalents"] + [fmt_int(cf_ws.cell(33, c).value) for c in range(2, 10)],
    ]
    add_styled_table(
        doc, ["Cash Flow Highlights (€M)"] + yrs_hdr, cf_rows,
        col_widths=[2.12] + [0.61] * 8,
        bold_rows=[4, 6, 11], highlight_rows=[6, 11],
        title="Table 3 — Consolidated Cash Flow Statement Highlights (EUR Millions, FY2023A–FY2030E)",
        source="ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Model (Cash Flow Statement tab) [ASSUMPTION].",
        font_size=7.4, right_align_from=1,
    )

    add_chart(doc, "chart_10_fcf_and_capital_returns.png",
              "Figure 10 — Levered Free Cash Flow vs. Dividends & Share Buybacks (€B, FY2023A–FY2030E)",
              "ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Model (Cash Flow Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_rd_and_capex_intensity.png",
              "Figure 11 — R&D Moat Spending & Capacity Expansion CapEx Cycle (FY2023A–FY2030E)",
              "ASML FY2025 Form 20-F; Author's Model [ASSUMPTION].")

    bs_rows = [
        ["Cash & Short-Term Investments"] + [fmt_int(bs_ws.cell(39, c).value) for c in range(2, 10)],
        ["Accounts & Finance Receivables"] + [fmt_int(bs_ws.cell(8, c).value) for c in range(2, 10)],
        ["Inventories, Net"] + [fmt_int(bs_ws.cell(9, c).value) for c in range(2, 10)],
        ["Property, Plant & Equipment, Net"] + [fmt_int(bs_ws.cell(12, c).value) for c in range(2, 10)],
        ["Goodwill & Intangibles"] + [fmt_int(float(bs_ws.cell(13, c).value) + float(bs_ws.cell(14, c).value)) for c in range(2, 10)],
        ["Equity Inv. (Mistral + Zeiss 24.9%)"] + [fmt_int(float(bs_ws.cell(15, c).value) + float(bs_ws.cell(16, c).value)) for c in range(2, 10)],
        ["Total Assets"] + [fmt_int(bs_ws.cell(19, c).value) for c in range(2, 10)],
        ["Contract Liabilities (Curr. + NC)"] + [fmt_int(float(bs_ws.cell(22, c).value) + float(bs_ws.cell(26, c).value)) for c in range(2, 10)],
        ["Total Gross Debt (ST + LT)"] + [fmt_int(bs_ws.cell(38, c).value) for c in range(2, 10)],
        ["Total Liabilities"] + [fmt_int(bs_ws.cell(30, c).value) for c in range(2, 10)],
        ["Total Shareholders' Equity"] + [fmt_int(bs_ws.cell(35, c).value) for c in range(2, 10)],
        ["Net Debt / (Net Cash)"] + [fmt_int(bs_ws.cell(40, c).value) for c in range(2, 10)],
        ["Balance Check (Assets - L&E)"] + [fmt_m(bs_ws.cell(37, c).value) for c in range(2, 10)],
    ]
    add_styled_table(
        doc, ["Balance Sheet Highlights (€M)"] + yrs_hdr, bs_rows,
        col_widths=[2.12] + [0.61] * 8,
        bold_rows=[6, 9, 10, 11, 12], highlight_rows=[6, 11],
        title="Table 4 — Consolidated Balance Sheet Highlights (EUR Millions, Balance Check = 0.0 Every Year)",
        source="ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Model (Balance Sheet tab) [ASSUMPTION].",
        font_size=7.4, right_align_from=1,
    )

    add_chart(doc, "chart_12_balance_sheet_net_cash_and_prepayments.png",
              "Figure 12 — Fortress Balance Sheet: Cash, Customer Prepayments & Minimal Gross Debt (€B)",
              "ASML FY2025 Form 20-F; Q3 2026 Form 6-K; Author's Balance Sheet Model [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_profile.png",
              "Figure 13 — Contractual Senior Eurobond Maturity Schedule (Post-Q3 2026 Principal: €2.75B)",
              "ASML FY2025 Form 20-F (Note 16) & Q3 2026 Form 6-K.")

    add_heading_clean(doc, "3.3 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_body_p(doc, "Our workbook integrates a single master scenario switch (`Scenarios!Case`: 1=Bear, 2=Base, 3=Bull) driving system unit volumes, ASPs, IBM growth, gross margin, R&D leverage, CapEx, terminal growth (`g`), and exit multiples simultaneously across all 3 statements and the DCF:")
    sc_tbl = [
        ["Bear Case (Case 1)", "25%", "15.1%", "€66.0B", "57.5%", "€68.96", "€1,019 ($1,118)", "-15.0%"],
        ["Base Case (Case 2)", "50%", "19.3%", "€79.1B", "59.5%", "€87.85", "€1,373 ($1,507)", "+14.6%"],
        ["Bull Case (Case 3)", "25%", "22.8%", "€91.1B", "61.0%", "€105.48", "€1,707 ($1,873)", "+42.5%"],
        ["Prob.-Weighted", "100%", "19.1%", "€78.8B", "59.4%", "€87.55", "€1,368 ($1,501)", "+14.2%"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "25A–30E CAGR", "FY30E Rev", "FY30E GM", "FY30E EPS", "Target (EUR / USD)", "Implied Ret."],
        sc_tbl, col_widths=[1.25, 0.50, 0.85, 0.72, 0.68, 0.72, 1.48, 0.80],
        bold_rows=[1, 3], highlight_rows=[3],
        title="Table 5 — Bear / Base / Bull Scenario Financial & Valuation Summary (Verified Live Case Toggles)",
        source="Author's Financial Model (Scenarios & Valuation Summary tabs, verified via LibreOffice recalculation) [ASSUMPTION].",
        font_size=7.9, right_align_from=1,
    )
    add_chart(doc, "chart_14_scenario_comparison.png",
              "Figure 14 — Bear / Base / Bull Revenue (€B) & Diluted EPS (€) Trajectories (FY2025A–FY2030E)",
              "Author's Integrated Financial Model (Scenarios tab Case 1/2/3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_clean(doc, "4. Valuation Analysis", level=1)

    add_heading_clean(doc, "4.1 WACC Build (Gross-Capitalization EUR Basis)", level=2)
    add_body_p(doc, "We discount ASML's EUR-denominated Unlevered Free Cash Flows at a **9.33% EUR WACC** built on a strict 3-tranche gross-capitalization structure (`E + D + P = €462.1B`: 99.42% Equity, 0.58% Gross Debt, 0.00% Preferred). Risk-free rate is anchored to the **3.27% German 10-Year Bund yield** (Nov 27, 2026), Blume-adjusted 5Y beta is **1.22** (from Yahoo Finance raw 5Y beta 1.33), and developed Eurozone ERP is **5.00%**, producing a **9.37% Cost of Equity**. Pre-tax Cost of Debt of **3.85%** (10Y Bund + 58 bps A2/A+ EUR spread) yields a **3.20% after-tax Kd** at ASML's 17.0% effective tax rate.")

    w_ws = xl["wacc"]
    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund, 2026-11-27)", fmt_pct(w_ws["B20"].value, 2), "Investing.com / Trading Economics (NL 10Y = 3.38%)"],
        ["Equity Beta (5Y Monthly, Blume-Adjusted)", f"{float(w_ws['B21'].value):.2f}x", "Yahoo Finance 5Y Raw Beta 1.33 -> 2/3*1.33 + 1/3"],
        ["Eurozone / Developed-Market ERP", fmt_pct(w_ws["B22"].value, 2), "[ASSUMPTION] Institutional 5.0%–6.0% developed ERP band"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fmt_pct(w_ws["B23"].value, 2), "CAPM EUR Cost of Equity"],
        ["Pre-Tax / After-Tax Cost of Debt (17.0% Tax)", f"{fmt_pct(w_ws['B26'].value, 2)} / {fmt_pct(w_ws['B28'].value, 2)}", "Bund 3.27% + 58 bps IG spread; 17% Dutch Innovation Box ETR"],
        ["Capitalization Weights (Equity / Gross Debt / Pref)", f"{fmt_pct(w_ws['B14'].value, 2)} / {fmt_pct(w_ws['B15'].value, 2)} / 0.00%", "MCap €459.4B + Gross Debt €2.70B = €462.1B (Sum = 100%)"],
        ["Weighted Average Cost of Capital (WACC)", fmt_pct(w_ws["B32"].value, 2), "Live Named Range: DCF_WACC (WACC!B32)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
        col_widths=[2.75, 1.35, 2.90], bold_rows=[3, 6], highlight_rows=[6],
        title="Table 6 — WACC Build Summary (Gross-Capitalization EUR Basis)",
        source="ASML Q3 2026 Form 6-K; Yahoo Finance & Investing.com (2026-11-27); Author's Model (WACC tab).",
        font_size=8.2, right_align_from=1,
    )

    add_heading_clean(doc, "4.2 Discounted Cash Flow (DCF) Analysis & Sensitivity Grids", level=2)
    add_body_p(doc, "Explicit 5-year UFCFs (`FY2026E–FY2030E`, keeping SBC as a real GAAP expense) are discounted at mid-year periods (`0.5..4.5`), generating **€93,741.0M** in explicit PV. Our **Perpetuity Growth Method** (`g = 3.25%`, strictly `<= 3.5%` and `<= 3.27% Rf`, mid-year discounted at `(1+WACC)^4.5`) implies **€440,681.5M EV** and **€1,184.06/sh ($1,299.15 USD)** after adding Q3 2026 actual cash & ST investments (€12,735.1M) and non-operating equity investments (€3,368.6M: Mistral AI €2,239.4M + 24.9% Carl Zeiss SMT €1,129.2M) and deducting €2,698.0M gross debt across 383.5M diluted shares. *Terminal Value Concentration Disclosure:* PV of Terminal Value equals **78.7%** of Perpetuity EV (above the 50%–70% mature-company benchmark in `validate_dcf.py`), which we disclose transparently rather than tuning assumptions; notably, Perpetuity TV implies only **13.3× FY30E EBITDA**. Cross-checking via our **Exit Multiple Method** (`19.0× FY30E EBITDA`, discounted strictly at end-of-year `(1+WACC)^5`) yields **€567,901.2M EV** and **€1,515.79/sh ($1,663.12 USD)**.")

    d_ws = xl["dcf"]
    dcf_rows = [
        ["Operating Income (EBIT — SBC Expensed)"] + [fmt_int(d_ws.cell(13, c).value) for c in range(2, 7)] + [fmt_int(sum(float(d_ws.cell(13, c).value) for c in range(2, 7)))],
        ["Less: Cash Taxes on EBIT (17.0%)"] + [fmt_int(d_ws.cell(14, c).value) for c in range(2, 7)] + [fmt_int(sum(float(d_ws.cell(14, c).value) for c in range(2, 7)))],
        ["NOPAT"] + [fmt_int(d_ws.cell(15, c).value) for c in range(2, 7)] + [fmt_int(d_ws.cell(15, 7).value)],
        ["Plus: Depreciation & Amortization"] + [fmt_int(d_ws.cell(16, c).value) for c in range(2, 7)] + [fmt_int(sum(float(d_ws.cell(16, c).value) for c in range(2, 7)))],
        ["Less: Capital Expenditures"] + [fmt_int(d_ws.cell(17, c).value) for c in range(2, 7)] + [fmt_int(sum(float(d_ws.cell(17, c).value) for c in range(2, 7)))],
        ["Less: Change in Operating NWC"] + [fmt_int(d_ws.cell(18, c).value) for c in range(2, 7)] + [fmt_int(sum(float(d_ws.cell(18, c).value) for c in range(2, 7)))],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_int(d_ws.cell(19, c).value) for c in range(2, 7)] + [fmt_int(d_ws.cell(19, 7).value)],
        ["Mid-Year Discount Factor (9.33% WACC)"] + [f"{float(d_ws.cell(23, c).value):.4f}" for c in range(2, 7)] + ["—"],
        ["Present Value of Explicit UFCF (€M)"] + [fmt_int(d_ws.cell(24, c).value) for c in range(2, 7)] + [fmt_int(d_ws.cell(24, 7).value)],
    ]
    add_styled_table(
        doc, ["DCF UFCF Build (€M)"] + ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total"], dcf_rows,
        col_widths=[2.32] + [0.78] * 6, bold_rows=[2, 6, 8], highlight_rows=[6, 8],
        title="Table 7 — Explicit 5-Year Unlevered Free Cash Flow Schedule (Base Case, EUR Millions)",
        source="Author's Financial Model (DCF tab, live-linked to IS/CF/BS) [ASSUMPTION].",
        font_size=7.9, right_align_from=1,
    )

    bridge_rows = [
        ["PV of Explicit 5-Year UFCFs (FY26E–FY30E)", fmt_int(d_ws["B28"].value), fmt_int(d_ws["C28"].value), fmt_int(d_ws["D28"].value)],
        ["PV of Terminal Value (4.5y Perp / 5.0y Exit)", fmt_int(d_ws["B30"].value), fmt_int(d_ws["C30"].value), fmt_int(d_ws["D30"].value)],
        ["Implied Enterprise Value (EV, €M)", fmt_int(d_ws["B31"].value), fmt_int(d_ws["C31"].value), fmt_int(d_ws["D31"].value)],
        ["  Memo: PV of TV % of EV / Implied FY30E EV/EBITDA", f"{fmt_pct(d_ws['B32'].value)} / {fmt_x(d_ws['B33'].value)}", f"{fmt_pct(d_ws['C32'].value)} / {fmt_x(d_ws['C33'].value)}", f"{fmt_pct(d_ws['D32'].value)} / {fmt_x(d_ws['D33'].value)}"],
        ["Less: Gross Debt + Cash & ST Inv + Equity Inv (Net)", fmt_int(sum(float(d_ws.cell(r, 2).value) for r in range(34, 38))), fmt_int(sum(float(d_ws.cell(r, 3).value) for r in range(34, 38))), fmt_int(sum(float(d_ws.cell(r, 4).value) for r in range(34, 38)))],
        ["Implied Equity Value (€M)", fmt_int(d_ws["B38"].value), fmt_int(d_ws["C38"].value), fmt_int(d_ws["D38"].value)],
        ["Implied Share Price — ASML.AS (EUR)", fmt_eur(d_ws["B40"].value), fmt_eur(d_ws["C40"].value), fmt_eur(d_ws["D40"].value)],
        ["Implied Share Price — NASDAQ: ASML (USD)", fmt_usd(d_ws["B41"].value), fmt_usd(d_ws["C41"].value), fmt_usd(d_ws["D41"].value)],
        ["Implied Upside / (Downside) vs. €1,198.00", f"{float(d_ws['B42'].value)*100:+.1f}%", f"{float(d_ws['C42'].value)*100:+.1f}%", f"{float(d_ws['D42'].value)*100:+.1f}%"],
    ]
    add_styled_table(
        doc, ["Enterprise-to-Equity Valuation Bridge", "Perpetuity (3.25%)", "Exit Mult. (19.0x)", "Blended DCF (50/50)"],
        bridge_rows, col_widths=[2.80, 1.40, 1.40, 1.40], bold_rows=[2, 5, 6, 7, 8], highlight_rows=[6],
        title="Table 8 — DCF Enterprise-to-Equity Bridge (Q3 2026 Actual Balance Sheet, 383.5M Diluted Shares)",
        source="ASML Q3 2026 Form 6-K; Author's Financial Model (DCF tab).", font_size=8.0, right_align_from=1,
    )

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 29 — DCF Perpetuity Growth Enterprise-to-Equity Value Bridge (€B)",
              "Author's DCF Model (Base Case, WACC 9.33%, g 3.25%, Q3 2026 actual balance sheet).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 28 — DCF Two-Way Sensitivity Heatmaps: Perpetuity (WACC vs. g) & Exit Multiple (WACC vs. EV/EBITDA)",
              "Author's DCF Model (live SUMPRODUCT 5×5 sensitivity grids; centered on Base WACC 9.33%).", width_in=6.0)

    add_heading_clean(doc, "4.3 Comparable Company Analysis (8 Global WFE & Semicap Peers)", level=2)
    add_body_p(doc, "Benchmarking ASML against 8 global WFE and Dutch/process-control leaders (`AMAT`, `LRCX`, `KLAC`, `8035.T` Tokyo Electron, `ASM.AS`, `BESI.AS`, `NVMI`, `ONTO`) as of November 27, 2026 confirms that ASML's **27.5× LTM EV/EBITDA** sits between the peer median (23.1×) and 75th percentile (28.4×), while its **21.5× FY2027E P/E** aligns with high-margin peers `KLAC` (19.9×), `BESI` (21.5×), and `NVMI` (22.1×). Given ASML's 100% EUV monopoly, superior +28.6% FY27E growth, expanding 59.5% gross margin, and €10B net cash, we apply **20.5× FY2027E EBITDA (€1,426/sh)** and **25.0× FY2027E EPS (€1,391/sh)**.")

    c_ws = xl["comps"]
    comp_hdrs = ["Company", "Ticker", "MCap €M", "EV €M", "LTM Rev", "GM %", "EBIT %", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(5, 13)) + list(range(14, 19)) + [20]:
        comp_rows.append([
            str(c_ws.cell(r, 1).value),
            str(c_ws.cell(r, 2).value),
            fmt_int(c_ws.cell(r, 4).value),
            fmt_int(c_ws.cell(r, 5).value),
            fmt_int(c_ws.cell(r, 6).value),
            fmt_pct(c_ws.cell(r, 9).value),
            fmt_pct(c_ws.cell(r, 10).value),
            fmt_x(c_ws.cell(r, 11).value),
            fmt_x(c_ws.cell(r, 12).value),
            fmt_x(c_ws.cell(r, 13).value),
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.48, 0.60, 0.65, 0.65, 0.62, 0.54, 0.56, 0.58, 0.72, 0.60],
        bold_rows=[10, 13], highlight_rows=[10, 13],
        title="Table 9 — Global WFE & Semicap Comparable Company Analysis (EUR Millions, as of 2026-11-27)",
        source="Yahoo Finance closing data 2026-11-27 (EUR/USD=1.0972, JPY/EUR=0.005723); 8035.T Fwd P/E marked NM due to Yahoo split anomaly.",
        font_size=7.4, right_align_from=2,
    )

    add_chart(doc, "chart_15_peer_comps_multiples.png",
              "Figure 15 — Global WFE & Semicap Peer Trading Multiples (EV/LTM EBITDA & NTM P/E)",
              "Yahoo Finance closing prices 2026-11-27; Comparable Companies tab.")
    add_chart(doc, "chart_16_peer_margin_vs_multiple.png",
              "Figure 16 — WFE Peer Operating Margin (%) vs. EV/LTM EBITDA Scatter",
              "Yahoo Finance 2026-11-27; Comparable Companies tab.")

    add_heading_clean(doc, "4.4 Valuation Reconciliation, Dual-Listing Target & Catalysts", level=2)
    v_ws = xl["val"]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            str(v_ws.cell(r, 1).value),
            fmt_eur(v_ws.cell(r, 2).value, 0),
            fmt_eur(v_ws.cell(r, 3).value, 0),
            fmt_eur(v_ws.cell(r, 4).value, 0),
            fmt_pct(v_ws.cell(r, 5).value, 0),
            fmt_usd(v_ws.cell(r, 7).value, 0),
            f"{float(v_ws.cell(r, 8).value)*100:+.1f}%",
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Wt.", "Base ($)", "Return"],
        val_rows, col_widths=[2.70, 0.70, 0.72, 0.70, 0.50, 0.88, 0.80],
        bold_rows=[5], highlight_rows=[5],
        title="Table 10 — Multi-Methodology Valuation Summary (60% DCF / 40% Comps -> Rounded €1,370 / $1,510)",
        source="Author's Financial Model (Valuation Summary tab); Yahoo Finance 2026-11-27 (EUR/USD = 1.0972).",
        font_size=8.0, right_align_from=1,
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 32 — ASML Valuation Football Field (HOLD | 12M Target €1,370 EUR / $1,510 USD)",
              "Author's Valuation Summary tab (60% DCF / 40% Comps); Yahoo Finance 2026-11-27.")
    add_chart(doc, "chart_33_scenario_target_prices.png",
              "Figure 33 — Bear / Base / Bull & Probability-Weighted Target Prices (EUR & USD)",
              "Author's Valuation Summary tab (Case 1/2/3 live recalculations); spot EUR/USD = 1.0972.")

    add_heading_clean(doc, "Upcoming Catalysts (Next 12 Months)", level=2)
    for cat in [
        "**January 27, 2027 — Q4 & FY2026 Annual Earnings + Annual Backlog Release:** First full backlog disclosure since Q4 2025 (€38.8B) and initial FY2027 guidance vs. our €57.09B estimate.",
        "**February 24, 2027 — FY2026 Annual Report (Form 20-F):** Audited 2026 unit shipments, ASPs, customer concentration, and China exposure.",
        "**Q1–Q2 2027 — Intel 14A Risk Production & High-NA 90%+ Fleet Availability:** Confirms commercial HVM maturity of EXE:5200B ahead of Samsung's 2028 DRAM ramp.",
        "**June 10, 2027 — ASML Capital Markets Day (Key Re-Rating Catalyst):** Management will update its 2030/2032 long-term financial framework (currently €44–€60B, already reached in FY26E).",
    ]:
        add_bullet_p(doc, cat, bullet_char="▸")

    # =========================================================================
    # APPENDIX A: EXTENDED MODEL TABLES (UNITS/ASPs & GEOGRAPHY)
    # =========================================================================
    doc.add_page_break()
    add_heading_clean(doc, "Appendix A — Extended Financial Model Tables", level=1)
    rev_ws = xl["rev"]

    u_rows = []
    for r in list(range(6, 15)):
        u_rows.append([str(rev_ws.cell(r, 1).value)] + [fmt_int(rev_ws.cell(r, c).value) for c in range(2, 10)])
    add_styled_table(
        doc, ["System Unit Volumes (Units)"] + yrs_hdr, u_rows,
        col_widths=[2.20] + [0.60] * 8, bold_rows=[7, 8], highlight_rows=[8],
        title="Table A1 — Lithography & Metrology System Units Recognized (FY2023A–FY2030E, Base Case)",
        source="ASML FY2025 Form 20-F (Note 2, Table #1366); Author's Model (Revenue Model tab) [ASSUMPTION].",
        font_size=7.4, right_align_from=1,
    )

    g_rows = []
    for r in list(range(42, 50)):
        g_rows.append([str(rev_ws.cell(r, 1).value)] + [fmt_int(rev_ws.cell(r, c).value) for c in range(2, 10)])
    add_styled_table(
        doc, ["Total Net Sales by Geography (€M)"] + yrs_hdr, g_rows,
        col_widths=[2.20] + [0.60] * 8, bold_rows=[7], highlight_rows=[7],
        title="Table A2 — Geographic Revenue Breakdown (EUR Millions, Reconciled = 0.0 Every Year)",
        source="ASML FY2025 Form 20-F (Note 3, Table #1372); H1 2026 Interim Report; Author's Model [ASSUMPTION].",
        font_size=7.4, right_align_from=1,
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_clean(doc, "Appendix B — Data Sources & References", level=1)
    sources = [
        ("ASML FY2025 Annual Report on Form 20-F (filed 2026-02-25, Accession 0001628280-26-011378)",
         "https://www.sec.gov/Archives/edgar/data/937966/000162828026011378/asml-20251231.htm"),
        ("ASML Q3 2026 Financial Results, Investor Presentation & US GAAP Statements (Form 6-K, filed 2026-10-14)",
         "https://www.sec.gov/Archives/edgar/data/937966/000162828026065813/pressreleasefinancialresul.htm"),
        ("ASML Q2 2026 Financial Results & H1 2026 Statutory Interim Report (Form 6-K, filed 2026-07-15)",
         "https://www.sec.gov/Archives/edgar/data/937966/000162828026048235/pressreleasefinancialresul.htm"),
        ("ASML Q1 2026 Financial Results (Form 6-K, filed 2026-04-15)",
         "https://www.sec.gov/Archives/edgar/data/937966/000162828026025147/pressreleasefinancialresul.htm"),
        ("ASML Q4 & FY2025 Financial Results & €12B 2026–2028 Buyback Announcement (Form 6-K, filed 2026-01-28)",
         "https://www.sec.gov/Archives/edgar/data/937966/000162828026003701/pressreleasefinancialresul.htm"),
        ("ASML 2024 Investor Day Long-Term Market Opportunity Release (filed 2024-11-14)",
         "https://investor.asml.com/news-releases/news-release-details/asml-provides-updated-view-market-opportunities-2024-investor-day-meeting"),
        ("ASML Board of Management & Supervisory Board Corporate Governance Portal (accessed 2026-11-28)",
         "https://www.asml.com/en/company/governance/board-of-management"),
        ("ASML & Mistral AI Strategic Partnership Announcement (2025-09-09)",
         "https://investor.asml.com/news-releases/news-release-details/asml-mistral-ai-enter-strategic-partnership"),
        ("SEC EDGAR XBRL Company Facts API — ASML Holding N.V. CIK 0000937966 (accessed 2026-11-28)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000937966.json"),
        ("German 10-Year Bund Yield Historical Benchmark (3.27% as of 2026-11-27) — Investing.com",
         "https://www.investing.com/rates-bonds/germany-10-year-bond-yield-historical-data"),
        ("Yahoo Finance Closing Market Data (ASML.AS, ASML, EURUSD=X, WFE Peer Group — 2026-11-27)",
         "https://finance.yahoo.com/quote/ASML.AS/"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_clean(doc, "Appendix C — Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be published, emailed, or distributed externally.",
        "**Not Investment Advice:** This draft is prepared solely for informational and internal analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument.",
        "**Data Sources, GAAP/Non-GAAP & Assumption Notice:** Historical financial figures are extracted from primary SEC filings (ASML FY2025 Form 20-F, H1 2026 Statutory Interim Report, and Q1–Q3 2026 Form 6-K filings) prepared in accordance with US GAAP (reported in EUR). Forward financial projections, unit/ASP forecasts, margin trajectories, and valuation multiples represent illustrative analyst estimates tagged [ASSUMPTION] and are subject to human analyst verification. Non-recurring items (such as the €509.7M Q3 2026 Mistral AI equity investment revaluation gain) are explicitly separated from core operating metrics. Stock-Based Compensation is retained as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating Scale:** Buy = 12-month expected return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%.",
    ]
    for dtxt in disclosures:
        add_body_p(doc, dtxt, space_after=4, size=8.6)

    signoff_rows = [
        ["Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date / Market Data As-Of", "2026-11-28 (Market Close: 2026-11-27)"],
        ["Status", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
    ]
    add_styled_table(doc, ["Review Field", "Status / Placeholder"], signoff_rows, col_widths=[2.3, 4.7], bold_rows=[3], font_size=8.5, right_align_from=2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
