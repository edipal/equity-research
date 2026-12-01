#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report DOCX Assembler for Expedia Group, Inc. (NASDAQ: EXPE).
Programmatically builds research/companies/EXPE/reports/EXPE_Initiation_Report_2026-11-30.docx from:
  - Audited EXPE_Financial_Model_2026-11-30.xlsx (openpyxl data_only=True)
  - Task 1 EXPE_Research_Document_2026-11-30.md (parsed cleanly into native Word styles; zero raw markdown)
  - Task 3 EXPE_Valuation_Analysis_2026-11-30.md
  - Task 4 25 institutional 300 DPI PNG charts
  - Mandatory Appendices (Extended Model Extracts, Clickable Data Sources, Disclosures & Disclaimers)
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

REPO = Path("/home/antigravity/edipal/equity-research")
EXPE_DIR = REPO / "research/companies/EXPE"
MODEL_PATH = EXPE_DIR / "models/EXPE_Financial_Model_2026-11-30.xlsx"
RES_MD = EXPE_DIR / "reports/EXPE_Research_Document_2026-11-30.md"
VAL_MD = EXPE_DIR / "reports/EXPE_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = EXPE_DIR / "reports/charts"
OUT_DOCX = EXPE_DIR / "reports/EXPE_Initiation_Report_2026-11-30.docx"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_SLATE = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x3A)
RGB_RED = RGBColor(0xA6, 0x1C, 0x1C)


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="1F4E79"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1F4E79"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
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


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(run, instruction: str):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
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


def clean_md_inline(text: str) -> str:
    """Strip backticks and stray bold/italic markers for clean headings/table cells."""
    return text.replace("`", "")


def clean_md_plain(text: str) -> str:
    """Strip all markdown markers (backticks, **, *) for table headers and headings."""
    s = text.replace("`", "")
    s = re.sub(r"\*\*(.*?)\*\*", r"\1", s)
    s = re.sub(r"\*(.*?)\*", r"\1", s)
    return s


def add_rich_runs(p, text: str, font_size=9.5, base_color=RGB_DARK):
    """Parse **bold** and *italic* markdown inline tokens into native Word runs with zero raw tokens."""
    text = clean_md_inline(text)
    # Split on **...** first
    tokens = re.split(r"(\*\*.*?\*\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            inner = tok[2:-2]
            r = p.add_run(inner)
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold chunks
            sub = re.split(r"(\*[^*]+?\*)", tok)
            for s in sub:
                if not s:
                    continue
                if s.startswith("*") and s.endswith("*") and len(s) > 2:
                    r = p.add_run(s[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(s)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = base_color


def add_h1(doc, text: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom navy border under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="1F4E79"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_md_plain(text))
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h2(doc, text: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_md_plain(text))
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE
    return p


def add_body(doc, text: str, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc, text: str, font_size=9.5, symbol="• "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.font.bold = True
    rs.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    rs = sp.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = RGB_SLATE


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, right_align_from=1, bold_rows=None, highlight_rows=None, font_size=8.2, caption=None, source=None, pad_v=32):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        rc = cp.add_run(clean_md_plain(caption))
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.bold = True
        rc.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, "1F4E79")
        set_cell_margins(cell, top=pad_v + 6, bottom=pad_v + 6, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(clean_md_plain(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, rdata in enumerate(rows):
        row = tbl.rows[1 + i]
        set_row_cant_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = "BDD7EE" if is_hl else ("EDF2F8" if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(clean_md_plain(str(val)))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (j == 0 and is_b)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = RGB_SLATE
    return tbl


def parse_md_sections(md_text: str) -> dict[str, str]:
    """Split a markdown document by '## N. TITLE' headings into clean sections."""
    sections = {}
    parts = re.split(r"^##\s+", md_text, flags=re.MULTILINE)
    for part in parts[1:]:
        lines = part.splitlines()
        title = lines[0].strip()
        body = "\n".join(lines[1:]).strip()
        sections[title] = body
    return sections


def render_md_body(doc, body_text: str):
    """Render markdown paragraphs, ### subheadings, bullets, and markdown tables cleanly into DOCX."""
    lines = body_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                for tl in tbl_lines[2:]:
                    cols = [re.sub(r"\*\*", "", c.strip()) for c in tl.strip("|").split("|")]
                    if len(cols) == len(headers):
                        rows.append(cols)
                if rows:
                    add_styled_table(doc, headers, rows, right_align_from=2, font_size=7.6)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            cleaned = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet(doc, cleaned, font_size=9.3)
            i += 1
            continue
        # Regular paragraph (merge consecutive plain lines)
        para_lines = [ln]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ")) or re.match(r"^\d+\.\s+", nxt) or nxt == "---":
                break
            para_lines.append(nxt)
            i += 1
        add_body(doc, " ".join(para_lines), space_after=4.5, font_size=9.5)


def fmt_m(v):
    if v is None:
        return "-"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v):
    return "-" if v is None else f"{v*100:.1f}%"


def fmt_eps(v):
    return "-" if v is None else (f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}")


def fmt_x(v):
    return "NM" if (v is None or isinstance(v, str)) else f"{v:.1f}x"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = docx.Document()
    # Set margins: 0.70" top/bottom, 0.75" left/right -> 7.0" usable width (charts <= 6.0" fit generously!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Footer: Draft banner + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Expedia Group, Inc. (NASDAQ: EXPE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = RGB_SLATE
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = RGB_SLATE
        add_field(r_pg, "PAGE")
        r_of = fp.add_run(" of "); r_of.font.name = "Calibri"; r_of.font.size = Pt(7.8); r_of.font.color.rgb = RGB_SLATE
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.8); r_num.font.color.rgb = RGB_SLATE
        add_field(r_num, "NUMPAGES")

    # Configure default Normal font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Pull headline metrics directly from audited model
    spot = ws_val["C6"].value
    tgt_raw = ws_val["C7"].value
    tgt_rnd = ws_val["C8"].value
    imp_ret = ws_val["C9"].value
    rating = ws_val["C10"].value
    mcap_b = ws_dcf["C12"].value / 1000.0
    ev_b = ws_dcf["C17"].value / 1000.0
    dil_sh = ws_dcf["C11"].value
    wacc_v = ws_wacc["C28"].value
    g_v = ws_dcf["C20"].value
    dcf_px = ws_dcf["C57"].value
    exit_px = ws_dcf["D57"].value

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (DENSE INSTITUTIONAL LAYOUT)
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(banner_tbl)
    c_top = banner_tbl.cell(0, 0)
    set_cell_bg(c_top, "A61C1C")
    set_cell_margins(c_top, top=25, bottom=25, left=80, right=80)
    p_top = c_top.paragraphs[0]
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_after = Pt(0)
    rt = p_top.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rt.font.name = "Calibri"; rt.font.size = Pt(8.5); rt.font.bold = True; rt.font.color.rgb = RGB_WHITE

    c_hdr = banner_tbl.cell(1, 0)
    set_cell_bg(c_hdr, "1F4E79")
    set_cell_margins(c_hdr, top=55, bottom=55, left=90, right=90)
    p_hdr = c_hdr.paragraphs[0]
    p_hdr.paragraph_format.space_after = Pt(0)
    rh1 = p_hdr.add_run("INITIATING COVERAGE   |   EXPEDIA GROUP, INC. (NASDAQ: EXPE)\n")
    rh1.font.name = "Calibri"; rh1.font.size = Pt(13.5); rh1.font.bold = True; rh1.font.color.rgb = RGB_WHITE
    rh2 = p_hdr.add_run("Global Online Travel & B2B Travel-Technology Platform   |   Date: November 30, 2026   |   SEC CIK: 0001324424")
    rh2.font.name = "Calibri"; rh2.font.size = Pt(8.8); rh2.font.italic = True; rh2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    for row in banner_tbl.rows:
        row.cells[0].width = Inches(7.0)

    # Top 2-Column Block: Left = Rating & Analyst Box | Right = Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(0)
    top_grid = doc.add_table(rows=1, cols=2)
    top_grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_grid)
    left_c, right_c = top_grid.cell(0, 0), top_grid.cell(0, 1)
    left_c.width = Inches(2.85); right_c.width = Inches(4.15)
    set_cell_bg(left_c, "EDF2F8")
    set_cell_margins(left_c, top=35, bottom=35, left=60, right=60)
    set_cell_margins(right_c, top=5, bottom=5, left=35, right=5)

    pl = left_c.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    pl.paragraph_format.line_spacing = 1.04
    r_rat = pl.add_run(f"Rating: {rating}\n")
    r_rat.font.name = "Calibri"; r_rat.font.size = Pt(12.5); r_rat.font.bold = True; r_rat.font.color.rgb = RGB_GREEN

    meta_lines = [
        ("Price (2026-11-30): ", f"${spot:.2f} (11/27: $246.62)"),
        ("12M Target Price: ", f"${tgt_rnd:.2f} ({imp_ret*100:+.1f}% / +33.5% tot.)"),
        ("52-Week Range: ", "$185.34 - $342.00"),
        ("Diluted Market Cap: ", f"${mcap_b:.1f}B ({dil_sh:.2f}M sh)"),
        ("Enterprise Value: ", f"${ev_b:.1f}B (Ex-Restr. Cash)"),
        ("Annual Dividend: ", "$1.92/sh (0.8% Yield; +20%)"),
        ("Credit Ratings: ", "BBB / Baa2 / BBB (Inv. Grade)"),
        ("Bear / Base / Bull: ", "$240 / $330 / $425"),
        ("Analyst Review: ", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status / Date: ", "DRAFT — REVIEW ONLY | 2026-11-30"),
    ]
    for k, v in meta_lines:
        rk = pl.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.font.bold = True; rk.font.color.rgb = RGB_NAVY
        rv = pl.add_run(v + "\n"); rv.font.name = "Calibri"; rv.font.size = Pt(7.8); rv.font.color.rgb = RGB_DARK

    pr = right_c.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_after = Pt(1)
    pr.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.70))
    pr_s = right_c.add_paragraph()
    pr_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_s.paragraph_format.space_after = Pt(0)
    rs1 = pr_s.add_run("Figure 1 - EXPE 24M Price Performance vs. S&P 500 (Source: yfinance, 2026-11-30)")
    rs1.font.name = "Calibri"; rs1.font.size = Pt(7.0); rs1.font.italic = True; rs1.font.color.rgb = RGB_SLATE

    # Thesis Headline Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bar_tbl)
    cb = bar_tbl.cell(0, 0); cb.width = Inches(7.0)
    set_cell_bg(cb, "D9E1F2"); set_cell_margins(cb, top=28, bottom=28, left=70, right=70)
    pb = cb.paragraphs[0]; pb.paragraph_format.space_after = Pt(0)
    rb = pb.add_run("INITIATING COVERAGE — BUY ($330 TARGET) | #1 B2B Travel-Tech Engine & Buyback Cannibal Mispriced at 8.5x GAAP EBITDA")
    rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY

    # 4 Concise Quantified Bullets for Page 1
    p1_bullets = [
        "**Initiating with BUY and $330.00 12M Target (+32.7% Price / +33.5% Total Return).** We initiate coverage on Expedia Group (NASDAQ: EXPE) with a BUY rating based on a tightly converging multi-methodology blend (50% DCF Perpetuity at $328.60, 25% FY2027E EV/GAAP EBITDA at 9.5x = $322.97, and 25% FY2027E GAAP P/E at 15.0x = $331.15; unrounded $327.83). At $248.70, EXPE trades at 8.5x LTM GAAP EBITDA (7.4x FY27E), 11.3x FY27E GAAP EPS ($22.08; 9.7x Adj. EPS $25.74), and an 11.0% LTM Post-SBC Owner FCF yield—an unwarranted distressed multiple relative to global OTA and hospitality peers.",
        "**Surging #1 B2B Platform & Asymmetric Agentic AI Fulfillment Moat.** Expedia's B2B segment (EPS / Rapid API / TAAP powering bank loyalty portals, airlines, and offline agencies) jumped +23.6% YoY in 9M 2026 to $4.38B (34.6% of consolidated revenue; 13.4% take rate) and is modeled to compound at an 11.6% 5Y CAGR to $10.1B (44.4% of revenue by FY31E) [ASSUMPTION]. Crucially, while conversational AI agents pose a real B2C search-traffic risk, AI platforms require merchant-of-record payments, 3.6M hotel contracts, and 24/7 disruption support—turning Expedia's Rapid API into high-margin fulfillment rails.",
        "**Post-Migration Margin Inflection & Relentless Capital Return Cannibalization.** Under CEO Ariane Gorin, 9M 2026 revenue accelerated +13.3% YoY while B2C Direct S&M declined -2.3% (+403 bps marketing leverage), propelling GAAP EBIT up +63.8% YoY to $2.38B and driving raised FY2026 guidance ($16.37B-$16.43B rev; +180-200 bps Adj. EBITDA expansion). Backed by $5.1B remaining buyback authorization, $711M Oct 2026 GBTG take-private cash proceeds, and $3.5B+ annual Post-SBC FCF, EXPE retires ~5% of diluted shares annually alongside a +20% raised $1.92/sh dividend—compounding GAAP EPS at an 18% CAGR through FY31E.",
        "**Disciplined Merchant Float Accounting & Key Risks.** Our valuation strictly expenses SBC ($460M-$592M/yr), excludes $1,543M Restricted Cash from the EV bridge, deducts $1,264M GAAP NCI at full book value, and applies an 80% haircut to Deferred Merchant Bookings ($12.58B) float in DCF NWC. Key risks include AI/Google B2C search inflation, Booking Holdings' Jan 2027 unified B2B launch, Vrbo vs. Airbnb competition, recent CFO turnover (3 CFOs in 15 months), and Barry Diller's rising 32.8% Class B voting control.",
    ]
    for b in p1_bullets:
        pb_i = add_bullet(doc, b, font_size=7.8, symbol="■ ")
        pb_i.paragraph_format.space_after = Pt(1.8)
        pb_i.paragraph_format.line_spacing = 1.04

    # Page 1 Bottom Financial Summary Table (FY2023A - FY2028E live from Excel)
    p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Summary Financials ($M, ex. EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["Gross Margin (ex-D&A) (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["GAAP EBITDA (Post-SBC) ($M)"] + [fmt_m(ws_is.cell(37, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA ($M)"] + [fmt_m(ws_is.cell(39, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(35, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(44, c).value) for c in p1_cols],
        ["Post-SBC Owner FCF ($M)"] + [fmt_m(ws_cf.cell(39, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (x at $248.70)"] + [fmt_x(ws_dcf["C17"].value / ws_is.cell(37, c).value) for c in p1_cols],
        ["GAAP P/E (x at $248.70)"] + [fmt_x(spot / ws_is.cell(35, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.35, 0.77, 0.77, 0.77, 0.78, 0.78, 0.78],
        right_align_from=1, bold_rows=[0, 4, 6, 8], highlight_rows=[6], font_size=7.2, pad_v=18,
        source="EXPE SEC Form 10-K/10-Q filings; internal draft model [ASSUMPTION] as of November 30, 2026. GAAP & Non-GAAP explicitly separated."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    rtoc = p_toc.add_run()
    rtoc.font.name = "Calibri"; rtoc.font.size = Pt(9.5)
    add_field(rtoc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Table of Contents page numbers populate automatically upon rendering in Microsoft Word / LibreOffice. All figures, tables, and charts reconcile directly to EXPE_Financial_Model_2026-11-30.xlsx.", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT")
    add_h2(doc, "1.1 Core Investment Thesis — Five Quantified Value Pillars")
    add_body(doc, "We initiate coverage on Expedia Group, Inc. (NASDAQ: EXPE) with a BUY rating and a 12-month target price of $330.00 (+32.7% price return; +33.5% total return including the $1.92 annualized dividend). Expedia is undergoing its cleanest operational and financial inflection in a decade under CEO Ariane Gorin, yet the market continues to value the equity at a distressed 8.5x LTM GAAP EBITDA (7.4x FY2027E GAAP EBITDA), 11.3x FY2027E GAAP Diluted EPS ($22.08), and 9.1x LTM Post-SBC Owner Free Cash Flow (11.0% Post-SBC FCF yield). Our thesis rests on five trackable pillars:")

    pillars = [
        "**Pillar 1 — #1 Global B2B Travel-Tech Compounder (35% Moving to 44% of Revenue):** Expedia's B2B segment (EPS / Rapid API / White Label Template / TAAP) grew +23.6% YoY in 9M 2026 to $4,384M (34.6% of consolidated revenue) following a +23.9% CAGR from FY2022 to FY2025. Powered by sticky enterprise integrations across Tier-1 bank loyalty portals (Chase, Amex, Wells Fargo), global airlines, and corporate TMCs, B2B commands higher revenue take rates (13.4% vs. 11.1% in B2C) and minimal brand marketing risk. Even modeling gradual deceleration to +8.5% by FY2031E (11.6% 5Y CAGR), B2B reaches $10.1B (44.4% of revenue) [ASSUMPTION], structurally transforming Expedia's growth and quality profile.",
        "**Pillar 2 — Post-Migration B2C Leverage & Direct App Shift:** After years of margin drag from unifying Expedia, Hotels.com, and Vrbo onto a single cloud stack and absorbing One Key loyalty transition friction, B2C accelerated to +7.4% YoY revenue growth in 9M 2026 while cutting Direct S&M -2.3% YoY (+403 bps B2C marketing leverage), driving B2C Segment Adjusted EBITDA up +24.9% YoY to $2,646M (33.7% margin). Growing mobile app adoption and member-only discounts reduce reliance on Google paid search.",
        "**Pillar 3 — Asymmetric Agentic AI Positioning (Rapid API Fulfillment Rails):** While investors fear conversational AI agents (OpenAI, Google AI Mode, Perplexity) will disintermediate consumer OTAs, pure LLM providers cannot easily replicate 3.6M hotel supply contracts, multi-currency merchant-of-record payment rails, fraud underwriting, or 24/7 trip-disruption servicing. Expedia's modular Rapid API positions the company as the premier commercial fulfillment backbone for AI agents, while internal AI automation has already lowered Cost of Revenue from 14.2% (FY22) to 9.5% (9M 26).",
        "**Pillar 4 — Merchant Booking Float Discipline & Investment-Grade Balance Sheet:** Expedia maintains BBB/Baa2/BBB ratings, $5,567M in unrestricted cash & short-term investments (strictly excluding $1,543M restricted cash), $711M in cash proceeds received October 2026 from the GBTG take-private, $558M in long-term marketable debt securities, and a newly extended $2.5B undrawn revolver maturing March 2031. Retiring the $942M 0% Convertible Notes in February 2026 eliminated ~3.9M shares of convertible overhang, and retiring the $749M 2027 notes organically drops Gross Debt to $4.71B (~1.0x GAAP EBITDA).",
        "**Pillar 5 — Relentless Share-Count Cannibalization & Growing Dividend:** Expedia has retired ~38M diluted shares (-24% share count from 161.8M in FY22 to 123.3M in 9M 26; 120.99M spot TSM diluted). With $5.1B in remaining repurchase authorization (expanded by $5.0B in May 2026), $3.5B-$4.9B in annual Post-SBC FCF, and a newly raised $1.92/sh quarterly dividend (+20% YoY), we model $1.9B-$2.2B/yr in ongoing buybacks shrinking diluted shares to 97.2M by FY31E and compounding GAAP Diluted EPS at a 17.9% CAGR ($18.31 to $41.69) [ASSUMPTION].",
    ]
    for pl_txt in pillars:
        add_bullet(doc, pl_txt, font_size=9.3)

    add_chart(doc, "chart_06_b2b_engine_and_mix.png", "Figure 2 - B2B Travel-Tech Engine Scale & Share of Consolidated Sales (FY2022A-FY2031E)", "EXPE FY2023-FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_18_merchant_float_and_liquidity.png", "Figure 3 - Merchant Booking Float Liabilities vs. Unrestricted Cash, Restricted Cash & AR", "EXPE FY2023-FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # SECTION 2: COMPANY 101 (FROM TASK 1 RESEARCH DOCUMENT — VERBATIM PROSE)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY OVERVIEW & INDUSTRY LANDSCAPE (COMPANY 101)")
    res_sections = parse_md_sections(RES_MD.read_text(encoding="utf-8"))

    # Map Task 1 sections cleanly with inline Task 4 charts
    sec_chart_hooks = {
        "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE": (
            "chart_21_dual_class_voting_structure.png",
            "Figure 4 - Dual-Class Governance: Economic Ownership vs. Combined Voting Power",
            "EXPE 2026 Proxy Statement (DEF 14A, filed Apr 29, 2026) & Q3 2026 Form 10-Q.",
        ),
        "4. PRODUCTS & SERVICES": (
            "chart_05_revenue_by_service_type.png",
            "Figure 5 - Revenue Disaggregation by Service Type (FY2022A-FY2031E)",
            "EXPE FY2023-FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].",
        ),
        "5. CUSTOMERS & GO-TO-MARKET": (
            "chart_09_business_model_mix.png",
            "Figure 6 - Business Model Revenue Mix (Merchant vs. Agency vs. Media)",
            "EXPE FY2023-FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].",
        ),
        "7. COMPETITIVE LANDSCAPE": (
            "chart_16_competitive_positioning_matrix.png",
            "Figure 7 - Competitive Positioning Matrix: Forward Growth vs. GAAP EBITDA Margin",
            "Yahoo Finance (yfinance) & EXPE Q3 2026 10-Q as of November 30, 2026.",
        ),
        "8. MARKET OPPORTUNITY (TAM)": (
            "chart_15_tam_penetration_opportunity.png",
            "Figure 8 - Global Travel TAM Expansion & Expedia Group Market Share Runway",
            "Phocuswright Global Travel TAM per EXPE Form 10-K; internal projections [ASSUMPTION].",
        ),
    }

    for sec_title, sec_body in res_sections.items():
        if sec_title.startswith("TABLE OF CONTENTS") or sec_title.startswith("10. DATA SOURCES"):
            continue
        add_h2(doc, f"2.{sec_title}")
        render_md_body(doc, sec_body)
        if sec_title in sec_chart_hooks:
            fn, cap, src = sec_chart_hooks[sec_title]
            add_chart(doc, fn, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS")

    add_h2(doc, "3.1 Historical Performance & FY2026 Operational Inflection")
    add_body(doc, "Between FY2022 and FY2025, Expedia Group completed its post-pandemic balance sheet repair and unified technology platform migration, lifting consolidated revenue from $11,667M to $14,733M (+8.1% 3-year CAGR) while expanding GAAP Operating Income from $1,085M (9.3% margin) to $1,871M (12.7% margin) and Levered Free Cash Flow from $2,778M to $3,110M (FY2023-FY2025 Form 10-Ks). In the first nine months of 2026 (9M 2026), execution accelerated decisively: revenue grew +13.3% YoY to $12,679M (LTM Q3 2026: $16,226M), GAAP Operating Income surged +63.8% YoY to $2,377M (LTM Q3 2026: $2,797M; 17.2% GAAP EBIT margin), and Non-GAAP Adjusted EBITDA rose +26.3% YoY to $3,350M (LTM Q3 2026: $4,198M; 25.9% margin). On November 4, 2026, management raised full-year FY2026 guidance to $131.4B-$131.9B Gross Bookings (+10% YoY), $16.37B-$16.43B revenue (+11%-12% YoY), and +180-200 bps Adjusted EBITDA margin expansion.")
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 9 - Consolidated Revenue & YoY Growth Trajectory (FY2022A-FY2031E)", "EXPE SEC Filings & internal draft model [ASSUMPTION].")

    add_h2(doc, "3.2 Segment, Service-Type & Geographic Revenue Projections (FY2026E-FY2031E)")
    add_body(doc, "Our Base Case anchors FY2026E directly to 9M 2026 actuals plus management's Q4 2026 guidance midpoint ($16,399M revenue, +11.3% YoY; $131.7B Gross Bookings; $4,206M Adjusted EBITDA = 25.65% margin, +189 bps YoY). Over the 5-year explicit DCF window (FY2026E-FY2031E), we model consolidated revenue compounding at a 6.8% CAGR to $22,784M [ASSUMPTION]: B2C moderates to steady 3.0%-4.5% growth ($10,005M to $11,997M) reflecting U.S. leisure maturity and Airbnb competition; B2B compounds at an 11.6% CAGR ($5,849M to $10,115M, decelerating prudently from +20.8% in FY26E to +8.5% in FY31E as Booking Holdings enters B2B); and trivago grows 3%-6% annually ($545M to $673M). Geographically, faster international B2B expansion lifts non-U.S. points of sale from 40.9% (FY25A) to 47.0% (FY31E) [ASSUMPTION].")

    # Table: Segment, Service Type & Geography Revenue Breakdown (FY23A-FY31E select cols)
    t_cols = [4, 5, 6, 7, 8, 9, 11, 13]  # FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY29E, FY31E
    t_hdrs = ["Revenue Disaggregation ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY29E", "FY31E"]
    rev_rows = [
        ["B2C (Expedia, Hotels.com, Vrbo)"] + [fmt_m(ws_rev.cell(6, c).value) for c in t_cols],
        ["B2B (EPS / Rapid API / TAAP)"] + [fmt_m(ws_rev.cell(9, c).value) for c in t_cols],
        ["trivago (Third-Party Metasearch)"] + [fmt_m(ws_rev.cell(12, c).value) for c in t_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(15, c).value) for c in t_cols],
        ["Lodging (Hotels & Vrbo)"] + [fmt_m(ws_rev.cell(19, c).value) for c in t_cols],
        ["EG Advertising & trivago Adv."] + [fmt_m(ws_rev.cell(21, c).value + ws_rev.cell(22, c).value) for c in t_cols],
        ["Air & Other (Ins., Car, Cruise)"] + [fmt_m(ws_rev.cell(20, c).value + ws_rev.cell(23, c).value) for c in t_cols],
        ["United States (Points of Sale)"] + [fmt_m(ws_rev.cell(28, c).value) for c in t_cols],
        ["International (All Other Countries)"] + [fmt_m(ws_rev.cell(29, c).value) for c in t_cols],
        ["Total Gross Bookings ($M)"] + [fmt_m(ws_rev.cell(42, c).value) for c in t_cols],
        ["Booked Room Nights (M)"] + [f"{ws_rev.cell(44, c).value:,.1f}" for c in t_cols],
        ["Consolidated Revenue Margin (%)"] + [fmt_pct(ws_rev.cell(46, c).value) for c in t_cols],
    ]
    add_styled_table(
        doc, t_hdrs, rev_rows,
        col_widths=[2.04, 0.62, 0.62, 0.62, 0.66, 0.61, 0.61, 0.61, 0.61],
        right_align_from=1, bold_rows=[3, 9], highlight_rows=[3], font_size=7.4,
        caption="Table 1 - Revenue Disaggregation by Segment, Service Type, Geography & Operating KPIs ($M)",
        source="EXPE FY2023-FY2025 10-Ks, Q3 2026 10-Q & Earnings Release; internal draft model [ASSUMPTION]. All breakdowns reconcile 0.00."
    )
    add_chart(doc, "chart_03_revenue_by_segment_stacked_area.png", "Figure 10 - Revenue by Reportable Operating Segment (FY2022A-FY2031E)", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 11 - Revenue by Geography & International Mix Expansion (FY2022A-FY2031E)", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_07_gross_bookings_and_take_rate.png", "Figure 12 - Gross Bookings Mix (B2C vs. B2B) & Revenue Take Rates", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_08_room_nights_and_adr.png", "Figure 13 - Booked Room Nights & Average Daily Rate (ADR) Trajectory", "EXPE SEC Filings & internal draft model [ASSUMPTION].")

    add_h2(doc, "3.3 Profitability, B2B Commission Mix Dynamics & SBC Expense Discipline")
    add_body(doc, "A crucial analytical nuance in modeling Expedia's P&L is the accounting treatment of B2B partner commissions. Per Note 11 of the Q3 2026 Form 10-Q, B2B Direct Selling & Marketing equals 61.3% of B2B revenue (primarily variable revenue-share payouts to bank loyalty and airline partners), compared with 40.3% in B2C (Google search and brand spend). Consequently, as B2B rises from 32.9% (FY25A) to 44.4% (FY31E) of total sales, mix shift alone adds ~210 bps to consolidated Direct S&M—meaning our Base Case models consolidated Direct S&M improving only modestly from 49.3% (FY26E) to 48.6% (FY31E) despite strong underlying B2C marketing leverage. Margin expansion is therefore driven primarily by structural operating leverage across Cost of Revenue (9.5% to 8.8%, aided by AI support automation and lower-COR B2B mix), Indirect S&M (5.1% to 4.6%), Technology & Content (7.9% to 7.4%), G&A (4.8% to 4.3%), and D&A (5.5% to 5.0%), lifting GAAP EBIT margin from 17.3% (FY26E) to 21.2% (FY31E) with Stock-Based Compensation ($460M-$592M/yr) strictly expensed [ASSUMPTION].")

    add_chart(doc, "chart_10_gross_and_ebit_margins.png", "Figure 14 - Gross Margin (ex-D&A) & GAAP Operating (EBIT) Margin Progression", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_gaap_vs_adj_ebitda_margins.png", "Figure 15 - GAAP EBITDA vs. Non-GAAP Adjusted EBITDA (Explicit SBC Separation)", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_segment_adj_ebitda_bridge.png", "Figure 16 - Segment Adjusted EBITDA Build & Unallocated Corporate Overhead", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_17_marketing_and_opex_leverage.png", "Figure 17 - Operating Expense Leverage & B2B Direct S&M Mix Dynamics", "EXPE SEC Filings & internal draft model [ASSUMPTION].")

    add_h2(doc, "3.4 Cash Flow, Merchant Booking Float, Capital Allocation & Credit Profile")
    add_body(doc, "Expedia is a prolific cash generator: Operating Cash Flow expanded from $2,690M (FY23A) to $3,880M (FY25A) and $4,556M (LTM Q3 2026), yielding $3,746M in Levered FCF and $3,304M in Post-SBC Owner FCF (20.4% Post-SBC FCF margin). However, quarterly cash flows exhibit sharp seasonality tied to Deferred Merchant Bookings ($12,579M at September 30, 2026 vs. $10,428M at YE2025): Q1-Q2 bookings generate massive upfront cash inflows (+$4,252M 9M 2026 CFO), while peak Q3 summer check-ins unwind supplier payouts (-$1,157M Q3 2026 CFO). On capital allocation, management has balanced organic investment (~5.0% CapEx/revenue, largely capitalized software), targeted tuck-in M&A ($676M in 9M 2026 for two B2B tech firms and one AI trip planner), conservative debt management (retiring $750M 5.0% notes and $942M 0% convertibles in 2026; retiring $749M 2027 notes organically in FY27E), a reinstated and 20%-increased $1.92/sh dividend, and ~$1.9B-$2.2B/yr in open-market share repurchases.")

    add_chart(doc, "chart_12_fcf_and_sbc_discipline.png", "Figure 18 - Levered FCF, Post-SBC Owner FCF & SBC Expense (FY2022A-FY2031E)", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_19_capital_return_and_share_shrink.png", "Figure 19 - Share Buybacks, Dividends & Diluted Share Count Reduction", "EXPE SEC Filings & internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_20_debt_maturity_and_leverage.png", "Figure 20 - Investment-Grade Senior Notes Maturity Wall & Gross Leverage Trajectory", "EXPE Q3 2026 Form 10-Q Note 4; internal draft model [ASSUMPTION].")

    add_h2(doc, "3.5 Scenario Analysis (Bear / Base / Bull)")
    add_body(doc, "Our integrated workbook is controlled by a single Case selector (Scenarios!$C$5: 1=Bear, 2=Base, 3=Bull) that updates all three financial statements, working capital, capital returns, and DCF outputs dynamically with 0.00 balance checks across all three cases:")
    sc_hdrs = ["Scenario Metric (Base = Active)", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    sc_rows = [
        ["Scenario Probability Weight", "25%", "55%", "20%"],
        ["FY2026E-FY2031E Revenue CAGR", "3.4%", "6.8%", "9.9%"],
        ["FY2031E Consolidated Revenue ($M)", "$19,215", "$22,784", "$26,469"],
        ["FY2031E GAAP EBIT Margin (Post-SBC)", "15.7%", "21.2%", "25.3%"],
        ["FY2027E GAAP Diluted EPS ($/sh)", "$17.85", "$22.08", "$26.04"],
        ["FY2031E GAAP Diluted EPS ($/sh)", "$24.86", "$41.69", "$70.54"],
        ["Terminal Growth Rate (g) / Exit Mult.", "2.00% / 7.0x", "2.50% / 9.0x", "3.00% / 11.0x"],
        ["Implied DCF Perpetuity Price ($/sh)", "$201.18", "$328.60", "$471.39"],
        ["Blended 12M Target Price ($/sh)", "$240.00 (-3.5%)", "$330.00 (+32.7%)", "$425.00 (+70.9%)"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[2.65, 1.45, 1.45, 1.45],
        right_align_from=1, bold_rows=[7, 8], highlight_rows=[8], font_size=8.2,
        caption="Table 2 - Bear / Base / Bull Scenario Operating & Valuation Summary [ASSUMPTION]",
        source="EXPE_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; LibreOffice-verified across Cases 1, 2, 3)."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png", "Figure 21 - Bear / Base / Bull Scenario Revenue & GAAP EBIT Trajectories", "EXPE_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 VALUATION REPORT + EXCEL TABLES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    val_sections = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    val_chart_hooks = {
        "3. WACC & DISCOUNTED CASH FLOW (DCF) VALUATION": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 22 - DCF 5x5 Sensitivity Heatmap ($/sh): WACC vs. Terminal Growth (g)", "EXPE_Financial_Model_2026-11-30.xlsx (DCF tab; live SUMPRODUCT formulas)."),
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 23 - Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($B)", "EXPE_Financial_Model_2026-11-30.xlsx (DCF tab; 120.99M TSM diluted shares)."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS (9 GLOBAL PEERS)": [
            ("chart_31_peer_multiples_comparison.png", "Figure 24 - Peer Valuation Multiples: EV/LTM GAAP EBITDA & Forward P/E", "Yahoo Finance (yfinance) & EXPE Q3 2026 10-Q as of November 30, 2026."),
        ],
        "5. SCENARIO ANALYSIS (BEAR / BASE / BULL)": [
            ("chart_32_valuation_football_field.png", "Figure 25 - Expedia Group (EXPE) Institutional Valuation Football Field ($/share)", "EXPE_Financial_Model_2026-11-30.xlsx (Valuation Summary tab)."),
        ],
    }

    for v_title, v_body in val_sections.items():
        add_h2(doc, f"4.{v_title}")
        render_md_body(doc, v_body)
        if v_title in val_chart_hooks:
            for fn, cap, src in val_chart_hooks[v_title]:
                add_chart(doc, fn, cap, src)

    # =========================================================================
    # APPENDICES (A: EXTENDED MODEL TABLES, B: SOURCES & HYPERLINKS, C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: DETAILED FINANCIAL MODEL EXTRACTS (FY2022A-FY2031E)")

    ext_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ext_hdrs = ["Income Statement ($M, ex. EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_ext_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in ext_cols],
        ["Cost of Revenue (ex-D&A)"] + [fmt_m(ws_is.cell(8, c).value) for c in ext_cols],
        ["Gross Profit (ex-D&A)"] + [fmt_m(ws_is.cell(9, c).value) for c in ext_cols],
        ["Direct Selling & Marketing"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["Indirect S&M / Tech / G&A"] + [fmt_m(ws_is.cell(12, c).value + ws_is.cell(13, c).value + ws_is.cell(14, c).value) for c in ext_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_is.cell(15, c).value) for c in ext_cols],
        ["Imp. / Legal / Restructuring"] + [fmt_m(ws_is.cell(16, c).value + ws_is.cell(17, c).value + ws_is.cell(18, c).value) for c in ext_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(20, c).value) for c in ext_cols],
        ["GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(21, c).value) for c in ext_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(25, c).value) for c in ext_cols],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(26, c).value) for c in ext_cols],
        ["GAAP Net Income (EXPE)"] + [fmt_m(ws_is.cell(30, c).value) for c in ext_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(35, c).value) for c in ext_cols],
        ["GAAP EBITDA (Post-SBC)"] + [fmt_m(ws_is.cell(37, c).value) for c in ext_cols],
        ["Non-GAAP Adjusted EBITDA"] + [fmt_m(ws_is.cell(39, c).value) for c in ext_cols],
        ["Stock-Based Comp. (Memo)"] + [fmt_m(ws_is.cell(41, c).value) for c in ext_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(33, c).value:.1f}" for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, is_ext_rows,
        col_widths=[1.80] + [0.52]*10,
        right_align_from=1, bold_rows=[0, 2, 7, 11, 12, 13, 14], highlight_rows=[7, 12], font_size=6.8,
        caption="Table A-1 - Consolidated Income Statement (FY2022A-FY2031E, Base Case)",
        source="EXPE_Financial_Model_2026-11-30.xlsx (Income Statement tab). Actuals per FY23-FY25 10-Ks; Estimates [ASSUMPTION]."
    )

    cfbs_hdrs = ["Cash Flow & Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cfbs_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(18, c).value) for c in ext_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(20, c).value) for c in ext_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(37, c).value) for c in ext_cols],
        ["Post-SBC Owner FCF"] + [fmt_m(ws_cf.cell(39, c).value) for c in ext_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(27, c).value) for c in ext_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(28, c).value) for c in ext_cols],
        ["Unrestricted Cash & ST Inv."] + [fmt_m(ws_bs.cell(46, c).value) for c in ext_cols],
        ["Restricted Cash (Escrow)"] + [fmt_m(ws_bs.cell(7, c).value) for c in ext_cols],
        ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(9, c).value) for c in ext_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in ext_cols],
        ["Deferred Merchant Bookings"] + [fmt_m(ws_bs.cell(23, c).value) for c in ext_cols],
        ["Total Gross Debt (Ex-Leases)"] + [fmt_m(ws_bs.cell(45, c).value) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(33, c).value) for c in ext_cols],
        ["EXPE Stockholders' Equity"] + [fmt_m(ws_bs.cell(39, c).value) for c in ext_cols],
        ["Non-Controlling Interest (NCI)"] + [fmt_m(ws_bs.cell(40, c).value) for c in ext_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(43, c).value:.2f}" for c in ext_cols],
    ]
    add_styled_table(
        doc, cfbs_hdrs, cfbs_rows,
        col_widths=[1.80] + [0.52]*10,
        right_align_from=1, bold_rows=[0, 2, 3, 6, 9, 10, 11, 15], highlight_rows=[3, 15], font_size=6.8,
        caption="Table A-2 - Cash Flow Statement & Balance Sheet Summary (FY2022A-FY2031E, Base Case)",
        source="EXPE_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Check = 0.00 across all periods."
    )

    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources_list = [
        ("Expedia Group Q3 2026 Form 10-Q (filed November 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442426000062/expe-20260930.htm"),
        ("Expedia Group Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed November 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442426000059/earningsrelease-q32026.htm"),
        ("Expedia Group 2026 Definitive Proxy Statement (Form DEF 14A, filed April 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442426000022/expe-20260429.htm"),
        ("Expedia Group Form 8-K — Appointment of CFO Derek Andersen (filed April 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442426000016/expe-20260417.htm"),
        ("Expedia Group Form 8-K — $2.5B Unsecured Revolving Credit Facility (filed March 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000110465926036875/tm269986d1_8k.htm"),
        ("Expedia Group FY2025 Form 10-K (filed February 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442426000008/expe-20251231.htm"),
        ("Expedia Group Q4 & FY2025 Earnings Release (Form 8-K Ex. 99.1, filed February 12, 2026)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442426000005/earningsrelease-q42025.htm"),
        ("Expedia Group FY2024 Form 10-K (filed February 7, 2025)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442425000008/expe-20241231.htm"),
        ("Expedia Group FY2023 Form 10-K (filed February 9, 2024)", "https://www.sec.gov/Archives/edgar/data/1324424/000132442424000007/expe-20231231.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0001324424, retrieved November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001324424.json"),
        ("Yahoo Finance Market Data & Peer Financials (EXPE, BKNG, ABNB, TCOM, TRIP, MMYT, UBER, DASH, MAR, HLT, ^TNX; November 30, 2026)", "https://finance.yahoo.com/quote/EXPE/"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions prior to full human review and compliance sign-off.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or investment strategy. Past performance is not indicative of future results. Investing in public equities involves material risk, including the possible loss of principal.",
        "**Data Sources, Assumptions & GAAP / Non-GAAP Separation:** Historical financial statements and operational disclosures are sourced strictly from primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form DEF 14A, Form 8-K) and verified market feeds cited in Appendix B. Forward projections, WACC parameters (ERP), and scenario probabilities represent illustrative internal analyst assumptions ([ASSUMPTION]) subject to revision. GAAP and Non-GAAP metrics (including Stock-Based Compensation treatment in GAAP EBITDA vs. Adjusted EBITDA and Levered FCF vs. Post-SBC Owner FCF) are explicitly separated and reconciled throughout this report.",
        "**Standardized Rating Definitions:** Buy = expected 12-month return >= +15.0%; Hold = expected 12-month return between -10.0% and +15.0%; Sell = expected 12-month return <= -10.0%.",
    ]
    for d_txt in disclaimers:
        add_body(doc, d_txt, space_after=5.0, font_size=8.6)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Prepared for Review By", "Supervisory Approval", "Draft Date"]):
        c = sign_tbl.cell(0, j)
        set_cell_bg(c, "D9E1F2"); set_cell_margins(c, top=35, bottom=35, left=60, right=60)
        r = c.paragraphs[0].add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 30, 2026"]):
        c = sign_tbl.cell(1, j)
        set_cell_bg(c, "FFFFFF"); set_cell_margins(c, top=40, bottom=40, left=60, right=60)
        r = c.paragraphs[0].add_run(v)
        r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = RGB_DARK

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report at {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
