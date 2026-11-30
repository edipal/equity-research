#!/usr/bin/env python3
"""
Task 5 — Institutional Initiating Coverage Report Assembly (.docx) for Amazon.com, Inc. (NASDAQ: AMZN)
Builds research/companies/AMZN/reports/AMZN_Initiation_Report_2026-11-28.docx programmatically via python-docx,
reading cached values directly from the LibreOffice-recalculated 9-tab workbook (data_only=True),
incorporating Task 1 research prose verbatim, embedding all 18 Task 4 300 DPI PNG charts (<= 6.0" width),
and including mandatory Data Sources (clickable hyperlinks) and Disclosures & Important Disclaimers appendices.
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

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/AMZN")
MODEL_PATH = ROOT / "models/AMZN_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = ROOT / "reports/AMZN_Research_Document_2026-11-28.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/AMZN_Initiation_Report_2026-11-28.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_SUB = "D9E1F2"
HEX_ALT = "F2F5F9"
HEX_TOT = "BDD7EE"
RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1A, 0x1A, 0x1A)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xB0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x34)


def shade_cell(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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


def set_table_borders(table, color="BFBFBF"):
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


def add_styled_runs(p, text: str, size=9.5, base_color=RGB_DARK, base_italic=False):
    """Parse markdown **bold** and *italic* cleanly into native Word runs (zero raw markdown tokens)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True; r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
            r.italic = base_italic
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = base_color


def add_heading_bar(doc, title: str, level: int = 1):
    if level == 1:
        p = doc.add_heading(title, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(13.5)
            run.font.bold = True
            run.font.color.rgb = RGB_NAVY
        # Bottom border rule
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        return p
    elif level == 2:
        p = doc.add_heading(title, level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(11.5)
            run.font.bold = True
            run.font.color.rgb = RGB_NAVY
        return p
    else:
        p = doc.add_heading(title, level=3)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(10.5)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        return p


def add_para(doc, text: str, size=9.5, space_after=4.5, italic=False, color=RGB_DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, size=size, base_color=color, base_italic=italic)
    return p


def add_bullet(doc, text: str, prefix="■ ", size=9.5, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r_pre = p.add_run(prefix)
    r_pre.font.name = "Calibri"; r_pre.font.size = Pt(size); r_pre.font.color.rgb = RGB_NAVY; r_pre.bold = True
    add_styled_runs(p, text, size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(caption)
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.bold = True; r.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers, rows, col_aligns=None, highlight_rows=None, font_size=8.0, source_note=None):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_tr = tbl.rows[0]
    trPr = hdr_tr._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_tr.cells[j]
        shade_cell(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (j == 0 and not col_aligns) else (col_aligns[j] if col_aligns else WD_ALIGN_PARAGRAPH.RIGHT)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row in enumerate(rows):
        tr = tbl.rows[1 + i]
        is_hi = i in highlight_rows
        bg = HEX_TOT if is_hi else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row):
            cell = tr.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (j == 0 and not col_aligns) else (col_aligns[j] if col_aligns else WD_ALIGN_PARAGRAPH.RIGHT)
            txt = str(val).replace("**", "").replace("*", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.bold = is_hi or (str(val).startswith("**") and str(val).endswith("**"))
            r.italic = (str(val).startswith("*") and str(val).endswith("*") and not r.bold)
            r.font.color.rgb = RGB_DARK

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2); ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(source_note)
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = RGB_GREY
    return tbl


def parse_md_section(md_text: str, sec_num: int) -> str:
    """Extract content of '## {sec_num}. ...' up to next '## ' heading."""
    pat = rf"^## {sec_num}\..*?\n(.*?)(?=^## |\Z)"
    m = re.search(pat, md_text, flags=re.M | re.S)
    return m.group(1).strip() if m else ""


def render_md_block(doc, md_chunk: str):
    """Convert markdown paragraphs, subheadings (###/####), bullets, and markdown tables into native DOCX elements."""
    lines = md_chunk.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_heading_bar(doc, ln[5:].strip(), level=3)
            i += 1
        elif ln.startswith("### "):
            add_heading_bar(doc, ln[4:].strip(), level=2)
            i += 1
        elif ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Parse markdown table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            aligns = [WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.LEFT if len(hdrs) <= 5 and j >= 1 else WD_ALIGN_PARAGRAPH.RIGHT for j in range(1, len(hdrs))]
            # For text-heavy competitor/TAM tables, left-align text columns
            if "Competitor" in hdrs[0]:
                aligns = [WD_ALIGN_PARAGRAPH.LEFT]*len(hdrs)
            elif "Addressable" in hdrs[0]:
                aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT]
            add_styled_table(doc, hdrs, trows, col_aligns=aligns, font_size=7.8)
        elif re.match(r"^(\d+\.\s+|- |\* )", ln):
            m = re.match(r"^(\d+\.\s+|- |\* )(.*)", ln)
            bullet_body = m.group(2).strip()
            add_bullet(doc, bullet_body, prefix="• ", size=9.3, space_after=3.0)
            i += 1
        else:
            # Join wrapped paragraph lines
            para_lines = [ln]
            i += 1
            while i < len(lines) and lines[i].strip() and not lines[i].strip().startswith(("#", "|", "- ", "* ")) and not re.match(r"^\d+\.\s+", lines[i].strip()):
                para_lines.append(lines[i].strip())
                i += 1
            txt = " ".join(para_lines)
            is_note = txt.startswith("*Note:") or txt.startswith("*Sources:")
            add_para(doc, txt, size=8.3 if is_note else 9.5, space_after=4.5, italic=is_note, color=RGB_GREY if is_note else RGB_DARK)


def fmt_m(v): return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
def fmt_b(v): return f"${v/1000:,.1f}B" if v >= 0 else f"(${abs(v)/1000:,.1f}B)"
def fmt_p(v): return f"{v*100:.1f}%"
def fmt_p2(v): return f"{v*100:.2f}%"
def fmt_x(v): return f"{v:.1f}x"
def fmt_ps(v): return f"${v:,.2f}"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    md_task1 = TASK1_PATH.read_text(encoding="utf-8")

    doc = Document()
    # Page setup: Letter, 0.70" margins (usable width = 7.1", charts capped <= 6.0" per spec)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("AMAZON.COM, INC. (NASDAQ: AMZN) — INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = RGB_GREY

        # Running footer with DRAFT disclaimer + Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(7.5); rf1.font.color.rgb = RGB_GREY
        add_field(ftr.add_run(), "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(7.5); rf2.font.color.rgb = RGB_GREY
        add_field(ftr.add_run(), "NUMPAGES")
        for r in ftr.runs:
            r.font.name = "Calibri"; r.font.size = Pt(7.5); r.font.color.rgb = RGB_GREY

    # Default Normal style
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # Pull headline audited numbers
    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C23"].value)
    imp_ret = float(ws_val["G23"].value)
    rating = str(ws_val["D23"].value)
    fd_sh = float(ws_dcf["C11"].value)
    mkt_cap = float(ws_dcf["C12"].value)
    core_ev = float(ws_dcf["C18"].value)
    head_ev = mkt_cap + float(ws_dcf["C13"].value) - float(ws_dcf["C16"].value)
    wacc_v = float(ws_wacc["C30"].value)
    tg_v = float(ws_dcf["C22"].value)
    exit_m = float(ws_dcf["C23"].value)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner Table
    btbl = doc.add_table(rows=2, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = btbl.rows[0].cells[0]; shade_cell(c0, "8B0000"); set_cell_margins(c0, 35, 35, 80, 80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.bold = True; r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c1 = btbl.rows[1].cells[0]; shade_cell(c1, HEX_NAVY); set_cell_margins(c1, 70, 70, 100, 100)
    p1 = c1.paragraphs[0]; p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   AMAZON.COM, INC. (NASDAQ: AMZN)")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14); r1a.bold = True; r1a.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1b = c1.add_paragraph(); p1b.paragraph_format.space_before = Pt(2); p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Consumer Discretionary / Cloud Infrastructure, E-Commerce & Digital Advertising  |  Date: November 28, 2026  |  USD / US GAAP")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.8); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # 2-Column Top Tearsheet: Left Rating/Analyst Box | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.55); right_c.width = Inches(4.55)
    shade_cell(left_c, HEX_ALT); set_cell_margins(left_c, 65, 65, 80, 80)
    set_cell_margins(right_c, 20, 20, 60, 20)

    lp = left_c.paragraphs[0]; lp.paragraph_format.space_after = Pt(3)
    rr = lp.add_run(f"RATING: {rating}")
    rr.font.name = "Calibri"; rr.font.size = Pt(13); rr.bold = True; rr.font.color.rgb = RGB_GREEN

    meta_lines = [
        ("12M Target Price:", f"{fmt_ps(tgt_px)} ({imp_ret*100:+.1f}%)"),
        ("Current Price (11/27/26):", fmt_ps(cur_px)),
        ("52-Week Range:", "$196.00 – $287.20"),
        ("Fully Diluted Shares:", f"{fd_sh:,.1f}M"),
        ("FD Market Cap:", f"${mkt_cap/1000:,.1f}B"),
        ("Core Operating EV*:", f"${core_ev/1000:,.1f}B"),
        ("Headline EV (Ex-AI):", f"${head_ev/1000:,.1f}B"),
        ("Bear / Base / Bull:", "$190 / $295 / $390"),
        ("Prepared for Review:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Date:", "2026-11-28"),
    ]
    for k, v in meta_lines:
        pm = left_c.add_paragraph(); pm.paragraph_format.space_before = Pt(0); pm.paragraph_format.space_after = Pt(1.8)
        rk = pm.add_run(k + " "); rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.bold = True; rk.font.color.rgb = RGB_NAVY
        rv = pm.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = RGB_DARK

    rp = right_c.paragraphs[0]; rp.alignment = WD_ALIGN_PARAGRAPH.CENTER; rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.35))
    rps = right_c.add_paragraph(); rps.alignment = WD_ALIGN_PARAGRAPH.CENTER; rps.paragraph_format.space_after = Pt(0)
    rs1 = rps.add_run("Figure 1: AMZN 24M Price Performance vs. $295.00 Target. Source: Morningstar / Digrin (11/27/26).")
    rs1.font.name = "Calibri"; rs1.font.size = Pt(7.2); rs1.italic = True; rs1.font.color.rgb = RGB_GREY

    # Section Bar
    sbar = doc.add_table(rows=1, cols=1); sbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    sc = sbar.rows[0].cells[0]; shade_cell(sc, HEX_SUB); set_cell_margins(sc, 40, 40, 80, 80)
    psb = sc.paragraphs[0]; psb.paragraph_format.space_after = Pt(0)
    rsb = psb.add_run("INITIATING COVERAGE — BUY ($295 PT, +16.1%) | LOOK PAST THE $220B+ AI CAPEX TROUGH TO THE $578B AWS BACKLOG & $240B FCF HARVEST")
    rsb.font.name = "Calibri"; rsb.font.size = Pt(9.2); rsb.bold = True; rsb.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets
    add_bullet(doc, "**Initiate BUY with $295.00 12-Month Target (+16.1% Upside):** At $254.12 (Nov 27, 2026), AMZN's Core Operating EV ($2,694.5B, net of $200.0B after-tax/haircut Anthropic & OpenAI equity stakes) trades at just 14.7x LTM GAAP EBITDA and 10.7x FY2027E GAAP EBITDA ($251.6B)—a ~18%–35% discount to Big Tech peers (16.5x LTM median) and retail benchmarks (WMT 23.2x). Our $295 target blends Perpetuity DCF ($223.76, 25%), Exit Multiple DCF ($320.55 at 10.5x FY31E EBITDA, 30%), Forward Comps ($317.74 at 13.5x FY27E EBITDA, 25%), and SOTP ($326.92, 20%), corroborated by our $293.00 probability-weighted scenario value `[ASSUMPTION]`.", size=8.6, space_after=2.5)
    add_bullet(doc, "**AWS Re-Acceleration (+39.3% YoY) & $578B Contract Backlog Validate AI CapEx:** AWS accelerated from 19.7% growth in FY2025 to 39.3% YoY in Q3 2026 ($183.9B annualized run rate, 38.7% operating margin) as remaining performance obligations surged 2.9x YoY to $578B (6.1-yr weighted life), anchored by >$100B compute expansions with both OpenAI ($138B total) and Anthropic (>$100B). AWS custom silicon (Trainium/Graviton/Nitro) surpassed a $25B annual run rate with Bedrock token volume up ~17x YoY, underpinning our conservative 22.9% FY26E–FY31E AWS CAGR ($176.7B → $496.3B) `[ASSUMPTION]`.", size=8.6, space_after=2.5)
    add_bullet(doc, "**AI CapEx Trough ($220B FY26E → $254B FY27E) Sets Up a $240B FCF Harvest:** Near-term negative FCF (LTM -$42.4B; FY26E -$12.3B) and $115.1B of 9M 2026 bond issuance reflect front-loaded gigawatt data center construction rather than structural deterioration. Even retaining SBC ($20B–$29B/yr) as real expense and deducting 2.0% of revenue for capitalized video content, mix shift toward AWS (34.1% of FY31E sales) and Advertising ($165.3B by FY31E) expands GAAP EBIT margins from 13.4% (FY26E) to 20.3% (FY31E), driving Levered FCF to $64.2B (FY28E), $133.0B (FY29E), and $240.0B (FY31E) `[ASSUMPTION]`.", size=8.6, space_after=2.5)
    add_bullet(doc, "**Key Risks Balanced by $200B Net AI Equity Cushion:** Primary downside risks include prolonged FY27–28 CapEx >$260B/yr delaying ROIC payback, cloud share competition vs. Google Cloud (+103% YoY) and Azure (+48%), federal FTC (Mar 2027) and California (Jan 2027) antitrust trials plus the Aug 2026 FTC ad-auction complaint, and tariff headwinds. Crucially, even assigning $0 credit to Amazon's $290.3B gross Anthropic/OpenAI stakes, Exit Multiple DCF ($302.43) and SOTP ($308.80) still imply +19%–22% upside.", size=8.6, space_after=3.5)

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 7, 8, 9, 10]
    p1_hdrs = ["Key Metric ($M except per-share)", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Net Sales ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["  YoY Net Sales Growth (%)"] + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
        ["AWS Segment Net Sales ($M)"] + [fmt_m(ws_rev.cell(12, c).value) for c in p1_cols],
        ["Gross Margin (%)"] + [fmt_p(ws_is.cell(11, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(17, c).value) for c in p1_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Retained)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["Core Operating Diluted EPS ($)"] + [fmt_ps(ws_is.cell(37, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(24, c).value) for c in p1_cols],
        ["Core EV / EBITDA (x, at $254.12)"] + [fmt_x(core_ev / ws_is.cell(20, c).value) for c in p1_cols],
        ["Core P/E (x, at $254.12)"] + [fmt_x(cur_px / ws_is.cell(37, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 4, 6, 8}, font_size=7.6,
                     source_note="*Core EV ($2,694.5B) = FD Market Cap ($2,804.6B) + Gross Fin. Debt ($204.2B ex-ASC 842 op leases) - Cash/Mkt Sec ($114.2B) - Net AI Stakes ($200.0B). 'A'=SEC actual; 'E'=draft estimate [ASSUMPTION].")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    add_field(p_toc.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
    add_para(doc, "Note: Table of Contents page numbers populate automatically upon Word/LibreOffice field update. All exhibits and financial tables reconcile directly to the audited 9-tab workbook (AMZN_Financial_Model_2026-11-28.xlsx).", size=8.5, italic=True, color=RGB_GREY)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_para(doc, "We initiate coverage of Amazon.com, Inc. (NASDAQ: AMZN) with a **BUY** rating and a **12-month Price Target of $295.00**, representing **+16.1% upside** from the November 27, 2026 closing price of $254.12 (and +15.3% upside on our $293.00 probability-weighted Bear/Base/Bull expected value). Amazon stands at a rare institutional inflection point: the equity market is penalizing peak FY2026–FY2027 AI infrastructure cash outflows ($220B → $254B CapEx; -$42.4B LTM FCF) while under-pricing both the contracted multi-year earnings power of its **$578 billion cloud backlog** and **$290.3 billion in gross Anthropic and OpenAI equity holdings** sitting on its balance sheet.")

    add_heading_bar(doc, "Four Core Pillars of Our BUY Thesis", level=2)
    add_bullet(doc, "**Pillar 1 — AWS AI Inflection & Custom Silicon Economics ($578B Backlog):** After decelerating to 13.3% growth in FY2023 during enterprise cloud optimization, AWS re-accelerated to 18.5% (FY2024), 19.7% (FY2025), and **39.3% YoY in Q3 2026** ($46.0B quarterly revenue; $183.9B annualized run rate) while expanding segment operating margins to **38.7%**. Remaining performance obligations nearly tripled YoY from $200B to **$578B** (6.1-year weighted-average remaining life), anchored by multi-gigawatt compute expansions with OpenAI ($138B total over 8 years) and Anthropic (>$100B over 10 years). Critically, AWS's custom silicon portfolio (Trainium2/3, Graviton5, Nitro) surpassed a **$25B annual run rate** in Q2 2026, lowering AI inference unit costs by 30%–40% vs. merchant GPUs and creating a structural margin moat alongside Bedrock (token volume +17x YoY) and planned late-2027 external Trainium chip sales.")
    add_bullet(doc, "**Pillar 2 — Structural Margin Expansion via Services Mix & Logistics Automation:** Services revenue (AWS, 3P Seller Services, Advertising, Prime Subscriptions) reached **60.6% of LTM Q3 2026 net sales** (up from 48.5% in FY2021), transforming Amazon's profit structure. Combined with the eight-region U.S. fulfillment redesign (>76% intra-region fulfillment) and >1 million deployed warehouse robots (*Proteus*, *Sparrow*), consolidated GAAP operating margins surged from 2.4% (FY2022) to a record **13.9% in Q3 2026**. Even retaining Stock-Based Compensation ($20B–$29B/yr) as a real operating expense and absorbing peak 5-year AI server depreciation ($113B–$180B/yr), we model consolidated GAAP EBIT margins expanding +690 bps from 13.4% (FY2026E) to **20.3% (FY2031E)** `[ASSUMPTION]`.")
    add_bullet(doc, "**Pillar 3 — Transient AI CapEx Trough Precedes a Massive FCF Harvest:** Management's ~$220B FY2026 CapEx plan (and our modeled $253.5B FY2027E peak) mirrors Amazon's 2020–2021 fulfillment buildout—front-loading fixed capacity ahead of contracted multi-year demand. As gigawatt campuses reach steady-state utilization and CapEx/Revenue normalizes from 26.5% (FY2027E) toward 13.5% (FY2031E, ~$196B/yr matching ~$180B D&A), Levered Free Cash Flow inflects dramatically from **-$12.3B (FY2026E)** and **+$2.1B (FY2027E)** to **+$64.2B (FY2028E)**, **+$133.0B (FY2029E)**, and **+$240.0B (FY2031E)** `[ASSUMPTION]`, enabling rapid deleveraging and resumed share repurchases ($135B cumulative FY29E–FY31E).")
    add_bullet(doc, "**Pillar 4 — Compelling Core Valuation + $200B Net AI Equity Cushion:** Stripping out Cash & Marketable Securities ($114.2B) and our conservatively haircut **$200.0B** net realizable value for Anthropic ($238.7B gross, post-Nov 18, 2026 IPO) and OpenAI ($50.0B gross) stakes—after deducting ~$50.8B embedded deferred tax liability (23%) and ~$39.5B (~16.6%) lock-up/concentration haircut—Amazon's Core Operating EV ($2,694.5B) trades at just **14.7x LTM GAAP EBITDA** and **10.7x FY2027E EBITDA**, a steep discount to Big Tech peers (16.5x LTM median) and blue-chip retail (WMT 23.2x). Even assigning **$0 value** to AI equity stakes, Exit Multiple DCF ($302.43) and SOTP ($308.80) still support a BUY rating.")

    add_heading_bar(doc, "Balanced Risk Assessment & Disconfirming Evidence", level=2)
    render_md_block(doc, parse_md_section(md_task1, 9))

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — TASK 1 VERBATIM + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)
    add_heading_bar(doc, "2.1 Business Description & Scale", level=2)
    render_md_block(doc, parse_md_section(md_task1, 1))
    add_chart(doc, "chart_05_revenue_disaggregation_mix.png",
              "Figure 2: Structural Revenue Mix Shift Toward High-Margin Services (FY2021A – FY2031E)",
              "AMZN FY2023 & FY2025 Form 10-K Note 10, Q3 2026 Form 10-Q Note 8, internal draft model [ASSUMPTION].")

    add_heading_bar(doc, "2.2 Company History & Strategic Evolution", level=2)
    render_md_block(doc, parse_md_section(md_task1, 2))

    add_heading_bar(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_block(doc, parse_md_section(md_task1, 3))

    add_heading_bar(doc, "2.4 Products & Services Ecosystem", level=2)
    render_md_block(doc, parse_md_section(md_task1, 4))
    add_chart(doc, "chart_06_aws_revenue_and_margin.png",
              "Figure 3: AWS Revenue Hyper-Growth & Operating Margin Durability (FY2021A – FY2031E)",
              "AMZN FY2023/FY2025 10-K, Q3 2026 10-Q ($578B contract backlog as of Sep 30, 2026), internal draft model [ASSUMPTION].")

    add_heading_bar(doc, "2.5 Customers & Go-to-Market Architecture", level=2)
    render_md_block(doc, parse_md_section(md_task1, 5))

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY", level=1)
    add_heading_bar(doc, "3.1 Industry Overview", level=2)
    render_md_block(doc, parse_md_section(md_task1, 6))

    add_heading_bar(doc, "3.2 Competitive Landscape & Moat Assessment", level=2)
    render_md_block(doc, parse_md_section(md_task1, 7))
    add_chart(doc, "chart_17_cloud_market_share_backlog.png",
              "Figure 4: Cloud Infrastructure Market Share & Multi-Year AI Backlog Race (Q3 2026)",
              "Synergy Research Group Q3 2026 Cloud Market Share Report (Nov 2026) & Q3 2026 SEC 10-Q filings (MSFT, ORCL, AMZN, GOOGL).")

    add_heading_bar(doc, "3.3 Total Addressable Market (TAM)", level=2)
    render_md_block(doc, parse_md_section(md_task1, 8))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_heading_bar(doc, "4.1 Historical Performance & Revenue Trajectory (FY2021A – FY2031E)", level=2)
    add_para(doc, "Amazon's historical financial trajectory from FY2021A through LTM Q3 2026 reflects a remarkable operational transformation. Consolidated net sales compounded at **11.1% annually** from $469,822M (FY2021A) to $716,924M (FY2025A) before re-accelerating to **$797,455M on an LTM Q3 2026 basis** (+16.0% YoY in 9M 2026) on the back of AWS's AI surge (+35.1% 9M 2026; +39.3% Q3 2026) and Advertising resilience ($78.0B LTM). Concurrently, GAAP operating income expanded nearly 8.5x from its FY2022 trough ($12,248M, 2.4% margin) to $104,366M (13.1% margin) in LTM Q3 2026. Anchored to 9M 2026 actuals plus Q4 2026 management guidance ($240B–$247B revenue; $28.5B–$33.5B EBIT), we project FY2026E net sales of **$828,394M (+15.6%)** and GAAP EBIT of **$111,005M (13.4% margin)**, compounding to **$1,453,352M revenue (11.9% 5Y CAGR)** and **$295,031M EBIT (20.3% margin)** by FY2031E `[ASSUMPTION]`.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 5: Consolidated Net Sales & YoY Growth Trajectory (FY2021A – FY2031E)",
              "AMZN FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 6: Revenue by Reportable Segment — North America, International & AWS (FY2021A – FY2031E)",
              "AMZN FY2023/FY2025 10-K Note 10, Q3 2026 10-Q Note 8, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 7: Consolidated Net Sales by Geography — Customer Location (FY2021A – FY2031E)",
              "AMZN FY2023/FY2025 10-K Note 10, internal draft model [ASSUMPTION].")

    # Segment & Disaggregation Summary Table (FY23A, FY24A, FY25A, FY26E, FY27E, FY29E, FY31E)
    m_cols = [4, 5, 6, 8, 9, 11, 13]
    m_hdrs = ["Segment / Revenue Line ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E"]
    seg_trows = [
        ["North America Net Sales"] + [fmt_m(ws_rev.cell(6, c).value) for c in m_cols],
        ["International Net Sales"] + [fmt_m(ws_rev.cell(9, c).value) for c in m_cols],
        ["AWS Net Sales"] + [fmt_m(ws_rev.cell(12, c).value) for c in m_cols],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev.cell(15, c).value) for c in m_cols],
        ["  Online Stores (1P)"] + [fmt_m(ws_rev.cell(28, c).value) for c in m_cols],
        ["  Third-Party Seller Services"] + [fmt_m(ws_rev.cell(30, c).value) for c in m_cols],
        ["  Advertising Services"] + [fmt_m(ws_rev.cell(31, c).value) for c in m_cols],
        ["  Subscription Services (Prime)"] + [fmt_m(ws_rev.cell(32, c).value) for c in m_cols],
        ["  Physical Stores & Other"] + [fmt_m(ws_rev.cell(29, c).value + ws_rev.cell(34, c).value) for c in m_cols],
        ["North America EBIT ($M)"] + [fmt_m(ws_rev.cell(19, c).value) for c in m_cols],
        ["International EBIT ($M)"] + [fmt_m(ws_rev.cell(21, c).value) for c in m_cols],
        ["AWS EBIT ($M)"] + [fmt_m(ws_rev.cell(23, c).value) for c in m_cols],
    ]
    add_styled_table(doc, m_hdrs, seg_trows, highlight_rows={2, 3, 11}, font_size=7.6,
                     source_note="Source: Audited AMZN Revenue Model tab (FY2023/FY2025 10-K Note 10, Q3 2026 10-Q Note 8, Base Case projections [ASSUMPTION]).")

    add_heading_bar(doc, "4.2 Profitability, Margin Bridge & Operating Leverage Assumptions", level=2)
    add_para(doc, "Our Base Case projection assumptions `[ASSUMPTION]` balance high-margin revenue mix tailwinds against rising AI infrastructure depreciation:")
    add_bullet(doc, "**Gross Margin Expansion (+500 bps FY26E–FY31E):** Cost of Sales declines from 47.8% of revenue in FY2026E to 42.8% in FY2031E (Gross Margin rising from 52.2% to 57.2%) as AWS expands from 21.3% to 34.1% of revenue and Advertising expands from 9.8% to 11.4%.")
    add_bullet(doc, "**Fulfillment Efficiency vs. Technology & Infrastructure Investment:** Fulfillment expense leverages -220 bps (14.9% → 12.7% of sales) via regionalization and robotics density. Conversely, Technology & Infrastructure rises from 16.5% (FY2026E) to a peak of 17.5% (FY2029E) before moderating to 17.3% (FY2031E), explicitly absorbing the surge in 5-year AI server depreciation (D&A climbing from 10.1% / $83.7B in FY2026E to 13.6% / $165.6B in FY2029E and $180.2B in FY2031E).")
    add_bullet(doc, "**Strict GAAP SBC & Tax Discipline:** Stock-Based Compensation ($20.7B FY26E → $29.1B FY31E; 2.5% → 2.0% of sales) remains strictly expensed inside GAAP EBIT and EBITDA. Cash/effective tax rates reflect the 2025 Tax Act's 100% bonus depreciation benefit in FY2027E–FY2028E (18.0%–18.5%), normalizing to 21.0% by FY2031E. Non-operating AI equity mark-to-market gains ($68.4B actual in 9M 2026) are conservatively set to **$0** in FY2027E–FY2031E.")

    add_chart(doc, "chart_07_segment_ebit_contribution.png",
              "Figure 8: Segment Operating Income Contribution — AWS Engine & Retail Inflection",
              "AMZN FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_10_gross_and_ebit_margins.png",
              "Figure 9: Consolidated Gross, GAAP EBITDA & GAAP EBIT Margin Trajectory (SBC Retained)",
              "Audited AMZN Income Statement tab (FY2021A – FY2031E) [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_leverage_breakdown.png",
              "Figure 10: Operating Expense Leverage — Fulfillment Deflation vs. Tech & Infrastructure Investment",
              "Audited AMZN Income Statement tab (FY2021A – FY2031E) [ASSUMPTION].")

    add_heading_bar(doc, "4.3 AI CapEx Supercycle, Cash Flow Harvest & Balance Sheet Fortitude", level=2)
    add_para(doc, "Amazon's cash flow statement captures the central debate in mega-cap technology: gross purchases of property and equipment jumped from $52.7B (FY2023A) and $83.0B (FY2024A) to $131.8B (FY2025A) and **$215.2B LTM Q3 2026** (FY2026E guided at ~$220B; modeled peak of **$253.5B / 26.5% of sales in FY2027E**). Roughly 75% of 9M 2026 property additions ($147.2B of $196.9B accrual additions) went directly into AWS data centers and AI compute. Crucially, our cash flow model also deducts **-2.0% of revenue** (`CF Row 16`, ~$16.6B–$29.1B/yr) for capitalized Prime Video/sports content and other operating asset additions to mirror historical cash conversion (-2.2% FY25A; -2.3% LTM Q3 26). Even under this conservative cash framework, as CapEx moderates from 26.5% (FY2027E) to 13.5% (FY2031E), Levered Free Cash Flow inflects from **$(12.3)B (FY2026E)** and **$2.1B (FY2027E)** to **$64.2B (FY2028E)**, **$133.0B (FY2029E)**, and **$240.0B (FY2031E)**, allowing Amazon to deleverage Gross Debt from a $271.0B peak (FY2027E) back to $191.0B (FY2031E) while funding $135B of FY29E–FY31E share repurchases `[ASSUMPTION]`.")

    add_chart(doc, "chart_12_ai_capex_vs_cfo_fcf.png",
              "Figure 11: The AI CapEx Supercycle — CFO vs. Gross CapEx & Levered Free Cash Flow Harvest",
              "Audited AMZN Cash Flow Statement tab (FY2021A – FY2031E); includes -2.0% Rev capitalized content spend [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_debt_cash_ai_stakes.png",
              "Figure 12: Capital Structure & Liquidity Cushion — Gross Financial Debt vs. Cash & Net AI Stakes",
              "AMZN 10-K / Q3 2026 10-Q Notes 2, 3, 5 (excludes $100.3B ASC 842 operating leases) & draft model [ASSUMPTION].")

    add_heading_bar(doc, "4.4 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_para(doc, "Using our single workbook-wide `Case` selector (`Scenarios!C4`), we stress-test Amazon across three fully integrated 3-statement scenarios—verifying that the Balance Sheet balances (`0.00`) and Cash remains comfortably positive (`>= $43.9B`) even in the Bear Case:")
    sc_hdrs = ["Scenario (Prob.)", "FY26-31E Rev CAGR", "FY31E AWS Rev", "FY31E EBIT Mgn", "FY31E Lev FCF", "Perp DCF", "Exit DCF", "Blended Target"]
    sc_rows = [
        ["Bear Case (20%)", "7.8%", "$318B", "12.5%", "$97,359M", "$66.60", "$161.44", "$190.00 (-25.2%)"],
        ["Base Case (60%)", "11.9%", "$496B", "20.3%", "$240,010M", "$223.76", "$320.55", "$295.00 (+16.1%)"],
        ["Bull Case (20%)", "15.2%", "$669B", "24.8%", "$356,468M", "$353.53", "$482.92", "$390.00 (+53.5%)"],
        ["Prob-Weighted EV", "—", "—", "—", "—", "—", "—", "$293.00 (+15.3%)"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, highlight_rows={1, 3}, font_size=7.8,
                     source_note="Source: Audited AMZN Financial Model (Case=1/2/3 runs via Scenarios!C4; all Balance Checks = 0.00 across all 3 scenarios) [ASSUMPTION].")
    add_chart(doc, "chart_14_scenario_revenue_fcf_comparison.png",
              "Figure 13: Bear / Base / Bull Scenario Valuation Targets & FY2031E Cash Flow Outcomes",
              "Audited AMZN Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (TASK 3 RECONCILED TO EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_heading_bar(doc, "5.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Valuation", level=2)
    add_para(doc, f"We value Amazon using an institutional 5-year Unlevered Free Cash Flow DCF (`FY2027E–FY2031E`) discounted at a gross-capitalization WACC of **{fmt_p2(wacc_v)}** (`WACC!C30`, named range `DCF_WACC`). Cost of Equity (**10.57%**) combines the 4.94% 10-year US Treasury yield (Nov 27, 2026), a 1.25 Blume-adjusted equity beta `[ASSUMPTION]`, and a 4.50% Damodaran US ERP. After-tax Cost of Debt (**4.19%**) reflects AMZN's AA-rated 5.30% July 2036 senior notes at a 21.0% marginal tax rate, weighted strictly on gross capitalization (`E = $2,804.6B` / `93.21%`, `D = $204.2B` / `6.79%`, `P = $0` / `0.00%`; excluding `$100.3B` ASC 842 operating leases).")
    add_para(doc, f"Explicit UFCFs are discounted using the mid-year convention (`t - 0.5`: 0.5..4.5), generating **$347,819M** in PV of explicit cash flows. Under our **Perpetuity Growth Method** (`g = 3.25%`, discounted at mid-year `4.5`), PV of TV equals **$2,011,643M** (**85.3% of EV**—above the 50%–70% mature diagnostic due to the FY27E $253.5B CapEx trough and >10% Year 5 growth; we retain fundamental inputs rather than tuning WACC or `g`), yielding **$223.76/share** (implying a severely conservative **6.5x FY31E EBITDA** exit multiple). Cross-checking via our **Exit Multiple Method** (**10.5x FY31E EBITDA = $475.2B**, strictly discounted at end-of-year `N = 5.0`) yields **$320.55/share (+26.1%)**—and **$302.43/share (+19.0%)** even assigning **$0 value** to Amazon's $290.3B gross Anthropic/OpenAI equity stakes.")

    # DCF Bridge Table
    dcf_hdrs = ["DCF Valuation Bridge ($M except per-share)", "Perpetuity (g=3.25%)", "Exit Mult. (10.5x)"]
    dcf_rows = [
        ["PV of Explicit 5-Year UFCFs (FY27E-FY31E, Mid-Year)", fmt_m(ws_dcf["C45"].value), fmt_m(ws_dcf["D45"].value)],
        ["Undiscounted Terminal Value", fmt_m(ws_dcf["C46"].value), fmt_m(ws_dcf["D46"].value)],
        ["PV of Terminal Value (Perp: t=4.5 | Exit: t=5.0)", fmt_m(ws_dcf["C47"].value), fmt_m(ws_dcf["D47"].value)],
        ["Implied Enterprise Value (EV)", fmt_m(ws_dcf["C48"].value), fmt_m(ws_dcf["D48"].value)],
        ["  Memo: Terminal Value % of EV (Diagnostic)", fmt_p(ws_dcf["C49"].value), fmt_p(ws_dcf["D49"].value)],
        ["  Memo: Implied Terminal EV / FY31E EBITDA", fmt_x(ws_dcf["C50"].value), fmt_x(ws_dcf["D50"].value)],
        ["Less: Total Gross Financial Debt (Excl. Op Leases)", fmt_m(ws_dcf["C51"].value), fmt_m(ws_dcf["D51"].value)],
        ["Plus: Cash & Marketable Securities (Sep 30, 2026)", fmt_m(ws_dcf["C53"].value), fmt_m(ws_dcf["D53"].value)],
        ["Plus: Net Realizable AI Equity Stakes (After-Tax/Haircut)", fmt_m(ws_dcf["C54"].value), fmt_m(ws_dcf["D54"].value)],
        ["Implied Equity Value ($M)", fmt_m(ws_dcf["C55"].value), fmt_m(ws_dcf["D55"].value)],
        ["Implied Share Price (11,036.4M Diluted Shares)", fmt_ps(ws_dcf["C56"].value), fmt_ps(ws_dcf["D56"].value)],
        ["Stress Check: Implied Share Price Excl. AI Stakes ($0)", fmt_ps(ws_dcf["C58"].value), fmt_ps(ws_dcf["D58"].value)],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, highlight_rows={3, 9, 10}, font_size=8.0,
                     source_note="Source: Audited AMZN DCF & WACC tabs (WACC = 10.13%, SBC retained in GAAP EBIT/UFCF, Q3 2026 10-Q bridge).")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 14: Perpetuity Growth DCF 5×5 Sensitivity Matrix — WACC vs. Terminal Growth Rate (g)",
              "Audited AMZN DCF tab (live SUMPRODUCT grid; Base center cell = $223.76/sh).")
    add_chart(doc, "chart_29_dcf_exit_sensitivity_heatmap.png",
              "Figure 15: Exit Multiple DCF 5×5 Sensitivity Matrix — WACC vs. FY2031E Exit EV/EBITDA",
              "Audited AMZN DCF tab (live SUMPRODUCT grid, end-of-year N=5.0; Base center cell = $320.55/sh).")
    add_chart(doc, "chart_30_dcf_value_bridge_waterfall.png",
              "Figure 16: Enterprise-to-Equity Value Bridge Waterfall (Exit Multiple Base = $320.55/sh)",
              "Audited AMZN DCF tab (Q3 2026 10-Q Cash $114.2B, Gross Financial Debt $204.2B, Net AI Stakes $200.0B).")

    add_heading_bar(doc, "5.2 Comparable Company Analysis & Sum-of-the-Parts (SOTP)", level=2)
    add_para(doc, "Across our 8-company Big Tech and global retail peer set (`MSFT`, `GOOGL`, `META`, `ORCL`, `WMT`, `COST`, `SHOP`, `MELI`), the full-group median trades at **17.9x LTM EV/EBITDA** and **22.7x Forward P/E**, while the 4-company Big Tech cloud/ads sub-group trades at **16.5x LTM EV/EBITDA** and **6.8x LTM EV/Revenue**. On a Core Operating EV basis ($2,694.5B), AMZN trades at just **14.7x LTM EBITDA** and **10.7x FY2027E EBITDA**. Applying a conservative **12.0x / 13.5x / 15.0x** EV/EBITDA band to FY2027E EBITDA ($251.6B) yields **$283.54 / $317.74 / $351.93 per share**. Independently, our **Sum-of-the-Parts (SOTP)** valuation—valuing AWS at 23.0x FY27E EBIT ($2,128B), Advertising at 6.5x FY27E Sales ($625B), and Core Retail/3P/Prime at 1.2x FY27E Sales ($744B, vs. WMT 1.5x / COST 1.6x) plus +$110.1B Net Cash & AI Stakes—implies **$326.92/share** ($281.81–$372.03 range; **$308.80** excluding AI stakes).")

    # Comparable Companies Table (8 peers + Stats + AMZN)
    comp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap", "EV ($M)", "LTM Rev", "YoY Gr", "GM %", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 20, 22]:
        nm = str(ws_comp.cell(r, 1).value)
        tkr = ws_comp.cell(r, 2).value
        lbl = f"{nm} ({tkr})" if tkr and tkr != "—" else nm
        if r in range(6, 14) or r == 22:
            comp_rows.append([
                lbl[:28], fmt_ps(ws_comp.cell(r, 3).value), fmt_m(ws_comp.cell(r, 4).value), fmt_m(ws_comp.cell(r, 7).value),
                fmt_m(ws_comp.cell(r, 8).value), fmt_p(ws_comp.cell(r, 9).value), fmt_p(ws_comp.cell(r, 10).value),
                fmt_p(ws_comp.cell(r, 12).value), fmt_x(ws_comp.cell(r, 13).value), fmt_x(ws_comp.cell(r, 14).value),
                fmt_x(ws_comp.cell(r, 15).value)
            ])
        else:
            comp_rows.append([
                lbl[:28], "—", "—", "—", "—", fmt_p(ws_comp.cell(r, 9).value), fmt_p(ws_comp.cell(r, 10).value),
                fmt_p(ws_comp.cell(r, 12).value), fmt_x(ws_comp.cell(r, 13).value), fmt_x(ws_comp.cell(r, 14).value),
                fmt_x(ws_comp.cell(r, 15).value)
            ])
    add_styled_table(doc, comp_hdrs, comp_rows, highlight_rows={10, 13, 14}, font_size=7.0,
                     source_note="Source: Audited AMZN Comparable Companies tab (Nov 27, 2026 closing prices; LTM metrics from 2026 SEC filings; AMZN EV = Core Operating EV).")

    add_chart(doc, "chart_31_peer_comps_multiples.png",
              "Figure 17: Comparable Companies Benchmarking — LTM EV/EBITDA & Forward P/E",
              "Audited AMZN Comparable Companies tab (Close Nov 27, 2026; primary 2026 SEC filings).")
    add_chart(doc, "chart_33_sotp_valuation_breakdown.png",
              "Figure 18: Sum-of-the-Parts (SOTP) Valuation Breakdown (Base = $326.92/sh)",
              "Audited AMZN Valuation Summary tab (FY2027E SOTP: AWS 23x EBIT, Ads 6.5x Rev, Retail 1.2x Rev + Net Cash/AI Stakes).")

    add_heading_bar(doc, "5.3 Multi-Methodology Valuation Summary & Football Field", level=2)
    vs_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return"]
    vs_rows = []
    for r in [16, 17, 18, 19, 20, 21, 22, 23]:
        if r == 23:
            vs_rows.append(["12-Month Target Price (Rounded Nearest $5) — BUY", fmt_ps(ws_val["B22"].value), fmt_ps(tgt_px), fmt_ps(ws_val["D22"].value), "100.0%", fmt_ps(tgt_px), f"{imp_ret*100:+.1f}%"])
        else:
            vs_rows.append([
                str(ws_val.cell(r, 1).value), fmt_ps(ws_val.cell(r, 2).value), fmt_ps(ws_val.cell(r, 3).value),
                fmt_ps(ws_val.cell(r, 4).value), fmt_p(ws_val.cell(r, 5).value), fmt_ps(ws_val.cell(r, 6).value),
                f"{ws_val.cell(r, 7).value*100:+.1f}%"
            ])
    add_styled_table(doc, vs_hdrs, vs_rows, highlight_rows={6, 7}, font_size=7.8,
                     source_note="Source: Audited AMZN Valuation Summary tab. Standardized rating scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%.")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19: Amazon.com (AMZN) Valuation Football Field Summary ($254.12 Current vs. $295.00 Target)",
              "Audited AMZN Valuation Summary tab (55% Intrinsic DCF / 45% Forward Comps & SOTP; Diamonds denote Base Case).")

    # =========================================================================
    # APPENDICES: A (FINANCIAL TABLES), B (DATA SOURCES), C (DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: DETAILED FINANCIAL MODEL EXTRACTS (BASE CASE)", level=1)

    # Full Income Statement Table
    add_heading_bar(doc, "A.1 Consolidated Statements of Operations ($M, US GAAP)", level=2)
    a_cols = [4, 5, 6, 8, 9, 10, 11, 12, 13]
    a_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_trows = [
        ["Total Net Sales"] + [fmt_m(ws_is.cell(7, c).value) for c in a_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(9, c).value) for c in a_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(10, c).value) for c in a_cols],
        ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(11, c).value) for c in a_cols],
        ["Fulfillment"] + [fmt_m(ws_is.cell(12, c).value) for c in a_cols],
        ["Technology & Infrastructure"] + [fmt_m(ws_is.cell(13, c).value) for c in a_cols],
        ["Sales & Marketing"] + [fmt_m(ws_is.cell(14, c).value) for c in a_cols],
        ["G&A & Other OpEx"] + [fmt_m(ws_is.cell(15, c).value + ws_is.cell(16, c).value) for c in a_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(17, c).value) for c in a_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in a_cols],
        ["Memo: D&A Expense"] + [fmt_m(ws_is.cell(19, c).value) for c in a_cols],
        ["Memo: GAAP EBITDA"] + [fmt_m(ws_is.cell(20, c).value) for c in a_cols],
        ["Memo: Stock-Based Comp."] + [fmt_m(ws_is.cell(22, c).value) for c in a_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(31, c).value) for c in a_cols],
        ["Core Operating Net Income"] + [fmt_m(ws_is.cell(33, c).value) for c in a_cols],
        ["Core Diluted EPS ($)"] + [fmt_ps(ws_is.cell(37, c).value) for c in a_cols],
    ]
    add_styled_table(doc, a_hdrs, is_trows, highlight_rows={0, 2, 8, 11, 15}, font_size=6.8,
                     source_note="Source: Audited AMZN Income Statement tab (FY2025 10-K, Q3 2026 10-Q, Base Case estimates [ASSUMPTION]).")

    # Cash Flow & Balance Sheet Summary Table
    add_heading_bar(doc, "A.2 Cash Flow & Balance Sheet Highlights ($M, Balance Check = $0 Every Period)", level=2)
    cfbs_rows = [
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(17, c).value) for c in a_cols],
        ["Gross Purchases of PP&E"] + [fmt_m(ws_cf.cell(19, c).value) for c in a_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(24, c).value) for c in a_cols],
        ["  Levered FCF Margin (%)"] + [fmt_p(ws_cf.cell(25, c).value) for c in a_cols],
        ["Cash & Marketable Securities"] + [fmt_m(ws_bs.cell(34, c).value) for c in a_cols],
        ["Property & Equipment, Net"] + [fmt_m(ws_bs.cell(11, c).value) for c in a_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(15, c).value) for c in a_cols],
        ["Total Gross Financial Debt*"] + [fmt_m(ws_bs.cell(33, c).value) for c in a_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(30, c).value) for c in a_cols],
        ["Balance Check (A - L - E)"] + [fmt_m(ws_bs.cell(32, c).value) for c in a_cols],
    ]
    add_styled_table(doc, a_hdrs, cfbs_rows, highlight_rows={0, 2, 6, 7, 9}, font_size=6.8,
                     source_note="*Gross Financial Debt excludes ASC 842 operating lease liabilities ($100.3B at Sep 30, 2026). Balance Check = $0 and Cash Tie-Out = $0 across all periods.")

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("Amazon.com, Inc. FY2025 Form 10-K (filed Feb 6, 2026; Accession 0001018724-26-000004)",
         "https://www.sec.gov/Archives/edgar/data/1018724/000101872426000004/amzn-20251231.htm"),
        ("Amazon.com, Inc. Q3 2026 Form 10-Q (period ended Sep 30, 2026; filed Oct 30, 2026; Accession 0001018724-26-000040)",
         "https://www.sec.gov/Archives/edgar/data/1018724/000101872426000040/amzn-20260930.htm"),
        ("Amazon.com, Inc. Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed Oct 29, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1018724/000101872426000038/amzn-20260930xex991.htm"),
        ("Amazon.com, Inc. 2026 Definitive Proxy Statement (Form DEF 14A, filed Apr 9, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1018724/000110465926041026/tm261382-1_def14a.htm"),
        ("Amazon.com, Inc. FY2023 Form 10-K (FY2021-FY2022 segment & disaggregation actuals, filed Feb 2, 2024)",
         "https://www.sec.gov/Archives/edgar/data/1018724/000101872424000008/amzn-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (AMZN CIK 0001018724 & Peer Filings: MSFT, GOOGL, META, ORCL, WMT, COST, MELI)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001018724.json"),
        ("Market Data & 10-Year US Treasury Yield (Close Nov 27, 2026: AMZN $254.12; 10Y UST 4.94% — FRED DGS10 / Morningstar)",
         "https://fred.stlouisfed.org/series/dgs10"),
        ("Synergy Research Group — Worldwide Cloud Infrastructure Market Share Q3 2026 (Nov 2026)",
         "https://www.srgresearch.com/"),
        ("S&P Global Ratings — Amazon.com, Inc. Senior Unsecured Notes Rated 'AA' (March 10, 2026)",
         "https://www.spglobal.com/ratings/en/regulatory/article/-/view/sourceId/101673852"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(8.8); r_b.bold = True; r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    add_para(doc, "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon to execute securities transactions.", size=8.8)
    add_para(doc, "**Not Investment Advice:** This draft does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results. Investing in public equities involves material risk, including the possible loss of principal.", size=8.8)
    add_para(doc, "**Data Provenance & Assumption Notice:** All historical financial figures are extracted from primary SEC filings cited in Appendix B (FY2023 Form 10-K, FY2025 Form 10-K, Q3 2026 Form 10-Q, Q3 2026 Form 8-K, and 2026 DEF 14A). Forward financial projections, scenario parameters, WACC inputs, and SOTP valuation multiples represent illustrative analyst draft assumptions (`[ASSUMPTION]`) subject to independent human analyst verification. GAAP and Non-GAAP metrics are explicitly separated throughout; Stock-Based Compensation is retained as a real operating expense in GAAP EBIT and DCF Unlevered Free Cash Flow.", size=8.8)
    add_para(doc, "**Conflict & Rating Scale Disclosure:** Standardized 12-month total return rating scale: **Buy** (`>= +15.0%`), **Hold** (`-10.0% to +15.0%`), **Sell** (`<= -10.0%`). Neither the workspace nor its tooling holds any beneficial financial position in Amazon.com, Inc. or any peer issuer mentioned herein.", size=8.8)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    shdrs = ["Lead Research Analyst", "Supervisory Analyst Review", "Draft Date"]
    svals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-28"]
    for j in range(3):
        c_h = sign_tbl.rows[0].cells[j]; shade_cell(c_h, HEX_SUB); set_cell_margins(c_h, 40, 40, 60, 60)
        ph = c_h.paragraphs[0]; ph.alignment = WD_ALIGN_PARAGRAPH.CENTER; ph.paragraph_format.space_after = Pt(0)
        rh = ph.add_run(shdrs[j]); rh.font.name = "Calibri"; rh.font.size = Pt(8.5); rh.bold = True; rh.font.color.rgb = RGB_NAVY
        c_v = sign_tbl.rows[1].cells[j]; set_cell_margins(c_v, 50, 50, 60, 60)
        pv = c_v.paragraphs[0]; pv.alignment = WD_ALIGN_PARAGRAPH.CENTER; pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(svals[j]); rv.font.name = "Calibri"; rv.font.size = Pt(8.5); rv.font.color.rgb = RGB_DARK

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
