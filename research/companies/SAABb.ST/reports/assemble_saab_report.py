#!/usr/bin/env python3
"""
Programmatic DOCX Assembly for Saab AB (SAABb.ST / STO: SAAB-B.ST)
Institutional Equity Research Initiation Report Draft (35-48 pages, 22 embedded 300 DPI charts, 15+ Excel-linked tables).
Report Date: 2026-11-30 | Market Close: 2026-11-27 (SEK 643.10) | Rating: Sell | 12M Target: SEK 525.00 (-18.4%)
"""

from __future__ import annotations

import json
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SAABb.ST")
XLSX_PATH = BASE_DIR / "models" / "SAABb.ST_Financial_Model_2026-11-30.xlsx"
RES_MD = BASE_DIR / "reports" / "SAABb.ST_Research_Document_2026-11-30.md"
VAL_MD = BASE_DIR / "reports" / "SAABb.ST_Valuation_Analysis_2026-11-30.md"
SCEN_JSON = BASE_DIR / "data" / "scenario_audit_summary.json"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "SAABb.ST_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color: str):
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


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.extend([rFonts, color, u, sz])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly into Word runs — ZERO raw markdown tokens left!"""
    # Clean any stray markdown links [label](url) into plain label (URLs handled in Appendix B)
    text = re.sub(r'\[([^\]]+)\]\((https?://[^)]+)\)', r'\1', text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **...** first
    tokens = re.split(r'(\*\*.*?\*\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold tokens
            sub_tokens = re.split(r'(\*[^*]+\*)', tok)
            for st in sub_tokens:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(st)
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_heading_bar(doc, text: str, level: int = 1):
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.2))
        r.bold = True
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return h


def add_para(doc, text: str, space_after=4.5, size=9.5, italic=False, color=DARK_RGB):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if italic:
        r = p.add_run(text.replace("`", "").replace("**", ""))
        r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = color
    else:
        add_formatted_runs(p, text, base_size=size, base_color=color)
    return p


def add_bullet(doc, text: str, symbol="•", size=9.5, space_after=3.5, line_spacing=1.12):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    rb = p.add_run(f"{symbol} ")
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_chart(doc, img_name: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / img_name
    if not img_path.is_file():
        return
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
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], caption: str | None = None,
                     source: str | None = None, bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2,
                     right_align_from: int = 1, cell_pad: int = 42):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.bold = True
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row (repeat on page breaks)
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=min(55, cell_pad + 10), bottom=min(55, cell_pad + 10), left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_b = i in bold_rows
        is_hl = i in highlight_rows
        bg = MBLUE_HEX if is_hl else (GREY_HEX if (i % 2 == 1 and not is_b) else ("E9EFF7" if is_b else "FFFFFF"))
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.bold = is_b or is_hl
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.font.color.rgb = MUTED_RGB


def parse_md_section(md_text: str, heading_pattern: str) -> str:
    """Extract body of a ## section from markdown text."""
    lines = md_text.splitlines()
    capture = False
    out = []
    for ln in lines:
        if ln.startswith("## "):
            if capture:
                break
            if heading_pattern.lower() in ln.lower():
                capture = True
                continue
        elif capture:
            out.append(ln)
    return "\n".join(out).strip()


def render_markdown_block(doc, md_block: str, inline_charts: dict[str, tuple[str, str, str]] | None = None):
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    inline_charts = inline_charts or {}
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_heading_bar(doc, title, level=2)
            for key, chart_tuple in list(inline_charts.items()):
                if key.lower() in title.lower():
                    # Will embed after first paragraph of this subheading? Better: embed right before next subheading or immediately
                    pass
            i += 1
            continue
        # Pipe table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells[:1]):
                    brows.add(len(trows))
                trows.append(raw_cells)
                i += 1
            src_line = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src_line = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            add_styled_table(doc, hdrs, trows, source=src_line, bold_rows=brows, font_size=8.0, right_align_from=2 if len(hdrs) >= 6 else 1)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip(), symbol="•")
            i += 1
            continue
        m_num = re.match(r'^(\d+)\.\s+(.*)', ln)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}.")
            i += 1
            continue
        # Italic source / note line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            add_para(doc, ln.strip("*"), size=8.3, italic=True, color=MUTED_RGB)
            i += 1
            continue
        # Regular paragraph
        add_para(doc, ln)
        # Check if an inline chart triggers after a keyword in this paragraph
        for key, (img_fn, cap, src) in list(inline_charts.items()):
            if key.lower() in ln.lower():
                add_chart(doc, img_fn, cap, src)
                del inline_charts[key]
        i += 1


def fmt_int(v):
    if v is None:
        return "—"
    return f"{v:,.0f}" if v >= 0 else f"({abs(v):,.0f})"


def fmt_dec(v, d=1):
    if v is None:
        return "—"
    return f"{v:,.{d}f}" if v >= 0 else f"({abs(v):,.{d}f})"


def fmt_pct(v):
    if v is None:
        return "—"
    return f"{v*100:.1f}%"


def fmt_mult(v):
    if v is None or isinstance(v, str):
        return str(v) if v else "—"
    return f"{v:.1f}x"


def build_docx():
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_text = RES_MD.read_text(encoding="utf-8")
    scen = json.loads(SCEN_JSON.read_text())

    curr_px = float(ws_dcf["C8"].value)      # 643.10
    target_px = float(ws_val["C11"].value)   # 525.00
    raw_pt = float(ws_val["C10"].value)      # 527.22
    imp_ret = float(ws_val["G11"].value)     # -0.1836
    rating = str(ws_val["G12"].value)        # Sell
    mcap_b = float(ws_dcf["C10"].value) / 1000.0
    ev_b = float(ws_dcf["F12"].value) / 1000.0
    wacc_v = float(ws_wacc["C30"].value)
    g_v = float(ws_dcf["C16"].value)

    doc = Document()

    # Page setup: Standard Letter with 0.75" left/right & 0.65" top/bottom margins (usable width = 7.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr_p = sec.header.paragraphs[0]
        hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr_p.add_run("Saab AB (STO: SAAB-B.ST / SAABb.ST)  |  INITIATING COVERAGE — SELL (PT: SEK 525.00)  |  DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running Footer (pages 2+)
        ftr_p = sec.footer.paragraphs[0]
        ftr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = ftr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = ftr_p.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        add_field(r_pg, "PAGE")
        fr2 = ftr_p.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr2.font.color.rgb = MUTED_RGB
        r_num = ftr_p.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.0)
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_fp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Market Close: 2026-11-27  |  Report Date: 2026-11-30")
        fr_fp.font.name = "Calibri"
        fr_fp.font.size = Pt(7.8)
        fr_fp.font.color.rgb = RED_RGB
        fr_fp.bold = True

    # Set default Normal style to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (STRICT 1-PAGE FIT)
    # =========================================================================
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(b_tbl)
    c0 = b_tbl.rows[0].cells[0]
    set_cell_shading(c0, RED_HEX)
    set_cell_margins(c0, top=26, bottom=26, left=90, right=90)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.font.color.rgb = WHITE_RGB

    c1 = b_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=48, bottom=48, left=90, right=90)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(1)
    r1 = p1.add_run("INITIATING COVERAGE  |  SAAB AB (STO: SAAB-B.ST / SAABb.ST)  |  NOVEMBER 30, 2026")
    r1.bold = True
    r1.font.name = "Calibri"
    r1.font.size = Pt(11.5)
    r1.font.color.rgb = WHITE_RGB
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(0)
    p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("European Aerospace & Defense  |  Non-SEC Swedish Issuer (IFRS, Reporting Currency: SEK)  |  Market Close: 2026-11-27")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(8.0)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(1.5)
    sp.paragraph_format.space_after = Pt(1.5)

    # Two-Column Tearsheet Block: Left = Rating Box + Analyst Review Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    remove_table_borders(top_tbl)
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(3.15)
    right_c.width = Inches(3.85)
    set_cell_margins(left_c, top=28, bottom=28, left=55, right=55)
    set_cell_margins(right_c, top=15, bottom=15, left=30, right=15)
    set_cell_shading(left_c, GREY_HEX)

    rating_lines = [
        ("Rating:", f"{rating.upper()} (Initiating Coverage)", True, RED_RGB),
        ("Price (2026-11-27 Close):", f"SEK {curr_px:.2f}", True, DARK_RGB),
        ("12M Price Target:", f"SEK {target_px:.2f} ({imp_ret*100:+.1f}%)", True, RED_RGB),
        ("52-Week Range:", "SEK 458.00 – SEK 748.80", False, DARK_RGB),
        ("Diluted Shares (Q3 26):", f"{float(ws_dcf['C9'].value):.2f}M (post 4:1 split)", False, DARK_RGB),
        ("Diluted Market Cap:", f"SEK {mcap_b:.1f}B (USD {mcap_b/10.2076:.1f}B)", False, DARK_RGB),
        ("Enterprise Value:", f"SEK {ev_b:.1f}B (net Cash & Helsing)", False, DARK_RGB),
        ("Net Liquidity (Q3 26):", "SEK 8.7B (-0.6x Net Debt/EBITDA)", False, DARK_RGB),
        ("S&P Rating / Dividend:", "BBB+ (Stable) | SEK 2.40 (0.4%)", False, DARK_RGB),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False, MUTED_RGB),
        ("Status / Review Date:", "DRAFT — INTERNAL REVIEW | 2026-11-30", False, MUTED_RGB),
    ]
    for idx, (k, v, is_b, colr) in enumerate(rating_lines):
        pr = left_c.paragraphs[0] if idx == 0 else left_c.add_paragraph()
        pr.paragraph_format.space_before = Pt(0)
        pr.paragraph_format.space_after = Pt(1.0)
        pr.paragraph_format.line_spacing = 1.04
        rk = pr.add_run(f"{k} ")
        rk.bold = True
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.9)
        rk.font.color.rgb = NAVY_RGB
        rv = pr.add_run(v)
        rv.bold = is_b
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.9)
        rv.font.color.rgb = colr

    # Figure 1 inside right cell — sized cleanly at 3.35" inside 3.85" column so zero clipping!
    p_f1 = right_c.paragraphs[0]
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(0)
    p_f1.paragraph_format.space_after = Pt(1.5)
    p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.35))
    p_f1s = right_c.add_paragraph()
    p_f1s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1s.paragraph_format.space_before = Pt(0)
    p_f1s.paragraph_format.space_after = Pt(0)
    rf1s = p_f1s.add_run("Figure 1: SAAB-B.ST 24M Price vs. OMXS30 & 12M Target. Source: Yahoo Finance (2026-11-27).")
    rf1s.italic = True
    rf1s.font.name = "Calibri"
    rf1s.font.size = Pt(7.0)
    rf1s.font.color.rgb = MUTED_RGB

    sp1b = doc.add_paragraph()
    sp1b.paragraph_format.space_before = Pt(1.5)
    sp1b.paragraph_format.space_after = Pt(1.5)

    # Main Thesis Bar
    tbar = doc.add_table(rows=1, cols=1)
    tbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(tbar)
    tc = tbar.rows[0].cells[0]
    set_cell_shading(tc, LBLUE_HEX)
    set_cell_margins(tc, top=30, bottom=30, left=75, right=75)
    ptb = tc.paragraphs[0]
    ptb.paragraph_format.space_before = Pt(0)
    ptb.paragraph_format.space_after = Pt(0)
    rtb = ptb.add_run("INITIATING COVERAGE — SELL | WORLD-CLASS NORDIC DEFENSE FRANCHISE ALREADY PRICING IN A FLAWLESS SUPERCYCLE")
    rtb.bold = True
    rtb.font.name = "Calibri"
    rtb.font.size = Pt(9.0)
    rtb.font.color.rgb = NAVY_RGB

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_before = Pt(1.5)
    sp2.paragraph_format.space_after = Pt(1.5)

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating at Sell with SEK 525.00 Target Price (-18.4% Downside) on Peak Multiple Stretch.** Saab is executing at a historic operational peak—lifting 9M 2026 organic sales +27.5% YoY and expanding backlog to SEK 364.2B (3.92x LTM sales). Yet at SEK 643.10 (SEK 348.2B market cap; SEK 331.0B EV net of SEK 26.1B liquid investments & SEK 9.6B Helsing/associate stakes), Saab trades at 24.4x LTM EV/EBITDA, 18.1x FY2027E EV/EBITDA, and 32.8x FY2027E P/E—a 35%–67% premium vs. European defense peers (13.4x / 19.6x), including faster-growing Rheinmetall (11.0x / 16.5x).",
        "**Constructive Base Case Projections Still Yield -18.4% Downside.** Our Base Case [ASSUMPTION] models Saab outperforming its upgraded 2023–2027 ~22% CAGR target—reaching SEK 99.4B in FY26E (+25.6%), SEK 120.2B in FY27E (+21.0%, matching consensus), and SEK 171.1B by FY30E (16.7% 5Y CAGR)—with EBIT margins expanding +344 bps from 9.8% FY25A adj. to 13.2% by FY30E (SBC expensed). Blending 50% DCF Perpetuity (SEK 476.11 at 7.78% WACC, 3.00% g, EOY), 25% DCF Exit Multiple (SEK 672.21 at 15.5x FY30E EBITDA), and 25% EU Comps (SEK 484.44 at 13.4x) yields SEK 527.22 raw (rounded: SEK 525.00; prob.-weighted SEK 537.13, -16.5%).",
        "**Cash Flow Quality Watch: Customer Advance Windfalls Mask SEK 9–11B Peak CapEx Intensity.** Upfront sovereign milestone advances lifted Contract Liabilities +SEK 12.8B YTD to SEK 46.6B in Q3 2026, generating +SEK 8.1B of 9M26 working-capital cash flow (63% of CFO). As book-to-bill normalizes from 2.1x–2.3x toward 1.1x–1.3x while CapEx peaks at 9.0%–9.5% of sales (SEK 9.4B–10.8B/yr across Karlskoga, Grayling MI, India, and Linköping), explicit UFCF compresses to SEK 3.9B–6.1B in FY27E–FY28E before inflecting to SEK 13.8B in FY30E.",
        "**Asymmetric Risk/Reward Skewed ~3.5:1 to the Downside; Key Risks to Sell.** Reverse-DCF confirms SEK 643.10 already embeds Bull-case assumptions (~21% 5Y CAGR and >14.5% EBIT margins), creating a -50.2% Bear Case (SEK 320) vs. only +14.3% Bull Case (SEK 735) if Ukraine ceasefire talks or EU fiscal fatigue slow orders. Key upside risks: simultaneous 2027 NATO (10 aircraft) & Canada (6 aircraft) GlobalEye firm wins, faster Boeing T-7A breakeven, or a >USD 30B Helsing GmbH IPO.",
    ]
    for btxt in p1_bullets:
        add_bullet(doc, btxt, symbol="■", size=8.0, space_after=1.8, line_spacing=1.05)

    # Bottom Page 1 Financial Summary Table (FY23A, FY24A, FY25A, FY26E, FY27E) — compact single-page fit
    p1_cols = [3, 4, 5, 7, 8]  # IS cols: FY23A, FY24A, FY25A, FY26E, FY27E
    ev_m = float(ws_dcf["F12"].value)
    p1_rows = [
        ["Consolidated Sales (MSEK)"] + [fmt_int(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue Growth (YoY %)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["Operating Income — EBIT (MSEK)"] + [fmt_int(ws_is.cell(16, c).value) for c in p1_cols],
        ["EBIT Margin (% — SBC Expensed)"] + [fmt_pct(ws_is.cell(17, c).value) for c in p1_cols],
        ["EBITDA (MSEK — IFRS)"] + [fmt_int(ws_is.cell(20, c).value) for c in p1_cols],
        ["Diluted EPS (SEK)"] + [f"{ws_is.cell(36, c).value:.2f}" for c in p1_cols],
        ["P / E (x, at SEK 643.10)"] + [fmt_mult(curr_px / ws_is.cell(36, c).value) for c in p1_cols],
        ["EV / Revenue (x, at Current EV)"] + [fmt_mult(ev_m / ws_is.cell(6, c).value) for c in p1_cols],
        ["EV / EBITDA (x, at Current EV)"] + [fmt_mult(ev_m / ws_is.cell(20, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc,
        ["Financial & Valuation Summary (IFRS)", "FY2023A", "FY2024A", "FY2025A*", "FY2026E", "FY2027E"],
        p1_rows,
        source="Saab FY24–FY25 Annual Reports & Q3 2026 Interim Report; FY26E–FY27E Base Model [ASSUMPTION]. *FY25A EBIT incl. SEK 336M TransponderTech gain (adj. 9.8%).",
        bold_rows={0, 3, 6, 9},
        font_size=7.4,
        right_align_from=1,
        cell_pad=19,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & REPORT NAVIGATION (STRICT 1-PAGE FIT)
    # =========================================================================
    h_toc = add_heading_bar(doc, "TABLE OF CONTENTS & REPORT GUIDE", level=1)
    h_toc.paragraph_format.page_break_before = True
    add_para(
        doc,
        "This institutional initiating coverage draft covers Saab AB (STO: SAAB-B.ST / SAABb.ST) as of November 30, 2026 (market close November 27, 2026: SEK 643.10). Every historical figure is audited against Saab's primary IFRS reports (FY2024 Year-End Report, FY2025 Annual & Sustainability Report, Q3 2026 Interim Report), and all forward projections and valuation tables are linked directly to the accompanying 9-tab Excel model (SAABb.ST_Financial_Model_2026-11-30.xlsx, 1,380 live formulas, zero errors).",
        size=8.6,
        space_after=3.0,
    )
    toc_rows = [
        ["Cover Tearsheet", "Executive Summary, Rating Box, 24M Price Chart & Headline Financial Summary", "Page 1"],
        ["Section 1", "Investment Thesis & Key Risks (4 Core Pillars, Variant Perception, 8 Quantified Risks, Scenarios)", "Section 1"],
        ["Section 2", "Company Overview, Segment Architecture & Governance (5 Business Areas, Backlog, Wallenberg / Investor AB)", "Section 2"],
        ["Section 3", "Industry Landscape, NATO Rearmament Supercycle & Competitive Positioning (TAM/SAM/SOM, 12 Primes)", "Section 3"],
        ["Section 4", "Financial Performance, 3-Statement Model & Cash Flow Quality (IS, BS, CF, Customer Advances vs. CapEx)", "Section 4"],
        ["Section 5", "Valuation Analysis & 12-Month Price Target (SEK WACC, Perpetuity & Exit DCF, 5×5 Heatmap, Comps, Football Field)", "Section 5"],
        ["Appendix A", "Complete 3-Statement Financial Projections (FY2023A–FY2030E Base Case — IS, CF, BS Summary)", "Appendix A"],
        ["Appendix B", "Methodology, Audit Controls, Disclosures & Primary Data Sources (Dated Source URLs)", "Appendix B"],
    ]
    add_styled_table(
        doc,
        ["Section", "Coverage Scope & Analytical Contents", "Navigation"],
        toc_rows,
        caption="Report Contents & Section Overview",
        bold_rows={0, 1, 4, 5},
        font_size=8.0,
        right_align_from=2,
        cell_pad=24,
    )

    fig_summary = [
        ["Figures 1–5", "24M Price Performance vs. OMXS30 (Core), Order Backlog & Book-to-Bill, Bear/Base/Bull Scenarios, Backlog Duration, Segment Scale vs. Margin"],
        ["Figures 6–9", "Workforce Scaling (FTEs), Dual-Class Ownership & Voting Control, Defense SAM/SOM Trajectory, Growth vs. EBITDA Margin Positioning Matrix"],
        ["Figures 10–17", "Revenue & Growth, Revenue by Segment Stacked Area (Core), Revenue by Geography Stacked Bar (Core), Margin Trajectory, OpEx & R&D Leverage, Headline FCF vs. Customer Advances, Contract Liabilities vs. CapEx, ROCE/ROE/Net Liquidity"],
        ["Figures 18–22", "DCF Enterprise-to-Equity Value Bridge (incl. Helsing Stake), DCF 5×5 Sensitivity Heatmap (Core), Growth vs. EV/EBITDA Regression Scatter, Peer FY+1 EV/EBITDA & P/E Bars, Valuation Football Field (Core)"],
    ]
    add_styled_table(
        doc,
        ["Exhibit Range", "22 Embedded Institutional Exhibits (300 DPI PNGs — Linked to Audited Model & Primary Filings)"],
        fig_summary,
        caption="Summary of Embedded Analytical Exhibits",
        font_size=7.9,
        right_align_from=2,
        cell_pad=22,
    )

    add_heading_bar(doc, "Executive Valuation & Model Audit Snapshot (Base Case — Case 2)", level=2)
    snap_rows = [
        ["Blended 12M Price Target", "SEK 525.00 (Raw: SEK 527.22)", "50% Perpetuity DCF (476.11) / 25% Exit DCF (672.21) / 25% EU Comps (484.44)"],
        ["Implied 12M Return / Rating", "-18.4% / SELL", "Below -10.0% standardized Sell threshold vs. SEK 643.10 close (2026-11-27)"],
        ["Bear / Base / Bull Targets", "SEK 320 / 525 / 735", "Probability-Weighted Expected Value: SEK 537.13 (-16.5%); ~3.5:1 downside skew"],
        ["Discount Rate & Terminal Anchors", "7.78% SEK WACC | 3.00% g | 15.5x", "Sweden 10Y Rf 2.97%, Blume Beta 0.92, ERP 5.50%, After-Tax Kd 3.33% (Gross-Cap)"],
        ["Hidden Asset & Balance Sheet Bridge", "+SEK 17,234M (+SEK 31.83/sh)", "Liquid Inv. SEK 26,122M + Helsing/Assoc. SEK 9,616M − Debt SEK 18,054M − NCI SEK 450M"],
        ["Model Audit & QA Status", "PASS (0 Errors / 1,380 Formulas)", "recalc_xlsx PASS; validate_dcf PASS; BS Check = 0.00 across Bear/Base/Bull"],
    ]
    add_styled_table(
        doc,
        ["Metric", "Audited Output", "Analytical Basis & Source Reference"],
        snap_rows,
        bold_rows={0, 1},
        highlight_rows={1},
        font_size=7.8,
        right_align_from=3,
        cell_pad=22,
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    h_sec1 = add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    h_sec1.paragraph_format.page_break_before = True
    add_heading_bar(doc, "1.1 Core Investment Thesis — Sell (12M Target: SEK 525.00, -18.4%)", level=2)
    add_para(
        doc,
        "We initiate coverage of **Saab AB (STO: SAAB-B.ST / SAABb.ST)** with a **Sell** rating and a **12-month Price Target of SEK 525.00** per share (-18.4% vs. the November 27, 2026 closing price of SEK 643.10). Our recommendation reflects strict institutional valuation discipline rather than skepticism toward Saab's operational capabilities. Since Russia's invasion of Ukraine in February 2022 and Sweden's March 2024 NATO accession, Saab has executed an extraordinary transformation—more than doubling consolidated sales from SEK 42.0B (FY2022) to SEK 92.9B (LTM Q3 2026), expanding adjusted EBIT margins by +250 bps (from 7.8% to 10.3% LTM), and amassing an all-time record **SEK 364.2 billion order backlog** (3.92x LTM sales) spanning Gripen E/F fighters, GlobalEye AEW&C jets, A26 stealth submarines, and NATO-standard ground combat weapons."
    )
    add_para(
        doc,
        "However, equity investing is about **price paid relative to discounted cash flows and peer alternatives**. Following a multi-year re-rating that lifted Saab's diluted market capitalization to **SEK 348.2 billion**, the stock trades at **24.4x LTM EV/EBITDA, 18.1x FY2027E EV/EBITDA, and 32.8x FY2027E P/E**—a **35% to 67% premium** over European defense primes (median 13.4x FY+1 EV/EBITDA and 19.6x FY+1 P/E). Our four core thesis pillars anchor our Sell view:"
    )
    thesis_pillars = [
        "**Pillar 1 — Peak Valuation Already Embeds Bull-Case Growth & Margins:** Reverse-DCF analysis at our 7.78% SEK WACC and 3.00% perpetuity growth rate demonstrates that SEK 643.10 implicitly requires FY2030E UFCF of ~SEK 19.3B—matching our Bull Case (21.1% 5-year revenue CAGR to SEK 206.5B and 14.7% EBIT margin). Even giving Saab full credit for beating its upgraded 2023–2027 ~22% CAGR target (our Base Case models SEK 120.2B FY27E revenue and SEK 171.1B FY30E revenue at 13.2% EBIT margin), intrinsic Perpetuity DCF yields SEK 476.11/sh (-26.0%) and European Trading Comps yield SEK 484.44/sh (-24.7%).",
        "**Pillar 2 — Customer Advance Payment Windfalls vs. SEK 9–11B Peak CapEx Cycle:** Investors capitalizing Saab's 9M 2026 Operational Cash Flow (SEK 7.7B) or LTM Levered FCF (SEK 12.4B) risk overstating steady-state cash generation. Upfront sovereign advances (led by Poland's SEK 47B A26 submarine deal and GlobalEye) drove +SEK 8.1B of net Contract Liability inflows in 9M 2026 (Contract Liabilities reached SEK 46.6B). Simultaneously, Saab is executing a massive SEK 30.7B FY26E–FY28E CapEx expansion (9.5% → 9.0% → 7.5% of sales). As book-to-bill normalizes from >2.1x toward 1.1x–1.3x, working capital turns from a massive cash tailwind into a cash outflow, compressing FY2027E–FY2028E UFCF to SEK 3.9B–6.1B before rebounding to SEK 13.8B in FY2030E.",
        "**Pillar 3 — Margin Expansion Ceiling Amid R&D Step-Up & Industrial Scaling Friction:** While Surveillance (13.7% Q3 2026 EBIT margin) is scaling powerfully, Q3 2026 also revealed early friction points: Dynamics EBIT declined 18% YoY as margin compressed 500 bps (from 19.3% to 14.3%) on product mix and R&D; Group internally funded R&D jumped +47% YoY in 9M 2026 to SEK 3.7B (5.7% of sales) to fund A3-001 UCAV, AI agents, and next-gen sensors; Naval absorbed shipyard ramp costs (6.1% Q3 margin); and Boeing T-7A losses continue to weigh on Aeronautics (6.2% LTM margin). Keeping Stock-Based Compensation (~SEK 1.0–1.6B/yr) strictly expensed, we view ~13.2% as a realistic FY2030E EBIT margin ceiling.",
        "**Pillar 4 — Asymmetric Downside Skew (~3.5:1) to Ukraine Ceasefire & NATO Budget Normalization:** Any diplomatic freeze in Ukraine or EU fiscal pushback against NATO's aspirational 3.5% core GDP target would trigger swift European defense multiple compression toward historical 12x–14x EV/EBITDA bands even if Saab's firm backlog protects near-term revenue. Across our audited live model scenarios, Bear Case downside (SEK 320, -50.2%) dwarfs Bull Case upside (SEK 735, +14.3%) by 3.5-to-1.",
    ]
    for tp in thesis_pillars:
        add_bullet(doc, tp, symbol="■")

    add_chart(
        doc,
        "chart_05_order_backlog_and_book_to_bill.png",
        "Figure 2 — Order Backlog, Annual Order Intake & Book-to-Bill Normalization (FY2023A–FY2030E)",
        "Saab Q3 2026 Interim Report (p. 21, 23); Base Case projections [ASSUMPTION] from Financial Model."
    )
    add_chart(
        doc,
        "chart_14_scenario_revenue_ebit_comparison.png",
        "Figure 3 — Bear / Base / Bull Scenario Operating & Valuation Asymmetry [ASSUMPTION]",
        "Internal draft Financial Model (Scenarios tab; Case 1/2/3 audited with BS Check = 0.00 across all periods)."
    )

    add_heading_bar(doc, "1.2 Investment Risks (10 Material Risks Across 4 Categories)", level=2)
    risks_md = parse_md_section(res_text, "9. RISK ASSESSMENT")
    render_markdown_block(doc, risks_md)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)

    add_heading_bar(doc, "2.1 Business Description & Scale", level=2)
    render_markdown_block(
        doc,
        parse_md_section(res_text, "1. COMPANY OVERVIEW"),
        inline_charts={
            "30,649": (
                "chart_08_fte_headcount_growth.png",
                "Figure 4 — Rapid Workforce Scaling: +12,638 FTEs Added Since FY2021 (+70.2%)",
                "Saab FY2025 Annual Report (p. 226); Q3 2026 Interim Report (p. 2, 24)."
            )
        }
    )

    add_heading_bar(doc, "2.2 Company History & Strategic Evolution", level=2)
    render_markdown_block(doc, parse_md_section(res_text, "2. COMPANY HISTORY"))

    add_heading_bar(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_markdown_block(
        doc,
        parse_md_section(res_text, "3. MANAGEMENT TEAM"),
        inline_charts={
            "47.5%": (
                "chart_09_ownership_and_voting_structure.png",
                "Figure 5 — Dual-Class Ownership & Voting Structure (Wallenberg Sphere: 47.5% Votes)",
                "Saab Q3 2026 Interim Report (p. 11, Modular Finance as of 30 Sep 2026)."
            )
        }
    )

    add_heading_bar(doc, "2.4 Products, Platforms & Business Areas", level=2)
    render_markdown_block(
        doc,
        parse_md_section(res_text, "4. PRODUCTS"),
        inline_charts={
            "Combitech": (
                "chart_07_segment_ebit_margin_comparison.png",
                "Figure 6 — LTM Q3 2026 Segment Sales Scale vs. Adjusted EBIT Margin",
                "Saab Q3 2026 Interim Report (p. 24; Surveillance adjusted for SEK 336M TransponderTech gain)."
            )
        }
    )

    add_heading_bar(doc, "2.5 Customers, Go-to-Market & Contract Mechanics", level=2)
    render_markdown_block(doc, parse_md_section(res_text, "5. CUSTOMERS"))
    add_chart(
        doc,
        "chart_06_backlog_duration_profile.png",
        "Figure 7 — Q3 2026 Order Backlog Delivery Schedule (SEK 364.2B Total; 85% FY2027E Coverage)",
        "Saab Q3 2026 Interim Report (p. 4, Order backlog duration as of 30 Sep 2026)."
    )

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)

    add_heading_bar(doc, "3.1 European & Global Defense Industry Overview", level=2)
    render_markdown_block(doc, parse_md_section(res_text, "6. INDUSTRY OVERVIEW"))

    add_heading_bar(doc, "3.2 Competitive Landscape & Moat Assessment", level=2)
    render_markdown_block(doc, parse_md_section(res_text, "7. COMPETITIVE LANDSCAPE"))
    add_chart(
        doc,
        "chart_16_competitive_positioning_matrix.png",
        "Figure 8 — Global Defense Competitive Positioning: YoY Growth vs. LTM EBITDA Margin",
        "Yahoo Finance (2026-11-27 close) & Saab Q3 2026 Interim Report (Comparable Companies tab)."
    )

    add_heading_bar(doc, "3.3 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_markdown_block(doc, parse_md_section(res_text, "8. MARKET OPPORTUNITY"))
    add_chart(
        doc,
        "chart_15_defense_tam_evolution.png",
        "Figure 9 — NATO & Allied Serviceable Addressable Market (SAM) vs. Saab Consolidated Sales (2025–2030E)",
        "SIPRI Military Expenditure Database (Apr 2026), NATO reports, internal SAM/SOM sizing [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "4.1 Historical Financial Performance (FY2022A–LTM Q3 2026)", level=2)
    add_para(
        doc,
        "Saab's financial trajectory from FY2022 through Q3 2026 represents a step-change in top-line velocity, operating leverage, and balance-sheet strength. Consolidated sales compounded at **23.5% annually** between FY2022 (SEK 42,006M) and FY2025 (SEK 79,146M), before accelerating further to **+26.7% reported (+27.5% organic)** in 9M 2026 (SEK 65,170M; LTM Q3 2026 sales SEK 92,867M). Gross margin expanded from 21.2% in FY2022 to 21.7% in FY2025 and **23.1% in 9M 2026** (23.4% in Q3 2026), propelled by rapid mix shift into higher-margin Surveillance (GlobalEye, Giraffe 1X) and Dynamics munitions. Combined with tight discipline on marketing and administrative expenses—which fell from 9.2% of sales in FY2022 to 7.1% in 9M 2026—reported EBIT more than tripled from SEK 3,274M (7.8%) in FY2022 to SEK 9,920M (10.7%; adjusted SEK 9,584M or 10.3%) on an LTM Q3 2026 basis, lifting ROCE from 8.8% to **16.7%** and flipping Net Liquidity from -SEK 2.1B (FY2021) to **+SEK 8.7B** as of September 30, 2026."
    )
    add_chart(
        doc,
        "chart_02_revenue_and_growth.png",
        "Figure 10 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E, Base Case)",
        "Saab FY2022–FY2025 Annual Reports; Base Case projections [ASSUMPTION] from Financial Model."
    )
    add_chart(
        doc,
        "chart_18_roce_roe_net_liquidity.png",
        "Figure 11 — Capital Returns (ROCE / ROE) & Net Liquidity Inflection (FY2021A–Q3 2026A)",
        "Saab FY2025 Annual Report (p. 226); Q3 2026 Interim Report (p. 6, 20)."
    )

    add_heading_bar(doc, "4.2 Segment & Geographic Projection Assumptions (FY2026E–FY2030E)", level=2)
    add_para(
        doc,
        "Our Base Case 5-year revenue build `[ASSUMPTION]` is bottom-up across all five reporting operating segments on Saab's restated April 1, 2026 Naval organizational structure, anchored tightly to the **SEK 364.2 billion Q3 2026 order backlog** (which already locks in SEK 27.9B for Q4 2026, SEK 102.1B for FY2027E, SEK 89.2B for FY2028E, SEK 62.0B for FY2029E, and SEK 83.0B beyond 2029):"
    )
    seg_bullets = [
        "**Surveillance (+40.0% FY26E → +24.0% FY27E → +11.0% FY30E; 20.6% 5Y CAGR):** Fastest-growing division on GlobalEye deliveries (Sweden, France, undisclosed Middle East) and Giraffe 1X radar volumes scaling past 300 units/year, plus partial conversion of the NATO/Canada/Netherlands pipeline.",
        "**Naval — formerly Kockums + Naval Combat Systems (+26.0% FY26E → +22.0% FY27E → +11.5% FY30E; 18.2% 5Y CAGR):** Propelled by Poland's SEK 47B A26 submarine contract (2026–2038), Sweden's A26 program, Germany's SEK 8.7B MEKO frigate CMS award, and Sweden's SEK 2.0B FDI frigate sensors.",
        "**Dynamics (+23.0% FY26E → +22.0% FY27E → +8.0% FY30E; 15.2% 5Y CAGR):** Strong FY26E–FY27E ramp as Karlskoga expansion and new Grayling (Michigan) and India factories commission, moderating to +8%–10% in FY29E–FY30E as urgent European consumable restocking normalizes.",
        "**Aeronautics (+17.5% FY26E → +18.0% FY27E → +10.0% FY30E; 14.5% 5Y CAGR):** Sustained ramp toward 25–30 Gripen E/F jets/yr covering Sweden (60), Brazil (36), Colombia (17), Thailand (4), and Ukraine (16, scheduled 2029–2030), alongside Sweden's SEK 2.9B future fighter concept work.",
        "**Combitech (+7.5% FY26E → +8.0% FY27E → +6.5% FY30E; 7.3% 5Y CAGR):** Steady Nordic defense engineering, cybersecurity, and Sferical AI consulting growth constrained primarily by skilled-engineer hiring capacity.",
    ]
    for sb in seg_bullets:
        add_bullet(doc, sb, symbol="•")

    # Segment Revenue Table from Excel (FY23A..FY30E)
    seg_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    seg_hdrs = ["Segment Revenue (MSEK)", "FY23A*", "FY24A*", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    seg_trows = []
    for r in range(6, 13):
        lbl = str(ws_rev.cell(r, 1).value).split(" (")[0]
        if r == 12:
            lbl = "Total Consolidated Sales"
        seg_trows.append([lbl] + [fmt_int(ws_rev.cell(r, c).value) for c in seg_cols])
    seg_trows.append(["YoY Consolidated Growth (%)"] + [fmt_pct(ws_rev.cell(13, c).value) for c in seg_cols])
    seg_trows.append(["Ending Order Backlog (MSEK)"] + [fmt_int(ws_rev.cell(26, c).value) for c in seg_cols])
    seg_trows.append(["Book-to-Bill Ratio (x)"] + [fmt_mult(ws_rev.cell(27, c).value) for c in seg_cols])
    add_styled_table(
        doc, seg_hdrs, seg_trows,
        caption="Table 1 — Segment Revenue, Order Backlog & Book-to-Bill Model (MSEK, Base Case)",
        source="Saab YE24 p. 23 (*pre-Naval reorg), Q3 2026 Interim Report p. 23-24 (FY25A restated), Financial Model (Revenue Model tab) [ASSUMPTION].",
        bold_rows={6, 8}, highlight_rows={6}, font_size=7.6, right_align_from=1
    )

    add_chart(
        doc,
        "chart_03_revenue_by_product_stacked_area.png",
        "Figure 12 — Revenue by Operating Segment (FY2023A–FY2030E, Stacked Area — Core Priority Chart)",
        "Saab YE24 p. 23, Q3 2026 Interim Report p. 24, Financial Model (Revenue Model tab) [ASSUMPTION]."
    )
    add_chart(
        doc,
        "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 13 — Consolidated Revenue by Geography (FY2023A–FY2030E, Stacked Bar — Core Priority Chart)",
        "Saab FY2024 YE Report p. 23, FY2025 AR p. 152, Q3 2026 Interim Report p. 24, Financial Model [ASSUMPTION]."
    )

    # Geographic Revenue Table
    geo_trows = []
    for r in range(32, 41):
        lbl = str(ws_rev.cell(r, 1).value)
        geo_trows.append([lbl] + [fmt_int(ws_rev.cell(r, c).value) for c in seg_cols])
    add_styled_table(
        doc, ["Geographic Revenue (MSEK)", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        geo_trows,
        caption="Table 2 — Geographic Revenue Disaggregation (MSEK, Reconciles 100% to Consolidated Sales)",
        source="Saab FY2024 YE Report p. 23, FY2025 AR p. 152, Q3 2026 Interim Report p. 24, Financial Model [ASSUMPTION].",
        bold_rows={8}, highlight_rows={8}, font_size=7.6, right_align_from=1
    )

    add_heading_bar(doc, "4.3 Margin, OpEx, CapEx & Working Capital Assumptions", level=2)
    add_para(
        doc,
        "Our Base Case `[ASSUMPTION]` projects Gross Margin expanding +270 bps from 21.7% (FY2025A) to **24.4% by FY2030E** as Surveillance and Dynamics outgrow Aeronautics and T-7A production losses gradually abate. Simultaneously, Marketing and Administrative expenses leverage sharply from 7.6% of sales (FY2025A) to **5.6% by FY2030E** (-200 bps), partially offset by elevated internally funded R&D rising from 4.6% (FY2025A) to **5.6%** (FY2028E–FY2030E) to finance autonomous aircraft, EW, and AI combat software. Net, IFRS EBIT margin expands **+344 bps** from 9.8% FY2025A adjusted to **13.2% in FY2030E** (EBITDA margin rising from 14.3% to **17.0%**). Crucially, **Share-Based Compensation (~0.95% of sales, SEK 0.94B–1.63B/yr) remains strictly expensed** inside IFRS EBIT and UFCF."
    )
    add_para(
        doc,
        "On cash conversion, we explicitly model Saab's capital-intensive industrial buildout: Total CapEx (PP&E + capitalized development/intangibles) rises from SEK 7,222M (9.1% of sales in FY2025A) to **SEK 9,441M (9.5%) in FY2026E** and peaks at **SEK 10,820M (9.0%) in FY2027E** before stepping down to **SEK 8,726M (5.1%) by FY2030E**. Working capital shifts from a massive **+SEK 9,753M inflow in FY2026E** (driven by 9M 2026 Poland A26 & GlobalEye advances lifting Contract Liabilities to ~176 days of sales) to modest annual outflows of **-SEK 0.6B to -SEK 2.7B in FY2027E–FY2030E** as Contract Liabilities normalize toward 142 days alongside moderating book-to-bill."
    )

    # Full Consolidated Income Statement Table (FY22A..FY30E)
    is_c_idx = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdrs = ["Income Statement (MSEK)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_row_map = [
        (6, "Sales (Revenue)", fmt_int),
        (8, "Cost of Goods Sold", fmt_int),
        (9, "Gross Profit", fmt_int),
        (10, "Gross Margin (%)", fmt_pct),
        (11, "Marketing Expenses", fmt_int),
        (12, "Administrative Expenses", fmt_int),
        (13, "R&D Expenses (Internal)", fmt_int),
        (14, "Other Op. Inc/(Exp), Net", fmt_int),
        (15, "Share of Assoc. & JVs", fmt_int),
        (16, "Operating Income (EBIT)", fmt_int),
        (17, "EBIT Margin (%)", fmt_pct),
        (19, "Memo: Total D&A", fmt_int),
        (20, "EBITDA (SBC Expensed)", fmt_int),
        (21, "EBITDA Margin (%)", fmt_pct),
        (25, "Net Financial Items", fmt_int),
        (26, "Income Before Taxes", fmt_int),
        (27, "Income Tax Expense", fmt_int),
        (29, "Consolidated Net Income", fmt_int),
        (31, "Net Income — Parent", fmt_int),
        (34, "Diluted Shares (M)", lambda v: f"{v:.1f}"),
        (36, "Diluted EPS (SEK)", lambda v: f"{v:.2f}"),
    ]
    is_trows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in is_c_idx] for r, lbl, fn in is_row_map]
    add_styled_table(
        doc, is_hdrs, is_trows,
        caption="Table 3 — Consolidated Income Statement (IFRS, MSEK, FY2022A–FY2030E Base Case)",
        source="Saab FY2023–FY2025 Annual Reports & Q3 2026 Interim Report (p. 15); FY2026E–FY2030E Base Model [ASSUMPTION].",
        bold_rows={0, 2, 9, 12, 18, 20}, highlight_rows={9, 20}, font_size=7.2, right_align_from=1
    )

    add_chart(
        doc,
        "chart_10_gross_and_ebit_margin_trajectory.png",
        "Figure 14 — Gross Margin, EBITDA Margin & EBIT Margin Trajectory (FY2022A–FY2030E)",
        "Saab IFRS Financial Statements; Financial Model (Income Statement tab) [ASSUMPTION]."
    )
    add_chart(
        doc,
        "chart_11_opex_and_rd_leverage.png",
        "Figure 15 — SG&A Operating Leverage vs. Internally Funded R&D Reinvestment (FY2022A–FY2030E)",
        "Saab IFRS Financial Statements; Financial Model (Income Statement tab) [ASSUMPTION]."
    )

    # Full Cash Flow Statement Table
    cf_row_map = [
        (6, "Consolidated Net Income", fmt_int),
        (7, "D&A & Write-downs", fmt_int),
        (8, "Share-Based Comp (Non-Cash)", fmt_int),
        (9, "Other Non-Cash & Provisions", fmt_int),
        (10, "Δ Contract Liab/Assets (Advances)", fmt_int),
        (11, "Δ Other Working Capital", fmt_int),
        (12, "Cash Flow from Operations (CFO)", fmt_int),
        (14, "Tangible PP&E CapEx", fmt_int),
        (15, "Intangible & Cap. R&D CapEx", fmt_int),
        (18, "Cash Flow from Investing (CFI)", fmt_int),
        (20, "Levered FCF (CFO - CapEx)", fmt_int),
        (31, "Memo: FCF ex-Advances ΔWC", fmt_int),
        (25, "Cash Flow from Financing (CFF)", fmt_int),
        (29, "Ending Liquid Assets (Cash)", fmt_int),
    ]
    cf_trows = [[lbl] + [fn(ws_cf.cell(r, c).value) for c in is_c_idx] for r, lbl, fn in cf_row_map]
    add_styled_table(
        doc, ["Cash Flow Statement (MSEK)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        cf_trows,
        caption="Table 4 — Consolidated Cash Flow Statement & Recurring FCF Quality Analysis (MSEK)",
        source="Saab FY2023–FY2025 Annual Reports & Q3 2026 Interim Report (p. 18); Financial Model (Cash Flow Statement tab) [ASSUMPTION].",
        bold_rows={6, 10, 11, 13}, highlight_rows={6, 10}, font_size=7.2, right_align_from=1
    )

    add_chart(
        doc,
        "chart_12_fcf_vs_capex_and_advances.png",
        "Figure 16 — Cash Flow Quality: Headline Levered FCF vs. Customer Advance Working Capital",
        "Saab Cash Flow Statements; Financial Model (Cash Flow Statement tab) [ASSUMPTION]."
    )
    add_chart(
        doc,
        "chart_13_contract_liabilities_vs_capex.png",
        "Figure 17 — Customer Advance Balance (Contract Liabilities) vs. Peak CapEx Intensity",
        "Saab Balance Sheet & Cash Flow Statement; Financial Model [ASSUMPTION]."
    )

    add_heading_bar(doc, "4.4 Scenario Analysis (Bear / Base / Bull — Audited Live Model Toggle)", level=2)
    add_para(
        doc,
        "All three scenarios are wired via a single workbook-wide `Case` toggle (`Scenarios!B4`: `1=Bear`, `2=Base`, `3=Bull`) driving segment growth, margins, CapEx, working-capital advance days, terminal growth `g`, and exit multiples simultaneously. We independently recalculated and verified **Balance Sheet Check = 0.00** and **Cash Tie-Out = 0.00** across every period in all three cases:"
    )
    sc_trows = [
        [
            "Bear Case (Case 1 — 20%)",
            f"{scen['Bear']['rev_cagr_25_30']*100:.1f}%",
            f"{scen['Bear']['rev_30']/1000:.1f}",
            f"{scen['Bear']['ebit_m_30']*100:.1f}%",
            f"{scen['Bear']['eps_30']:.2f}",
            f"{scen['Bear']['g']*100:.2f}% / {scen['Bear']['exit_mult']:.1f}x",
            f"SEK {scen['Bear']['blended_rounded']:.0f}",
            f"{scen['Bear']['implied_return']*100:+.1f}%",
        ],
        [
            "Base Case (Case 2 — 55%)",
            f"{scen['Base']['rev_cagr_25_30']*100:.1f}%",
            f"{scen['Base']['rev_30']/1000:.1f}",
            f"{scen['Base']['ebit_m_30']*100:.1f}%",
            f"{scen['Base']['eps_30']:.2f}",
            f"{scen['Base']['g']*100:.2f}% / {scen['Base']['exit_mult']:.1f}x",
            f"SEK {scen['Base']['blended_rounded']:.0f}",
            f"{scen['Base']['implied_return']*100:+.1f}%",
        ],
        [
            "Bull Case (Case 3 — 25%)",
            f"{scen['Bull']['rev_cagr_25_30']*100:.1f}%",
            f"{scen['Bull']['rev_30']/1000:.1f}",
            f"{scen['Bull']['ebit_m_30']*100:.1f}%",
            f"{scen['Bull']['eps_30']:.2f}",
            f"{scen['Bull']['g']*100:.2f}% / {scen['Bull']['exit_mult']:.1f}x",
            f"SEK {scen['Bull']['blended_rounded']:.0f}",
            f"{scen['Bull']['implied_return']*100:+.1f}%",
        ],
        [
            "Prob.-Weighted Expected Value",
            "—", "—", "—", "—", "20% / 55% / 25%",
            "SEK 537.13",
            "-16.5%",
        ],
    ]
    add_styled_table(
        doc,
        ["Scenario (Probability)", "FY25-30E CAGR", "FY30E Rev (SEKB)", "FY30E EBIT%", "FY30E EPS", "Term g / Exit", "Blended Target", "Implied Return"],
        sc_trows,
        caption="Table 5 — Bear / Base / Bull Scenario Operating & Valuation Summary [ASSUMPTION]",
        source="Internal draft Financial Model (Scenarios & Valuation Summary tabs; BS Check = 0.00 verified in all 3 cases).",
        bold_rows={1, 3}, highlight_rows={1, 3}, font_size=8.0, right_align_from=1
    )

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "5. VALUATION ANALYSIS", level=1)

    add_heading_bar(doc, "5.1 SEK Nominal Gross-Capitalization WACC Build (7.78%)", level=2)
    add_para(
        doc,
        "We discount Saab's SEK nominal Unlevered Free Cash Flows at a **7.78% Gross-Capitalization WACC** (`WACC!C30`). Using Gross Capitalization (`E + D + P = SEK 366.3B`, yielding 95.07% Equity / 4.93% Gross Debt / 0.00% Preferred) prevents negative debt-weight distortions on Saab's net-cash balance sheet. Critically, we compute Saab's equity beta using a **2-year weekly regression vs. OMXS30** (Nov 2024–Nov 2026, n=103: raw `0.875`, Blume-adjusted **`0.92`**) rather than 5-year monthly beta (`-0.23`), because the February 2022 Ukraine invasion created an extreme one-off negative market correlation that severely understates Saab's forward systematic risk."
    )
    wacc_rows = [
        ["Sweden 10-Year Government Bond Yield (Rf)", "2.97%", "Trading Economics (Nov 30, 2026); AAA SEK sovereign"],
        ["Raw Equity Beta (2Y Weekly vs. OMXS30, n=103)", "0.875", "Yahoo Finance (Nov 2024–Nov 2026 post-shock regression)"],
        ["Blume-Adjusted Beta ((2/3)*0.875 + (1/3)*1.0)", "0.92", "Standard institutional mean-reversion adjustment"],
        ["SEK Equity Risk Premium (ERP)", "5.50%", "Mature AAA European market ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β_adj × ERP)", "8.01%", "2.97% + 0.9167 × 5.50%"],
        ["Pre-Tax Cost of Debt (Kd, S&P BBB+ Stable)", "4.20%", "Sweden 10Y (2.97%) + 123 bps MTN/EMTN credit spread"],
        ["Statutory Swedish Corporate Tax Rate (t)", "20.60%", "Saab FY2025 Annual Report Note 13"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", "3.33%", "4.20% × (1 - 20.6%)"],
        ["Gross Capital Weights (Equity / Gross Debt / Pref)", "95.07% / 4.93% / 0.00%", "E = SEK 348.2B, D = SEK 18.1B (incl. leases), P = 0"],
        ["Weighted Average Cost of Capital (WACC)", "7.78%", "95.07% × 8.01% + 4.93% × 3.33% (WACC!C30)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
        caption="Table 6 — SEK Nominal Gross-Capitalization WACC Build",
        source="Financial Model (WACC tab); Trading Economics (2026-11-30); Yahoo Finance (2026-11-27); Saab Q3 2026 Interim Report.",
        bold_rows={4, 7, 9}, highlight_rows={9}, font_size=8.2, right_align_from=1
    )

    add_heading_bar(doc, "5.2 Discounted Cash Flow (DCF) Model — Perpetuity Growth & Exit Multiple", level=2)
    add_para(
        doc,
        "Explicit 5-year Unlevered Free Cash Flows (`FY2026E–FY2030E`) link live from our integrated 3-statement model with **End-of-Year (EOY) discounting (`t = 1..5`)** and **Stock-Based Compensation strictly expensed** in IFRS EBIT. Under our Base Case, cumulative 5-year explicit UFCF totals **SEK 45,435M** (PV = **SEK 36,071M**). Applying our **3.00% perpetuity terminal growth rate** (`g <= 3.5%` Swedish nominal GDP cap, strictly `< WACC`) produces an undiscounted Terminal Value of **SEK 297,435M** (10.2x FY30E EBITDA) and PV of Terminal Value of **SEK 204,493M** (`85.0%` of Implied EV `SEK 240,564M`). We explicitly disclose that TV% of EV exceeds the 50%–70% mature-company diagnostic benchmark—and deliberately refrain from tuning WACC or `g`—because Saab's front-loaded FY26E–FY28E SEK 30.7B factory CapEx cycle depresses explicit cash flows while building long-lived capacity. Adding our complete Enterprise-to-Equity bridge (`+SEK 26,122M` liquid investments `+ SEK 9,616M` Helsing GmbH & associate stakes `- SEK 18,054M` gross debt incl. IFRS 16 leases `- SEK 450M` NCI = **`+SEK 17,234M`**) yields **SEK 476.11/sh (-26.0%)** on Perpetuity Growth and **SEK 672.21/sh (+4.5%)** on Exit EV/EBITDA Multiple (`15.5x` FY30E EBITDA)."
    )

    # UFCF Table
    dcf_c = [2, 3, 4, 5, 6, 7, 8]
    ufcf_trows = [
        ["Revenue (MSEK)"] + [fmt_int(ws_dcf.cell(21, c).value) for c in dcf_c[:-1]] + [fmt_pct(ws_dcf.cell(21, 8).value)],
        ["EBIT — SBC Expensed (MSEK)"] + [fmt_int(ws_dcf.cell(22, c).value) for c in dcf_c[:-1]] + [fmt_pct(ws_dcf.cell(22, 8).value)],
        ["Less: Cash Taxes (21.5% ETR)"] + [fmt_int(ws_dcf.cell(25, c).value) for c in dcf_c],
        ["NOPAT (EBIAT)"] + [fmt_int(ws_dcf.cell(26, c).value) for c in dcf_c],
        ["Plus: D&A"] + [fmt_int(ws_dcf.cell(27, c).value) for c in dcf_c],
        ["Less: Total CapEx"] + [fmt_int(ws_dcf.cell(28, c).value) for c in dcf_c],
        ["Plus/(Less): Δ Net Working Capital"] + [fmt_int(ws_dcf.cell(29, c).value) for c in dcf_c],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_int(ws_dcf.cell(30, c).value) for c in dcf_c],
        ["EOY Discount Factor (7.78% WACC)"] + ["—"] + [f"{ws_dcf.cell(33, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["PV of Explicit UFCF (MSEK)"] + ["—"] + [fmt_int(ws_dcf.cell(34, c).value) for c in range(3, 9)],
    ]
    add_styled_table(
        doc, ["DCF UFCF Build (MSEK)", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Sum/CAGR"],
        ufcf_trows,
        caption="Table 7 — Base Case 5-Year Unlevered Free Cash Flow Schedule (EOY Discounting)",
        source="Internal draft Financial Model (DCF tab; SBC strictly expensed in EBIT & UFCF) [ASSUMPTION].",
        bold_rows={3, 7, 9}, highlight_rows={7, 9}, font_size=7.8, right_align_from=1
    )

    add_chart(
        doc,
        "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 18 — Perpetuity DCF Enterprise-to-Equity Value Bridge (Incl. SEK 17.8/sh Helsing Stake)",
        "Internal draft Financial Model (DCF tab; 541.47M Q3 2026 diluted shares)."
    )

    # Dual 5x5 Sensitivity Table (WACC x g)
    sens_hdrs = ["WACC \\ Term. g"] + [f"{ws_dcf.cell(50, c).value*100:.2f}%" for c in range(2, 7)]
    sens_rows = []
    for r in range(51, 56):
        w_s = f"{ws_dcf.cell(r, 1).value*100:.2f}%"
        sens_rows.append([w_s] + [f"SEK {ws_dcf.cell(r, c).value:.2f}" for c in range(2, 7)])
    add_styled_table(
        doc, sens_hdrs, sens_rows,
        caption="Table 8 — Live 5×5 Perpetuity DCF Sensitivity Matrix: WACC vs. Terminal Growth (SEK/sh)",
        source="Internal draft Financial Model (DCF tab, live SUMPRODUCT grid; Base center cell = SEK 476.11 vs. Current SEK 643.10).",
        bold_rows={2}, highlight_rows={2}, font_size=8.2, right_align_from=1
    )

    add_chart(
        doc,
        "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 19 — DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g — Core Priority Chart)",
        "Internal draft Financial Model (DCF tab, live SUMPRODUCT 5×5 sensitivity grid; Base WACC 7.78%, g 3.00%)."
    )

    add_heading_bar(doc, "5.3 Comparable Company Analysis (12 European & U.S. Defense Primes)", level=2)
    add_para(
        doc,
        "We compare Saab against **8 European defense primes** (`RHM.DE`, `BA.L`, `HO.PA`, `SAF.PA`, `AM.PA`, `LDO.MI`, `KOG.OL`, `HAG.DE`) and **4 U.S. defense primes** (`LMT`, `NOC`, `GD`, `RTX`), translated into SEK Billions at November 27, 2026 closing FX rates. At **18.1x FY2027E EV/EBITDA** and **32.8x FY2027E P/E**, Saab trades well above both the 12-peer global median (`13.7x` FY+1 EV/EBITDA; `19.1x` FY+1 P/E) and the 8-peer European median (`13.4x` FY+1 EV/EBITDA; `19.6x` FY+1 P/E). Crucially, applying European 8-peer FY+1 EV/EBITDA quartiles (`25th: 12.2x`, `Median: 13.4x`, `75th: 17.5x`) to Saab's FY2027E Base EBITDA (`SEK 18,323M`) plus `+SEK 17,234M` net cash and Helsing stake implies **SEK 445.85 – SEK 484.44 – SEK 624.32/sh**—meaning even at the **75th percentile of European peers**, Saab still implies -2.9% downside from SEK 643.10."
    )

    comp_rows = []
    comp_bold = set()
    comp_hl = set()
    row_indices = list(range(6, 18)) + [19, 20, 21, 22, 23, 26, 29]
    for r in row_indices:
        idx_out = len(comp_rows)
        nm = str(ws_comp.cell(r, 1).value)
        if r in (21, 26):
            comp_bold.add(idx_out)
        if r == 29:
            comp_hl.add(idx_out)
            nm = "Saab AB (SAAB-B.ST — Model Base)"
        vals = [
            nm,
            fmt_dec(ws_comp.cell(r, 3).value, 1) if isinstance(ws_comp.cell(r, 3).value, (int, float)) else "—",
            fmt_dec(ws_comp.cell(r, 4).value, 1) if isinstance(ws_comp.cell(r, 4).value, (int, float)) else "—",
            fmt_pct(ws_comp.cell(r, 6).value),
            fmt_pct(ws_comp.cell(r, 7).value),
            fmt_mult(ws_comp.cell(r, 8).value),
            fmt_mult(ws_comp.cell(r, 9).value),
            fmt_mult(ws_comp.cell(r, 12).value),
            fmt_mult(ws_comp.cell(r, 13).value),
        ]
        comp_rows.append(vals)
    add_styled_table(
        doc,
        ["Company (Ticker)", "MktCap (SEKB)", "EV (SEKB)", "Rev Gr.", "EBITDA%", "LTM EV/Rev", "LTM EV/EBITDA", "FY+1 EV/EBITDA", "FY+1 P/E"],
        comp_rows,
        caption="Table 9 — Comparable Company Analysis: 12 Global & European Defense Primes (SEK Billions)",
        source="Yahoo Finance (2026-11-27 close); FX: EUR/SEK 11.1978, USD/SEK 10.2076, GBP/SEK 13.3748, NOK/SEK 1.0439; Financial Model (Comparable Companies tab).",
        bold_rows=comp_bold, highlight_rows=comp_hl, font_size=7.4, right_align_from=1
    )

    add_chart(
        doc,
        "chart_30_comps_growth_vs_multiple_scatter.png",
        "Figure 20 — Defense Prime Valuation vs. Growth Regression (FY+1 EV/EBITDA)",
        "Yahoo Finance (2026-11-27 close) & Financial Model (Comparable Companies tab)."
    )
    add_chart(
        doc,
        "chart_31_peer_multiples_comparison.png",
        "Figure 21 — European & U.S. Defense Peer FY+1 EV/EBITDA & FY+1 P/E Comparison",
        "Yahoo Finance (2026-11-27 close) & Financial Model (Comparable Companies tab)."
    )

    add_heading_bar(doc, "5.4 Valuation Reconciliation, Football Field & Catalysts", level=2)
    add_para(
        doc,
        "Blending our three standalone valuation pillars—**50% DCF Perpetuity Growth (SEK 476.11)**, **25% DCF Exit Multiple (SEK 672.21)**, and **25% European Trading Comps (SEK 484.44)**—yields a raw 12-month target price of **SEK 527.22**, which we round to **SEK 525.00** (implying **-18.4% downside** vs. SEK 643.10 and supporting our standardized **Sell** rating, well below the -10.0% Sell threshold). Precedent M&A transactions receive 0% weight given Investor AB's 47.5% Wallenberg voting control and Sweden's national-security sovereignty mandate. Key 12-month catalysts include February 2027 FY2026 results and post-2027 target updates, H1 2027 Ukraine ceasefire negotiations, Dynamics Grayling/India commissioning, and NATO/Canada GlobalEye contract negotiations (the primary upside risk to our Sell rating)."
    )

    val_rows = []
    for r in range(6, 12):
        lbl = str(ws_val.cell(r, 1).value)
        wt = f"{ws_val.cell(r, 5).value*100:.0f}%" if isinstance(ws_val.cell(r, 5).value, (int, float)) else str(ws_val.cell(r, 5).value)
        val_rows.append([
            lbl,
            f"SEK {ws_val.cell(r, 2).value:.2f}",
            f"SEK {ws_val.cell(r, 3).value:.2f}",
            f"SEK {ws_val.cell(r, 4).value:.2f}",
            wt,
            f"SEK {ws_val.cell(r, 6).value:.2f}",
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low", "Base", "High", "Weight", "Weighted Base", "Implied Return"],
        val_rows,
        caption="Table 10 — Blended Valuation Reconciliation & 12-Month Target Price (SEK / Share)",
        source="Internal draft Financial Model (Valuation Summary tab); Market Close 2026-11-27 (SEK 643.10).",
        bold_rows={4, 5}, highlight_rows={5}, font_size=8.0, right_align_from=1
    )

    add_chart(
        doc,
        "chart_32_valuation_football_field.png",
        "Figure 22 — Saab AB Valuation Football Field (SEK per Share — Core Priority Chart)",
        "Internal draft Financial Model (Valuation Summary & Scenarios tabs); Yahoo Finance (2026-11-27)."
    )

    # =========================================================================
    # APPENDICES A, B, AND C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: CONSOLIDATED BALANCE SHEET & CREDIT SUMMARY", level=1)
    bs_row_map = [
        (6, "Intangible Fixed Assets", fmt_int),
        (7, "Tangible PP&E & Biological", fmt_int),
        (8, "Right-of-Use Assets (IFRS 16)", fmt_int),
        (10, "Financial Inv. (Helsing GmbH)", fmt_int),
        (11, "LT Interest-Bearing Inv.", fmt_int),
        (13, "Total Fixed Assets", fmt_int),
        (14, "Liquid Assets (Cash)", fmt_int),
        (15, "ST Interest-Bearing Inv.", fmt_int),
        (16, "Inventories", fmt_int),
        (17, "Accounts Receivable", fmt_int),
        (18, "Contract Assets (PoC)", fmt_int),
        (20, "Total Current Assets", fmt_int),
        (21, "TOTAL ASSETS", fmt_int),
        (23, "LT Interest-Bearing Debt", fmt_int),
        (24, "LT Lease Liabilities", fmt_int),
        (28, "Contract Liabilities (Advances)", fmt_int),
        (29, "Accounts Payable", fmt_int),
        (31, "TOTAL LIABILITIES", fmt_int),
        (32, "Parent Shareholders' Equity", fmt_int),
        (33, "Non-Controlling Interest", fmt_int),
        (34, "TOTAL EQUITY", fmt_int),
        (39, "Total Gross Debt (incl. Leases)", fmt_int),
        (40, "Total Liquid Investments", fmt_int),
        (41, "Net Debt / (Net Liquidity)", fmt_int),
        (43, "Equity / Assets Ratio (%)", fmt_pct),
        (36, "Balance Check (Assets - L&E)", lambda v: f"{v:.2f}"),
    ]
    bs_trows = [[lbl] + [fn(ws_bs.cell(r, c).value) for c in is_c_idx] for r, lbl, fn in bs_row_map]
    add_styled_table(
        doc, ["Balance Sheet (MSEK)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        bs_trows,
        caption="Table A1 — Consolidated Statement of Financial Position & Credit Metrics (MSEK)",
        source="Saab FY2023–FY2025 Annual Reports & Q3 2026 Interim Report (p. 16); Financial Model (Balance Sheet tab) [ASSUMPTION].",
        bold_rows={5, 11, 12, 17, 20, 23, 25}, highlight_rows={12, 20, 25}, font_size=7.0, right_align_from=1
    )

    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    refs = [
        ("Saab AB — Q3 2026 Interim Report (Jan–Sep 2026), published 2026-10-23", "https://www.saab.com/globalassets/cision/documents/2026/20261023-saab-q3-results-2026positioned-to-capture-growing-demand-en-0-5449176.pdf"),
        ("Saab AB — Q3 2026 Investor Presentation, published 2026-10-23", "https://www.saab.com/contentassets/9697f6ddab09432c995c593936cc9c1a/q3-2026_presentation-final.pdf"),
        ("Saab AB — Annual and Sustainability Report 2025, published 2026-03-02", "https://www.saab.com/globalassets/corporate/investor-relations/annual-report/2026/saab-ar25-eng.pdf"),
        ("Saab AB — Year-End Report 2024, published 2025-02-07", "https://www.saab.com/globalassets/cision/documents/2025/20250207-saab-year-end-report-2024making-steady-progress-on-our-profitable-growth-journey-en-0-4984391.pdf"),
        ("Saab AB — Annual and Sustainability Report 2023, published 2024-03-01", "https://www.saab.com/globalassets/corporate/investor-relations/pdf/saab-annual-and-sustainability-report-2023.pdf"),
        ("Saab AB — Q2 2026 Interim Report, published 2026-07-17", "https://www.saab.com/globalassets/cision/documents/2026/20260717-saab-q2-results-2026-strong-order-bookings-reinforce-market-position-en-0-5398923.pdf"),
        ("Saab AB — Medium-Term Financial Targets (2023–2027), accessed 2026-11-30", "https://www.saab.com/investors/financials/financial-targets"),
        ("Saab AB — EMTN Programme Offering Circular, published 2026-07-23", "https://www.saab.com/contentassets/325fb0f8ee2b4a428bec4f53238e09ca/saab-emtn-establishment---offering-circular.pdf"),
        ("SIPRI / Defense News — Global Military Spending Reaches Record $2.887T ($864B Europe), published 2026-04-27", "https://www.defensenews.com/global/europe/2026/04/27/global-military-spending-surges-and-reaches-record-high/"),
        ("European Council / Eurogroup — Defence Financing Note, published 2026-10-26", "https://www.consilium.europa.eu/media/z3nabcrt/2026-10-26-eurogroup-note-defence-financing.pdf"),
        ("NATO — NATO's New Airborne Warning and Control System (GlobalEye) Announcement, published 2026-07-07", "https://www.nato.int/en/news-and-events/articles/news/2026/07/07/natos-new-airborne-warning-and-control-system-is-announced"),
        ("Trading Economics — Sweden 10-Year Government Bond Yield (2.97%), accessed 2026-11-30", "https://tradingeconomics.com/sweden/government-bond-yield"),
    ]
    for idx, (label, url) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        r_idx = p.add_run(f"{idx}. ")
        r_idx.bold = True
        r_idx.font.name = "Calibri"
        r_idx.font.size = Pt(8.8)
        add_hyperlink(p, label, url)
    add_para(doc, "13. Market Data: Yahoo Finance (yfinance) live closing share prices, FX rates, historical returns, and peer trading multiples for SAAB-B.ST and 12 global defense primes as of 2026-11-27 close.", size=8.8)

    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    add_para(
        doc,
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. External publication, client distribution, or trading execution based on this draft is strictly prohibited."
    )
    add_para(
        doc,
        "**Not Investment Advice:** This draft is prepared exclusively for internal institutional evaluation and does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, including shares or debt instruments of Saab AB (publ)."
    )
    add_para(
        doc,
        "**Data Sources, GAAP/IFRS Basis & Assumptions:** Historical financial figures are extracted directly from Saab AB's audited IFRS Annual Reports (FY2023–FY2025) and Q3 2026 Interim Report (IAS 34). All forward financial projections, operating drivers, market sizing estimates, and valuation weights represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human verification. Stock-Based Compensation is kept strictly expensed in IFRS EBIT and DCF Unlevered Free Cash Flow."
    )
    add_para(
        doc,
        "**Standardized Rating Definitions:** Buy = 12-month expected total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings reflect risk-adjusted return expectations relative to intrinsic DCF and comparable peer valuations."
    )

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "PENDING"],
        ["Draft Report Date / Market Close", "2026-11-30 / 2026-11-27 (SEK 643.10)", "DRAFT"],
    ]
    add_styled_table(
        doc, ["Review Role", "Assignee / Identifier", "Status"], sign_rows,
        caption="Internal Review & Approval Sign-Off Block",
        bold_rows={0}, font_size=8.5, right_align_from=2
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()
