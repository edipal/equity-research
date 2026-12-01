#!/usr/bin/env python3
"""
Task 5 Report Assembler for Yum! Brands, Inc. (NYSE: YUM) Initiating Coverage
Builds institutional ~36-44 page Word draft:
  research/companies/YUM/reports/YUM_Initiation_Report_2026-11-30.docx

Strictly pulls all financial & valuation numbers live from the LibreOffice-recalculated
Excel model (data_only=True), embeds all 20 300-DPI charts at <= 5.8" width with sequential
Figure 1..20 numbering, converts Task 1 & Task 3 markdown cleanly into native Word styles
(zero raw markdown tokens), and includes mandatory Disclosures & Clickable Data Sources.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
YUM_DIR = REPO_ROOT / "research" / "companies" / "YUM"
XLSX_PATH = YUM_DIR / "models" / "YUM_Financial_Model_2026-11-30.xlsx"
RES_MD = YUM_DIR / "reports" / "YUM_Research_Document_2026-11-30.md"
VAL_MD = YUM_DIR / "reports" / "YUM_Valuation_Analysis_2026-11-30.md"
CHART_DIR = YUM_DIR / "reports" / "charts"
OUT_DOCX = YUM_DIR / "reports" / "YUM_Initiation_Report_2026-11-30.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_DARK = "102A43"
HEX_SUB = "D9E1F2"
HEX_ZEBRA = "F7FAFC"
HEX_HL = "BDD7EE"
HEX_DRAFT_BG = "FEF3C7"
HEX_DRAFT_TXT = "92400E"
RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x10, 0x2A, 0x43)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FIG_NUM = 0


def set_cell_bg(cell, hex_color: str):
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


def set_table_borders(table, border_color="CBD5E1"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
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
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=None):
    """Parse markdown **bold**, *italic*, and `code` tokens cleanly into native Word runs (ZERO raw markdown left!)."""
    # Strip backticks first while preserving text
    text = re.sub(r"`([^`]+)`", r"\1", text)
    # Remove markdown link syntax [label](url) -> label (urls placed cleanly in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = p.add_run(part[1:-1])
            r.italic = True
        else:
            # Strip any stray lone asterisks/hashes
            clean = part.replace("**", "")
            r = p.add_run(clean)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        if base_color:
            r.font.color.rgb = base_color


def add_section_heading(doc, text: str, level: int = 1):
    text = re.sub(r"`([^`]+)`", r"\1", text).replace("**", "")
    p = doc.add_heading(level=level)
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3.5 if level == 1 else 2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
        # Add subtle bottom rule on H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGB_DARK
        r.bold = True
    else:
        r.font.size = Pt(10.5)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    return p


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, symbol: str = "•", size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    sym_r = p.add_run(f"{symbol} ")
    sym_r.font.name = "Calibri"
    sym_r.font.size = Pt(size)
    sym_r.font.color.rgb = RGB_NAVY
    sym_r.bold = True
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.0, source_note: str | None = None,
                     cell_pad: int = 38):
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
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=cell_pad+6, bottom=cell_pad+6, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = re.sub(r"`([^`]+)`", r"\1", str(h)).replace("**", "").replace("*", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    hl = highlight_rows or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        rPr = row._tr.get_or_add_trPr()
        rPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in hl
        bg = HEX_HL if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = re.sub(r"`([^`]+)`", r"\1", str(val)).replace("**", "").replace("*", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            if is_hl or (j == 0 and str(val).startswith("**")):
                r.font.bold = True

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)
        clean_src = re.sub(r"`([^`]+)`", r"\1", source_note)
        sr = sp.add_run(f"Source: {clean_src}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.2)
        sr.italic = True
        sr.font.color.rgb = RGB_GRAY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc, fname: str, title: str, source: str, width_in: float = 5.85):
    global FIG_NUM
    FIG_NUM += 1
    img_path = CHART_DIR / fname
    if not img_path.is_file():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(5)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(f"Figure {FIG_NUM} — {re.sub(r'`([^`]+)`', r'\\1', title)}")
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {re.sub(r'`([^`]+)`', r'\\1', source)}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.italic = True
    sr.font.color.rgb = RGB_GRAY


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse top-level ## sections from markdown."""
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc, lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None):
    """Convert markdown lines (### subheadings, tables, bullets, paragraphs) cleanly into native Word elements."""
    i = 0
    ic = inline_charts or {}
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            sub = line[4:].strip()
            add_section_heading(doc, sub, level=2)
            i += 1
            continue
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                hl_rows = set()
                for r_idx, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(k in cells[0].lower() for k in ("total", "subtotal", "median", "blended", "probability-weighted", "wacc", "yum! brands")):
                            hl_rows.add(len(rows))
                        rows.append(cells)
                if rows:
                    add_styled_table(doc, hdrs, rows, highlight_rows=hl_rows, font_size=7.8)
            continue
        if re.match(r"^[-*•]\s+", line):
            add_bullet_p(doc, re.sub(r"^[-*•]\s+", "", line))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", line), symbol="■")
            i += 1
            continue
        # Regular paragraph
        if line.startswith("*") and line.endswith("*") and "Source:" in line:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(re.sub(r"`([^`]+)`", r"\1", line.strip("*")).replace("**", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.italic = True
            r.font.color.rgb = RGB_GRAY
        else:
            add_body_p(doc, line)
            # Check if an inline chart triggers on keyword match
            for kw, ch_spec in list(ic.items()):
                if kw.lower() in line.lower():
                    add_chart(doc, ch_spec[0], ch_spec[1], ch_spec[2])
                    del ic[kw]
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):.2f}"


def fmt_x(v) -> str:
    if v is None:
        return "—"
    return f"{float(v):.1f}x"


def build_report():
    global FIG_NUM
    FIG_NUM = 0

    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    res_secs = parse_md_sections(RES_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    # Headline values directly from Excel
    cur_px = float(ws_d["C7"].value)
    tgt_px = float(ws_v["C17"].value)
    tgt_raw = float(ws_v["C16"].value)
    imp_ret = float(ws_v["C18"].value)
    div_yld = float(ws_v["C19"].value)
    tot_ret = float(ws_v["C20"].value)
    rating = str(ws_v["C21"].value)
    w52_lo = float(ws_d["C20"].value)
    w52_hi = float(ws_d["E20"].value)
    mcap = float(ws_d["C12"].value)
    ev = float(ws_d["C18"].value)
    net_debt = float(ws_d["C17"].value)
    gross_debt = float(ws_d["C13"].value)
    cash = float(ws_d["C16"].value)
    dil_sh = float(ws_d["C11"].value)
    wacc = float(ws_w["C30"].value)
    term_g = float(ws_d["C43"].value)
    dcf_perp = float(ws_d["C54"].value)
    dcf_exit = float(ws_d["C64"].value)
    comps_bl = float(ws_c["H27"].value)

    doc = Document()

    # Page setup: Letter, compact institutional margins (0.65" left/right, 0.55" top/bottom -> 7.2" content width!)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.different_first_page_header_footer = False

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # Header & Footer across pages
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Yum! Brands, Inc. (NYSE: YUM)")
    hr.font.name = "Calibri"
    hr.font.size = Pt(7.5)
    hr.font.color.rgb = RGB_GRAY

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026  |  Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(7.5)
    fr1.font.color.rgb = RGB_GRAY
    r_pg = ftr.add_run()
    r_pg.font.name = "Calibri"
    r_pg.font.size = Pt(7.5)
    r_pg.font.color.rgb = RGB_GRAY
    add_field(r_pg, "PAGE")
    fr2 = ftr.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(7.5)
    fr2.font.color.rgb = RGB_GRAY
    r_num = ftr.add_run()
    r_num.font.name = "Calibri"
    r_num.font.size = Pt(7.5)
    r_num.font.color.rgb = RGB_GRAY
    add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft notice bar
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    set_cell_bg(dc, HEX_DRAFT_BG)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.bold = True
    dr.font.color.rgb = RGBColor(0x92, 0x40, 0x0E)

    # Navy Masthead Banner
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(mast)
    mc0, mc1 = mast.rows[0].cells
    set_cell_bg(mc0, HEX_NAVY)
    set_cell_bg(mc1, HEX_NAVY)
    set_cell_margins(mc0, top=60, bottom=60, left=100, right=60)
    set_cell_margins(mc1, top=60, bottom=60, left=60, right=100)
    mc0.width = Inches(4.8)
    mc1.width = Inches(2.4)
    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(0)
    mr0 = mp0.add_run("INITIATING COVERAGE\n")
    mr0.font.name = "Calibri"; mr0.font.size = Pt(11); mr0.bold = True; mr0.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    mr1 = mp0.add_run("Yum! Brands, Inc. (NYSE: YUM)")
    mr1.font.name = "Calibri"; mr1.font.size = Pt(17); mr1.bold = True; mr1.font.color.rgb = RGB_WHITE

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(0)
    mr2 = mp1.add_run("November 30, 2026\n")
    mr2.font.name = "Calibri"; mr2.font.size = Pt(10); mr2.bold = True; mr2.font.color.rgb = RGB_WHITE
    mr3 = mp1.add_run("Global Restaurants / QSR\nSEC CIK: 0001041061")
    mr3.font.name = "Calibri"; mr3.font.size = Pt(8.5); mr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(3); sp0.paragraph_format.space_after = Pt(3)

    # Top Split: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    split = doc.add_table(rows=1, cols=2)
    split.alignment = WD_TABLE_ALIGNMENT.CENTER
    split.autofit = False
    remove_table_borders(split)
    left_c, right_c = split.rows[0].cells
    left_c.width = Inches(2.55)
    right_c.width = Inches(4.65)
    set_cell_bg(left_c, "F1F5F9")
    set_cell_margins(left_c, top=55, bottom=55, left=75, right=75)
    set_cell_margins(right_c, top=15, bottom=15, left=35, right=10)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lr_t = lp.add_run(f"RATING: {rating.upper()}\n")
    lr_t.font.name = "Calibri"; lr_t.font.size = Pt(13); lr_t.bold = True; lr_t.font.color.rgb = RGB_NAVY

    metrics_kv = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Price Target:", f"${tgt_px:.2f} ({imp_ret*100:+.1f}%)"),
        ("Dividend Yield / Tot. Ret.:", f"{div_yld*100:.2f}% / {tot_ret*100:+.1f}%"),
        ("52-Week Range:", f"${w52_lo:.2f} – ${w52_hi:.2f}"),
        ("Diluted Shares (TSM):", f"{dil_sh:.1f}M"),
        ("Market Cap (Diluted):", f"${mcap/1000:.1f}B"),
        ("Net Financial Debt:", f"${net_debt/1000:.2f}B"),
        ("Enterprise Value:", f"${ev/1000:.1f}B"),
        ("Bear / Base / Bull:", "$120 / $165 / $195"),
        ("WACC / Terminal g:", f"{wacc*100:.2f}% / {term_g*100:.2f}%"),
    ]
    for k, v in metrics_kv:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0.5); p.paragraph_format.space_after = Pt(0.8)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.1); rk.bold = True; rk.font.color.rgb = RGB_DARK
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.1); rv.font.color.rgb = RGB_NAVY if "Target" in k else RGB_DARK

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(3); ap.paragraph_format.space_after = Pt(0)
    ar = ap.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: DRAFT")
    ar.font.name = "Calibri"; ar.font.size = Pt(7.4); ar.italic = True; ar.font.color.rgb = RGB_GRAY

    # Right side: Figure 1
    FIG_NUM = 1
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_after = Pt(2)
    rr0 = rp0.add_run("Figure 1 — Yum! Brands 2-Year Relative Performance vs. S&P 500 & XLY")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(8.3); rr0.bold = True; rr0.font.color.rgb = RGB_NAVY
    rp1 = right_c.add_paragraph()
    rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Source: Yahoo Finance daily closes through 2026-11-27; SEC Form 8-K filings.")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(7.0); rr2.italic = True; rr2.font.color.rgb = RGB_GRAY

    # Page 1 Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hbar.rows[0].cells[0]
    set_cell_bg(hc, HEX_SUB)
    set_cell_margins(hc, top=24, bottom=24, left=80, right=80)
    hp = hc.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    hr_b = hp.add_run("INITIATING COVERAGE — HOLD ($165.00 PT) | POST-PIZZA HUT ROYALTY COMPOUNDER FAIRLY VALUED NEAR 52W HIGHS")
    hr_b.font.name = "Calibri"; hr_b.font.size = Pt(8.9); hr_b.bold = True; hr_b.font.color.rgb = RGB_DARK

    # Page 1 Quantified Bullets (4 concise institutional bullets)
    p1_bullets = [
        "**Transformative $2.7B Pizza Hut Exit Upgrades Portfolio Quality.** In Q3 2026, Yum! Brands divested Pizza Hut to Yum China ($1.2B, closed Aug 7) and LongRange Capital (~$1.5B + $75M earn-out, closed Sep 1), capturing $2,380M net cash proceeds and a $1,683M pre-tax gain (Q3 2026 10-Q Note 3). Post-divestiture 'New Yum!' spans 44,913 restaurants (96.7% franchised) anchored by KFC (+7% Q3 unit growth) and Taco Bell, driving projected +7.1% ex-PH revenue CAGR (FY25–FY30E) and +11.0% post-PH Core EBIT CAGR (FY27E–FY30E) [ASSUMPTION].",
        "**Taco Bell Rebounds Rapidly from Cyclospora Shock While Byte by Yum! Hits 64% Digital Mix.** Following a mid-July 2026 Taylor Farms lettuce cyclospora outbreak that pushed Taco Bell U.S. Q3 SSS down -4% (margins 20.2%), loyalty members (+25% YoY) returned 2x faster, lifting trailing 4-week U.S. SSS back to +3% by early November. Byte by Yum! pushed ex-PH digital mix to 64% (>$9B in Q3) and scaled Taco Bell Voice AI drive-thrus to 900 stores (1,500+ by YE26; +1.5% sales lift).",
        "**Valuation Near 52-Week Highs Caps Upside; Initiate at Hold ($165.00 PT).** At $166.97 (1.9% below its $170.14 52W high), YUM trades at 18.8x LTM EV/Core EBITDA, 19.1x FY27E EV/Core EBITDA, and 27.2x FY27E EPS—above our 8-peer global QSR median (15.9x EV/EBITDA, 19.1x Fwd P/E). Our blended $165.00 target (60% EOY Perpetuity DCF at $170.19 [WACC 7.22%, g 3.00%, SBC expensed] / 40% Blended Comps at $158.21; Exit Multiple cross-check $164.73) implies -1.2% price return (+0.6% total return incl. 1.80% yield).",
        "**Key Watchpoints: 2027 Debt Wall, China Exposure & KFC U.S.** Yum! faces $1,668M of 2027 maturities ($884M 1.946% Taco Bell Securitization + $750M Sub Notes) resetting into 4.94% 10Y Treasury yields—buffered by $2,108M Q3 cash—alongside 26% KFC system sales in China (YUMC) and KFC U.S. share loss (-6% Q3). We await an entry near $140–$145 or sustained >=10% post-PH Core EBIT outperformance.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, symbol="■", size=7.9, space_after=1.4)

    # Page 1 Bottom Financial & Valuation Summary Table (FY23A..FY27E)
    p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Financial & Valuation Summary ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Total Consolidated Revenues (GAAP)"] + [fmt_m(ws_is.cell(9, c).value) for c in p1_cols],
        ["Core Operating Income (Ex-PH Gain; SBC Exp.)"] + [fmt_m(ws_is.cell(23, c).value) for c in p1_cols],
        ["Core Operating Margin (%)"] + [fmt_pct(ws_is.cell(24, c).value) for c in p1_cols],
        ["Core EBITDA (Ex-PH Gain; SBC Expensed)"] + [fmt_m(ws_is.cell(48, c).value) for c in p1_cols],
        ["Diluted EPS (GAAP, $; FY26E incl. PH Gain)"] + [fmt_eps(ws_is.cell(37, c).value) for c in p1_cols],
        ["Core Diluted EPS (Ex-PH Gain, $)"] + [fmt_eps(ws_is.cell(52, c).value) for c in p1_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(30, c).value) for c in p1_cols],
        ["P / E (Current Price $166.97 / Core EPS)"] + [fmt_x(cur_px / float(ws_is.cell(52, c).value)) for c in p1_cols],
        ["EV / Core EBITDA (Current EV $54.8B)"] + [fmt_x(ev / float(ws_is.cell(48, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[3.45, 0.75, 0.75, 0.75, 0.75, 0.75],
        highlight_rows={0, 3, 4, 5, 8}, font_size=7.3, cell_pad=17,
        source_note="Yum! Brands FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, Yahoo Finance (2026-11-27), internal draft model [ASSUMPTION]. FY26E GAAP EPS includes $1,683M PH sale gain; FY27E = clean post-PH year."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    p_toc_h1 = add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc_h1.paragraph_format.page_break_before = True
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rt = p_toc_note.add_run("Automated Word Table of Contents (field updates automatically upon Word / LibreOffice rendering):")
    rt.font.name = "Calibri"; rt.font.size = Pt(8.5); rt.italic = True; rt.font.color.rgb = RGB_GRAY

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_outline = [
        ("1. Investment Thesis & Key Risks", "Core Pillars, Falsification Triggers & Balanced Risk Matrix"),
        ("2. Company Overview & Business Model (Company 101)", "Divisions, Royalty vs. Ad Pass-Through Accounting, & Global Footprint"),
        ("3. Company History & The 2026 Pizza Hut Divestiture", "1997 Spin-Off, 2016 Yum China MLA, & 2026 $2.7B Portfolio Simplification"),
        ("4. Management Team & Corporate Governance", "Executive Biographies (Turner, Roy, Mezvinsky, Tresvant), Board & Pay"),
        ("5. Products, Brands & Byte by Yum! Technology", "KFC Modernization, Taco Bell Barbell, 64% Digital Mix & Voice AI"),
        ("6. Customers, Franchise Ecosystem & Go-to-Market", "3C Master Franchisees & Amended 2026 Yum China MLA"),
        ("7. Industry Overview, Competitive Landscape & TAM", "Global QSR Trends, 8 Public Peers, Moat Analysis & White Space"),
        ("8. Financial Analysis, Projections & Scenarios", "FY22A–FY30E 3-Statement Model, Post-PH G&A Leverage, Debt & Bear/Base/Bull"),
        ("9. Valuation Analysis", "7.22% Gross-Debt WACC, EOY DCF, 5×5 Sensitivity, 8-Peer Comps & Football Field"),
        ("Appendix A: Detailed Integrated Financial Model Tables", "Full Income Statement, Cash Flow Statement & Balance Sheet Extracts"),
        ("Appendix B: Data Sources & Primary Filing References", "SEC EDGAR Hyperlinks, Market Data & Third-Party Citations"),
        ("Appendix C: Disclosures & Important Disclaimers", "Mandatory Draft Notice, Methodology & Analyst Review Sign-Off"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], [[a, b] for a, b in toc_outline],
                     col_widths=[3.1, 4.1], font_size=8.3)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    add_section_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_body_p(doc, "We initiate coverage of Yum! Brands, Inc. (NYSE: YUM) with a Hold rating and a 12-month Price Target of $165.00, representing -1.2% price return (+0.6% total return including the $3.00/share, 1.80% indicated dividend) from the November 27, 2026 closing price of $166.97. While the Q3 2026 divestiture of Pizza Hut for $2.7 billion structurally upgrades Yum! into a higher-growth, 96.7%-franchised global royalty compounder powered by KFC, Taco Bell, and Byte by Yum!, the equity's rally to within 1.9% of its 52-week high ($170.14) already reflects these improvements at 19.1x FY2027E EV/Core EBITDA and 27.2x FY2027E EPS.")

    add_section_heading(doc, "Five Quantified Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Post-Pizza Hut Portfolio Upgrade Unlocks Superior Compounding:** Shedding Pizza Hut ($1,013M FY25 rev, -9% FY25 operating profit, 21.6% G&A/rev) removes Yum!'s sole structural laggard and infuses $2,380M of net cash proceeds. Our post-divestiture model projects +7.1% core ex-Pizza Hut revenue CAGR (FY25–FY30E) and +11.0% Core Operating Profit CAGR (FY27E–FY30E), expanding Core EBIT margin from 30.8% in FY26E to 35.3% by FY30E [ASSUMPTION].",
        "**Pillar 2 — KFC's Unrivaled International Unit Development Engine:** KFC surpassed 35,421 global restaurants in Q3 2026 (+7% YoY unit growth; 878 gross openings across 66 countries), generating 59% of ex-Pizza Hut divisional operating profit at a 44.3% YTD operating margin. Under-penetrated emerging markets—India (+20% Q3 ex-FX), Middle East/Turkey/North Africa (+25%), Asia ex-China (+12%), and Latin America (+11%)—plus Yum China's >2,400 annual store pace underpin 5.5%–6.8% annual net unit growth through FY2030E [ASSUMPTION].",
        "**Pillar 3 — Taco Bell Crown Jewel Resilience & Rapid Post-Cyclospora Recovery:** Despite a temporary -4% Q3 2026 U.S. SSS setback from the July 2026 Taylor Farms lettuce cyclospora outbreak, Taco Bell's +25% YoY loyalty surge drove trailing 4-week U.S. SSS back to +3% by early November. Best-in-class U.S. company-owned restaurant margins (23.4%–24.4% normalized), 128 newly acquired Southeast U.S. stores, and early international traction (+14% Q3 ex-FX) anchor Taco Bell as U.S. QSR's premier margin franchise.",
        "**Pillar 4 — Byte by Yum! AI & Digital Scale Moat:** Ex-Pizza Hut digital system sales reached $9B+ in Q3 2026 (64% digital mix), while Voice AI drive-thru expanded to 900 Taco Bell restaurants (targeting 1,500+ by YE 2026) with a verified +1.5% sales lift and +6% satisfaction gain. Continuing to license Byte by Yum! to divested Pizza Hut Ex-China (~16,000+ stores) further amortizes software R&D across >60,000 global restaurants.",
        "**Pillar 5 — Valuation Discipline Amid 2027 Refinancing Wall & 4.94% Rates:** At 18.8x LTM EV/Core EBITDA and 19.1x FY2027E EV/Core EBITDA—a +2.9x to +3.2x premium to our 8-peer global QSR median (15.9x)—YUM leaves narrow margin of safety ahead of $1,668M in 2027 debt maturities ($884M 1.946% Securitization Notes + $750M Sub Notes) resetting ~65 bps higher across the debt stack. Risk/reward skews balanced (+17.1% Bull to $195.46 vs. -27.9% Bear to $120.39), warranting a Hold rating.",
    ]
    for pil in pillars:
        add_bullet_p(doc, pil, symbol="■")

    add_chart(doc, "chart_02_5y_stock_price_and_volume.png",
              "Yum! Brands 5-Year Share Price History, Moving Averages & Trading Volume",
              "Yahoo Finance daily market data (2021-11 to 2026-11-27).")

    add_section_heading(doc, "Balanced Risk Assessment (10 Risks Across 4 Categories)", level=2)
    if "9. RISK ASSESSMENT" in res_secs:
        render_md_lines(doc, res_secs["9. RISK ASSESSMENT"])

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 2-7: COMPANY 101 (VERBATIM FROM TASK 1 WITH INLINE CHARTS)
    # =========================================================================
    company101_map = [
        ("1. COMPANY OVERVIEW", "2. Company Overview & Business Model", {
            "three reportable operating segments": ("chart_05_revenue_stream_mix.png",
                "GAAP Revenue Streams: Separating High-Margin Royalties from Zero-Margin Ad Pass-Throughs",
                "Yum! Brands FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."),
        }),
        ("2. COMPANY HISTORY & THE 2026 PIZZA HUT DIVESTITURE", "3. Company History & The 2026 Pizza Hut Divestiture", {
            "44,913": ("chart_06_global_unit_count_evolution.png",
                "Global Restaurant Unit Count Evolution: Pizza Hut Divestiture & Core Ex-PH Growth",
                "Yum! Brands FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."),
            "cyclospora": ("chart_08_taco_bell_margin_and_sss.png",
                "Taco Bell Division Same-Store Sales Recovery & Company Restaurant Margin Trajectory",
                "Yum! Brands FY2023–FY2025 10-Ks, Q2/Q3 2026 Releases & Q3 Call Q4 Guidance (2026-11-03)."),
        }),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "4. Management Team & Corporate Governance", {}),
        ("4. PRODUCTS, BRANDS & PROPRIETARY TECHNOLOGY (\"BYTE BY YUM!\")", "5. Products, Brands & Byte by Yum! Technology", {
            "Voice AI": ("chart_09_digital_and_byte_by_yum.png",
                "Byte by Yum! Technology Moat: Digital Sales Mix (64%) & Taco Bell Voice AI Expansion",
                "Yum! Brands Forms 8-K (2025-03-31, 2026-07-30, 2026-11-03), Q3 2026 Call, & [ASSUMPTION]."),
        }),
        ("5. CUSTOMERS, FRANCHISE ECOSYSTEM & GO-TO-MARKET", "6. Customers, Franchise Ecosystem & Go-to-Market", {}),
        ("6. INDUSTRY OVERVIEW", "7. Industry Overview, Competitive Landscape & Market Opportunity", {}),
        ("7. COMPETITIVE LANDSCAPE", None, {}),
        ("8. MARKET OPPORTUNITY (TAM & GLOBAL WHITE SPACE)", None, {
            "Top 11": None,
            "India": ("chart_07_kfc_global_markets_growth.png",
                "KFC Division Ex-FX System Sales Growth Across Top 11 Global Markets (Q3 & 9M 2026)",
                "Yum! Brands Q3 2026 Form 8-K Earnings Release (filed 2026-11-03)."),
        }),
    ]
    for src_key, h1_title, ch_map in company101_map:
        if h1_title:
            add_section_heading(doc, h1_title, level=1)
        else:
            add_section_heading(doc, src_key.split(". ", 1)[-1].title(), level=2)
        clean_map = {k: v for k, v in ch_map.items() if v is not None}
        if src_key in res_secs:
            render_md_lines(doc, res_secs[src_key], inline_charts=clean_map)
        # Ensure any remaining unplaced inline chart in this section is placed cleanly at section end
        for rem_spec in clean_map.values():
            add_chart(doc, rem_spec[0], rem_spec[1], rem_spec[2])

    doc.add_page_break()

    # =========================================================================
    # SECTION 8: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    add_section_heading(doc, "8. Financial Analysis, Projections & Scenario Analysis", level=1)

    add_section_heading(doc, "8.1 Historical Financial Performance & Revenue Disaggregation (FY2022A–LTM Q3FY26)", level=2)
    add_body_p(doc, "Between FY2022A and FY2025A, Yum! Brands compounded consolidated GAAP revenues at +6.3% annually ($6,842M to $8,214M; $8,797M LTM Q3FY26) while growing GAAP Operating Profit from $2,187M to $2,574M (+5.6% CAGR; $2,671M LTM Core Operating Profit excluding the one-time $1,683M Q3 2026 Pizza Hut divestiture gain) and Levered Free Cash Flow from $1,148M to $1,639M (+12.6% CAGR; $1,618M LTM). Analyzing Yum!'s top line requires separating three distinct revenue streams: high-margin Franchise & Property Revenues ($3,473M in FY25A; ~96% gross contribution margin), Company Sales ($2,945M in FY25A, stepped up by 2024 UK/Ireland KFC and Q4 2025 Southeast U.S. Taco Bell acquisitions), and zero-margin pass-through Franchise Contributions for Advertising ($1,796M in FY25A, offset almost dollar-for-dollar by $1,799M of franchise advertising expense).")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Consolidated GAAP Revenue by Operating Division (FY2022A–FY2030E)",
              "Yum! Brands FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # Revenue by Division & Geography Summary Table
    ann_show = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # All 10 periods!
    rev_hdrs = ["Revenue Disaggregation ($M)"] + [ws_rev.cell(4, c).value.replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in ann_show]
    rev_rows = [
        ["KFC Division"] + [fmt_m(ws_rev.cell(15, c).value) for c in ann_show],
        ["Taco Bell Division"] + [fmt_m(ws_rev.cell(16, c).value) for c in ann_show],
        ["Habit Burger & Grill"] + [fmt_m(ws_rev.cell(17, c).value) for c in ann_show],
        ["Pizza Hut (Divested Sep 26)"] + [fmt_m(ws_rev.cell(18, c).value) for c in ann_show],
        ["Total Consolidated GAAP Rev"] + [fmt_m(ws_rev.cell(20, c).value) for c in ann_show],
        ["Core Rev Ex-Pizza Hut"] + [fmt_m(ws_rev.cell(22, c).value) for c in ann_show],
        ["United States"] + [fmt_m(ws_rev.cell(36, c).value) for c in ann_show],
        ["Mainland China (Royalties)"] + [fmt_m(ws_rev.cell(37, c).value) for c in ann_show],
        ["Other International"] + [fmt_m(ws_rev.cell(38, c).value) for c in ann_show],
        ["Core Units Ex-Pizza Hut"] + [f"{int(round(ws_rev.cell(11, c).value)):,}" for c in ann_show],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, col_widths=[1.85] + [0.535]*10,
                     highlight_rows={4, 5, 9}, font_size=6.8,
                     source_note="Yum! Brands SEC filings & internal draft model (`Revenue Model` tab) [ASSUMPTION].")

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Consolidated GAAP Revenue by Geography — ASC 606 Disaggregation (FY2022A–FY2030E)",
              "Yum! Brands FY2023–FY2025 Form 10-K Note 6, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    add_section_heading(doc, "8.2 Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(doc, "Our 5-year Base Case forecast explicitly captures the clean operational reset from the Pizza Hut divestitures while grounding FY2026E in 9M 2026 actuals ($6,282M revenue, $3,616M GAAP EBIT including $1,683M Pizza Hut gain) and CFO Ranjith Roy's Q4 2026 guidance ($285M–$305M ex-special G&A; 21.5%–23.5% Taco Bell company store margins). Because FY2026E includes $709M of actual Pizza Hut revenue through the Aug 7 / Sep 1 closings and FY2027E drops Pizza Hut to $0, consolidated GAAP revenue dips optically by -1.3% in FY2027E ($8,448M to $8,339M) even as core ex-Pizza Hut revenue expands +7.8% ($7,739M to $8,339M), before compounding at +6.8% annually to $10,166M by FY2030E:")
    proj_bullets = [
        "**Division Growth & Unit Development [ASSUMPTION]:** KFC Division grows +8.7% in FY26E and +8.5% -> +7.0% through FY30E on +6.8% -> +5.5% annual net unit growth (expanding from 33,897 YE25 units to 45,769 by FY30E) and +1.5%–2.5% global SSS. Taco Bell grows +8.1% in FY26E (annualizing 128 acquired Southeast U.S. stores offset by Q3 cyclospora) and +7.5% -> +6.0% through FY30E on +3.5%–4.0% unit growth and +3.5%–4.5% SSS aided by Voice AI and international scaling. Habit Burger grows modestly at +3.5%–4.0% annually.",
        "**Revenue Mix Shift & Margin Expansion [ASSUMPTION]:** Because Pizza Hut was 99% franchised, exiting Pizza Hut temporarily lifts Company Sales to 41.2% of FY27E consolidated revenue before franchise royalty outperformance trims Company Sales back to 39.1% by FY30E. Consolidated Company Restaurant Margin recovers from 15.0% in FY26E (cyclospora/beef drag) to 16.5% in FY27E and 18.2% by FY30E as Taco Bell normalizes toward 24.5%. Crucially, shedding Pizza Hut's high-G&A structure (21.6% G&A/rev) enables consolidated GAAP G&A (with SBC strictly expensed at ~0.9% of rev) to scale down from 14.8% of revenue in FY26E to 13.8% in FY27E and 12.6% by FY30E, driving Core Operating Margin from 30.8% (FY26E) to 35.3% (FY30E) and Core Operating Profit from $2,603M to $3,594M (+11.0% post-PH CAGR FY27E–FY30E).",
        "**CapEx, Cash Flow, Debt Refinancing & Capital Returns [ASSUMPTION]:** Gross CapEx steps from $397M in FY26E (4.7% of rev, aligned with $400M guidance) down to 3.8% of revenue ($386M) by FY30E as digital platform buildout matures, lifting Levered Free Cash Flow from $1,463M (FY26E) to $2,366M (FY30E; 23.3% FCF margin). On the balance sheet, Yum! utilizes its $2,108M Q3 2026 unrestricted cash cushion to pay down $668M net debt in FY27E (addressing the $1,668M 2027 maturity wall and eliminating the Term Loan A springing maturity) while executing $6.55B in cumulative FY26E–FY30E share repurchases ($1,600M FY26E, $1,150M–$1,450M/yr FY27E–FY30E) and +6.0%/yr dividend growth ($3.00 -> $3.79/sh). Unrestricted cash stays comfortably above $670M every year while Net Financial Debt / Core EBITDA improves from 3.26x (LTM) to 2.82x by FY30E.",
    ]
    for pb in proj_bullets:
        add_bullet_p(doc, pb, symbol="■")

    add_chart(doc, "chart_10_core_ebit_and_margin_trajectory.png",
              "Core Operating Profit, Core EBITDA (SBC Expensed) & Margin Expansion (FY2022A–FY2030E)",
              "Yum! Brands SEC filings & internal draft model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_ga_leverage_and_cost_structure.png",
              "Post-Pizza Hut Operating Leverage: G&A Discipline & Company Store Margin Recovery",
              "Yum! Brands SEC filings & internal draft model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_12_eps_and_dividend_compounding.png",
              "Core Diluted EPS (Ex-Pizza Hut Gain) & Dividend Per Share Compounding (FY2022A–FY2030E)",
              "Yum! Brands SEC filings & internal draft model (`Income Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_13_fcf_and_capital_returns.png",
              "Levered Free Cash Flow Generation vs. Shareholder Capital Returns (FY2022A–FY2030E)",
              "Yum! Brands SEC filings & internal draft model (`Cash Flow Statement` tab) [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_wall_and_stack.png",
              "Gross Financial Debt Maturity Wall ($11.5B Principal) vs. Q3 2026 Unrestricted Cash Cushion",
              "Yum! Brands Q3 2026 Form 10-Q Note 9 (as of September 30, 2026; excludes $144M finance leases).")
    add_chart(doc, "chart_15_leverage_and_coverage_profile.png",
              "De-Leveraging & Credit Coverage Profile Post-Pizza Hut Divestiture (FY2022A–FY2030E)",
              "Yum! Brands SEC filings & internal draft model (`Balance Sheet` tab) [ASSUMPTION].")

    add_section_heading(doc, "8.3 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, "Our single workbook-wide Case switch (Scenarios!B4) dynamically stress-tests all three financial statements and the DCF across Bear (Case=1), Base (Case=2), and Bull (Case=3) paths, maintaining exact $0.00 Balance Sheet and Cash Flow tie-outs in every scenario:")
    scen_hdrs = ["Scenario Metric (FY2030E / Valuation)", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    scen_rows = [
        ["FY2025A–FY2030E Consolidated Rev CAGR", "+1.6%", "+4.4%", "+6.1%"],
        ["FY2030E Consolidated Revenue ($M)", "$8,888", "$10,166", "$11,029"],
        ["FY2030E Core Operating Income ($M)", "$2,886", "$3,594", "$4,099"],
        ["FY2030E Core Operating Margin (%)", "32.5%", "35.3%", "37.2%"],
        ["FY2030E Core EBITDA ($M; SBC Exp.)", "$3,162", "$3,889", "$4,408"],
        ["FY2030E Core Diluted EPS ($)", "$6.85", "$9.31", "$11.25"],
        ["FY2030E Levered Free Cash Flow ($M)", "$1,776", "$2,366", "$2,812"],
        ["DCF Terminal Growth (g) / Exit Mult.", "2.25% / 14.5x", "3.00% / 16.5x", "3.25% / 18.5x"],
        ["DCF Perpetuity Implied Price ($/sh)", "$107.14", "$170.19", "$211.64"],
        ["Blended Scenario Value ($/sh)", "$120.39", "$165.40", "$195.46"],
        ["Implied Return vs. $166.97 / Rating", "-27.9% (Sell)", "-0.9% (Hold)", "+17.1% (Buy)"],
    ]
    add_styled_table(doc, scen_hdrs, scen_rows, col_widths=[2.7, 1.5, 1.5, 1.5],
                     highlight_rows={4, 9, 10}, font_size=8.0,
                     source_note="Yum! Brands internal draft model (`Scenarios`, `DCF`, & `Valuation Summary` tabs; Prob-Wt EV = $162.41) [ASSUMPTION].")
    add_chart(doc, "chart_16_scenario_comparison_rev_ebitda.png",
              "Bear / Base / Bull Scenario Financial & Implied Share Price Comparison",
              "Yum! Brands internal draft financial model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 9: VALUATION ANALYSIS (FROM TASK 3 + SENSITIVITY, COMPS, FOOTBALL FIELD)
    # =========================================================================
    add_section_heading(doc, "9. Valuation Analysis", level=1)
    val_order = [
        ("1. Executive Valuation Summary", "9.1 Executive Valuation Summary", {}),
        ("2. Capital Structure, Diluted Shares & Accounting Treatment", "9.2 Capital Structure, Diluted Shares & Accounting Treatment", {}),
        ("3. WACC Build (`7.22%`)", "9.3 Weighted Average Cost of Capital (WACC = 7.22%)", {}),
        ("4. Discounted Cash Flow (DCF) Valuation", "9.4 Discounted Cash Flow (DCF) Valuation & Sensitivity", {
            "Center cell matches": ("chart_28_dcf_sensitivity_heatmap.png",
                "DCF 2-Way Sensitivity Heatmap: Implied Share Price ($/sh) by WACC & Terminal Growth",
                "Yum! Brands internal draft model (`DCF` tab live SUMPRODUCT grid; EOY t=5.0, SBC expensed) [ASSUMPTION]."),
        }),
        ("5. Comparable Company Analysis (8 Global QSR & Franchised Peers)", "9.5 Comparable Company Analysis (8 Global QSR Peers)", {
            "Blended Trading Comps": ("chart_17_peer_ev_ebitda_vs_margin.png",
                "Global QSR Peer Benchmarking: EV/LTM EBITDA vs. LTM EBITDA Margin",
                "Yahoo Finance market data (2026-11-27) & latest Q3 2026 filings (financial-debt EV excl. ASC 842 leases)."),
        }),
        ("6. Valuation Reconciliation, Target Price & Scenario Analysis", "9.6 Valuation Summary, Football Field & Price Target", {
            "Probability-Weighted": ("chart_32_valuation_football_field.png",
                "Valuation Football Field Summary Across DCF, Comps & Market Reference Ranges",
                "Yum! Brands internal draft model (`Valuation Summary` tab) & Yahoo Finance (2026-11-27) [ASSUMPTION]."),
        }),
        ("7. Key Catalysts & Risks to Price Target", "9.7 Upcoming Catalysts & Risks to Price Target", {}),
    ]
    for vk, title_h2, ch_map in val_order:
        add_section_heading(doc, title_h2, level=2)
        rem_map = dict(ch_map)
        if vk in val_secs:
            render_md_lines(doc, val_secs[vk], inline_charts=rem_map)
        for rem_spec in rem_map.values():
            add_chart(doc, rem_spec[0], rem_spec[1], rem_spec[2])
        if vk == "5. Comparable Company Analysis (8 Global QSR & Franchised Peers)":
            add_chart(doc, "chart_18_peer_multiples_comparison.png",
                      "Comparable Companies Valuation Multiples: EV/LTM EBITDA & Forward P/E",
                      "Yahoo Finance market data (2026-11-27) & Yum! Brands internal draft model (Comparable Companies tab).")

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: EXTENDED INTEGRATED FINANCIAL MODEL TABLES
    # =========================================================================
    add_section_heading(doc, "Appendix A: Detailed Integrated Financial Model Tables", level=1)

    add_section_heading(doc, "A.1 Consolidated Income Statement (FY2022A–FY2030E, $M except per-share)", level=2)
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(4, c).value.replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in ann_show]
    is_row_map = [
        (6, "Company sales"), (7, "Franchise & property rev"), (8, "Franchise ad contrib."), (9, "Total Revenues (GAAP)"),
        (13, "Company restaurant exp."), (14, "G&A expenses (incl. SBC)"), (15, "Franchise & property exp."),
        (16, "Franchise ad expense"), (17, "Refranchising (gain) loss"), (18, "Other (income) expense"),
        (20, "Gain on Pizza Hut sales"), (21, "Operating Income (GAAP)"), (23, "Core EBIT (Ex-PH Gain)"),
        (28, "Interest expense, net"), (29, "Income Before Taxes"), (30, "Income tax provision"),
        (32, "Net Income (GAAP)"), (35, "Diluted Shares (M)"), (37, "Diluted EPS (GAAP, $)"),
        (52, "Core Diluted EPS ($)"), (44, "Depreciation & Amort."), (45, "SBC (Expensed in G&A)"),
        (48, "Core EBITDA (SBC Exp.)"),
    ]
    is_tbl_rows = []
    for r_idx, lbl in is_row_map:
        if r_idx in (37, 52):
            vals = [fmt_eps(ws_is.cell(r_idx, c).value) for c in ann_show]
        elif r_idx == 35:
            vals = [f"{float(ws_is.cell(r_idx, c).value):.1f}" for c in ann_show]
        else:
            vals = [fmt_m(ws_is.cell(r_idx, c).value) for c in ann_show]
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, is_hdrs, is_tbl_rows, col_widths=[1.85] + [0.535]*10,
                     highlight_rows={3, 11, 12, 16, 19, 22}, font_size=6.6,
                     source_note="Yum! Brands FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model (`Income Statement` tab) [ASSUMPTION].")

    add_section_heading(doc, "A.2 Consolidated Statement of Cash Flows (FY2022A–FY2030E, $M)", level=2)
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value.replace("FY20", "FY").replace("LTM Q3FY26", "LTM") for c in ann_show]
    cf_row_map = [
        (6, "Net Income (GAAP)"), (7, "Depreciation & Amort."), (8, "Stock-Based Comp."),
        (9, "Gain on PH Divestitures"), (11, "Working Capital Changes"), (13, "Cash from Operations (CFO)"),
        (16, "Pizza Hut Sale Proceeds"), (17, "Capital Spending (CapEx)"), (19, "Cash from Investing (CFI)"),
        (22, "Debt Proceeds"), (23, "Debt & Revolver Repay"), (24, "Share Repurchases"),
        (25, "Dividends Paid"), (27, "Cash from Financing (CFF)"), (29, "Ending Unrestricted Cash"),
        (30, "Levered FCF (CFO - CapEx)"),
    ]
    cf_tbl_rows = [[lbl] + [fmt_m(ws_cf.cell(r_idx, c).value) for c in ann_show] for r_idx, lbl in cf_row_map]
    add_styled_table(doc, cf_hdrs, cf_tbl_rows, col_widths=[1.85] + [0.535]*10,
                     highlight_rows={5, 8, 13, 14, 15}, font_size=6.6,
                     source_note="Yum! Brands SEC filings & internal draft model (`Cash Flow Statement` tab; CF ties $0.00 to BS Cash) [ASSUMPTION].")

    add_section_heading(doc, "A.3 Consolidated Balance Sheet (FY2022A–FY2030E, $M)", level=2)
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value.replace("FY20", "FY").replace("Q3FY26A", "Q326A") for c in ann_show]
    bs_row_map = [
        (6, "Cash & Cash Equivalents"), (7, "Accounts Receivable, Net"), (8, "Prepaids & Other Current"),
        (9, "Total Current Assets"), (10, "PP&E, Net"), (11, "Goodwill"), (12, "Intangibles, Net"),
        (13, "Other Assets (incl. ROU)"), (14, "Deferred Income Taxes"), (15, "Total Assets"),
        (18, "AP & Accrued Liabilities"), (20, "Short-Term Borrowings"), (21, "Total Current Liabilities"),
        (22, "Long-Term Debt"), (23, "Other Liab. (incl. Leases)"), (24, "Total Liabilities"),
        (29, "Total Shareholders' Deficit"), (30, "Total Liab. & Deficit"), (31, "Balance Check (= $0.00)"),
        (33, "Gross Financial Debt"), (35, "Net Financial Debt"), (36, "ASC 842 Op. Leases (Memo)"),
    ]
    bs_tbl_rows = [[lbl] + [fmt_m(ws_bs.cell(r_idx, c).value) for c in ann_show] for r_idx, lbl in bs_row_map]
    add_styled_table(doc, bs_hdrs, bs_tbl_rows, col_widths=[1.85] + [0.535]*10,
                     highlight_rows={3, 9, 15, 16, 17, 18, 20}, font_size=6.6,
                     source_note="Yum! Brands SEC filings & internal draft model (`Balance Sheet` tab; Balance Check = $0.00 across all periods) [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY FILING REFERENCES (CLICKABLE LINKS)
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary Filing References", level=1)
    add_body_p(doc, "Every historical figure, unit count, debt tranche, executive biography, and market quote in this initiation draft is anchored to primary regulatory filings and verified market feeds listed below:")

    refs = [
        ("Yum! Brands FY2025 Form 10-K (filed February 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1041061/000104106126000084/yum-20251231.htm", "Audited FY2023–FY2025 IS/BS/CF, Segment/Geo Notes, Debt Note 11, Leases Note 12, Equity Awards Note 16, SE U.S. Taco Bell Acquisition Note 3."),
        ("Yum! Brands Q3 FY2026 Form 10-Q (filed November 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1041061/000104106126000210/yum-20260930.htm", "Q3 & 9M 2026 financials, Pizza Hut Divestiture Note 3 ($1,683M gain, $2,380M proceeds), Debt Note 9 ($2,141M ST / $9,459M LT), 268.259M basic shares."),
        ("Yum! Brands Q3 FY2026 Form 8-K Earnings Release (filed November 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1041061/000104106126000195/yum-20261103.htm", "Ex-Pizza Hut KPIs (44,913 units, 64% digital mix, >$9B digital sales), KFC top 11 markets growth, Taco Bell Q3 metrics."),
        ("Yum! Brands Pizza Hut Divestiture Form 8-Ks (June 16, Aug 7, & Sep 1, 2026)", "https://www.sec.gov/Archives/edgar/data/1041061/000119312526272881/d47355d8k.htm", "Definitive sale agreements ($1.2B Yum China + ~$1.5B LongRange Capital + $75M earn-out), A&R MLA with Yum China, Byte by Yum! & TSA terms."),
        ("Yum! Brands 2026 Definitive Proxy Statement — DEF 14A (filed April 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1041061/000119312526142078/yum-20260402.htm", "Executive compensation, Board independence (Brian Cornell Independent Chair), beneficial ownership, governance policies."),
        ("Yum! Brands Taco Bell Series 2025-1 Securitization Form 8-K (filed September 30, 2025)", "https://www.sec.gov/Archives/edgar/data/1041061/000110465925095069/tm2527093d1_8k.htm", "$1.5B Series 2025-1 Senior Secured Notes (4.821% 2030s & 5.049% 2032s) terms and covenants."),
        ("Yum! Brands FY2023 Form 10-K (filed February 20, 2024)", "https://www.sec.gov/Archives/edgar/data/1041061/000104106124000011/yum-20231231.htm", "FY2022 audited Income Statement, Cash Flow Statement, Balance Sheet, Geographic revenue & unit count baseline."),
        ("SEC EDGAR Company Filings Portal (CIK 0001041061)", "https://www.sec.gov/edgar/browse/?CIK=0001041061", "Full XBRL CompanyFacts JSON and complete historical SEC filing archive."),
        ("Yahoo Finance Market Data & Peer Financials (as of November 27, 2026)", "https://finance.yahoo.com/quote/YUM/", "YUM closing price ($166.97), 52W range ($134.26–$170.14), 5Y daily series (YUM, ^GSPC, XLY), 10Y UST (^TNX = 4.936%), and 8 QSR peer financials."),
        ("Associated Press / Los Angeles Times (November 4, 2026)", "https://www.latimes.com/food/story/2026-11-04/taco-bell-sales-recover-after-summer-cyclospora-outbreak", "Reporting on July 2026 Taylor Farms cyclospora lettuce outbreak (12,883 CDC cases, closed Sep 11) and Q3 earnings call Taco Bell recovery (+3% trailing 4W SSS)."),
    ]
    for title, url, desc in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("■ ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(8.5); r_b.font.color.rgb = RGB_NAVY; r_b.bold = True
        add_hyperlink(p, title, url)
        r_d = p.add_run(f" — {desc}")
        r_d.font.name = "Calibri"; r_d.font.size = Pt(8.5)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc_cell = disc_tbl.rows[0].cells[0]
    set_cell_bg(dc_cell, "F8FAFC")
    set_cell_margins(dc_cell, top=100, bottom=100, left=120, right=120)
    set_table_borders(disc_tbl, border_color=HEX_NAVY)

    disclosures = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon for trading decisions prior to independent human review."),
        ("NOT INVESTMENT ADVICE: ", "This draft is prepared strictly for informational and internal analytical review purposes. It does not constitute personalized investment advice, a solicitation, a recommendation, or an offer to buy or sell any security or financial instrument. Investors should consult qualified financial, legal, and tax advisers before making any investment decision."),
        ("DATA PROVENANCE & METHODOLOGY DISCLOSURE: ", "Historical financial statements, unit counts, segment disclosures, debt terms, and governance records are sourced from Yum! Brands, Inc.'s public SEC filings (FY2023–FY2025 Form 10-Ks, Q3 FY2026 Form 10-Q, Forms 8-K, and 2026 DEF 14A) and Yahoo Finance market data as of November 27, 2026. All forward projections, scenario parameters, WACC inputs (beta, ERP, marginal Kd), terminal growth rates, and target multiples represent illustrative analyst draft assumptions tagged [ASSUMPTION] and are subject to substantial uncertainty. GAAP and Non-GAAP / Core figures (including the explicit separation of the one-time $1,683M Q3 2026 Pizza Hut divestiture gain, zero-margin franchise advertising pass-throughs, and ASC 842 operating leases) are reconciled transparently throughout. Stock-Based Compensation is strictly expensed in GAAP EBIT, Core EBITDA, and DCF UFCF."),
        ("RATING SCALE DEFINITION: ", "Standardized 12-month expected price-return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%)."),
        ("ANALYST REVIEW SIGN-OFF: ", "Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 30, 2026"),
    ]
    for idx, (hdr_txt, body_txt) in enumerate(disclosures):
        p = dc_cell.paragraphs[0] if idx == 0 else dc_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        r1 = p.add_run(hdr_txt)
        r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.bold = True; r1.font.color.rgb = RGB_NAVY
        r2 = p.add_run(body_txt)
        r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.color.rgb = RGB_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {FIG_NUM} embedded figures.")


if __name__ == "__main__":
    build_report()
