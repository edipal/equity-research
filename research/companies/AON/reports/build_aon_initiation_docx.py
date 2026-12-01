#!/usr/bin/env python3
"""
Aon plc (NYSE: AON) — Institutional Equity Research Initiation Report Assembler (Task 5)
Programmatically builds research/companies/AON/reports/AON_Initiation_Report_2026-11-30.docx
directly from Task 1 prose, Task 2/3 audited Excel model (data_only=True), and Task 4 300 DPI PNGs.
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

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

ROOT = Path("research/companies/AON")
MODEL_PATH = ROOT / "models" / "AON_Financial_Model_2026-11-30.xlsx"
RES_MD_PATH = ROOT / "reports" / "AON_Research_Document_2026-11-30.md"
VAL_MD_PATH = ROOT / "reports" / "AON_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "AON_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY   = "1F4E79"
HEX_DARK   = "123250"
HEX_SUBHDR = "D9E1F2"
HEX_TOTAL  = "BDD7EE"
HEX_ZEBRA  = "F5F7FA"
HEX_BORDER = "C8D2DC"
HEX_WARN   = "FFF2CC"

RGB_NAVY   = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK   = RGBColor(0x12, 0x32, 0x50)
RGB_BLACK  = RGBColor(0x1A, 0x1A, 0x1A)
RGB_GRAY   = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED    = RGBColor(0x9C, 0x00, 0x06)
RGB_LINK   = RGBColor(0x05, 0x63, 0xC1)


def set_cell_shading(cell, hex_color: str):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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
    hl.append(new_run)
    paragraph._p.append(hl)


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


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=RGB_BLACK):
    """Parse **bold**, *italic*, `code`, and [link](url) cleanly into native Word runs (zero raw markdown)."""
    # First replace markdown links [label](url) with plain text or hyperlink tokens
    # Tokenize by links first
    link_pat = re.compile(r"\[([^\]]+)\]\((https?://[^)]+)\)")
    pos = 0
    for m in link_pat.finditer(text):
        if m.start() > pos:
            _emit_styled_text(p, text[pos:m.start()], font_size, base_color)
        add_hyperlink(p, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        _emit_styled_text(p, text[pos:], font_size, base_color)


def _emit_styled_text(p, seg: str, font_size: float, base_color):
    # Strip backticks cleanly
    seg = seg.replace("`", "")
    # Split on **bold** and *italic*
    tok_pat = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    idx = 0
    for m in tok_pat.finditer(seg):
        if m.start() > idx:
            r = p.add_run(seg[idx:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        idx = m.end()
    if idx < len(seg):
        r = p.add_run(seg[idx:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1):
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        # Add bottom navy border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = RGB_DARK
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc: Document, text: str, symbol: str = "•", font_size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(f"{symbol} ")
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.font.bold = True
    rs.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     right_align_from: int = 1,
                     bold_row_indices: set[int] | None = None,
                     total_row_indices: set[int] | None = None,
                     font_size: float = 8.0,
                     caption: str | None = None,
                     source: str | None = None):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.2)
        cr.font.bold = True
        cr.font.color.rgb = RGB_DARK

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    bold_row_indices = bold_row_indices or set()
    total_row_indices = total_row_indices or set()

    for i, rdata in enumerate(rows):
        row = tbl.rows[1 + i]
        prevent_row_split(row)
        is_tot = i in total_row_indices
        is_bld = is_tot or (i in bold_row_indices)
        bg = HEX_TOTAL if is_tot else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = RGB_DARK if is_tot else RGB_BLACK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = RGB_GRAY
    return tbl


def add_chart(doc: Document, fname: str, fig_num: int, title: str, source: str, width_in: float = 5.95):
    p_img = CHART_DIR / fname
    if not p_img.exists():
        raise FileNotFoundError(f"Missing chart PNG: {p_img}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(f"Figure {fig_num} — {title}")
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.4)
    rc.font.bold = True
    rc.font.color.rgb = RGB_DARK

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(p_img), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = RGB_GRAY


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown file by level-2 headings (## ...) into {heading: lines}."""
    sections: dict[str, list[str]] = {}
    curr = "_PREAMBLE"
    sections[curr] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]):
    """Convert markdown lines (headings, bullets, numbered lists, tables, paragraphs) cleanly into DOCX elements."""
    i = 0
    n = len(lines)
    while i < n:
        raw = lines[i].rstrip()
        s = raw.strip()
        if not s or s == "---" or s.startswith("<!--"):
            i += 1
            continue
        if s.startswith("### "):
            add_section_heading(doc, s[4:].strip(), level=2)
            i += 1
            continue
        if s.startswith("#### "):
            add_section_heading(doc, s[5:].strip(), level=3)
            i += 1
            continue
        if s.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            # Parse markdown table
            hdrs = [c.strip() for c in s.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            tot_idx = {len(trows) - 1} if trows and ("total" in trows[-1][0].lower() or "blended" in trows[-1][0].lower()) else set()
            add_styled_table(doc, hdrs, trows, right_align_from=1, total_row_indices=tot_idx, font_size=7.6)
            continue
        if s.startswith("- ") or s.startswith("* "):
            add_bullet(doc, s[2:].strip(), symbol="•")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}.")
            i += 1
            continue
        if s.startswith("*Source:"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(5)
            sr = sp.add_run(s.strip("*"))
            sr.font.name = "Calibri"
            sr.font.size = Pt(7.8)
            sr.font.italic = True
            sr.font.color.rgb = RGB_GRAY
            i += 1
            continue
        # Regular paragraph
        add_body(doc, s)
        i += 1


def fmt_c(v, dec=0):
    if v is None or isinstance(v, str):
        return str(v or "—")
    if dec == 0:
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    return f"({abs(v):,.{dec}f})" if v < 0 else f"{v:,.{dec}f}"


def fmt_p(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.{dec}f}%"


def fmt_m(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.{dec}f}x"


def fmt_px(v):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    res_secs = parse_md_sections(RES_MD_PATH.read_text(encoding="utf-8"))

    doc = Document()
    # Configure margins (0.65" left/right, 0.55" top/bottom -> 7.2" usable width; charts capped at <= 6.0"!)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.different_first_page_header_footer = True

    # Default Normal style
    norm = doc.styles["Normal"]
    norm.font.name = "Calibri"
    norm.font.size = Pt(9.5)
    norm.font.color.rgb = RGB_BLACK

    # Running Header (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("Aon plc (NYSE: AON) — Initiating Coverage | Rating: HOLD | PT: $362.00 | DRAFT — INTERNAL REVIEW ONLY")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.0)
    hr.font.italic = True
    hr.font.color.rgb = RGB_GRAY

    # Running Footer (Page 1 & Pages 2+)
    for ftr in (sec.first_page_footer, sec.footer):
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.8)
        r1.font.color.rgb = RGB_GRAY
        rp = fp.add_run()
        rp.font.name = "Calibri"
        rp.font.size = Pt(7.8)
        rp.font.color.rgb = RGB_GRAY
        add_field(rp, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.8)
        r2.font.color.rgb = RGB_GRAY
        rn = fp.add_run()
        rn.font.name = "Calibri"
        rn.font.size = Pt(7.8)
        rn.font.color.rgb = RGB_GRAY
        add_field(rn, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Notice Strip
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.rows[0].cells[0]
    c_dr.width = Inches(7.2)
    set_cell_shading(c_dr, HEX_WARN)
    set_cell_margins(c_dr, top=30, bottom=30, left=80, right=80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0)
    p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"
    r_dr.font.size = Pt(8.5)
    r_dr.font.bold = True
    r_dr.font.color.rgb = RGB_RED

    # Main Navy Masthead Banner
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_m0, c_m1 = t_mast.rows[0].cells
    c_m0.width, c_m1.width = Inches(4.8), Inches(2.4)
    for cm in (c_m0, c_m1):
        set_cell_shading(cm, HEX_NAVY)
        set_cell_margins(cm, top=70, bottom=70, left=90, right=90)
    pm0 = c_m0.paragraphs[0]
    pm0.paragraph_format.space_after = Pt(1)
    rm0a = pm0.add_run("INITIATING COVERAGE\n")
    rm0a.font.name = "Calibri"; rm0a.font.size = Pt(9.5); rm0a.font.bold = True; rm0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rm0b = pm0.add_run("Aon plc (NYSE: AON)")
    rm0b.font.name = "Calibri"; rm0b.font.size = Pt(17.0); rm0b.font.bold = True; rm0b.font.color.rgb = RGB_WHITE
    pm1 = c_m1.paragraphs[0]
    pm1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pm1.paragraph_format.space_after = Pt(0)
    rm1 = pm1.add_run("Global Insurance Brokerage\nNovember 30, 2026\nMarket Close: Nov 27, 2026")
    rm1.font.name = "Calibri"; rm1.font.size = Pt(8.8); rm1.font.color.rgb = RGB_WHITE

    # Spacer
    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(3); sp1.paragraph_format.space_after = Pt(2)

    # Top Split Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_tl, c_tr = t_top.rows[0].cells
    c_tl.width, c_tr.width = Inches(3.05), Inches(4.15)
    set_cell_margins(c_tl, top=15, bottom=15, left=0, right=40)
    set_cell_margins(c_tr, top=15, bottom=15, left=30, right=0)

    # Left Rating Box (sub-table inside c_tl)
    t_rat = c_tl.add_table(rows=9, cols=2)
    set_table_borders(t_rat)
    rat_items = [
        ("Rating", "HOLD"),
        ("Current Price (2026-11-27)", "$348.43"),
        ("12-Month Price Target", "$362.00 (+3.9%)"),
        ("52-Week Range", "$265.65 – $380.50"),
        ("Market Cap (Diluted, 213.2M)", "$74.3B ($74,285M)"),
        ("Pro Forma EV (Post-USI Close)", "$103.9B ($103,912M)"),
        ("Pro Forma Net Debt", "$29.5B (3.7x FY27E)"),
        ("Annual Dividend / Yield", "$3.28 / 0.94%"),
        ("Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx_r, (k_lbl, v_lbl) in enumerate(rat_items):
        row_r = t_rat.rows[idx_r]
        c0, c1 = row_r.cells
        c0.width, c1.width = Inches(1.58), Inches(1.37)
        bg = HEX_TOTAL if idx_r in (0, 2) else (HEX_ZEBRA if idx_r % 2 == 1 else "FFFFFF")
        set_cell_shading(c0, bg); set_cell_shading(c1, bg)
        set_cell_margins(c0, top=22, bottom=22, left=40, right=25)
        set_cell_margins(c1, top=22, bottom=22, left=25, right=40)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k_lbl); r0.font.name = "Calibri"; r0.font.size = Pt(7.6); r0.font.bold = (idx_r in (0, 2, 8))
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v_lbl); r1.font.name = "Calibri"; r1.font.size = Pt(7.6 if idx_r < 8 else 6.8); r1.font.bold = (idx_r in (0, 1, 2))
        if idx_r == 0:
            r1.font.color.rgb = RGB_NAVY
    # Remove default empty first paragraph in c_tl
    if c_tl.paragraphs[0].text == "":
        p_el = c_tl.paragraphs[0]._element
        p_el.getparent().remove(p_el)

    # Right Figure 1 Stock Chart
    ptr0 = c_tr.paragraphs[0]
    ptr0.paragraph_format.space_before = Pt(0); ptr0.paragraph_format.space_after = Pt(2)
    rtr0 = ptr0.add_run("Figure 1 — Aon plc (NYSE: AON) 2-Year Share Price vs. S&P 500")
    rtr0.font.name = "Calibri"; rtr0.font.size = Pt(8.0); rtr0.font.bold = True; rtr0.font.color.rgb = RGB_DARK
    ptr1 = c_tr.add_paragraph()
    ptr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ptr1.paragraph_format.space_after = Pt(1)
    ptr1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_vs_sp500.png"), width=Inches(3.72))
    ptr2 = c_tr.add_paragraph()
    ptr2.paragraph_format.space_after = Pt(0)
    rtr2 = ptr2.add_run("Source: Yahoo Finance daily closes through 2026-11-27; SEC Form 8-K filings.")
    rtr2.font.name = "Calibri"; rtr2.font.size = Pt(6.8); rtr2.font.italic = True; rtr2.font.color.rgb = RGB_GRAY

    # Headline Thesis Bar
    t_bar = doc.add_table(rows=1, cols=1)
    t_bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    cb = t_bar.rows[0].cells[0]
    cb.width = Inches(7.2)
    set_cell_shading(cb, HEX_SUBHDR)
    set_cell_margins(cb, top=36, bottom=36, left=75, right=75)
    pb = cb.paragraphs[0]; pb.paragraph_format.space_after = Pt(0)
    rb = pb.add_run("INITIATING COVERAGE — HOLD ($362.00 PT) | PREMIER POST-USI SCALE BALANCED BY 4.3x LEVERAGE & INTEGRATION LOAD")
    rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.font.bold = True; rb.font.color.rgb = RGB_DARK

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating Coverage at HOLD ($362.00 12M PT; +3.9% Upside / +4.8% Total Return):** Following Aon's transformative **$17.0B all-cash acquisition of USI** (closed November 16, 2026), we initiate coverage with a disciplined **HOLD** rating. Our $362.00 target blends 50% Perpetuity DCF ($387.48 at 7.78% WACC, 2.50% g, EOY t=5.0) and 50% FY2027E peer multiples (25% EV/Adj. EBITDA at 14.4x -> $341.18; 25% Fwd P/E at 17.8x -> $333.62), aligning with our probability-weighted scenario value ($365.95) and Street consensus ($367.37).",
        "**Premier Global + U.S. Middle-Market Brokerage Franchise:** Pairing Aon's asset-light, zero-underwriting-risk global Risk Capital & Human Capital platform ($17.7B LTM standalone rev; +6% Q3 2026 organic growth; 32.1% 9M26 Adj. Operating Margin) with NFP ($13B, 2024) and USI (~$3.0B rev, >10,500 colleagues) under President Mike Sicard lifts combined FY2027E revenue to **$21.69B** (~56% U.S. mix) with **$395M** in expected net Adjusted EBITDA synergies [ASSUMPTION].",
        "**Peak 4.3x Leverage, Buyback Pause & Interim CFO Cap Near-Term Re-Rating:** Funding USI 100% via debt/cash ($13.5B Senior Notes + $4.0B Term Loans) pushes Pro Forma Gross Debt to **$32.0B** ($29.5B Net Debt, strictly excluding $20.0B Fiduciary Assets), prompting S&P Negative Outlook ('A-') and Fitch Watch Negative ('BBB+'), pausing FY2027E buybacks to retire Term Loans, and overlapping with an active permanent CFO search following Edmund Reese's August 2026 transition.",
        "**Clear Path to Upgrade on Deleveraging & Synergy Delivery:** Our Base Case projects FCF scaling from **$4.04B** (FY27E) to **$6.28B** (FY31E), deleveraging Net Debt/EBITDA from **3.7x** to **2.6x** by FY29E and unlocking $1.5B–$3.5B annual buybacks from FY28E. Key upcoming catalysts include Q4 2026 earnings / initial FY2027 combined guidance (Jan/Feb 2027), permanent CFO appointment, and early Term Loan prepayments; downside Bear risk ($245) centers on producer attrition or P&C soft-market acceleration."
    ]
    sp_b = doc.add_paragraph(); sp_b.paragraph_format.space_before = Pt(2); sp_b.paragraph_format.space_after = Pt(0)
    for btxt in p1_bullets:
        add_bullet(doc, btxt, symbol="■", font_size=8.0, space_after=2.0)

    # Bottom Page 1 Financial & Valuation Summary Table (Compact 9-row table fitting 100% on Page 1!)
    p1_cols = [4, 5, 6, 8, 9, 10]
    p1_hdrs = ["Financial & Valuation Summary ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M) / YoY Growth"] + [f"{fmt_c(ws_is.cell(6, c).value)} ({fmt_p(ws_is.cell(7, c).value)})" for c in p1_cols],
        ["GAAP Operating Income ($M) / Margin"] + [f"{fmt_c(ws_is.cell(16, c).value)} ({fmt_p(ws_is.cell(17, c).value)})" for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_c(ws_is.cell(36, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA ($M)"] + [fmt_c(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(31, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(43, c).value) for c in p1_cols],
        ["Free Cash Flow (CFO - CapEx) ($M)"] + [fmt_c(ws_cf.cell(21, c).value) for c in p1_cols],
        ["Corporate Net Debt / GAAP EBITDA (x)"] + [fmt_m(ws_bs.cell(47, c - 1).value) for c in p1_cols],
        ["PF EV / Adj. EBITDA | Adj. P/E (x)*"] + [
            f"— | {fmt_m(348.43/ws_is.cell(43, c).value)}" if c < 8 else f"{fmt_m(103912.3/ws_is.cell(41, c).value)} | {fmt_m(348.43/ws_is.cell(43, c).value)}"
            for c in p1_cols
        ],
    ]
    tbl_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.10, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85],
        right_align_from=1, bold_row_indices={0, 3, 5, 6}, total_row_indices=set(),
        font_size=7.1,
        source="Aon FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION FY26E–28E]. *Pro Forma EV = $103.9B (Post-USI Close)."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=40, right=40)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "*Note: Table of Contents updates automatically upon PDF rendering or opening in Microsoft Word / LibreOffice.*", font_size=8.2)

    toc_guide = [
        ["Page 1", "Initiating Coverage Tear Sheet", "Rating (HOLD), $362.00 PT, Figure 1 Stock Chart, 4 Thesis Bullets, Summary Financials"],
        ["Section 1", "Investment Thesis, Signposts & Risk Matrix", "4 Thesis Pillars, Upgrade/Downgrade Triggers & 12 Categorized Risks"],
        ["Section 2", "Company 101 & Industry Deep Dive", "Business Model, History, Management Bios, Products, GTM, Industry, Peers, TAM"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "Historical 5Y+LTM, Post-USI FY26E–31E Model, Fiduciary Accounting, Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis & Catalysts", "Gross-Debt WACC (7.78%), 5Y EOY DCF, 2× 5×5 Sensitivities, Comps, Football Field"],
        ["Appendices", "Extended Tables, Sources & Disclosures", "11-Year Model Extracts, Hyperlinked SEC Sources & Mandatory Draft Disclaimers"],
    ]
    add_styled_table(doc, ["Section", "Report Module", "Key Deliverables & Analytical Coverage"], toc_guide,
                     col_widths=[1.0, 2.2, 4.0], right_align_from=99, font_size=8.2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & COMPREHENSIVE RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Comprehensive Risk Assessment", level=1)

    add_section_heading(doc, "1.1 Core Investment Thesis: Quality Compounder Entering a 12–18 Month Digestion Phase", level=2)
    add_body(doc,
        "We initiate coverage of **Aon plc (NYSE: AON)** with a **HOLD** rating and a **12-Month Price Target of $362.00** "
        "(**+3.9% implied upside**; +4.8% total return including Aon's 0.94% dividend yield vs. the November 27, 2026 closing price of $348.43). "
        "Over two decades under CEO Gregory C. Case, Aon has built an elite, asset-light, zero-underwriting-risk professional services franchise "
        "that compounds organic revenue at 5%–6% across cycles and converts ~20%–24% of revenue into free cash flow. With the November 16, 2026 "
        "completion of its **$17.0 billion all-cash acquisition of USI Advantage Corp.**, Aon now commands premier scale across both global "
        "multinational risk/reinsurance and the fast-growing U.S. middle market (~$21.69B FY2027E combined revenue `[ASSUMPTION]`). Yet paying "
        "~21.5x standalone EBITDA entirely with debt/cash lifts pro forma gross leverage to **4.32x FY2027E GAAP EBITDA** ($32.0B gross debt; "
        "$29.5B net debt), prompts a temporary buyback pause, and overlaps with an active permanent CFO search—balancing near-term risk/reward."
    )

    pillars = [
        ["Pillar 1: Resilient 5–6% Organic Growth Engine",
         "Combined Aon + NFP + USI sustains 5.0%–5.6% organic growth despite commercial P&C rate moderation via nominal exposure growth, E&S expansion, medical cost inflation (+7–9%), and USI/NFP cross-sell.",
         "Q3 2026 delivered +6% organic growth across all 4 solution lines (Commercial Risk +7%, Reinsurance +7%, Health +6%, Wealth +4%)."],
        ["Pillar 2: $395M USI Synergies & ABS Margin Leverage",
         "Aon Business Services (ABS) and $350M+ AAU restructuring savings combine with $395M expected USI net Adjusted EBITDA synergies to expand GAAP EBITDA margin from 31.5% (FY27E) to 35.1% (FY31E).",
         "9M 2026 Non-GAAP Adjusted Operating Margin expanded +80 bps YoY to 32.1% (+70 bps in Q3 2026 to 27.0%)."],
        ["Pillar 3: Rapid FCF Deleveraging & Buyback Return",
         "Asset-light CapEx (~1.6%–1.7% rev) drives $4.04B–$6.28B annual FCF (FY27E–FY31E), retiring $4.0B penalty-free USI Term Loans and lowering Net Debt/EBITDA from 3.7x (FY27E) to 2.6x (FY29E).",
         "Pause in FY27E ($0 buybacks) gives way to $1.5B–$3.5B annual buybacks in FY28E–FY31E ($7.7B authorization remaining as of Sept 30, 2026)."],
        ["Pillar 4: Leadership Alignment & Governance Watch",
         "Retaining USI CEO Mike Sicard as President of Aon & Global CEO of Middle Market mitigates producer attrition, while naming a permanent CFO (succeeding Interim CFO Nadin Virani) is a key H1 2027 catalyst.",
         "3-year cliff-vested rollover Aon equity awards lock in senior USI producers; permanent CFO search remains active."]
    ]
    add_styled_table(doc, ["Investment Thesis Pillar", "Forward Fundamental Hypothesis [ASSUMPTION]", "Primary Filing Proof Points"], pillars,
                     col_widths=[1.75, 3.05, 2.40], right_align_from=99, font_size=7.9,
                     caption="Table 1 — Aon plc Investment Thesis Pillars & Evidence Tracker",
                     source="Aon FY2025 10-K, Q3 2026 10-Q, Form 8-K filings (Aug–Nov 2026), internal draft model.")

    add_section_heading(doc, "1.2 Comprehensive Risk Assessment (12 Distinct Risks Across 4 Categories)", level=2)
    if "9. Comprehensive Risk Assessment" in res_secs:
        render_md_lines(doc, res_secs["9. Comprehensive Risk Assessment"])

    # =========================================================================
    # SECTION 2: COMPANY 101 & INDUSTRY DEEP DIVE (VERBATIM TASK 1 + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview, Strategy, Management & Industry Deep Dive (Company 101)", level=1)

    company_101_map = [
        ("1. Company Overview", "2.1 Company Overview & Business Architecture",
         [("chart_03_revenue_by_product_stacked_area.png", 2, "Revenue by Solution Line (FY2021A–FY2031E, Stacked Area)", "Aon FY2023/FY2025 10-K Note 3, Q3 2026 10-Q, internal draft model [ASSUMPTION FY26E–31E].")]),
        ("2. Company History & Strategic Evolution", "2.2 Company History & Strategic Evolution", []),
        ("3. Management Team & Corporate Governance", "2.3 Management Team & Corporate Governance", []),
        ("4. Products, Capabilities & Business Model", "2.4 Products, Capabilities & Monetization Model",
         [("chart_05_organic_revenue_growth_by_line.png", 3, "Disclosed Organic Revenue Growth by Solution Line (FY2022–Q3 2026)", "Aon FY2023/FY2025 Form 10-K MD&A & Q3 2026 Form 10-Q.")]),
        ("5. Customers & Go-to-Market Architecture", "2.5 Customers, Retention & Geographic Footprint",
         [("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geographic Region (FY2021A–FY2031E, Stacked Bar)", "Aon FY2023/FY2025 10-K Note 3, Q3 2026 10-Q, internal draft model [ASSUMPTION FY26E–31E].")]),
        ("6. Industry Overview & Structural Dynamics", "2.6 Industry Overview & Structural Cycle Dynamics", []),
        ("7. Competitive Landscape & Moat Assessment", "2.7 Competitive Landscape & Economic Moat Assessment",
         [("chart_02_peer_relative_performance.png", 5, "2-Year Relative Share Price Performance vs. Global Broker Peers", "Yahoo Finance daily adjusted closes through 2026-11-27.")]),
        ("8. Market Opportunity (TAM / SAM / SOM)", "2.8 Addressable Market Opportunity (TAM / SAM / SOM)", []),
    ]
    for src_key, heading_lbl, charts_after in company_101_map:
        add_section_heading(doc, heading_lbl, level=2)
        if src_key in res_secs:
            render_md_lines(doc, res_secs[src_key])
        for cf_name, f_num, f_title, f_src in charts_after:
            add_chart(doc, cf_name, f_num, f_title, f_src, width_in=5.95)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance (FY2021A–LTM Q3 2026A) & Post-USI Forecast Bridge", level=2)
    add_body(doc,
        "Aon has demonstrated exceptional multi-year compounding across revenue, margins, and free cash flow. Standalone revenue expanded from "
        "**$12,193M** in FY2021A to **$17,181M** in FY2025A (**+8.9% 4-year CAGR**; +6%–9% annual organic growth supplemented by the April 2024 "
        "NFP acquisition), reaching **$17,681M** on an LTM Q3 2026A basis despite divesting NFP Wealth in October 2025. Crucially, GAAP Operating Margin "
        "expanded from 17.1% in FY2021A (depressed by the $1.0B WTW termination fee) to **25.3%** in FY2025A and **26.3%** in LTM Q3 2026A, while "
        "**Non-GAAP Adjusted Operating Margin** climbed steadily from 30.1% (FY21A) to **32.4%** (FY25A) and **32.1%** in 9M 2026 (+80 bps YoY). "
        "Note that Stock-Based Compensation ($432M in FY25A; $368M LTM Q3 26A) is **strictly expensed** within Compensation & Benefits across both "
        "our GAAP EBIT/EBITDA and Non-GAAP Adjusted EBITDA metrics."
    )

    add_chart(doc, "chart_06_total_revenue_and_growth.png", 6,
              "Consolidated Revenue & Reported YoY Growth Trajectory (FY2021A–FY2031E)",
              "Aon FY2023/FY2025 10-K, internal draft model (Base Case) [ASSUMPTION FY26E–31E].")
    add_chart(doc, "chart_07_risk_vs_human_capital_margins.png", 7,
              "Segment Operating Margins: Risk Capital vs. Human Capital (GAAP & Non-GAAP)",
              "Aon FY2025 10-K Note 18 & Q3 2026 Earnings Release Non-GAAP Reconciliation.")

    # Extract Core Income Statement Table (FY23A..FY31E: cols 4,5,6,7,8,9,10,11,12,13 -> split cleanly to fit width: FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E, FY29E, FY31E)
    is_cols = [4, 5, 6, 7, 8, 9, 10, 11, 13]
    is_hdrs = ["Consolidated Income Statement ($M)", "23A", "24A", "25A", "LTM26", "26E", "27E", "28E", "29E", "31E"]
    is_row_specs = [
        (6,  "Total Consolidated Revenue", fmt_c),
        (8,  "Compensation & Benefits (incl. SBC)", fmt_c),
        (9,  "Information Technology", fmt_c),
        (10, "Premises", fmt_c),
        (11, "Depreciation of Fixed Assets", fmt_c),
        (12, "Amortization & Impairment of Intangibles", fmt_c),
        (13, "Other General Expense", fmt_c),
        (14, "AAU Restructuring & USI Integration", fmt_c),
        (15, "Total Operating Expenses", fmt_c),
        (16, "Operating Income (GAAP EBIT)", fmt_c),
        (17, "  GAAP Operating Margin (%)", fmt_p),
        (19, "Interest Expense", fmt_c),
        (21, "Income Before Income Taxes (EBT)", fmt_c),
        (22, "Income Tax Expense", fmt_c),
        (26, "Net Income Attributable to Aon", fmt_c),
        (31, "GAAP Diluted EPS ($/sh)", fmt_px),
        (36, "GAAP EBITDA (SBC Expensed)", fmt_c),
        (37, "  GAAP EBITDA Margin (%)", fmt_p),
        (39, "Non-GAAP Adjusted Operating Income", fmt_c),
        (40, "  Non-GAAP Adjusted Operating Margin (%)", fmt_p),
        (41, "Non-GAAP Adjusted EBITDA", fmt_c),
        (43, "Non-GAAP Adjusted Diluted EPS ($/sh)", fmt_px),
    ]
    is_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in is_cols] for r, lbl, fn in is_row_specs]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[2.25] + [0.55]*9, right_align_from=1,
        bold_row_indices={0, 8, 14, 15, 16, 18, 20}, total_row_indices={9, 21},
        font_size=7.0,
        caption="Table 2 — Consolidated Income Statement & Non-GAAP Reconciliation (FY2023A–FY2031E, Base Case)",
        source="Aon FY2023/FY2025 10-K, Q3 2026 10-Q, and AON_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION FY26E–31E]."
    )

    add_section_heading(doc, "3.2 Key Projection Assumptions (FY2026E–FY2031E, Base Case [ASSUMPTION])", level=2)
    add_body(doc,
        "Our five-year post-USI forecast models the exact mechanics of the November 16, 2026 USI closing across all three statements: "
        "**(1) Revenue Build:** FY2026E revenue of **$18,065.3M** (+5.1% YoY) anchors on 9M 2026 actuals ($13,381M) plus Q4 2026E incorporating "
        "1.5 months of USI (~$375M). FY2027E reaches **$21,691.7M** (+20.1% YoY, aligned with Street consensus $21,658M) as full-year USI (~$3.1B+) "
        "combines with ~5.5% standalone organic growth, before compounding at a **5.12% CAGR** through FY2031E (**$26,491.6M**). "
        "**(2) Operating Margin & Synergies:** Compensation & Benefits steps up temporarily to 53.1% of revenue in FY2027E (reflecting USI's higher "
        "producer-commission structure) before compressing 160 bps to **51.5%** by FY2031E as the **$395M** USI net Adjusted EBITDA synergies and "
        "$350M+ AAU savings fully scale via ABS. GAAP EBIT margin troughs at **22.4%** in FY2027E due to **$1,730M** of non-cash acquisition intangible "
        "amortization (NFP + USI step-up per Form 8-K Ex. 99.3 Note 5) and $260M of USI integration costs, then expands 670 bps to **29.1%** by FY2031E "
        "(GAAP EBITDA margin expands from **31.5%** to **35.1%**). "
        "**(3) Interest, Taxes & Cash Flow:** Beginning-balance interest expense climbs to **-$1,714M** in FY2027E on $32.0B gross debt before falling "
        "to -$1,313M by FY2031E as Aon retires $8.5B of debt. Effective tax rate settles at **21.5%** (reflecting OECD Pillar Two + higher U.S. USI mix), "
        "and we explicitly model the non-cash **Deferred Tax Liability unwind** (-17.5% of intangible amortization) in CFO so cash taxes match economic reality."
    )

    add_chart(doc, "chart_08_gaap_vs_nongaap_margin_bridge.png", 8,
              "Consolidated Profitability Margins: GAAP EBIT, Adjusted OI & GAAP EBITDA (FY2021A–FY2031E)",
              "Aon 10-K/10-Q filings, internal draft model (Base Case; SBC strictly expensed).")
    add_chart(doc, "chart_09_gaap_to_adjusted_eps_bridge.png", 9,
              "GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2021A–FY2031E)",
              "Aon 10-K/ERs, internal draft model [ASSUMPTION FY26E–31E].")
    add_chart(doc, "chart_10_opex_structure_evolution.png", 10,
              "Operating Expense Ratio Decomposition (% of Revenue, FY2021A–FY2031E)",
              "Aon 10-K filings, internal draft model (Base Case).")

    add_section_heading(doc, "3.3 Cash Flow Generation, Fiduciary Accounting & Post-USI Deleveraging", level=2)
    add_body(doc,
        "Aon's asset-light brokerage model requires minimal capital expenditures (**1.6%–1.7%** of revenue, primarily ABS software and IT), "
        "generating **$3,218M** in FY2025A Free Cash Flow and projected FCF scaling from **$3,588M** (FY26E) and **$4,036M** (FY27E) to **$6,284M** "
        "by FY2031E (23.7% FCF margin; **$26.3B cumulative 5-year FCF FY27E–FY31E**). Importantly, on our GAAP Balance Sheet, **Fiduciary Assets** "
        "($18,890M at Q3 2026; $19.8B–$23.8B post-USI) match **Fiduciary Liabilities** dollar-for-dollar and are strictly excluded from Corporate "
        "Unrestricted Cash. Prioritizing debt reduction in FY2027E ($2.5B repayments, $0 share repurchases) followed by $2.2B (FY28E) and $1.8B (FY29E) "
        "debt retirements eliminates the entire $4.0B USI Term Loan facility ahead of maturity, reducing **Corporate Net Debt / GAAP EBITDA from "
        "3.70x (FY27E) to 2.63x (FY29E) and 2.06x (FY31E)**—comfortably inside the Term Loan covenant step-down (4.75x -> 3.50x) and enabling "
        "aggressive buyback resumption ($1.5B FY28E -> $3.5B FY31E)."
    )

    add_chart(doc, "chart_11_fiduciary_float_and_income.png", 11,
              "Fiduciary Float Separation & Fiduciary Investment Income (FY2022A–FY2031E)",
              "Aon FY2023/FY2025 10-K, Q3 2026 10-Q Note 3, internal draft model.")
    add_chart(doc, "chart_12_fcf_and_conversion.png", 12,
              "Operating Cash Flow, Free Cash Flow & FCF Margin Trajectory (FY2021A–FY2031E)",
              "Aon 10-K/10-Q Statements of Cash Flows, internal draft model (Base Case).")
    add_chart(doc, "chart_13_capital_allocation_waterfall.png", 13,
              "Capital Deployment Priorities: Dividends, Buybacks & Deleveraging (FY2021A–FY2031E)",
              "Aon 10-K/10-Q filings, internal draft model (Base Case).")
    add_chart(doc, "chart_14_post_usi_deleveraging_path.png", 14,
              "Post-USI Balance Sheet Deleveraging Trajectory vs. Term Loan Covenant Step-Down",
              "Aon 10-K/10-Q, Form 8-K (Sept 22, 2026), internal draft model (Base Case).")

    # Cash Flow & Balance Sheet Highlight Table
    cf_cols = [4, 5, 6, 8, 9, 10, 11, 13]
    cf_hdrs = ["Cash Flow & Credit Summary ($M)", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "31E"]
    cf_rows = [
        ["Cash from Operating Activities (CFO)"] + [fmt_c(ws_cf.cell(14, c).value) for c in cf_cols],
        ["Capital Expenditures"] + [fmt_c(ws_cf.cell(15, c).value) for c in cf_cols],
        ["Free Cash Flow (CFO - |CapEx|)"] + [fmt_c(ws_cf.cell(21, c).value) for c in cf_cols],
        ["  FCF Margin (% of Revenue)"] + [fmt_p(ws_cf.cell(22, c).value) for c in cf_cols],
        ["Acquisitions of Businesses (incl. USI)"] + [fmt_c(ws_cf.cell(16, c).value) for c in cf_cols],
        ["Share Repurchases"] + [fmt_c(ws_cf.cell(25, c).value) for c in cf_cols],
        ["Cash Dividends Paid"] + [fmt_c(ws_cf.cell(26, c).value) for c in cf_cols],
        ["Unrestricted Corporate Cash & STI (BS)"] + [fmt_c(ws_bs.cell(43, c - 1).value) for c in cf_cols],
        ["Total Gross Debt (ST + LT) (BS)"] + [fmt_c(ws_bs.cell(44, c - 1).value) for c in cf_cols],
        ["Corporate Net Debt (Ex-Fiduciary) (BS)"] + [fmt_c(ws_bs.cell(45, c - 1).value) for c in cf_cols],
        ["Fiduciary Assets (= Fiduciary Liab.)"] + [fmt_c(ws_bs.cell(9, c - 1).value) for c in cf_cols],
        ["Corporate Net Debt / GAAP EBITDA (x)"] + [fmt_m(ws_bs.cell(47, c - 1).value) for c in cf_cols],
        ["Balance Sheet Check (A - L - E)"] + [fmt_c(ws_bs.cell(40, c - 1).value) for c in cf_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.40] + [0.60]*8, right_align_from=1,
        bold_row_indices={0, 8, 9, 11}, total_row_indices={2, 12},
        font_size=7.1,
        caption="Table 3 — Cash Flow, Capital Allocation & Corporate Leverage Summary (FY2023A–FY2031E, Base Case)",
        source="Aon FY2023/FY2025 10-K, Q3 2026 10-Q, and AON_Financial_Model_2026-11-30.xlsx (CF & BS tabs) [ASSUMPTION FY26E–31E]."
    )

    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body(doc,
        "Using our model's single workbook-wide `Case` switch (`Scenarios!C4`), we stress-test Aon's post-USI trajectory across three distinct "
        "macro and execution regimes (all strictly balancing `Assets = L + E` to `0.00` with positive corporate cash balances >$2.9B across all years): "
        "**Bear Case (25% probability, $244.65 DCF / $271 blended):** P&C pricing softens aggressively and USI producer attrition cuts FY27E–31E "
        "revenue CAGR to **3.0%**, limiting FY31E GAAP EBITDA margin to **31.6%** and keeping Net Debt / EBITDA above 3.3x through FY31E. "
        "**Base Case (55% probability, $362.00 blended / $387.48 DCF):** Mid-single-digit **5.1%** post-USI CAGR, full $395M synergy realization "
        "(**35.1%** FY31E GAAP EBITDA margin), and deleveraging to 2.1x by FY31E. "
        "**Bull Case (20% probability, $528.42 DCF / $449 blended):** Accelerated NFP + USI middle-market cross-sell and E&S/AI monetization drive "
        "**6.5%** CAGR and **37.3%** FY31E EBITDA margin, allowing rapid deleveraging to 1.4x and aggressive buyback acceleration."
    )
    add_chart(doc, "chart_15_scenario_revenue_and_ebitda.png", 15,
              "Bear / Base / Bull Scenario Trajectories: Consolidated Revenue & GAAP EBITDA (FY2026E–FY2031E)",
              "AON_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case 1=Bear, 2=Base, 3=Bull) [ASSUMPTION].")

    scen_tbl = [
        ["Bear Case (Case = 1)", "25%", "3.0%", "$23,728", "31.6%", "2.00% / 12.5x", "$244.65", "-29.8%"],
        ["Base Case (Case = 2)", "55%", "5.1%", "$26,492", "35.1%", "2.50% / 14.5x", "$362.00*", "+3.9%"],
        ["Bull Case (Case = 3)", "20%", "6.5%", "$28,579", "37.3%", "3.00% / 16.0x", "$528.42", "+51.7%"],
        ["Probability-Weighted Expected Value", "100%", "—", "—", "—", "—", "$365.95", "+5.0%"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "27E–31E CAGR", "FY31E Rev ($M)", "FY31E EBITDA %", "Term. g / Exit", "Implied Value", "vs. $348.43"],
        scen_tbl, col_widths=[1.70, 0.55, 0.85, 0.90, 0.85, 0.90, 0.80, 0.65], right_align_from=1,
        bold_row_indices={1}, total_row_indices={3}, font_size=7.4,
        caption="Table 4 — Bear / Base / Bull Scenario Output & Probability-Weighted Expected Value",
        source="AON_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs). *Base uses $362.00 blended PT ($387.48 Perpetuity DCF)."
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Multi-Methodology Valuation Analysis & Catalysts", level=1)

    add_section_heading(doc, "4.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Valuation (50% Weight)", level=2)
    add_body(doc,
        "Our primary intrinsic valuation employs a **5-year post-USI unlevered DCF (FY2027E–FY2031E)** with **End-of-Year (EOY) discounting "
        "(t = 1.0–5.0, Terminal Value at t = 5.0)** and a **gross-capitalization WACC of 7.78%** (`E = $74,285.3M` [69.87%] + `D = $32,041.0M` "
        "[30.13%]; `P = $0`). Cost of Equity (**9.19%**) combines the live 10-Year U.S. Treasury yield (**4.94%**, `^TNX` close on Nov 27, 2026), "
        "a post-USI re-levered equity beta of **0.85** (`[ASSUMPTION]` reflecting the jump in D/E from 21% to 43%), and a **5.00%** ERP. Pre-tax "
        "marginal cost of debt (**5.75%**, reflecting Aon's Sept 2026 10Y Senior Notes at 5.95% and SOFR+100bps Term Loans) taxed at **21.50%** "
        "yields an after-tax cost of debt of **4.51%**. Explicit UFCFs keep SBC strictly expensed and deduct the non-cash intangible step-up DTL unwind."
    )
    add_chart(doc, "chart_16_wacc_and_capital_structure.png", 16,
              "Post-USI Gross Capital Structure (E + D = $106.3B) & WACC Component Build (7.78%)",
              "Yahoo Finance ^TNX (2026-11-27), Q3 2026 10-Q, Form 8-K Ex. 99.3, internal draft model (WACC tab).")

    # Explicit UFCF + DCF Bridge Table
    dcf_cols = [3, 4, 5, 6, 7, 8]
    dcf_hdrs = ["DCF Explicit UFCF Schedule ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum"]
    dcf_rows = [
        ["Total Revenue"] + [fmt_c(ws_dcf.cell(19, c).value) for c in dcf_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_c(ws_dcf.cell(20, c).value) for c in dcf_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_c(ws_dcf.cell(22, c).value) for c in dcf_cols],
        ["Net Operating Profit After Tax (NOPAT)"] + [fmt_c(ws_dcf.cell(24, c).value) for c in dcf_cols],
        ["(+) Depreciation & Amortization"] + [fmt_c(ws_dcf.cell(25, c).value) for c in dcf_cols[:5]] + [fmt_c(sum(ws_dcf.cell(25, c).value for c in dcf_cols[:5]))],
        ["(-) Step-Up Intangible DTL Unwind"] + [fmt_c(ws_dcf.cell(26, c).value) for c in dcf_cols[:5]] + [fmt_c(sum(ws_dcf.cell(26, c).value for c in dcf_cols[:5]))],
        ["(-) Capital Expenditures"] + [fmt_c(ws_dcf.cell(27, c).value) for c in dcf_cols[:5]] + [fmt_c(sum(ws_dcf.cell(27, c).value for c in dcf_cols[:5]))],
        ["(-) Change in Net Working Capital"] + [fmt_c(ws_dcf.cell(28, c).value) for c in dcf_cols[:5]] + [fmt_c(sum(ws_dcf.cell(28, c).value for c in dcf_cols[:5]))],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_c(ws_dcf.cell(29, c).value) for c in dcf_cols],
        ["  UFCF Margin (% of Revenue)"] + [fmt_p(ws_dcf.cell(30, c).value) for c in dcf_cols],
        ["EOY Discount Factor (WACC 7.78%)"] + [f"{ws_dcf.cell(32, c).value:.4f}" for c in dcf_cols[:5]] + ["—"],
        ["Present Value of Explicit UFCF"] + [fmt_c(ws_dcf.cell(33, c).value) for c in dcf_cols],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.40] + [0.80]*6, right_align_from=1,
        bold_row_indices={0, 2, 3, 8}, total_row_indices={11}, font_size=7.4,
        caption="Table 5 — Base Case 5-Year Explicit Unlevered Free Cash Flow Build (FY2027E–FY2031E)",
        source="AON_Financial_Model_2026-11-30.xlsx (DCF tab) [ASSUMPTION]; SBC strictly expensed."
    )

    add_body(doc,
        "At our **7.78% WACC** and **2.50% terminal perpetuity growth rate** (`t = 5.0`), the PV of Explicit UFCFs (**$23,204M**) plus the "
        "PV of Terminal Value (**$89,035M**, or **79.3% of Implied EV**) produces an Implied Enterprise Value of **$112,239M** (implying a conservative "
        "**13.9x** exit EV/EBITDA). Deducting Pro Forma Gross Debt ($32,041M) and NCI ($116M) and adding Pro Forma Unrestricted Cash & STI ($2,530M, "
        "strictly excluding $20.0B Fiduciary Assets) yields Implied Equity Value of **$82,612M**, or **$387.48/sh (+11.2%)**. *Diagnostic Disclosure:* "
        "TV accounts for 79.3% of EV (above the generic 50%–70% mature-company benchmark); we intentionally retain fundamental WACC and g rather than "
        "tuning inputs, as durable ~95%-retention fee brokerages naturally derive most value from long-dated annuity cash flows—and our Exit Multiple "
        "cross-check (14.5x FY31E GAAP EBITDA at `t = 5.0`) corroborates this at **$404.67/sh** (implied `g = 2.70%`)."
    )
    add_chart(doc, "chart_17_dcf_valuation_waterfall.png", 17,
              "Base Case DCF Enterprise-to-Equity Valuation Bridge ($B)",
              "AON_Financial_Model_2026-11-30.xlsx (DCF tab; Post-USI Pro Forma Capital Structure).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 18,
              "DCF 2-Way Sensitivity Heatmap: Implied Share Price ($) — WACC × Terminal Growth (g)",
              "AON_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity matrix).")

    # Inline 5x5 Sensitivity Table (WACC x g)
    s1_hdrs = ["WACC \\ Terminal g"] + [fmt_p(ws_dcf.cell(55, c).value, 2) for c in range(2, 7)]
    s1_rows = [[fmt_p(ws_dcf.cell(r, 1).value, 2)] + [fmt_px(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(56, 61)]
    add_styled_table(
        doc, s1_hdrs, s1_rows, col_widths=[1.70] + [1.10]*5, right_align_from=1,
        bold_row_indices={2}, total_row_indices=set(), font_size=7.8,
        caption="Table 6 — Live 5×5 DCF Sensitivity Matrix: WACC × Terminal Growth Rate (Base Center: $387.48)",
        source="AON_Financial_Model_2026-11-30.xlsx (DCF tab Rows 55–60)."
    )

    add_section_heading(doc, "4.2 Global Insurance Broker Comparable Company Analysis (50% Weight)", level=2)
    add_body(doc,
        "We benchmark pro forma Aon against six pure-play public insurance brokers: **Marsh (`MRSH`, formerly `MMC`)**, **Arthur J. Gallagher (`AJG`)**, "
        "**Willis Towers Watson (`WTW`)**, **Brown & Brown (`BRO`)**, **Ryan Specialty (`RYAN`)**, and **The Baldwin Group (`BWIN`)**. "
        "As of November 27, 2026, the peer group trades at a **median 14.43x FY2027E EV / EBITDA** (25th–75th range: 13.56x–15.54x) and a "
        "**median 17.76x FY2027E Forward P/E** (25th–75th range: 15.89x–19.59x). Applying peer medians directly to Aon's pro forma FY2027E "
        "Adjusted EBITDA ($7,093.2M) and FY2027E Adjusted Diluted EPS ($18.79) yields **$341.18/sh** (EV/EBITDA) and **$333.62/sh** (Fwd P/E)—"
        "reflecting a slight valuation discount to our DCF because public multiples penalize Aon's peak Year-1 post-USI interest burden and leverage."
    )

    # Full Comparable Companies Table incl. Max/75th/Median/25th/Min + Aon Target Row
    comp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap", "EV ($M)", "LTM Rev", "FY27E Rev", "LTM EB%", "EV/LTM R", "EV/27E EB", "27E P/E"]
    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 19]:
        nm = str(ws_comp.cell(r, 1).value)
        if r in (13, 14, 15, 16, 17):
            comp_rows.append([
                f"Peer {nm}", "—", "—", "—", "—", "—",
                fmt_p(ws_comp.cell(r, 10).value),
                fmt_m(ws_comp.cell(r, 11).value),
                fmt_m(ws_comp.cell(r, 12).value),
                fmt_m(ws_comp.cell(r, 13).value),
            ])
        else:
            comp_rows.append([
                nm.replace(" (NYSE: ", " (").replace(" (NASDAQ: ", " ("),
                fmt_px(ws_comp.cell(r, 2).value),
                fmt_c(ws_comp.cell(r, 3).value),
                fmt_c(ws_comp.cell(r, 5).value),
                fmt_c(ws_comp.cell(r, 6).value),
                fmt_c(ws_comp.cell(r, 7).value),
                fmt_p(ws_comp.cell(r, 10).value),
                fmt_m(ws_comp.cell(r, 11).value),
                fmt_m(ws_comp.cell(r, 12).value),
                fmt_m(ws_comp.cell(r, 13).value),
            ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.85, 0.56, 0.62, 0.65, 0.60, 0.60, 0.56, 0.58, 0.60, 0.58],
        right_align_from=1, bold_row_indices={8}, total_row_indices={11}, font_size=6.8,
        caption="Table 7 — Global Insurance Broker Comparable Companies & Statistical Benchmarking (2026-11-27)",
        source="Yahoo Finance (2026-11-27), AON_Financial_Model_2026-11-30.xlsx (Comparable Companies tab; AON Pro Forma Post-USI)."
    )
    add_chart(doc, "chart_29_peer_multiples_comparison.png", 19,
              "Global Insurance Broker Relative Valuation Multiples (FY2027E EV/EBITDA & Forward P/E)",
              "Yahoo Finance (2026-11-27), AON_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")

    add_section_heading(doc, "4.3 Valuation Reconciliation, Football Field & Upcoming Catalysts", level=2)
    vs_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return"]
    vs_rows = []
    for r in [19, 20, 21, 22, 23, 24, 25]:
        vs_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_px(ws_val.cell(r, 2).value),
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            "HOLD" if r == 25 else fmt_p(ws_val.cell(r, 5).value, 0),
            "HOLD" if r == 25 else fmt_px(ws_val.cell(r, 6).value),
            fmt_p(ws_val.cell(r, 7).value),
        ])
    add_styled_table(
        doc, vs_hdrs, vs_rows,
        col_widths=[2.45, 0.78, 0.78, 0.78, 0.65, 0.90, 0.86], right_align_from=1,
        bold_row_indices={0, 1, 2, 5}, total_row_indices={6}, font_size=7.6,
        caption="Table 8 — Multi-Methodology Valuation Summary & 12-Month Price Target Reconciliation",
        source="AON_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). *Cross-checks assigned 0% weight."
    )
    add_chart(doc, "chart_32_valuation_football_field.png", 20,
              "Aon plc (NYSE: AON) — Valuation Football Field ($ / Share)",
              "AON_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Yahoo Finance market close 2026-11-27.")

    add_body(doc,
        "**Key 12–18 Month Catalysts:** (1) **Q4 2026 Earnings & Initial FY2027 Combined Post-USI Guidance (Jan/Feb 2027)** detailing USI revenue, "
        "$395M synergy phasing, and deleveraging timeline; (2) **Permanent CFO Appointment (H1 2027)** resolving executive transition overhang; "
        "(3) **2027 Reinsurance Renewal Cycles (Jan 1, Apr 1, Jun 1)** validating 5%–6% organic growth resilience; and (4) **Voluntary Term Loan "
        "Prepayments (H2 2027–FY2028)** driving S&P/Fitch rating stabilization and unlocking FY2028E share repurchase resumption."
    )

    # =========================================================================
    # APPENDICES: EXTENDED MODEL TABLES, DATA SOURCES & MANDATORY DISCLOSURES
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Tables (Solution Lines & Balance Sheet)", level=1)

    # Extended Revenue by Solution Line & Geography Table
    rm_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 13]
    rm_hdrs = ["Revenue Disaggregation ($M)", "21A", "22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "31E"]
    rm_specs = [
        (6,  "Commercial Risk Solutions"),
        (7,  "Reinsurance Solutions"),
        (8,  "Total Risk Capital"),
        (9,  "Health Solutions"),
        (10, "Wealth Solutions"),
        (11, "Total Human Capital"),
        (12, "Intersegment Eliminations"),
        (13, "Total Consolidated Revenue"),
        (26, "United States"),
        (30, "EMEA (Ex-U.K. & Ireland)"),
        (28, "United Kingdom"),
        (31, "Asia Pacific"),
        (27, "Americas (Ex-U.S.)"),
        (29, "Ireland"),
    ]
    rm_rows = [[lbl] + [fmt_c(ws_rev.cell(r, c).value) for c in rm_cols] for r, lbl in rm_specs]
    add_styled_table(
        doc, rm_hdrs, rm_rows,
        col_widths=[2.00] + [0.52]*10, right_align_from=1,
        bold_row_indices={2, 5}, total_row_indices={7}, font_size=6.8,
        caption="Table A-1 — Extended Revenue Model by Solution Line & Geography (FY2021A–FY2031E, Base Case)",
        source="Aon FY2023/FY2025 10-K Note 3, Q3 2026 10-Q Note 3, AON_Financial_Model_2026-11-30.xlsx (Revenue Model tab)."
    )

    # Extended Balance Sheet Table
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 12]
    bs_hdrs = ["Consolidated Balance Sheet ($M)", "22A", "23A", "24A", "25A", "Q3 26", "26E", "27E", "28E", "29E", "31E"]
    bs_specs = [
        (6,  "Cash & Cash Equivalents (Unrestricted)"),
        (7,  "Short-Term Investments (Unrestricted)"),
        (8,  "Receivables, Net"),
        (9,  "Fiduciary Assets"),
        (11, "Total Current Assets"),
        (12, "Goodwill"),
        (13, "Intangible Assets, Net"),
        (14, "Fixed Assets, Net"),
        (19, "Total Assets"),
        (21, "Short-Term Debt & Current Portion"),
        (22, "Fiduciary Liabilities"),
        (24, "Total Current Liabilities"),
        (25, "Long-Term Debt"),
        (27, "Deferred Tax Liabilities"),
        (30, "Total Liabilities"),
        (31, "Redeemable Noncontrolling Interests"),
        (36, "Total Aon Shareholders' Equity"),
        (38, "Total Equity"),
        (39, "Total Liabilities, RNCI & Equity"),
        (40, "Balance Sheet Check (= 0.00)"),
    ]
    bs_rows = [[lbl] + [fmt_c(ws_bs.cell(r, c).value) for c in bs_cols] for r, lbl in bs_specs]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.00] + [0.52]*10, right_align_from=1,
        bold_row_indices={4, 11, 14, 16, 17}, total_row_indices={8, 18, 19}, font_size=6.7,
        caption="Table A-2 — Extended Consolidated Balance Sheet (FY2022A–FY2031E, Base Case)",
        source="Aon FY2023/FY2025 10-K, Q3 2026 10-Q, Form 8-K Ex. 99.3, AON_Financial_Model_2026-11-30.xlsx (Balance Sheet tab)."
    )

    add_section_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    sources_list = [
        ("Aon plc FY2025 Form 10-K (filed Feb 13, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000162828026008116/aon-20251231.htm"),
        ("Aon plc FY2023 Form 10-K (filed Feb 16, 2024)", "https://www.sec.gov/Archives/edgar/data/315293/000162828024005392/aon-20231231.htm"),
        ("Aon plc Q3 2026 Form 10-Q (filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000162828026067879/aon-20260930.htm"),
        ("Aon plc Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000162828026067714/ex991prq32026.htm"),
        ("Aon plc Q4 / FY2025 Earnings Release (Form 8-K Ex. 99.1, filed Jan 30, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000162828026004273/ex991prq42025.htm"),
        ("Aon plc 2026 Definitive Proxy Statement (Form DEF 14A, filed Apr 28, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526187428/aon-20260428.htm"),
        ("Aon plc Form 8-K — Completion of $17.0B USI Acquisition & Mike Sicard Appointment (Ex. 99.1, filed Nov 16, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526463733/d181018dex991.htm"),
        ("Aon plc Form 8-K — $4.0B Term Loan & $3.0B Revolving Credit Facilities (filed Sept 22, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526397203/d38875d8k.htm"),
        ("Aon plc Form 8-K — $13.5B Senior Notes Offering 2029–2056 (filed Sept 17, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526394533/d105587d8k.htm"),
        ("Aon plc Form 8-K — USI Audited Financials & Unaudited Pro Forma Combined Statements (Ex. 99.3, filed Sept 11, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526388699/d67980dex993.htm"),
        ("Aon plc Form 8-K — USI Merger Agreement ($17.0B Cash, filed Aug 31, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526375328/d108801d8k.htm"),
        ("Aon plc Form 8-K — CFO Transition: Edmund Reese to Interim CFO Nadin Virani (filed Aug 17, 2026)", "https://www.sec.gov/Archives/edgar/data/315293/000119312526354083/d376816d8k.htm"),
        ("SEC EDGAR Company Portal — Aon plc (CIK 0000315293)", "https://www.sec.gov/edgar/browse/?CIK=0000315293"),
        ("Yahoo Finance Market Data & Consensus Estimates (AON, MRSH, AJG, WTW, BRO, RYAN, BWIN, ^TNX, ^GSPC; as of 2026-11-27)", "https://finance.yahoo.com/quote/AON"),
    ]
    for lbl, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, lbl, url)

    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions.",
        "**Not Investment Advice:** This research draft does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security. Any investment decision requires independent verification and consultation with qualified financial, legal, and tax advisors.",
        "**Data Integrity, Assumptions & GAAP / Non-GAAP Separation:** All historical financial figures are sourced from primary SEC EDGAR filings cited in Appendix B and verified deterministically against SEC XBRL companyfacts. Forward financial projections, synergy schedules, and valuation inputs represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating Scale:** BUY (>= +15.0% expected 12-month return), HOLD (-10.0% to +15.0%), SELL (<= -10.0%).",
    ]
    for d in disc_items:
        add_bullet(doc, d, symbol="▪", font_size=8.4, space_after=3.5)

    # Mandatory Analyst Review Sign-Off Box
    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status", "DRAFT — INTERNAL REVIEW ONLY"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Review Date", "[DATE]"],
    ]
    add_styled_table(doc, ["Review Stage", "Assigned Reviewer", "Governance Field", "Status / Date"], sign_rows,
                     col_widths=[1.7, 2.1, 1.4, 2.0], right_align_from=99, font_size=8.0)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
