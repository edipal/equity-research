#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage DOCX report for
International Flavors & Fragrances Inc. (NYSE: IFF) from Tasks 1-4 deliverables.
All financial & valuation tables are extracted directly from the audited Excel model
(data_only=True) and all 24 300-DPI charts are embedded inline (<= 6.0" width).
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

ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = ROOT / "research/companies/IFF/models/IFF_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "research/companies/IFF/reports/IFF_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "research/companies/IFF/reports/IFF_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ROOT / "research/companies/IFF/reports/charts"
OUT_DOCX = ROOT / "research/companies/IFF/reports/IFF_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
GREY_HEX = "F2F2F2"
BORDER_HEX = "BFBFBF"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX) -> None:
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


def clean_inline_md(text: str) -> list[tuple[str, bool, bool]]:
    """Parse **bold** and *italic* and strip backticks cleanly into (text, bold, italic) runs."""
    # Remove markdown links [label](url) -> label (except handled separately in appendix)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    runs = []
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            runs.append((tok[2:-2], True, False))
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            runs.append((tok[1:-1], False, True))
        else:
            runs.append((tok.replace("**", "").replace("*", ""), False, False))
    return runs


def add_rich_paragraph(doc, text: str, size: float = 9.5, space_after: float = 4.5,
                       space_before: float = 0.0, left_indent: float = 0.0,
                       bullet_prefix: str = "", bold_all: bool = False,
                       color: RGBColor = DARK_RGB) -> docx.text.paragraph.Paragraph:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)
    if bullet_prefix:
        rb = p.add_run(bullet_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.bold = True
        rb.font.color.rgb = NAVY_RGB
    for chunk, is_b, is_i in clean_inline_md(text):
        r = p.add_run(chunk)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.bold = bold_all or is_b
        r.italic = is_i
        r.font.color.rgb = color
    return p


def add_section_heading(doc, text: str, level: int = 1) -> None:
    p = doc.add_heading(text, level=level)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(13.5)
            r.bold = True
            r.font.color.rgb = NAVY_RGB
        # Add bottom navy border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3.5)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11.0)
            r.bold = True
            r.font.color.rgb = NAVY_RGB
    else:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2.5)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(10.0)
            r.bold = True
            r.font.color.rgb = DARK_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     sub_rows: set[int] | None = None,
                     font_size: float = 8.0,
                     source_note: str = "",
                     pad_y: int = 32) -> None:
    highlight_rows = highlight_rows or set()
    sub_rows = sub_rows or set()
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
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=max(pad_y, 24), bottom=max(pad_y, 24), left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        rPr = row._tr.get_or_add_trPr()
        rPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_sub = i in sub_rows
        bg = TOTAL_HEX if is_hl else (SUBHDR_HEX if is_sub else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF"))
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_y, bottom=pad_y, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hl or is_sub or (j == 0 and str(val).startswith("Total"))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source_note.replace('`', '')}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.5)
        sr.italic = True
        sr.font.color.rgb = MUTED_RGB


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.8) -> None:
    img_path = CHARTS_DIR / fname
    assert img_path.exists(), f"Missing chart PNG: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption.replace("`", ""))
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source.replace('`', '')}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = MUTED_RGB


def fmt_usd(v, dec=0) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    v = float(v)
    if abs(v) < 0.005:
        return "$0" if dec == 0 else f"${0:.{dec}f}"
    if v < 0:
        return f"(${abs(v):,.{dec}f})"
    return f"${v:,.{dec}f}"


def fmt_num(v, dec=0) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    v = float(v)
    if v < 0:
        return f"({abs(v):,.{dec}f})"
    return f"{v:,.{dec}f}"


def fmt_pct(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_mult(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v):.{dec}f}x"


def parse_research_sections(md_text: str) -> dict[int, list[str]]:
    """Split IFF_Research_Document_2026-11-30.md into numbered sections 1..10."""
    sections: dict[int, list[str]] = {}
    cur = 0
    for line in md_text.splitlines():
        m = re.match(r"^##\s+(\d+)\.\s+(.*)$", line.strip())
        if m:
            cur = int(m.group(1))
            sections[cur] = [line]
        elif cur > 0:
            sections[cur].append(line)
    return sections


def render_md_lines(doc, lines: list[str], skip_top_h2: bool = True) -> None:
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if skip_top_h2 and i == 0 and ln.startswith("## "):
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("## "):
            add_section_heading(doc, ln[3:].strip(), level=1)
            i += 1
            continue
        # Pipe table detection
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                rc = [c.strip().replace("**", "").replace("`", "") for c in lines[i].strip("|").split("|")]
                if len(rc) == len(hdrs):
                    trows.append(rc)
                i += 1
            if trows:
                add_styled_table(doc, hdrs, trows, font_size=7.6)
            continue
        # Bullet or numbered item
        if ln.startswith("* ") or ln.startswith("- "):
            add_rich_paragraph(doc, ln[2:].strip(), size=9.3, space_after=3.5, left_indent=0.18, bullet_prefix="• ")
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", ln)
        if m_num:
            add_rich_paragraph(doc, m_num.group(2).strip(), size=9.3, space_after=3.5, left_indent=0.18, bullet_prefix=f"{m_num.group(1)} ")
            i += 1
            continue
        # Regular paragraph
        add_rich_paragraph(doc, ln, size=9.5, space_after=4.5)
        i += 1


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_prec = wb["Precedent Transactions"]
    ws_val = wb["Valuation Summary"]

    spot = float(ws_val["B7"].value)         # 85.22
    pt_round = float(ws_val["B8"].value)     # 88.00
    pt_raw = float(ws_val["C19"].value)      # 88.05
    ret_pct = float(ws_val["B9"].value)      # 0.0326
    rating = str(ws_val["B6"].value)         # Hold
    mkt_cap = float(ws_val["D6"].value)      # 21406.2
    pf_ev = float(ws_val["D7"].value)        # 23588.2
    wacc = float(ws_wacc["C30"].value)       # 0.0824
    term_g = float(ws_dcf["C20"].value)      # 0.0250
    dcf_px = float(ws_dcf["C56"].value)      # 82.06

    doc = Document()
    # Page setup: Letter, 0.75" left/right, 0.65" top/bottom -> 7.0" usable width (charts capped <= 5.8"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | International Flavors & Fragrances Inc. (NYSE: IFF) | DRAFT — INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.italic = True
        hr.font.color.rgb = MUTED_RGB

        # Running Footer with Draft Notice + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

    # Default Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner Table
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = banner_tbl.rows[0].cells[0]
    set_cell_shading(c0, "FCE4D6")
    set_cell_margins(c0, top=20, bottom=20, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.2)
    r0.bold = True
    r0.font.color.rgb = RED_RGB

    c1 = banner_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=48, bottom=48, left=90, right=90)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(1.5)
    r1a = p1.add_run("INITIATING COVERAGE   |   ")
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(13.5)
    r1a.bold = True
    r1a.font.color.rgb = WHITE_RGB
    r1b = p1.add_run("International Flavors & Fragrances Inc. (NYSE: IFF)")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(12.5)
    r1b.bold = True
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    p1s = c1.add_paragraph()
    p1s.paragraph_format.space_before = Pt(0)
    p1s.paragraph_format.space_after = Pt(0)
    r1s = p1s.add_run("Specialty Chemicals — Flavors, Fragrances & Biosciences  |  Report Date: 2026-11-30  |  Market Anchor: 2026-11-27  |  SEC CIK: 0000051253")
    r1s.font.name = "Calibri"
    r1s.font.size = Pt(8.0)
    r1s.font.color.rgb = WHITE_RGB
    for row in banner_tbl.rows:
        row.cells[0].width = Inches(7.0)

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.55)
    right_c.width = Inches(4.45)
    set_cell_shading(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=36, bottom=36, left=65, right=65)
    set_cell_margins(right_c, top=18, bottom=18, left=40, right=15)

    # Populate Rating Box
    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lr = lp.add_run(f"RATING:  {rating.upper()}")
    lr.font.name = "Calibri"
    lr.font.size = Pt(12.5)
    lr.bold = True
    lr.font.color.rgb = NAVY_RGB

    kv_lines = [
        ("Price (2026-11-27):", f"${spot:.2f}"),
        ("12M Price Target:", f"${pt_round:.2f} (+{ret_pct*100:.1f}%)"),
        ("Bear / Bull Targets:", "$70.40 / $107.69"),
        ("52-Week Range:", "$62.06 – $95.27"),
        ("Market Cap (TSM):", f"${mkt_cap/1000:.2f}B"),
        ("Pro Forma Cont. EV:", f"${pf_ev/1000:.2f}B"),
        ("Dividend Yield:", "1.9% ($1.60/sh)"),
        ("EV / FY27E EBITDA:", f"{float(ws_val['F9'].value):.1f}x"),
        ("WACC / Terminal g:", f"{wacc*100:.2f}% / {term_g*100:.2f}%"),
    ]
    for k, v in kv_lines:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.9)
        rk.font.color.rgb = MUTED_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.bold = True
        rv.font.color.rgb = DARK_RGB

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(3.5)
    ap.paragraph_format.space_after = Pt(0)
    ra1 = ap.add_run("Prepared for Review By:\n")
    ra1.font.name = "Calibri"
    ra1.font.size = Pt(7.2)
    ra1.font.color.rgb = MUTED_RGB
    ra2 = ap.add_run("[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | DRAFT ONLY")
    ra2.font.name = "Calibri"
    ra2.font.size = Pt(7.4)
    ra2.bold = True
    ra2.font.color.rgb = NAVY_RGB

    # Right cell: Figure 1 Stock Chart (sized 3.75" inside 4.45" cell -> zero right clip!)
    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_after = Pt(1.5)
    rr = rp.add_run("Figure 1 — IFF 24-Month Share Price vs. S&P 500 (Yahoo Finance)")
    rr.font.name = "Calibri"
    rr.font.size = Pt(8.0)
    rr.bold = True
    rr.font.color.rgb = NAVY_RGB
    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_after = Pt(0)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))

    # Section bar for Page 1 Headline
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hbar.rows[0].cells[0]
    hc.width = Inches(7.0)
    set_cell_shading(hc, SUBHDR_HEX)
    set_cell_margins(hc, top=26, bottom=26, left=75, right=75)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(0)
    hr1 = hp1.add_run("INITIATING COVERAGE — HOLD ($88.00 PT) | PORTFOLIO TRANSFORMATION ON TRACK, BUT RE-RATING LARGELY PRICED IN")
    hr1.font.name = "Calibri"
    hr1.font.size = Pt(8.8)
    hr1.bold = True
    hr1.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets (compact typography for single-page tearsheet fit)
    p1_bullets = [
        "**Initiating at Hold with an $88.00 12-Month Target (+3.3% Upside):** Following a +26.5% YTD rally to $85.22 (52W low $62.06), IFF offers balanced risk/reward (Buy >= +15%, Hold -10%..+15%, Sell <= -10%). Our $88.00 target ($88.05 raw; Bear $70.40 / Bull $107.69) blends 50% Perpetuity DCF ($82.06/sh at 8.24% WACC, 2.50% g, SBC expensed), 30% FY27E EV/EBITDA ($104.79/sh at 16.0x vs. 18.5x peer median), and 20% FY27E Adj. P/E ($77.92/sh at 20.5x vs. 24.2x peer median).",
        "**CVC Food Ingredients Exit Creates High-Margin 'New IFF':** The pending $4.3B (~10.0x EBITDA) sale of Food Ingredients to CVC Capital Partners (Q2 2027 close; ~$3.8B net cash + 10% stake ~$200M; Form 8-K, 2026-06-01) isolates three specialty franchises — Taste (35.5%), Scent (34.2%), and Health & Biosciences (30.3%). Pro forma gross margin jumps +580 bps to 43.0% (FY26E), expanding Adj. EBITDA margin from 21.0% to 25.6% by FY30E [ASSUMPTION].",
        "**Rapid Deleveraging Unlocks $3.0B Buyback Engine:** Mandatory prepayment of the $999M Wells Fargo DDTL and $539M CP upon Q2 2027 close cuts Net Debt / Adj. EBITDA from 3.87x (FY26E) to 1.71x (FY27E) and 1.01x (FY30E) [ASSUMPTION]. Following $584M 9M 26 buybacks ($500M ASR settled Nov 3), $3.0B of modeled FY27E–FY30E repurchases drives 17.9% Adj. EPS CAGR ($3.17 to $6.12) [ASSUMPTION].",
        "**Execution & European Antitrust Overhang Justify Valuation Discount:** Despite May 2026 U.S. DOJ closure without charges, active EC and UK CMA fragrance probes ($115M 9M 26 regulatory costs; Q3 2026 10-Q Note 18) and stranded-cost separation risk justify our 2.5x EV/EBITDA discount vs. European peers until closing and antitrust clearance occur.",
    ]
    for b in p1_bullets:
        bp = add_rich_paragraph(doc, b, size=7.8, space_after=2.0, space_before=1.2, left_indent=0.14, bullet_prefix="■ ")
        bp.paragraph_format.line_spacing = 1.05

    # Page 1 Bottom Financial Summary Table (compact 11 single-line rows fitting strictly on Page 1!)
    p1_headers = ["Summary Financials ($M, except per-share)", "FY2024A*", "FY2025A*", "FY2026E", "FY2027E", "FY2028E"]
    p1_cols = [5, 6, 8, 9, 10]
    p1_rows = [
        ["Net Sales (Revenue)", *[fmt_usd(ws_is.cell(6, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth (%)", *[fmt_pct(ws_is.cell(7, c).value) for c in p1_cols]],
        ["GAAP Gross Margin (%)", *[fmt_pct(ws_is.cell(10, c).value) for c in p1_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_usd(ws_is.cell(17, c).value) for c in p1_cols]],
        ["Adjusted Operating EBITDA (Non-GAAP)", *[fmt_usd(ws_is.cell(35, c).value) for c in p1_cols]],
        ["  Adjusted Operating EBITDA Margin (%)", *[fmt_pct(ws_is.cell(36, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_usd(ws_is.cell(38, c).value, 2) for c in p1_cols]],
        ["Adjusted Diluted EPS ex-Amort. ($/sh)", *[fmt_usd(ws_is.cell(39, c).value, 2) for c in p1_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_usd(ws_cf.cell(30, c).value) for c in p1_cols]],
        ["Net Debt / Adjusted EBITDA (x)", *[fmt_mult(ws_bs.cell(48, c).value, 2) for c in p1_cols]],
        ["Pro Forma EV / Adj. EBITDA | Adj. P/E (at $85.22)", f"— | {fmt_mult(spot/ws_is.cell(39,5).value)}", f"— | {fmt_mult(spot/ws_is.cell(39,6).value)}", f"{fmt_mult(pf_ev/ws_is.cell(35,8).value)} | {fmt_mult(spot/ws_is.cell(39,8).value)}", f"{fmt_mult(pf_ev/ws_is.cell(35,9).value)} | {fmt_mult(spot/ws_is.cell(39,9).value)}", f"{fmt_mult(pf_ev/ws_is.cell(35,10).value)} | {fmt_mult(spot/ws_is.cell(39,10).value)}"],
    ]
    add_styled_table(
        doc, p1_headers, p1_rows,
        col_widths=[2.65, 0.87, 0.87, 0.87, 0.87, 0.87],
        highlight_rows={4, 7},
        font_size=7.3,
        pad_y=18,
        source_note="*FY24A–FY25A consolidated Form 10-K basis; FY26E–FY28E Continuing Operations ('New IFF') [ASSUMPTION]. GAAP & Non-GAAP explicitly separated. Sources: FY25 10-K, Q3 26 10-Q, Audited Model."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')

    toc_guide = [
        ("Page 1", "Initiating Coverage Tearsheet — Hold ($88.00 PT), Key Thesis Bullets & Financial Snapshot"),
        ("Section 1", "Investment Thesis, Key Catalysts & Comprehensive Risk Assessment (10 Risks Across 4 Categories)"),
        ("Section 2", "Company 101 — Business Overview, Transformation History, Management, Products, Customers & GTM"),
        ("Section 3", "Industry Overview, Competitive Landscape & Global TAM / SAM / SOM Market Opportunity"),
        ("Section 4", "Financial Analysis, Projection Assumptions & Audited Bear / Base / Bull Scenario Analysis"),
        ("Section 5", "Multi-Methodology Valuation Analysis — WACC, DCF, 5×5 Sensitivity, Peer Comps, Precedents & Football Field"),
        ("Appendix A", "Extended Audited Financial Model Schedules (Consolidated Balance Sheet & Cash Flow Statement FY2021A–FY2030E)"),
        ("Appendix B", "Data Sources & Primary SEC EDGAR Filing References (Clickable Hyperlinks)"),
        ("Appendix C", "Disclosures, Methodology Guardrails & Important Disclaimers (Mandatory Analyst Sign-Off)"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope & Key Deliverables"], toc_guide,
                     col_widths=[1.3, 5.7], font_size=8.5,
                     source_note="Page numbers update automatically via LibreOffice / Word TOC field refresh.")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_rich_paragraph(
        doc,
        "We initiate coverage of **International Flavors & Fragrances Inc. (NYSE: IFF)** with a **Hold** rating and a **12-month Price Target of $88.00** (raw blended: $88.05; +3.3% price return vs. $85.22 close on November 27, 2026; +5.1% total return including the 1.9% dividend yield). IFF is executing one of the cleanest corporate turnarounds in specialty chemicals, unwinding nearly a decade of debt-fueled conglomerate bloat (Frutarom 2018; DuPont N&B 2021) to emerge in mid-2027 as a focused, high-margin specialty formulation leader across **Taste**, **Scent**, and **Health & Biosciences** ('New IFF'). Yet with shares up +26.5% YTD and trading above our unmanipulated intrinsic Perpetuity DCF value of **$82.06/share**, near-term upside depends on closing the CVC Food Ingredients carve-out cleanly, eliminating stranded overhead, and clearing European fragrance antitrust probes."
    )

    add_section_heading(doc, "Four Core Pillars of Our Investment Thesis", level=2)
    pillars = [
        "**1. Transformative Portfolio Simplification Elevates Structural Margin Profile:** By divesting Pharma Solutions ($2.85B, closed May 2025) and signing a definitive $4.3B (~10.0x EBITDA) agreement to sell Food Ingredients (~$3.1B sales, ~13.9% EBITDA margin) to CVC Capital Partners (Form 8-K, 2026-06-01), IFF removes its most capital-intensive, lower-margin commodity texturants business. Continuing operations ('New IFF') immediately step up from 36.2% (FY2025A consolidated) to **43.0% GAAP gross margin in FY2026E** (43.2% actual in 9M 2026) and expand Adjusted Operating EBITDA margin from **21.0% (FY2026E)** to **25.6% by FY2030E** [ASSUMPTION] — directly closing the historical quality gap with Givaudan (21.4% LTM EBITDA margin) and Symrise (15.0%).",
        "**2. Rapid Deleveraging & $3.0B Post-Close Buyback Engine Drive 17.9% EPS CAGR:** Expected net cash proceeds of ~$3.8B upon Q2 2027 CVC closing trigger mandatory repayment of the $999M Wells Fargo Delayed Draw Term Loan (5.52%) and retirement of $539M commercial paper plus $802M 2027 Notes, slashing Net Debt / Adjusted Operating EBITDA from **3.87x (FY2026E)** to **1.71x (FY2027E)** and **1.01x by FY2030E** [ASSUMPTION]. Freed from balance-sheet distress, IFF deploys $3.0B in modeled FY2027E–FY2030E share repurchases (following $584M in 9M 2026, including the $500M ASR settled Nov 3, 2026), shrinking diluted shares from 253.5M (FY2026E) to 226.1M (FY2030E) and compounding Adjusted Diluted EPS ex-Amortization from **$3.17 to $6.12** (17.9% CAGR) [ASSUMPTION].",
        "**3. Durable Formulation Switching Costs Across Non-Discretionary CPG End Markets:** IFF's three continuing divisions supply mission-critical flavors, prestige/consumer fragrances, enzymes, cultures, and probiotics that typically represent just 1%–5% of a customer's bill of materials [ASSUMPTION] while dictating product taste, scent, and efficacy. Supported by ~$636M–$732M/yr in sustained R&D (~8.2%–8.4% of continuing sales) and 60 global creative centers, New IFF holds an estimated **16.5% share of its ~$46B merchant SAM** and supports a steady **4.21% FY2026E–FY2030E revenue CAGR** [ASSUMPTION].",
        "**4. Valuation Discipline Keeps Us at Hold Ahead of 2027 Catalysts:** At $85.22, IFF trades at **14.8x FY2026E** and **13.2x FY2027E** Pro Forma Continuing Operations Adjusted EBITDA — an attractive 3.7x–5.3x discount to the 18.5x peer median. However, on unmanipulated intrinsic cash flow (8.24% gross-cap WACC anchored to 4.94% 10Y UST, 2.50% g, SBC expensed), our Perpetuity DCF implies **$82.06/share (-3.7%)**, while FY2027E P/E (22.4x) reflects transitional interest and stranded-cost friction prior to FY2028E earnings inflection ($4.78/sh). A pullback below $76 or clean EC/CMA antitrust + CVC closure would create a compelling Buy entry.",
    ]
    for pl in pillars:
        add_rich_paragraph(doc, pl, size=9.3, space_after=4.0, left_indent=0.14)

    add_section_heading(doc, "Disconfirming Evidence & Balanced Bear / Bull Perspectives", level=2)
    add_rich_paragraph(
        doc,
        "In accordance with institutional research integrity standards, we weigh material **disconfirming evidence** alongside our constructive operational view: (i) IFF incurred **$115M of regulatory costs in 9M 2026** ($34M in Q3 alone) tied to ongoing European Commission and UK CMA fragrance antitrust probes, keeping GAAP EBIT margin (9.8% in 9M 2026) well below Non-GAAP Adjusted EBITDA (21.4%); (ii) IFF recorded another **$263M in held-for-sale losses and $23M in goodwill impairment** on Botanicals in 9M 2026, extending a $6.1B multi-year impairment track record (FY2022–FY2025); and (iii) Health & Biosciences delivered only modest Q3 2026 growth, still lagging pure-play enzyme leader Novonesis (37.4% EBITDA margin). Our **Bear Case ($70.40, -17.4%)** models Food Ingredients separation delays, an adverse EC antitrust penalty, and 2.1% revenue CAGR; our **Bull Case ($107.69, +26.4%)** models clean EC leniency, accelerated H&B/Fine Fragrance wins (6.2% CAGR), and 28.3% FY2030E EBITDA margins."
    )

    # Pull Risk Assessment (Section 9) from Task 1 Research Document
    research_sections = parse_research_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    add_section_heading(doc, "Comprehensive Risk Assessment (10 Key Risks Across 4 Categories)", level=2)
    if 9 in research_sections:
        render_md_lines(doc, research_sections[9], skip_top_h2=True)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 WITH INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & BUSINESS PROFILE (COMPANY 101)", level=1)

    add_section_heading(doc, "2.1 Company Overview & Business Model", level=2)
    if 1 in research_sections:
        render_md_lines(doc, research_sections[1], skip_top_h2=True)
    add_chart(doc, "chart_05_global_footprint_by_region.png",
              "Figure 5 — IFF Global Manufacturing & R&D Facility Footprint (289 Sites, FY2025 10-K)",
              "IFF FY2025 Form 10-K Item 2 Properties (filed 2026-02-27; pre-Food Ingredients separation).", width_in=5.8)

    add_section_heading(doc, "2.2 Company History & Strategic Portfolio Transformation", level=2)
    if 2 in research_sections:
        render_md_lines(doc, research_sections[2], skip_top_h2=True)
    add_chart(doc, "chart_06_portfolio_transformation_timeline.png",
              "Figure 6 — Strategic Portfolio Simplification Timeline: From Conglomerate to 'New IFF' (2018–2027E)",
              "IFF Form 10-K/10-Q/8-K filings (2018–2026); Form 8-K CVC Agreement (2026-06-01).", width_in=5.9)

    add_section_heading(doc, "2.3 Management Team, Corporate Governance & Ownership", level=2)
    if 3 in research_sections:
        render_md_lines(doc, research_sections[3], skip_top_h2=True)
    add_chart(doc, "chart_27_ownership_structure.png",
              "Figure 19 — Beneficial Ownership Structure (>5% Institutional Holders & Insiders)",
              "IFF 2026 Definitive Proxy Statement (DEF 14A, filed 2026-03-18; based on 255.44M pre-ASR shares).", width_in=5.6)

    add_section_heading(doc, "2.4 Products, Continuing Segments & IP Moat", level=2)
    if 4 in research_sections:
        render_md_lines(doc, research_sections[4], skip_top_h2=True)
    add_chart(doc, "chart_08_segment_ebitda_margins.png",
              "Figure 7 — Core Continuing Segment Profitability & Adjusted EBITDA Margin Expansion (FY2023A–FY2030E)",
              "IFF FY2025 Form 10-K Note 7, Q3 2026 Earnings Release, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.9)

    add_section_heading(doc, "2.5 Customers & Go-to-Market Strategy", level=2)
    if 5 in research_sections:
        render_md_lines(doc, research_sections[5], skip_top_h2=True)

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM", level=1)

    add_section_heading(doc, "3.1 Industry Overview & Secular Growth Drivers", level=2)
    if 6 in research_sections:
        render_md_lines(doc, research_sections[6], skip_top_h2=True)

    add_section_heading(doc, "3.2 Competitive Landscape & Relative Positioning", level=2)
    if 7 in research_sections:
        render_md_lines(doc, research_sections[7], skip_top_h2=True)
    add_chart(doc, "chart_16_competitive_positioning_matrix.png",
              "Figure 14 — Competitive Profitability Matrix: Gross Margin vs. EBITDA Margin (Bubble Size = EV)",
              "Yahoo Finance peer financials (2026-11-27); Audited IFF Financial Model (Comparable Companies tab).", width_in=5.8)
    add_chart(doc, "chart_18_peer_relative_stock_performance.png",
              "Figure 15 — 2-Year Relative Share Price Performance: IFF vs. Global F&F Peers & S&P 500",
              "Yahoo Finance 2-year daily closing prices ending 2026-11-27 (local currency price return).", width_in=5.8)

    add_section_heading(doc, "3.3 Global Market Opportunity (TAM / SAM / SOM)", level=2)
    if 8 in research_sections:
        render_md_lines(doc, research_sections[8], skip_top_h2=True)
    add_chart(doc, "chart_15_tam_sam_som_breakdown.png",
              "Figure 13 — 'New IFF' Global Addressable Market Funnel: $65B TAM, $46B SAM & $7.57B SOM (16.5%)",
              "IFF Research Document Section 8 (synthesized from peer filings & industry benchmarks) [ASSUMPTION].", width_in=5.8)

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_section_heading(doc, "4.1 Historical Financial Performance & Continuing Operations Perimeter", level=2)
    add_rich_paragraph(
        doc,
        "Analyzing IFF's historical income statement requires explicitly separating **audited consolidated GAAP reporting (FY2021A–FY2025A)** from **recast Continuing Operations ('New IFF')** following the Q2 2026 classification of Food Ingredients and Soy Crush, Concentrates & Lecithin (SCL) as discontinued operations (Q3 2026 Form 10-Q, filed 2026-11-03). Consolidated revenue peaked at $12,440M in FY2022A before stepping down to $10,890M in FY2025A after the May 2025 Pharma Solutions divestiture. Between FY2022A and FY2025A, IFF absorbed **$6,090M of cumulative non-cash goodwill impairments** ($2,250M FY22, $2,623M FY23, $64M FY24, $1,153M FY25), masking underlying operational stabilization. On a continuing operations basis, 9M 2026 delivered **$5,802M** in sales, **43.2%** GAAP gross margin (+80 bps YoY), **$571M** in GAAP operating income (+11.7% YoY), **$1,244M** in Adjusted Operating EBITDA (**21.4%** margin), and **$2.58** in Adjusted Diluted EPS ex-Amortization (Q3 2026 Earnings Release)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Historical vs. Continuing Operations ('New IFF') Revenue Trajectory (FY2021A–FY2030E)",
              "IFF FY2021–FY2025 Form 10-Ks, Form 8-K Recast (2026-08-04), Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)

    # Consolidated & Continuing Operations Income Statement Table (FY23A–FY30E + 9M 26A)
    is_t_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    is_t_hdrs = ["Income Statement ($M, except EPS)", "FY23A*", "FY24A*", "FY25A*", "9M 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_t_rows = [
        ["Net Sales (Revenue)", *[fmt_num(ws_is.cell(6, c).value) for c in is_t_cols]],
        ["  YoY Growth (%)", *[fmt_pct(ws_is.cell(7, c).value) for c in is_t_cols]],
        ["Cost of Sales (COGS)", *[fmt_num(ws_is.cell(8, c).value) for c in is_t_cols]],
        ["Gross Profit", *[fmt_num(ws_is.cell(9, c).value) for c in is_t_cols]],
        ["  Gross Margin (%)", *[fmt_pct(ws_is.cell(10, c).value) for c in is_t_cols]],
        ["R&D Expenses", *[fmt_num(ws_is.cell(11, c).value) for c in is_t_cols]],
        ["SG&A Expenses (incl. SBC)", *[fmt_num(ws_is.cell(12, c).value) for c in is_t_cols]],
        ["PPA Intangible Amortization", *[fmt_num(ws_is.cell(13, c).value) for c in is_t_cols]],
        ["Goodwill Imp. & Restruct./Other", *[fmt_num(ws_is.cell(14, c).value + ws_is.cell(15, c).value) for c in is_t_cols]],
        ["Operating Income (GAAP EBIT)", *[fmt_num(ws_is.cell(17, c).value) for c in is_t_cols]],
        ["  GAAP EBIT Margin (%)", *[fmt_pct(ws_is.cell(18, c).value) for c in is_t_cols]],
        ["Interest Expense", *[fmt_num(ws_is.cell(19, c).value) for c in is_t_cols]],
        ["Other Non-Op Exp. / (Inc.), Net", *[fmt_num(ws_is.cell(20, c).value) for c in is_t_cols]],
        ["Provision (Benefit) for Taxes", *[fmt_num(ws_is.cell(22, c).value) for c in is_t_cols]],
        ["Net Income (Cont. / Reported)", *[fmt_num(ws_is.cell(24, c).value) for c in is_t_cols]],
        ["GAAP EBITDA (EBIT + D&A)", *[fmt_num(ws_is.cell(32, c).value) for c in is_t_cols]],
        ["Adjusted Operating EBITDA", *[fmt_num(ws_is.cell(35, c).value) for c in is_t_cols]],
        ["  Adjusted EBITDA Margin (%)", *[fmt_pct(ws_is.cell(36, c).value) for c in is_t_cols]],
        ["Diluted Shares (M)", *[fmt_num(ws_is.cell(37, c).value, 1) for c in is_t_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_usd(ws_is.cell(38, c).value, 2) for c in is_t_cols]],
        ["Adjusted EPS ex-Amort. ($/sh)", *[fmt_usd(ws_is.cell(39, c).value, 2) for c in is_t_cols]],
    ]
    add_styled_table(
        doc, is_t_hdrs, is_t_rows,
        col_widths=[2.05] + [0.55]*9,
        highlight_rows={0, 9, 16, 20}, sub_rows={3, 14},
        font_size=7.0,
        source_note="*FY23A–FY25A on audited consolidated Form 10-K basis; 9M 26A per Q3 2026 10-Q Continuing Operations; FY26E–FY30E Base Case [ASSUMPTION] from audited Excel model."
    )

    add_section_heading(doc, "4.2 Segment & Geographic Revenue Projections [ASSUMPTION]", level=2)
    add_rich_paragraph(
        doc,
        "Across FY2026E–FY2030E, we project New IFF continuing operations revenue to grow from **$7,574M to $8,932M (4.21% CAGR)** [ASSUMPTION], underpinned by balanced mid-single-digit expansion across **Taste** ($2,689M to $3,182M; 4.3% CAGR driven by sugar/sodium reduction modulators and regional CPG wins), **Scent** ($2,591M to $3,066M; 4.3% CAGR supported by prestige Fine Fragrance double-digit volume momentum and Consumer Fragrance encapsulation), and **Health & Biosciences** ($2,295M to $2,684M; 4.0% CAGR as probiotics stabilize and enzymatic polymers scale). Geographically, **Greater Asia** leads mix expansion (24.1% to 25.7% of continuing revenue by FY2030E), while **EMEA** (33.8% to 32.6%), **North America** (29.0% to 28.6%), and **Latin America** (13.1%) remain resilient anchors."
    )
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — 'New IFF' Core Continuing Operations Revenue by Segment (FY2023A–FY2030E)",
              "IFF FY2025 Form 10-K Note 7, Form 8-K Recast (2026-08-04), Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Revenue by Geographic Region (FY2023A–FY2030E)",
              "IFF FY2025 Form 10-K Note 7, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)

    # Revenue by Segment & Geography Summary Table
    rm_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    rm_hdrs = ["Segment & Geo Breakdown ($M)", "FY23A", "FY24A", "FY25A*", "FY25C", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rm_rows = [
        ["Taste", *[fmt_num(ws_rev.cell(6, c).value) for c in rm_cols]],
        ["Health & Biosciences", *[fmt_num(ws_rev.cell(8, c).value) for c in rm_cols]],
        ["Scent", *[fmt_num(ws_rev.cell(10, c).value) for c in rm_cols]],
        ["Core 3-Segment Continuing Sales", *[fmt_num(ws_rev.cell(12, c).value) for c in rm_cols]],
        ["Pharma & Food Ing. (Divested/Disc.)", *[fmt_num(ws_rev.cell(13, c).value + ws_rev.cell(14, c).value) for c in rm_cols]],
        ["Total Reported / Continuing Sales", *[fmt_num(ws_rev.cell(15, c).value) for c in rm_cols]],
        ["EMEA", *[fmt_num(ws_rev.cell(25, c).value) for c in rm_cols]],
        ["North America", *[fmt_num(ws_rev.cell(26, c).value) for c in rm_cols]],
        ["Greater Asia", *[fmt_num(ws_rev.cell(27, c).value) for c in rm_cols]],
        ["Latin America", *[fmt_num(ws_rev.cell(28, c).value) for c in rm_cols]],
    ]
    add_styled_table(
        doc, rm_hdrs, rm_rows,
        col_widths=[2.05] + [0.55]*9,
        highlight_rows={3, 5}, font_size=7.0,
        source_note="*FY25A = Consolidated 10-K ($10,890M); FY25C = Recast Continuing Ops ($7,630M incl. $369M Pharma stub); FY26E–FY30E = Base Case [ASSUMPTION]."
    )

    add_section_heading(doc, "4.3 Margin Expansion, OpEx Leverage & Cash Flow Inflection [ASSUMPTION]", level=2)
    add_rich_paragraph(
        doc,
        "**Gross Margin & OpEx Drivers:** We project Continuing Operations GAAP gross margin expanding +240 bps over five years from **43.0% (FY2026E) to 45.4% (FY2030E)** [ASSUMPTION], driven by productivity savings, plant utilization gains, and higher-margin bioscience/fine fragrance mix. Crucially, we preserve R&D investment at **8.2%–8.4% of sales** ($636M to $732M) to defend IFF's creative brief win rate, while extracting **430 bps of SG&A leverage** (19.7% in FY2026E down to 15.4% in FY2030E) as ~$175M of FY2026E regulatory/divestiture expenses wind down to ~$20M and Food Ingredients stranded corporate costs are eliminated. **Stock-Based Compensation (~1.1% of sales, $83M–$98M/yr) remains fully expensed inside GAAP EBIT and DCF UFCF.**"
    )
    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 8 — GAAP Gross Profit & Structural Gross Margin Step-Up (FY2021A–FY2030E)",
              "IFF FY2021–FY2025 Form 10-Ks, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)
    add_chart(doc, "chart_11_ebitda_and_ebit_margins.png",
              "Figure 9 — GAAP EBIT vs. GAAP EBITDA vs. Adjusted Operating EBITDA Margin Convergence",
              "IFF FY2021–FY2025 Form 10-Ks, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)
    add_chart(doc, "chart_23_rd_and_sga_intensity.png",
              "Figure 16 — OpEx Structure: Protecting ~8.2% R&D While Extracting 430 bps of SG&A Leverage",
              "IFF FY2021–FY2025 Form 10-Ks, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)

    add_rich_paragraph(
        doc,
        "**Free Cash Flow & Balance-Sheet Transformation:** Capital expenditures moderate from 5.0% of continuing sales ($379M in FY2026E) to 4.3% ($384M by FY2030E) [ASSUMPTION] following the exit of capital-heavy Food Ingredients plants, while disciplined working-capital management keeps DSO (~65 days), DIO (~112–118 days), and DPO (~84–86 days) stable. Consequently, **Levered Free Cash Flow surges from $582M (7.7% margin) in FY2026E to $926M (11.8%) in FY2027E and $1,377M (15.4%) by FY2030E** [ASSUMPTION]. Combined with ~$3.8B of Q2 2027 CVC net cash proceeds, Gross Debt declines from **$6,273M** (Q3 2026) to **$3,534M** (FY2028E–FY2030E), cutting Net Debt / Adjusted EBITDA from **3.87x (FY2026E) to 1.71x (FY2027E) and 1.01x (FY2030E)** while funding $3.0B in FY2027E–FY2030E share repurchases and a resumed +4% annual dividend growth path starting FY2028E."
    )
    add_chart(doc, "chart_12_free_cash_flow_bridge.png",
              "Figure 10 — Operating Cash Flow, CapEx & Levered Free Cash Flow Inflection (FY2021A–FY2030E)",
              "IFF FY2021–FY2025 Form 10-Ks, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)
    add_chart(doc, "chart_13_eps_trajectory.png",
              "Figure 11 — GAAP vs. Adjusted Diluted EPS Inflection & Share Count Contraction (FY2021A–FY2030E)",
              "IFF Form 10-Ks, Q3 2026 Earnings Release, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)
    add_chart(doc, "chart_25_deleveraging_and_net_debt.png",
              "Figure 17 — Multi-Year Balance Sheet Deleveraging: Net Debt / Adj. EBITDA (4.73x to 1.01x)",
              "IFF FY2021–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, Audited Financial Model [ASSUMPTION FY26E–FY30E].", width_in=5.8)
    add_chart(doc, "chart_26_debt_maturity_schedule.png",
              "Figure 18 — Debt Maturity Ladder & Effective Coupons as of September 30, 2026 ($6,273M Gross Debt)",
              "IFF Q3 2026 Form 10-Q Note 14 (filed 2026-11-03); excludes $1M bank overdrafts; $2.0B RCF undrawn.", width_in=5.8)

    add_section_heading(doc, "4.4 Audited Bear / Base / Bull Scenario Analysis", level=2)
    add_rich_paragraph(
        doc,
        "Our workbook drives all financial statements and DCF projections through a single `Case` selector (`Scenarios!B4`: `1=Bear, 2=Base, 3=Bull`), audited via LibreOffice recalculation across all three cases (`0.00` Balance Sheet check and `0.00` Cash tie-out in every case). Assigning **20% Bear / 60% Base / 20% Bull** probability weights yields a **Probability-Weighted Expected Value of $88.45/share (+3.8%)**, closely corroborating our **$88.00 Base Case 12-month Price Target**."
    )
    sc_hdrs = ["Scenario", "Prob.", "FY26E–30E Rev CAGR", "FY30E Adj. EBITDA Mgn", "Term. g", "DCF Value ($/sh)", "Blended PT ($/sh)", "Wtd. Contrib."]
    sc_rows = [
        ["Bear Case (Case=1)", "20.0%", fmt_pct(ws_val["C24"].value, 2), fmt_pct(ws_val["D24"].value, 2), "2.00%", fmt_usd(ws_val["E24"].value, 2), fmt_usd(ws_val["F24"].value, 2), fmt_usd(ws_val["G24"].value, 2)],
        ["Base Case (Case=2)", "60.0%", fmt_pct(ws_val["C25"].value, 2), fmt_pct(ws_val["D25"].value, 2), "2.50%", fmt_usd(ws_val["E25"].value, 2), fmt_usd(ws_val["F25"].value, 2), fmt_usd(ws_val["G25"].value, 2)],
        ["Bull Case (Case=3)", "20.0%", fmt_pct(ws_val["C26"].value, 2), fmt_pct(ws_val["D26"].value, 2), "3.00%", fmt_usd(ws_val["E26"].value, 2), fmt_usd(ws_val["F26"].value, 2), fmt_usd(ws_val["G26"].value, 2)],
        ["Probability-Weighted EV", "100.0%", "—", "—", "—", fmt_usd(ws_val["E27"].value, 2), fmt_usd(ws_val["F27"].value, 2), fmt_usd(ws_val["G27"].value, 2)],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[1.45, 0.55, 0.95, 1.05, 0.60, 0.80, 0.80, 0.80],
        highlight_rows={3}, sub_rows={1}, font_size=7.8,
        source_note="Audited IFF Financial Model (`Scenarios` & `Valuation Summary` tabs; LibreOffice verified Case=1, 2, 3) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_comparison.png",
              "Figure 12 — Bear / Base / Bull Operating Drivers & Implied Valuation Comparison",
              "Audited IFF Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].", width_in=5.8)

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "5.1 Gross-Capitalization WACC Build (8.24%)", level=2)
    add_rich_paragraph(
        doc,
        "We construct IFF's Weighted Average Cost of Capital strictly on a **3-tranche Gross Capitalization basis (`E + D + P`, excluding $31M NCI)** anchored to November 27, 2026 spot market rates: 10-Year U.S. Treasury yield of **4.94%** (`^TNX`), 5-year monthly equity beta of **0.876**, and an institutional 5.00% U.S. equity risk premium `[ASSUMPTION]` yield a **9.32% Cost of Equity**. Applying a **6.00% pre-tax marginal cost of debt** `[ASSUMPTION]` and **24.0% normalized tax rate** yields a **4.56% after-tax cost of debt**. Weighting Equity (`$21,406M`, 77.34%) and Gross Debt (`$6,273M`, 22.66%; Preferred = `$0M`, 0.0%) produces an unmanipulated **WACC of 8.24%**."
    )
    wacc_hdrs = ["WACC Component", "Symbol", "Value", "Source / Methodology"]
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury)", "Rf", fmt_pct(ws_wacc["C6"].value, 2), "Yahoo Finance ^TNX close (2026-11-27)"],
        ["Equity Beta (5Y Monthly vs. S&P 500)", "β", f"{float(ws_wacc['C7'].value):.3f}", "Yahoo Finance 5Y monthly beta (2026-11-27)"],
        ["Equity Risk Premium (US Market)", "ERP", fmt_pct(ws_wacc["C8"].value, 2), "Institutional US ERP [ASSUMPTION]"],
        ["Cost of Equity (CAPM: Rf + β × ERP)", "Ke", fmt_pct(ws_wacc["C9"].value, 2), "9.32% unmanipulated CAPM Cost of Equity"],
        ["Pre-Tax Marginal Cost of Debt", "Kd (pre)", fmt_pct(ws_wacc["C12"].value, 2), "Q3 2026 10-Q Note 14 / IG spread [ASSUMPTION]"],
        ["Marginal Corporate Tax Rate", "t", fmt_pct(ws_wacc["C13"].value, 1), "FY2025 10-K Note 10 normalized rate [ASSUMPTION]"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", "Kd (AT)", fmt_pct(ws_wacc["C14"].value, 2), "4.56% tax-adjusted cost of debt"],
        ["Equity / Gross Debt / Preferred Weights", "E/D/P", "77.3% / 22.7% / 0.0%", "Gross Cap V = $27,679M (E=$21,406M, D=$6,273M, P=$0M)"],
        ["Weighted Average Cost of Capital", "WACC", fmt_pct(ws_wacc["C30"].value, 2), "(77.34% × 9.32%) + (22.66% × 4.56%) = 8.24%"],
    ]
    add_styled_table(
        doc, wacc_hdrs, wacc_rows,
        col_widths=[2.45, 0.70, 1.35, 2.50],
        highlight_rows={8}, sub_rows={3, 6}, font_size=7.9,
        source_note="Yahoo Finance (2026-11-27), IFF Q3 2026 Form 10-Q, Audited Financial Model (`WACC` tab)."
    )

    add_section_heading(doc, "5.2 Discounted Cash Flow (DCF) Valuation (50% Weight — $82.06/sh)", level=2)
    add_rich_paragraph(
        doc,
        "Explicit FY2026E–FY2030E Continuing Operations UFCFs (with Stock-Based Compensation strictly retained as a real operating expense) are discounted using the **mid-year convention (`t - 0.5`)**, yielding **$4,753.6M** in PV of explicit cash flows. Applying a conservative **2.50% perpetuity growth rate (`g`)** `[ASSUMPTION]` — discounted consistently at mid-year `(1 + WACC)^4.5` — produces an undiscounted Terminal Value of **$25,761.1M** (implying a conservative **11.4x FY2030E GAAP EBITDA** exit multiple) and PV of Terminal Value of **$18,040.7M**. **Diagnostic Disclosure:** PV of Terminal Value equals **79.1% of Implied EV** (`$22,794.3M`), exceeding the `50%–70%` mature-company diagnostic benchmark due to our 5-year explicit horizon capturing near-term separation/legal friction (`FY26E UFCF $768M`) ahead of steady-state profitability (`FY30E UFCF $1,442M`); we retain unmanipulated WACC and `g` rather than tuning inputs to clear the diagnostic flag. Applying our complete equity bridge (`-$6,273M` gross debt, `-$31M` NCI, `+$272M` continuing cash, `+$3,850M` PV of CVC net cash proceeds and 10% retained equity stake; excluding ASC 842 operating leases since lease rent is expensed in UFCF) yields **$20,612.3M** Equity Value, or **$82.06/share** (`-3.7%` vs. `$85.22`) across **251.188M** TSM diluted shares. Cross-checking via an Exit Multiple TV (`15.5x` FY30E GAAP EBITDA strictly discounted at end-of-year `(1 + WACC)^5.0`) implies **$104.10/share** (`0%` weight)."
    )

    dcf_hdrs = ["DCF Explicit UFCF & Bridge ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y / Value"]
    dcf_rows = [
        ["Continuing Operations Revenue", *[fmt_num(ws_dcf.cell(26, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H26"].value, 1)],
        ["GAAP EBIT (SBC Expensed)", *[fmt_num(ws_dcf.cell(27, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H27"].value, 1)],
        ["Less: Cash Taxes (24.0% Rate)", *[fmt_num(ws_dcf.cell(29, c).value, 1) for c in range(3, 8)], fmt_num(sum(ws_dcf.cell(29, c).value for c in range(3, 8)), 1)],
        ["NOPAT", *[fmt_num(ws_dcf.cell(30, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H30"].value, 1)],
        ["Plus: Total D&A (PP&E + PPA)", *[fmt_num(ws_dcf.cell(31, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H31"].value, 1)],
        ["Less: Capital Expenditures", *[fmt_num(ws_dcf.cell(32, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H32"].value, 1)],
        ["Plus / (Less): Change in NWC", *[fmt_num(ws_dcf.cell(33, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H33"].value, 1)],
        ["Unlevered Free Cash Flow (UFCF)", *[fmt_num(ws_dcf.cell(34, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H34"].value, 1)],
        ["Mid-Year PV Factor (WACC 8.24%)", *[f"{ws_dcf.cell(38, c).value:.4f}" for c in range(3, 8)], "—"],
        ["Present Value of Explicit UFCF", *[fmt_num(ws_dcf.cell(39, c).value, 1) for c in range(3, 8)], fmt_num(ws_dcf["H39"].value, 1)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.35, 0.76, 0.76, 0.76, 0.76, 0.76, 0.85],
        highlight_rows={7, 9}, sub_rows={3}, font_size=7.6,
        source_note="Audited IFF Financial Model (`DCF` tab). Mid-year explicit discounting (`t - 0.5`); SBC strictly expensed in EBIT & UFCF [ASSUMPTION]."
    )

    add_chart(doc, "chart_29_dcf_ev_to_equity_waterfall.png",
              "Figure 21 — DCF Enterprise-to-Equity Valuation Bridge ($82.06/share on 251.188M TSM Shares)",
              "Audited IFF Financial Model (`DCF` tab), Q3 2026 Form 10-Q, Form 8-K CVC Agreement (2026-06-01).", width_in=5.8)

    # 5x5 Sensitivity Table + Heatmap Chart
    sens_hdrs = ["WACC \\ Terminal g", "1.50%", "2.00%", "2.50% (Base)", "3.00%", "3.50%"]
    sens_rows = []
    for r in range(72, 77):
        w_lbl = f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%"
        if r == 74:
            w_lbl += " (Base)"
        sens_rows.append([w_lbl] + [fmt_usd(ws_dcf.cell(r, c).value, 2) for c in range(3, 8)])
    add_styled_table(
        doc, sens_hdrs, sens_rows,
        col_widths=[1.75, 1.05, 1.05, 1.05, 1.05, 1.05],
        highlight_rows={2}, font_size=8.0,
        source_note="Audited IFF Financial Model (`DCF` tab, live 5×5 SUMPRODUCT grid — zero Excel What-If Data Tables; center cell = $82.06)."
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 20 — DCF Sensitivity 5×5 Heatmap (WACC vs. Terminal Growth Rate g)",
              "Audited IFF Financial Model (`DCF` tab; float-formatted implied share prices centered on 8.24% WACC & 2.50% g).", width_in=5.5)

    add_section_heading(doc, "5.3 Comparable Companies Analysis (50% Combined Weight)", level=2)
    add_rich_paragraph(
        doc,
        "We benchmark New IFF against **9 global public specialty ingredients, flavor & fragrance, and bioscience peers** normalized to USD as of November 27, 2026 (peer medians: **18.5x LTM EV/EBITDA**, **24.2x Forward P/E**, **39.2% gross margin**, **18.5% EBITDA margin**). Although New IFF's FY2026E pro forma margins (**43.0% gross / 21.0% Adjusted EBITDA**) already exceed peer medians, we apply a disciplined discount until CVC closes and EC/CMA antitrust inquiries clear: **16.0x FY2027E Adjusted EBITDA** (range 14.5x–17.5x; 2.5x discount to peer median, **30% weight**) implies **$104.79/sh** (`$94.15–$115.42`), while **20.5x FY2027E Adjusted EPS ex-Amortization** (range 18.0x–23.0x; 3.7x discount to peer median, **20% weight**) implies **$77.92/sh** (`$68.42–$87.42`)."
    )

    comp_hdrs = ["Company", "Ticker", "Mkt Cap", "EV ($M)", "Gross Mgn", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 15)) + [16, 17, 18, 19, 20, 22]:
        nm = str(ws_comp.cell(r, 1).value)
        tk = str(ws_comp.cell(r, 2).value)
        mc = fmt_num(ws_comp.cell(r, 3).value) if isinstance(ws_comp.cell(r, 3).value, (int, float)) else "—"
        ev_v = fmt_num(ws_comp.cell(r, 6).value) if isinstance(ws_comp.cell(r, 6).value, (int, float)) else "—"
        gm = fmt_pct(ws_comp.cell(r, 9).value)
        em = fmt_pct(ws_comp.cell(r, 10).value)
        er = fmt_mult(ws_comp.cell(r, 11).value)
        ee = fmt_mult(ws_comp.cell(r, 12).value)
        pe = fmt_mult(ws_comp.cell(r, 13).value)
        comp_rows.append([nm, tk, mc, ev_v, gm, em, er, ee, pe])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.85, 0.65, 0.68, 0.68, 0.65, 0.72, 0.58, 0.62, 0.57],
        highlight_rows={11, 14}, sub_rows={9, 10, 12, 13}, font_size=7.2,
        source_note="Yahoo Finance USD-normalized as of 2026-11-27 (EUR/USD=1.0972, CHF/USD=1.1983, DKK/USD=0.1468); IFF on Pro Forma FY26E Continuing Ops basis."
    )
    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 22 — Peer Valuation Regression: LTM EBITDA Margin vs. EV/EBITDA Multiple",
              "Yahoo Finance (2026-11-27); Audited IFF Financial Model (`Comparable Companies` tab).", width_in=5.7)
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 23 — Global Peer Trading Multiples Comparison: EV/EBITDA & Forward P/E",
              "Yahoo Finance (2026-11-27); Audited IFF Financial Model (`Comparable Companies` tab).", width_in=5.9)

    add_section_heading(doc, "5.4 Precedent M&A Transactions Cross-Check (0% Weight)", level=2)
    add_rich_paragraph(
        doc,
        "Across **6 disclosed specialty ingredients and F&F transactions (2019–2026)** — ranging from IFF's Food Ingredients sale (`10.0x`) and Pharma Solutions (`13.3x`) up to Firmenich/DSM (`22.0x`) and Chr. Hansen/Novozymes (`27.6x`) — the **median precedent multiple is 17.0x LTM EV/EBITDA** (25th–75th percentile: `13.9x–21.0x`). Applied to IFF's LTM Q3 2026 Continuing Operations Adjusted EBITDA (`$1,569M`), precedent deals imply a takeover cross-check of **$78.41 – $97.74 – $122.80 per share**. Per our control-premium weighting guardrail, we assign **0% weight** to Precedent M&A in our standalone 12-month Price Target and display it strictly as a strategic valuation cross-check."
    )
    prec_hdrs = ["Announced", "Target / Asset", "Acquirer", "EV ($M)", "LTM Rev", "LTM EBITDA", "EV/Rev", "EV/EBITDA"]
    prec_rows = []
    for r in list(range(6, 12)) + [14, 15, 16]:
        prec_rows.append([
            str(ws_prec.cell(r, 1).value), str(ws_prec.cell(r, 2).value), str(ws_prec.cell(r, 3).value),
            fmt_num(ws_prec.cell(r, 4).value) if isinstance(ws_prec.cell(r, 4).value, (int, float)) else "—",
            fmt_num(ws_prec.cell(r, 5).value) if isinstance(ws_prec.cell(r, 5).value, (int, float)) else "—",
            fmt_num(ws_prec.cell(r, 6).value) if isinstance(ws_prec.cell(r, 6).value, (int, float)) else "—",
            fmt_mult(ws_prec.cell(r, 7).value), fmt_mult(ws_prec.cell(r, 8).value),
        ])
    add_styled_table(
        doc, prec_hdrs, prec_rows,
        col_widths=[0.70, 2.00, 1.35, 0.65, 0.60, 0.65, 0.50, 0.55],
        highlight_rows={7}, sub_rows={6, 8}, font_size=7.2,
        source_note="Company SEC filings, merger proxies & press releases (2019–2026); `Precedent Transactions` tab (0% weight in Price Target)."
    )

    add_section_heading(doc, "5.5 Valuation Reconciliation, Football Field & 12M Price Target ($88.00)", level=2)
    val_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Wtd. Base", "Return", "Basis / Notes"]
    val_rows = []
    for r in range(14, 20):
        val_rows.append([
            str(ws_val.cell(r, 1).value), fmt_usd(ws_val.cell(r, 2).value, 2), fmt_usd(ws_val.cell(r, 3).value, 2),
            fmt_usd(ws_val.cell(r, 4).value, 2), fmt_pct(ws_val.cell(r, 5).value, 0), fmt_usd(ws_val.cell(r, 6).value, 2),
            fmt_pct(ws_val.cell(r, 7).value, 1), str(ws_val.cell(r, 8).value),
        ])
    add_styled_table(
        doc, val_hdrs, val_rows,
        col_widths=[1.85, 0.65, 0.65, 0.65, 0.52, 0.65, 0.55, 1.48],
        highlight_rows={5}, font_size=7.3,
        source_note="Audited IFF Financial Model (`Valuation Summary` tab). Rounded 12M Target = $88.00 (+3.3% vs. $85.22 spot) -> Standardized Rating: HOLD."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 24 — Valuation Football Field & 12-Month Target Price Summary (Spot: $85.22 | Target: $88.00)",
              "Audited IFF Financial Model (`Valuation Summary` tab); Yahoo Finance 52-week range ending 2026-11-27.", width_in=5.9)

    add_section_heading(doc, "5.6 Key 12–18 Month Catalysts & Rating Triggers", level=2)
    cats = [
        "**Q4 2026 Earnings & FY2027 Continuing Ops Guidance (February 2027):** First full-year standalone FY2027 'New IFF' outlook (~$7.86B sales / ~$1.78B Adjusted EBITDA Base Case) and stranded-cost elimination cadence.",
        "**CVC Food Ingredients Closing (Target Q2 2027; Outside Date May 28, 2027):** Receipt of ~$3.8B net cash proceeds funds mandatory DDTL repayment ($999M) and CP retirement ($539M), lowering Net Debt / Adjusted EBITDA to ~1.7x and unlocking $1.2B+ FY2027E buybacks.",
        "**European Commission / UK CMA Fragrance Antitrust Resolution (2027E):** Clean or low-penalty resolution following May 2026 U.S. DOJ closure would eliminate $100M+/yr in regulatory legal drag and narrow IFF's peer multiple gap.",
        "**Rating Triggers:** Upgrade to **Buy** on pullback below **$76.00** with fundamentals intact OR clean EC/CMA clearance + on-time CVC close; downgrade to **Sell** if CVC closing slips >6 months, antitrust fines exceed $500M, or Continuing Ops Adjusted EBITDA margins fall below 20.0%.",
    ]
    for ct in cats:
        add_rich_paragraph(doc, ct, size=9.2, space_after=3.5, left_indent=0.16, bullet_prefix="• ")

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED AUDITED FINANCIAL MODEL SCHEDULES", level=1)

    add_section_heading(doc, "A.1 Consolidated Balance Sheet Highlights (FY2023A–FY2030E & Q3 2026A)", level=2)
    bs_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = [
        ["Cash & Cash Equivalents", *[fmt_num(ws_bs.cell(6, c).value) for c in bs_cols]],
        ["Trade Receivables, Net", *[fmt_num(ws_bs.cell(7, c).value) for c in bs_cols]],
        ["Inventories", *[fmt_num(ws_bs.cell(8, c).value) for c in bs_cols]],
        ["Assets HFS / Discontinued Ops", *[fmt_num(ws_bs.cell(9, c).value) for c in bs_cols]],
        ["Total Current Assets", *[fmt_num(ws_bs.cell(11, c).value) for c in bs_cols]],
        ["PP&E, Net", *[fmt_num(ws_bs.cell(12, c).value) for c in bs_cols]],
        ["Goodwill & Other Intangibles", *[fmt_num(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in bs_cols]],
        ["TOTAL ASSETS", *[fmt_num(ws_bs.cell(18, c).value) for c in bs_cols]],
        ["Short-Term Debt & Curr. LT Debt", *[fmt_num(ws_bs.cell(22, c).value) for c in bs_cols]],
        ["Liabilities HFS / Disc. Ops", *[fmt_num(ws_bs.cell(25, c).value) for c in bs_cols]],
        ["Total Current Liabilities", *[fmt_num(ws_bs.cell(26, c).value) for c in bs_cols]],
        ["Long-Term Debt", *[fmt_num(ws_bs.cell(27, c).value) for c in bs_cols]],
        ["TOTAL LIABILITIES", *[fmt_num(ws_bs.cell(32, c).value) for c in bs_cols]],
        ["TOTAL EQUITY (INCL. NCI)", *[fmt_num(ws_bs.cell(40, c).value) for c in bs_cols]],
        ["Balance Sheet Check (Must = 0.00)", *[f"{ws_bs.cell(42, c).value:.2f}" for c in bs_cols]],
        ["Total Gross Debt", *[fmt_num(ws_bs.cell(45, c).value) for c in bs_cols]],
        ["Net Debt", *[fmt_num(ws_bs.cell(46, c).value) for c in bs_cols]],
        ["Net Debt / Adj. EBITDA (x)", *[fmt_mult(ws_bs.cell(48, c).value, 2) for c in bs_cols]],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.05] + [0.55]*9,
        highlight_rows={7, 13, 14, 17}, sub_rows={4, 10, 12}, font_size=7.0,
        source_note="IFF FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, Audited Financial Model (`Balance Sheet` tab; Check = 0.00 across all periods)."
    )

    add_section_heading(doc, "A.2 Consolidated Cash Flow Statement (FY2023A–FY2030E & 9M 2026A)", level=2)
    cf_hdrs = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "9M 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows = [
        ["Net Income (Cont. / Reported)", *[fmt_num(ws_cf.cell(6, c).value) for c in bs_cols]],
        ["Depreciation & Amortization", *[fmt_num(ws_cf.cell(7, c).value) for c in bs_cols]],
        ["Stock-Based Compensation", *[fmt_num(ws_cf.cell(8, c).value) for c in bs_cols]],
        ["Deferred Taxes & Non-Cash Adj.", *[fmt_num(ws_cf.cell(9, c).value + ws_cf.cell(10, c).value) for c in bs_cols]],
        ["Changes in Working Capital", *[fmt_num(ws_cf.cell(11, c).value) for c in bs_cols]],
        ["Cash Flow from Operations (CFO)", *[fmt_num(ws_cf.cell(12, c).value) for c in bs_cols]],
        ["Capital Expenditures", *[fmt_num(ws_cf.cell(15, c).value) for c in bs_cols]],
        ["Business Disposals & Other Inv.", *[fmt_num(ws_cf.cell(16, c).value) for c in bs_cols]],
        ["Cash Flow from Investing (CFI)", *[fmt_num(ws_cf.cell(17, c).value) for c in bs_cols]],
        ["Net Debt Borrowings/(Repay)", *[fmt_num(ws_cf.cell(20, c).value) for c in bs_cols]],
        ["Share Repurchases (ASR/Buyback)", *[fmt_num(ws_cf.cell(21, c).value) for c in bs_cols]],
        ["Cash Dividends Paid", *[fmt_num(ws_cf.cell(22, c).value) for c in bs_cols]],
        ["Cash Flow from Financing (CFF)", *[fmt_num(ws_cf.cell(24, c).value) for c in bs_cols]],
        ["Ending Cash & Equivalents", *[fmt_num(ws_cf.cell(27, c).value) for c in bs_cols]],
        ["Cash Tie-Out Check (Must = 0.00)", *[f"{ws_cf.cell(28, c).value:.2f}" for c in bs_cols]],
        ["Levered Free Cash Flow (CFO-CapEx)", *[fmt_num(ws_cf.cell(30, c).value) for c in bs_cols]],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.05] + [0.55]*9,
        highlight_rows={5, 13, 14, 15}, sub_rows={8, 12}, font_size=7.0,
        source_note="IFF FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q (9M 2026A Combined), Audited Financial Model (`Cash Flow Statement` tab)."
    )

    # APPENDIX B: DATA SOURCES & CLICKABLE HYPERLINKS (ZERO drive.google.com URLs!)
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY FILING REFERENCES", level=1)
    sec_refs = [
        ("FY2025 Form 10-K (filed 2026-02-27) — Consolidated Statements, Item 1/2, Notes 6, 7, 10, 14, 21", "https://www.sec.gov/Archives/edgar/data/51253/000005125326000006/iff-20251231.htm"),
        ("FY2024 Form 10-K (filed 2025-02-28) — Historical FY2022–FY2024 Comparative Statements", "https://www.sec.gov/Archives/edgar/data/51253/000005125325000013/iff-20241231.htm"),
        ("Q3 2026 Form 10-Q (filed 2026-11-03) — Continuing vs. Discontinued Ops, Note 14 Debt, Note 18 Antitrust/DOJ Closure", "https://www.sec.gov/Archives/edgar/data/51253/000005125326000041/iff-20260930.htm"),
        ("2026 Definitive Proxy Statement DEF 14A (filed 2026-03-18) — Executive Bios, Governance & Ownership", "https://www.sec.gov/Archives/edgar/data/51253/000114036126009960/ny20055514x1_def14a.htm"),
        ("Form 8-K (filed 2026-06-01) — Food Ingredients Definitive Sale Agreement to CVC Capital Partners ($4.3B EV)", "https://www.sec.gov/Archives/edgar/data/51253/000119312526249963/d118591d8k.htm"),
        ("Form 8-K (filed 2026-06-23) — $1.0B Wells Fargo Delayed Draw Term Loan Credit Agreement", "https://www.sec.gov/Archives/edgar/data/51253/000114036126026107/ef20076605_8k.htm"),
        ("Form 8-K (filed 2026-08-04) — Recast FY2025 & Q1 2026 Continuing Operations Financial Information", "https://www.sec.gov/Archives/edgar/data/51253/000005125326000032/iff-20260804.htm"),
        ("Form 8-K (filed 2026-11-03) — Q3 2026 Earnings Release & Updated FY2026 Guidance", "https://www.sec.gov/Archives/edgar/data/51253/000005125326000039/iff-20261103.htm"),
        ("Form 8-K (filed 2026-11-03) — Executive Transaction Incentive Awards (CVC Separation)", "https://www.sec.gov/Archives/edgar/data/51253/000114036126041833/ef20084809_8k.htm"),
        ("SEC EDGAR Company Submissions Index (CIK: 0000051253)", "https://www.sec.gov/edgar/browse/?CIK=0000051253"),
    ]
    for label, url in sec_refs:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.16)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.8)
        rb.bold = True
        rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_rich_paragraph(
        doc,
        "**Market & Peer Financial Data:** Live equity quotes, 5-year price series (`IFF`, `^GSPC`, `SPY`), 10-Year U.S. Treasury yield (`^TNX`: 4.936%), spot FX rates (`EUR/USD=1.0972`, `CHF/USD=1.1983`, `DKK/USD=0.1468`), and global peer financial metrics (`GIVN.SW`, `DSFIR.AS`, `SY1.DE`, `NSIS-B.CO`, `KRZ.IR`, `MKC`, `SXT`, `INGR`, `ECL`) pulled via Yahoo Finance (`yfinance`), anchored as of **2026-11-27**. Institutional consensus terminals (FactSet, Bloomberg, S&P Capital IQ) are noted as subscription required and were not used.",
        size=8.8, space_before=4.0, space_after=6.0
    )

    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated modeling and workflow assistance. It has NOT been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst and must not be published or distributed externally.",
        "**Not Investment Advice:** Nothing in this report constitutes personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security. Investors should perform independent due diligence and consult qualified financial advisors before making investment decisions.",
        "**Data Sources, Assumptions & GAAP / Non-GAAP Separation:** All historical financial figures are extracted verbatim from IFF's primary SEC EDGAR filings (CIK: 0000051253) and Yahoo Finance market feeds (anchored 2026-11-27). Forward projections, WACC inputs, terminal growth rates, and peer multiple discounts represent explicit draft analyst estimates marked [ASSUMPTION] and are subject to material revision. GAAP and Non-GAAP metrics (including Adjusted Operating EBITDA and Adjusted Diluted EPS ex-Amortization) are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF UFCF.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Current Draft Rating for NYSE: IFF = **Hold** ($88.00 12-month Target vs. $85.22 spot = +3.3%).",
    ]
    for di in disc_items:
        add_rich_paragraph(doc, di, size=8.6, space_after=4.0, left_indent=0.14, bullet_prefix="• ")

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    s_hdrs = ["Lead Research Analyst Sign-Off", "Supervisory Analyst Review", "Draft Staging Date"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]
    for j in range(3):
        c_h = sign_tbl.rows[0].cells[j]
        set_cell_shading(c_h, SUBHDR_HEX)
        set_cell_margins(c_h, top=40, bottom=40, left=60, right=60)
        p_h = c_h.paragraphs[0]
        p_h.paragraph_format.space_after = Pt(0)
        r_h = p_h.add_run(s_hdrs[j])
        r_h.font.name = "Calibri"
        r_h.font.size = Pt(8.5)
        r_h.bold = True
        r_h.font.color.rgb = NAVY_RGB

        c_v = sign_tbl.rows[1].cells[j]
        set_cell_margins(c_v, top=45, bottom=45, left=60, right=60)
        p_v = c_v.paragraphs[0]
        p_v.paragraph_format.space_after = Pt(0)
        r_v = p_v.add_run(s_vals[j])
        r_v.font.name = "Calibri"
        r_v.font.size = Pt(8.8)
        r_v.bold = True
        r_v.font.color.rgb = DARK_RGB
        c_h.width = Inches(2.33)
        c_v.width = Inches(2.33)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled initiation report draft: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
