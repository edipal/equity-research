#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional Initiation Report Assembler (.docx) for TotalEnergies SE (NYSE: TTE)
Reads cached values from recalc'd TTE_Financial_Model_2026-11-30.xlsx (data_only=True),
integrates Task 1 & Task 3 prose cleanly into native Word styles (zero raw markdown tokens),
embeds all 22 300-DPI charts at <= 6.0 inches, adds clickable hyperlinks, TOC field, footer page numbers,
and mandatory Disclosures & Important Disclaimers appendix.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/TTE")
MODEL_PATH = BASE_DIR / "models" / "TTE_Financial_Model_2026-11-30.xlsx"
RES_MD = BASE_DIR / "reports" / "TTE_Research_Document_2026-11-30.md"
VAL_MD = BASE_DIR / "reports" / "TTE_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BASE_DIR / "thesis.md"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "TTE_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
KEY_HEX = "BDD7EE"
ALT_HEX = "F5F7FA"
BANNER_RED_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB  = RGBColor(0xB9, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC") -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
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


def clean_inline_md(text: str) -> str:
    """Remove raw markdown backticks, escaped asterisks, and markdown links safely before rich run parsing."""
    text = text.replace("\\*", "*")
    text = re.sub(r"`([^`]*)`", r"\1", text)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    return text.strip()


def add_rich_paragraph(doc, text: str, *, style: str | None = None, font_size: float = 9.5,
                       space_after: float = 4.5, space_before: float = 0.0,
                       color: RGBColor = DARK_RGB, italic: bool = False, bullet_prefix: str | None = None):
    """Parse **bold** and *italic* inline tokens cleanly into native Word runs with zero raw markdown symbols."""
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12

    if bullet_prefix:
        rb = p.add_run(bullet_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(font_size)
        rb.font.bold = True
        rb.font.color.rgb = NAVY_RGB

    cleaned = clean_inline_md(text)
    # Split on **bold** segments first
    parts = re.split(r"(\*\*[^*]+\*\*)", cleaned)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**") and len(part) > 4
        inner = part[2:-2] if is_bold else part
        # Strip any leftover single *italic* wrappers
        subparts = re.split(r"(\*[^*]+\*)", inner)
        for sp in subparts:
            if not sp:
                continue
            is_it = (sp.startswith("*") and sp.endswith("*") and len(sp) > 2) or italic
            txt = sp[1:-1] if (sp.startswith("*") and sp.endswith("*") and len(sp) > 2) else sp
            # Final defense: strip stray markdown tokens
            txt = txt.replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.italic = is_it
            r.font.color.rgb = color
    return p


def add_section_heading(doc, text: str, level: int = 1):
    h = doc.add_heading(clean_inline_md(text).replace("**", ""), level=level)
    h.paragraph_format.space_before = Pt(11 if level == 1 else (8 if level == 2 else 6))
    h.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.bold = True
        if level == 1:
            r.font.size = Pt(14)
            r.font.color.rgb = NAVY_RGB
        elif level == 2:
            r.font.size = Pt(11.5)
            r.font.color.rgb = NAVY_RGB
        else:
            r.font.size = Pt(10.2)
            r.font.color.rgb = DARK_RGB
    if level == 1:
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return h


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *,
                     font_size: float = 8.2, col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, title: str | None = None,
                     source: str | None = None) -> None:
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(clean_inline_md(title).replace("**", ""))
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for c_idx, h_txt in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(clean_inline_md(str(h_txt)).replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    hl = highlight_rows or set()
    for r_idx, row_vals in enumerate(rows):
        row = tbl.rows[1 + r_idx]
        is_hl = r_idx in hl
        bg = KEY_HEX if is_hl else (ALT_HEX if r_idx % 2 == 1 else None)
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            raw_s = str(val)
            is_bold = is_hl or (raw_s.strip().startswith("**") and raw_s.strip().endswith("**"))
            clean_s = clean_inline_md(raw_s).replace("**", "").replace("*", "")
            r = p.add_run(clean_s)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                if c_idx < len(row.cells):
                    row.cells[c_idx].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {clean_inline_md(source).replace('**', '')}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = GREY_RGB


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9) -> None:
    p_img = CHARTS_DIR / fname
    if not p_img.is_file():
        return
    pc = doc.add_paragraph()
    pc.paragraph_format.space_before = Pt(6)
    pc.paragraph_format.space_after = Pt(2)
    pc.paragraph_format.keep_with_next = True
    rc = pc.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.2)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

    pp = doc.add_paragraph()
    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pp.paragraph_format.space_before = Pt(0)
    pp.paragraph_format.space_after = Pt(2)
    pp.paragraph_format.keep_with_next = True
    pp.add_run().add_picture(str(p_img), width=Inches(min(width_in, 6.0)))

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(0)
    ps.paragraph_format.space_after = Pt(6)
    rs = ps.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.8)
    rs.font.italic = True
    rs.font.color.rgb = GREY_RGB


def render_md_section_to_docx(doc, md_text: str, *, chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None) -> None:
    """Convert Markdown prose, subheadings, bullets, and tables cleanly into native Word elements."""
    hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        if not stripped or stripped == "---":
            i += 1
            continue

        # Markdown Table block
        if stripped.startswith("|") and "|" in stripped[1:]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hl_set = set()
                for row_l in tbl_lines[2:]:
                    cells = [c.strip() for c in row_l.strip("|").split("|")]
                    if len(cells) < len(hdrs):
                        cells += [""] * (len(hdrs) - len(cells))
                    elif len(cells) > len(hdrs):
                        cells = cells[:len(hdrs)]
                    if any(c.startswith("**") for c in cells[:1]) and ("Total" in cells[0] or "Blended" in cells[0] or "Median" in cells[0] or "TotalEnergies" in cells[0]):
                        hl_set.add(len(body))
                    body.append(cells)
                add_styled_table(doc, hdrs, body, font_size=8.0, highlight_rows=hl_set)
            continue

        # Headings
        if stripped.startswith("#### "):
            add_section_heading(doc, stripped[5:], level=3)
            i += 1
            continue
        if stripped.startswith("### "):
            htxt = stripped[4:]
            add_section_heading(doc, htxt, level=2)
            for key, ch_list in hooks.items():
                if key.lower() in htxt.lower():
                    for cf, cap, src in ch_list:
                        add_chart(doc, cf, cap, src)
            i += 1
            continue
        if stripped.startswith("## "):
            htxt = stripped[3:]
            add_section_heading(doc, htxt, level=1)
            for key, ch_list in hooks.items():
                if key.lower() in htxt.lower():
                    for cf, cap, src in ch_list:
                        add_chart(doc, cf, cap, src)
            i += 1
            continue
        if stripped.startswith("# "):
            i += 1
            continue

        # Bullet / Numbered list
        if stripped.startswith("- ") or stripped.startswith("* "):
            add_rich_paragraph(doc, stripped[2:], font_size=9.2, space_after=3.0, bullet_prefix="▪  ")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", stripped)
        if m_num:
            add_rich_paragraph(doc, m_num.group(2), font_size=9.2, space_after=3.5, bullet_prefix=f"{m_num.group(1)}. ")
            i += 1
            continue

        # Source/italic caption line
        if stripped.startswith("*") and stripped.endswith("*") and not stripped.startswith("**"):
            add_rich_paragraph(doc, stripped[1:-1], font_size=8.2, space_after=4.5, color=GREY_RGB, italic=True)
            i += 1
            continue

        # Regular paragraph
        add_rich_paragraph(doc, stripped, font_size=9.4, space_after=4.5)
        i += 1


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_p(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_w   = wb["WACC"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    doc = Document()

    # Configure margins (0.75" left/right -> 7.0" usable width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("TOTALENERGIES SE (NYSE: TTE)  |  INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.8); rh.font.color.rgb = GREY_RGB

        # Running footer (pages 2+) with Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(7.8); rf1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(7.8); rf2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rfp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Report Date: November 30, 2026  |  [ANALYST NAME — REVIEW REQUIRED]")
        rfp.font.name = "Calibri"; rfp.font.size = Pt(7.6); rfp.font.color.rgb = RED_RGB; rfp.font.bold = True

    # Default Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE COVER & EXECUTIVE SUMMARY
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    shade_cell(bc, BANNER_RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.bold = True; br.font.color.rgb = RED_RGB

    # Navy Masthead Table
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    shade_cell(c0, NAVY_HEX); shade_cell(c1, NAVY_HEX)
    set_cell_margins(c0, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c1, top=80, bottom=80, left=80, right=100)
    c0.width = Inches(4.7); c1.width = Inches(2.3)

    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(10.0); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("TotalEnergies SE (NYSE: TTE / EPA: TTE.PA)\n")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(15.5); r0b.font.bold = True; r0b.font.color.rgb = WHITE_RGB
    r0c = p0.add_run("Multi-Energy Compounder at a Deep European Discount — Initiate at Buy ($105 PT)")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(9.5); r0c.font.italic = True; r0c.font.color.rgb = WHITE_RGB

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("November 30, 2026\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(9.0); r1a.font.color.rgb = WHITE_RGB
    r1b = p1.add_run("Integrated Oil, LNG & Power\n")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.5); r1b.font.italic = True; r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r1c = p1.add_run("[ANALYST NAME — REVIEW REQUIRED]")
    r1c.font.name = "Calibri"; r1c.font.size = Pt(8.2); r1c.font.bold = True; r1c.font.color.rgb = WHITE_RGB

    # Key Rating & Valuation Strip (6-column crisp table)
    curr_px = float(ws_v["D5"].value)
    tgt_px  = float(ws_v["B7"].value)
    ret_pct = float(ws_v["B9"].value)
    tot_ret = float(ws_v["D9"].value)
    mcap_b  = float(ws_v["D6"].value)/1e3
    ev_b    = float(ws_v["F6"].value)/1e3
    rating  = str(ws_v["B5"].value)

    k_tbl = doc.add_table(rows=2, cols=6)
    k_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(k_tbl, border_color="BDD7EE")
    k_hdrs = ["Rating", "Price (2026-11-27)", "12M Target Price", "Implied Return", "52-Week Range", "Mkt Cap / EV"]
    k_vals = [rating.upper(), f"${curr_px:.2f} (€78.56)", f"${tgt_px:.2f}", f"{ret_pct*100:+.1f}% ({tot_ret*100:+.1f}% TR)", "$62.16 – $95.78", f"${mcap_b:.1f}B / ${ev_b:.1f}B"]
    for idx in range(6):
        ch, cv = k_tbl.cell(0, idx), k_tbl.cell(1, idx)
        shade_cell(ch, SUBHDR_HEX); shade_cell(cv, KEY_HEX if idx in (0, 2, 3) else "FFFFFF")
        set_cell_margins(ch, top=35, bottom=35, left=40, right=40)
        set_cell_margins(cv, top=40, bottom=40, left=40, right=40)
        ph = ch.paragraphs[0]; ph.alignment = WD_ALIGN_PARAGRAPH.CENTER; ph.paragraph_format.space_after = Pt(0)
        rh = ph.add_run(k_hdrs[idx]); rh.font.name = "Calibri"; rh.font.size = Pt(7.8); rh.font.bold = True; rh.font.color.rgb = NAVY_RGB
        pv = cv.paragraphs[0]; pv.alignment = WD_ALIGN_PARAGRAPH.CENTER; pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(k_vals[idx]); rv.font.name = "Calibri"; rv.font.size = Pt(8.8); rv.font.bold = True; rv.font.color.rgb = DARK_RGB

    # Page 1: 4 Quantified Executive Bullets
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(1)
    bullets_p1 = [
        "**Initiate at Buy with a $105.00 12-Month Target Price (+22.3% Price / +26.9% Total Return):** Our blended valuation (50% EOY DCF Perpetuity at $118.34, 25% EOY DCF Exit Multiple at $98.58, 25% Normalized FY27E Peer Comps at $85.01) yields $105.07 ($105.00 rounded) — even after modeling sharp post-2026 commodity normalization ($93/b to $75/b Brent; $19.0/b to $7.5/b European refining margins) and explicitly deducting $11,085M of IAS 32 Perpetual Subordinated Hybrid Notes and $4,268M of NCI.",
        "**Only Supermajor With a Scaled, Profitable Integrated Power Pillar:** Following the April 29, 2026 closing of its 50% EPH/TTEP European flexible power JV (doubling net flex-gas capacity to 12.3 GW; total net capacity 33.8 GW), Integrated Power reached 44.3 TWh in 9M 2026 (+25% YoY) on track for 60 TWh in FY26E and >100 TWh by 2030, delivering 9.7% FY25 ROACE toward a ~12% target alongside ~3%/yr low-cost upstream growth and a #3 global LNG franchise (>50 Mtpa by 2030).",
        "**Fortress Balance Sheet & >40% CFFO Shareholder Return Algorithm:** 9M 2026 CFFO surged +48% YoY to $30.6B (Net Income $19.5B, +91% YoY; LTM ROACE 17.4%), slashing ex-lease gearing to 9.1% (Aa3/A+). Management raised the 2026 quarterly dividend +5.9% to €0.90/share (€3.60 annualized; ~4.6% yield), sustains $6.0B–$7.5B/yr buybacks, and flagged a potential 2027 extra dividend if FY26 CFFO reaches $43B.",
        "**Compelling Valuation Disconnect Post-NYSE Direct Listing:** Trading at 4.40x LTM EV/EBITDA and 11.9% LTM FCF yield (vs. XOM 8.75x / CVX 7.59x / 10-peer median 5.41x), TotalEnergies' December 8, 2025 conversion to 1:1 direct NYSE ordinary shares removes structural U.S. institutional friction, offering +3.5:1 asymmetric upside (Bull $158.00 / Base $105.00 / Bear $65.00).",
    ]
    for btxt in bullets_p1:
        add_rich_paragraph(doc, btxt, font_size=8.3, space_after=1.8, bullet_prefix="■  ")

    # Page 1: Figure 1 Stock Performance Chart (compact 4.4" so all 8 rows of Summary Table fit cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: TotalEnergies (NYSE: TTE) 24-Month Indexed Price Performance vs. XLE & S&P 500",
              "Yahoo Finance (Market Close November 27, 2026)", width_in=4.40)

    # Page 1 Financial Summary Table (FY23A–FY28E)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Key Financials (IFRS, $M)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Gross Sales ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["IFRS EBITDA ($M)"] + [fmt_m(ws_is.cell(18, c).value) for c in p1_cols],
        ["EBITDA Margin (%)"] + [fmt_p(ws_is.cell(19, c).value) for c in p1_cols],
        ["Net Income — TTE Share ($M)"] + [fmt_m(ws_is.cell(29, c).value) for c in p1_cols],
        ["Diluted EPS (USD)"] + [fmt_px(ws_is.cell(34, c).value) for c in p1_cols],
        ["Operating Cash Flow ($M)"] + [fmt_m(ws_cf.cell(11, c).value) for c in p1_cols],
        ["Organic FCF ($M)"] + [fmt_m(ws_cf.cell(18, c).value) for c in p1_cols],
        ["Gearing Ex-Leases (%)"] + [fmt_p(ws_bs.cell(49, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, font_size=7.4, highlight_rows={1, 4, 6},
                     title="Summary Financial Table (FY2023A–FY2028E, Base Case)",
                     source="TotalEnergies FY2025 Form 20-F, Q3 2026 Form 6-K, Analyst Financial Model [ASSUMPTION]")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    ptoc = doc.add_paragraph()
    rtoc = ptoc.add_run()
    rtoc.font.name = "Calibri"; rtoc.font.size = Pt(9.5)
    add_field(rtoc, 'TOC \\o "1-3" \\h \\z \\u')
    add_rich_paragraph(doc, "Note: Right-click and select Update Field in Microsoft Word (automatically populated on LibreOffice PDF export).", font_size=8.0, color=GREY_RGB, italic=True)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCOREBOARD & CATALYSTS (From thesis.md)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis, Scorecard & Catalysts", level=1)
    thesis_txt = THESIS_MD.read_text(encoding="utf-8")
    # Strip top header metadata block up to ## 1. CORE INVESTMENT THESIS
    m_th = re.search(r"## 1\. CORE INVESTMENT THESIS", thesis_txt)
    if m_th:
        body_th = thesis_txt[m_th.start():].split("*DRAFT — FOR INTERNAL ANALYST")[0]
        # Demote ## -> ### so they sit cleanly under Section 1
        body_th = re.sub(r"^## ", "### ", body_th, flags=re.MULTILINE)
        render_md_section_to_docx(doc, body_th)

    # =========================================================================
    # SECTION 2: COMPANY 101 — RESEARCH & COMPETITIVE DEEP DIVE (From Task 1 Verbatim!)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview, Five-Segment Architecture & Industry Deep Dive", level=1)
    res_txt = RES_MD.read_text(encoding="utf-8")
    # Extract sections 1 through 9 from Task 1 verbatim (excluding TOC & Data Sources which go to Appendix B)
    m_s1 = re.search(r"## 1\. COMPANY OVERVIEW", res_txt)
    m_s10 = re.search(r"## 10\. DATA SOURCES", res_txt)
    if m_s1 and m_s10:
        body_res = res_txt[m_s1.start():m_s10.start()]
        # Demote ## -> ### and ### -> #### so they nest cleanly under Section 2
        body_res = re.sub(r"^### ", "#### ", body_res, flags=re.MULTILINE)
        body_res = re.sub(r"^## ", "### ", body_res, flags=re.MULTILINE)
        chart_hooks_t1 = {
            "4. PRODUCTS": [
                ("chart_03_revenue_by_product_stacked_area.png", "Figure 3: External Sales by Actual IFRS Operating Segment (FY2023A–FY2030E)", "FY2025 Form 20-F Note 3, Q3 2026 Form 6-K, Revenue Model tab"),
                ("chart_05_segment_adjusted_noi_mix.png", "Figure 5: Multi-Energy Earnings Mix — Segment Adjusted NOI & Integrated Power Share", "FY2025 Form 20-F Note 3, Q3 2026 Form 6-K, Revenue Model tab"),
                ("chart_06_segment_roace_comparison.png", "Figure 6: Capital Efficiency — FY2025 Segment ROACE & Capital Employed vs. LTM 3Q26", "FY2025 Form 20-F Item 5 & Q3 2026 Form 6-K"),
            ],
            "4.1 Exploration": [
                ("chart_09_upstream_production_and_lng_ramp.png", "Figure 9: Low-Cost Upstream Production (~3%/yr) & Global #3 LNG Sales Ramp (>50 Mtpa)", "FY2025 Form 20-F, Q3 2026 Form 6-K Tables 17 & 30, Strategy & Outlook [ASSUMPTION]"),
            ],
            "4.3 Integrated Power": [
                ("chart_10_integrated_power_twh_and_capacity.png", "Figure 10: Integrated Power — Net Electricity Production Ramp & EPH/TTEP Flexible Gas Step-Change", "Q3 2026 Form 6-K Table 35 & Revenue Model tab [ASSUMPTION]"),
            ],
            "5. CUSTOMERS": [
                ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: External Sales by Geographic Region (FY2023A–FY2030E)", "FY2025 Form 20-F Note 4 & Revenue Model tab"),
            ],
            "6. INDUSTRY": [
                ("chart_07_commodity_macro_cycle.png", "Figure 7: Commodity Macro Deck — Brent Crude & European TTF Normalization (Bear/Base/Bull)", "Q3 2026 Form 6-K Table 3 & Scenarios tab [ASSUMPTION]"),
                ("chart_08_european_refining_margin_surge.png", "Figure 8: European Refining Margin Marker (ERM) Surge & Downstream Mean-Reversion", "Q3 2026 Form 6-K Table 48 & Revenue Model tab [ASSUMPTION]"),
            ],
        }
        render_md_section_to_docx(doc, body_res, chart_hooks=chart_hooks_t1)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING (Task 2 Excel Tables)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Modeling", level=1)

    add_rich_paragraph(
        doc,
        "Our integrated five-year IFRS financial model (FY2026E–FY2030E) reconciles TotalEnergies' historical Form 20-F (FY2023A–FY2025A) and Q3 2026 Form 6-K (9M 2026 / LTM 3Q26A) actuals directly across five operating segments, five geographic regions, full Income Statement, Cash Flow Statement, and Balance Sheet schedules. Crucially, our model avoids extrapolating 2026's Middle East geopolitical windfall ($93.9/b 9M26 Brent, $19.4/b ERM, $33.2/b 3Q26 ERM) into perpetuity. Instead, Base Case gross Sales rise +22.1% YoY in FY2026E to $245,731M (IFRS EBITDA $57,420M, Diluted EPS $11.33) before normalizing to $222,578M in FY2027E ($80/b Brent, $9.5/b ERM; EBITDA $45,035M, EPS $7.98) and $217,456M in FY2028E ($75/b Brent, $7.5/b ERM; EBITDA $43,295M). From FY2028E to FY2030E, structural multi-energy volume expansion — Suriname GranMorgu first oil, Brazil pre-salt, Qatar NFE/NFS & Rio Grande LNG (>50 Mtpa), and Integrated Power (>100 TWh) — plus management's $7.5B cash savings program drive an inflection back to $231,935M Sales, $49,653M IFRS EBITDA (21.4% margin), $9.81 Diluted EPS, and $19,751M Organic Free Cash Flow [ASSUMPTION].",
        font_size=9.4, space_after=5.0
    )

    add_chart(doc, "chart_02_revenue_and_ebitda_trajectory.png",
              "Figure 2: Consolidated Gross Sales, IFRS EBITDA & Margin Trajectory (FY2023A–FY2030E)",
              "FY2025 Form 20-F, Q3 2026 Form 6-K, Income Statement tab (Base Case)")

    # Income Statement Table (FY23A–FY30E excl. LTM for clean 8-col fit)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    is_hdrs = ["IFRS Income Statement ($M)"] + [ws_is.cell(4, c).value for c in ann_cols]
    is_rows = [
        ["Gross Sales (IFRS)"] + [fmt_m(ws_is.cell(5, c).value) for c in ann_cols],
        ["Less: Excise Taxes"] + [fmt_m(ws_is.cell(6, c).value) for c in ann_cols],
        ["Revenues from Sales (Net)"] + [fmt_m(ws_is.cell(7, c).value) for c in ann_cols],
        ["Purchases, Net of Inventory"] + [fmt_m(ws_is.cell(8, c).value) for c in ann_cols],
        ["Other Operating Expenses (incl. SBC)"] + [fmt_m(ws_is.cell(10, c).value) for c in ann_cols],
        ["Exploration & DD&I"] + [fmt_m((ws_is.cell(11, c).value or 0) + (ws_is.cell(12, c).value or 0)) for c in ann_cols],
        ["Equity Method Affiliates Earnings"] + [fmt_m(ws_is.cell(15, c).value) for c in ann_cols],
        ["IFRS EBIT (incl. Eq. Affiliates)"] + [fmt_m(ws_is.cell(16, c).value) for c in ann_cols],
        ["IFRS EBITDA (EBIT + DD&I)"] + [fmt_m(ws_is.cell(18, c).value) for c in ann_cols],
        ["EBITDA Margin (% of Gross Sales)"] + [fmt_p(ws_is.cell(19, c).value) for c in ann_cols],
        ["Cost of Net Debt & Other Fin., Net"] + [fmt_m((ws_is.cell(22, c).value or 0) + (ws_is.cell(23, c).value or 0)) for c in ann_cols],
        ["Income Taxes (Eff. Rate 37.5%–40.5%)"] + [fmt_m(ws_is.cell(25, c).value) for c in ann_cols],
        ["Net Income — TotalEnergies Share"] + [fmt_m(ws_is.cell(29, c).value) for c in ann_cols],
        ["Memo: Adjusted NOI (Non-GAAP)"] + [fmt_m(ws_is.cell(36, c).value) for c in ann_cols],
        ["Diluted Shares (Millions)"] + [f"{ws_is.cell(33, c).value:,.1f}" for c in ann_cols],
        ["Diluted EPS (USD / Share)"] + [fmt_px(ws_is.cell(34, c).value) for c in ann_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, font_size=7.4, highlight_rows={0, 8, 12, 15},
                     title="Table 3.1: Consolidated IFRS Income Statement & Adjusted NOI Reconciliation (FY2023A–FY2030E)",
                     source="TotalEnergies FY2025 Form 20-F, Q3 2026 Form 6-K, Income Statement tab (SBC $585M–$680M strictly expensed)")

    add_chart(doc, "chart_11_profitability_margins_evolution.png",
              "Figure 11: IFRS Profitability Margins Evolution (FY2023A–FY2030E, SBC Strictly Expensed)",
              "Income Statement tab (FY2023A–FY2030E, Base Case)")

    add_section_heading(doc, "3.1 Cash Flow Generation, CapEx Discipline & >40% CFFO Shareholder Return Policy", level=2)
    add_rich_paragraph(
        doc,
        "TotalEnergies' financial model demonstrates exceptional through-cycle cash conversion. Across FY2026E–FY2030E under our Base Case, TotalEnergies generates $177.4B in cumulative Operating Cash Flow (CFO) and $90.9B in cumulative Organic Free Cash Flow (after $86.5B of disciplined organic PP&E and intangible CapEx averaging $17.3B/year — aligned with management's $15B–$18B net investment corridor). This cash engine comfortably funds both TotalEnergies' progressive EUR-denominated ordinary dividend (€3.60/share annualized in FY2026E = ~$3.95/share, growing ~4.5%/yr to ~$4.68/share by FY2030E) and $6.0B–$7.5B in annual share repurchases, sustaining a 40%–46% CFFO payout ratio while steadily shrinking diluted share count from 2,213.5M to ~1,987M by FY2030E [ASSUMPTION].",
        font_size=9.4, space_after=4.5
    )

    cf_hdrs = ["IFRS Cash Flow Summary ($M)"] + [ws_cf.cell(4, c).value for c in ann_cols]
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in ann_cols],
        ["DD&I & Non-Cash (incl. SBC)"] + [fmt_m((ws_cf.cell(7, c).value or 0)+(ws_cf.cell(8, c).value or 0)+(ws_cf.cell(9, c).value or 0)) for c in ann_cols],
        ["Working Capital Change"] + [fmt_m(ws_cf.cell(10, c).value) for c in ann_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(11, c).value) for c in ann_cols],
        ["Memo: CFFO (Excl. Working Capital)"] + [fmt_m(ws_cf.cell(12, c).value) for c in ann_cols],
        ["Organic CapEx (PP&E / Intang.)"] + [fmt_m(ws_cf.cell(15, c).value) for c in ann_cols],
        ["Organic Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(18, c).value) for c in ann_cols],
        ["Ordinary Dividends Paid (Parent)"] + [fmt_m(ws_cf.cell(23, c).value) for c in ann_cols],
        ["Share Repurchases (Treasury)"] + [fmt_m(ws_cf.cell(22, c).value) for c in ann_cols],
        ["Total Shareholder Payout (% CFFO)"] + [fmt_p(ws_cf.cell(35, c).value) for c in ann_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(32, c).value) for c in ann_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, font_size=7.4, highlight_rows={3, 6, 9, 10},
                     title="Table 3.2: Consolidated IFRS Cash Flow Statement & Shareholder Distribution Policy (FY2023A–FY2030E)",
                     source="TotalEnergies FY2025 Form 20-F, Q3 2026 Form 6-K, Cash Flow Statement tab (Base Case)")

    add_chart(doc, "chart_12_cfo_capex_and_fcf_generation.png",
              "Figure 12: Operating Cash Flow, Organic CapEx Discipline & Organic Free Cash Flow (FY2023A–FY2030E)",
              "Cash Flow Statement tab (FY2023A–FY2030E, Base Case)")
    add_chart(doc, "chart_13_shareholder_returns_payout_policy.png",
              "Figure 13: Progressive Ordinary Dividends + Share Repurchases vs. >40% CFFO Policy Floor",
              "Cash Flow Statement tab (FY2023A–FY2030E, Base Case)")

    add_section_heading(doc, "3.2 Balance Sheet Fortress, Gearing & Perpetual Subordinated Hybrid Notes", level=2)
    add_rich_paragraph(
        doc,
        "As of September 30, 2026 (Q3 2026 Form 6-K, Table 101 & Table 91), TotalEnergies carries $34,208M in cash and cash equivalents plus $3,595M in current financial assets ($37,803M total liquidity) against $63,171M in IFRS carrying gross financial debt ($49,090M non-current + $13,901M current borrowings + $180M other current financial liabilities, inclusive of $8,773M IFRS 16 leases and debt-hedging adjustments). On management's ex-lease basis, Net Debt fell to $13,792M (9.1% gearing, down from 17.3% a year earlier; 14.1% including leases), underpinning its sector-leading Moody's Aa3 / S&P A+ credit ratings. Critically, TotalEnergies also carries $11,085M (€9,750M nominal across 8 tranches, weighted-average EUR coupon 2.925%) of Perpetual Subordinated Hybrid Notes inside IFRS Shareholders' Equity — explicitly broken out on our Balance Sheet tab (Row 33) and modeled with zero Balance Sheet imbalance (Check = $0.00 across every historical and projected period in Bear, Base, and Bull cases).",
        font_size=9.4, space_after=4.5
    )

    add_chart(doc, "chart_15_balance_sheet_net_debt_and_gearing.png",
              "Figure 15: Net Financial Debt (Ex-Leases vs. Incl. Leases) & Gearing Deleveraging Trajectory",
              "FY2025 Form 20-F, Q3 2026 Form 6-K Table 91, Balance Sheet tab")
    add_chart(doc, "chart_16_perpetual_hybrid_notes_profile.png",
              "Figure 16: Perpetual Subordinated Hybrid Notes (€9,750M / $11,085M Book) First-Call Ladder & Coupons",
              "FY2025 Form 20-F Note 9 & Q3 2026 Form 6-K Note 9 (Excl. €1,500M called Oct 6, 2026)")

    add_section_heading(doc, "3.3 Bear / Base / Bull Scenario Framework", level=2)
    add_chart(doc, "chart_14_scenario_ebitda_and_fcf_comparison.png",
              "Figure 14: Bear / Base / Bull IFRS EBITDA Trajectory & Asymmetric Valuation Skew (+3.5:1)",
              "Scenarios & Valuation Summary tabs (Case 1 Bear / Case 2 Base / Case 3 Bull)")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 Prose + Excel Tables + Core Charts)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Multi-Methodology Valuation Analysis", level=1)
    val_txt = VAL_MD.read_text(encoding="utf-8")
    m_v1 = re.search(r"## 1\. EXECUTIVE VALUATION SUMMARY", val_txt)
    if m_v1:
        body_val = val_txt[m_v1.start():].split("*DRAFT — FOR INTERNAL ANALYST")[0]
        body_val = re.sub(r"^### ", "#### ", body_val, flags=re.MULTILINE)
        body_val = re.sub(r"^## ", "### ", body_val, flags=re.MULTILINE)
        chart_hooks_t3 = {
            "2. CAPITAL STRUCTURE": [
                ("chart_17_3tranche_wacc_breakdown.png", "Figure 17: 3-Tranche Gross-Capitalization USD WACC Breakdown (7.89%)", "WACC tab, Yahoo Finance ^TNX (2026-11-27), Q3 2026 Form 6-K"),
            ],
            "3. DISCOUNTED CASH FLOW": [
                ("chart_29_dcf_ev_to_equity_waterfall.png", "Figure 29: DCF Perpetuity Enterprise-to-Equity Valuation Bridge Waterfall (Explicit -$11.1B Hybrid Deduction)", "DCF tab & Q3 2026 Form 6-K Table 101 / Note 9"),
                ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28: DCF Perpetuity Sensitivity Matrix — WACC vs. Terminal Growth ($/share)", "DCF tab (Live 5x5 SUMPRODUCT Sensitivity Grid, EOY Discounting)"),
            ],
            "4. COMPARABLE COMPANY": [
                ("chart_30_comps_ev_ebitda_vs_fcf_yield.png", "Figure 30: Peer Relative Value Scatter — LTM EV/EBITDA vs. LTM Organic FCF Yield", "Comparable Companies tab (Yahoo Finance Close November 27, 2026)"),
                ("chart_31_peer_multiples_benchmark.png", "Figure 31: Global Integrated Oil & Gas Peer Multiples — EV/EBITDA & EV/DACF", "Comparable Companies tab (10 Peers + TotalEnergies)"),
            ],
            "5. SCENARIO ANALYSIS": [
                ("chart_32_valuation_football_field.png", "Figure 32: Master Valuation Football Field — Current Price ($85.83) vs. 12M Target ($105.00)", "Valuation Summary tab (50% DCF Perp / 25% DCF Exit / 25% Trading Comps)"),
            ],
        }
        render_md_section_to_docx(doc, body_val, chart_hooks=chart_hooks_t3)

    # Full 10-Peer Comparable Companies Table from Excel (including mandatory Max/75th/Median/25th/Min!)
    comp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap ($M)", "EV ($M)", "EV/EBITDA", "EV/DACF", "Fwd P/E", "FCF Yield"]
    comp_rows = []
    comp_hl = set()
    for idx_r, r in enumerate(list(range(5, 15)) + [16, 17, 18, 19, 20, 22]):
        nm = str(ws_c.cell(r, 1).value)
        tkr = str(ws_c.cell(r, 2).value or "—")
        is_stat = r in (16, 17, 18, 19, 20)
        px_s = "—" if is_stat else fmt_px(ws_c.cell(r, 3).value)
        mc_s = "—" if is_stat else fmt_m(ws_c.cell(r, 4).value)
        ev_s = "—" if is_stat else fmt_m(ws_c.cell(r, 8).value)
        eb_s = f"{ws_c.cell(r, 12).value:.2f}x"
        da_s = f"{ws_c.cell(r, 13).value:.2f}x"
        pe_s = f"{ws_c.cell(r, 14).value:.2f}x"
        fy_s = f"{ws_c.cell(r, 15).value*100:.1f}%"
        if r in (18, 22):
            comp_hl.add(len(comp_rows))
        comp_rows.append([nm, tkr, px_s, mc_s, ev_s, eb_s, da_s, pe_s, fy_s])
    add_styled_table(doc, comp_hdrs, comp_rows, font_size=7.6, highlight_rows=comp_hl,
                     title="Table 4.1: Global Integrated Oil & Gas Comparable Companies & Quartile Statistics (Close 2026-11-27)",
                     source="Comparable Companies tab; Yahoo Finance market close November 27, 2026 (CAD=1.4245, EUR/USD=1.0972)")

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Balance Sheet & Segment Sales)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Schedules", level=1)

    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_hdrs = ["IFRS Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in bs_cols]
    bs_rows = [
        ["Cash & Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Current Financial Assets"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in bs_cols],
        ["Net PP&E"] + [fmt_m(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Equity Affiliates"] + [fmt_m(ws_bs.cell(14, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(17, c).value) for c in bs_cols],
        ["Current Debt & Fin. Liab."] + [fmt_m(ws_bs.cell(22, c).value) for c in bs_cols],
        ["Non-Current Financial Debt"] + [fmt_m(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(29, c).value) for c in bs_cols],
        ["Perpetual Hybrid Notes (Eq.)"] + [fmt_m(ws_bs.cell(33, c).value) for c in bs_cols],
        ["Equity — TotalEnergies Share"] + [fmt_m(ws_bs.cell(36, c).value) for c in bs_cols],
        ["Non-Controlling Interests"] + [fmt_m(ws_bs.cell(37, c).value) for c in bs_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(38, c).value) for c in bs_cols],
        ["Balance Sheet Check (= 0)"] + [fmt_m(ws_bs.cell(40, c).value) for c in bs_cols],
        ["Net Debt (Ex-Leases)"] + [fmt_m(ws_bs.cell(48, c).value) for c in bs_cols],
        ["Gearing Ex-Leases (%)"] + [fmt_p(ws_bs.cell(49, c).value) for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, font_size=7.0, highlight_rows={5, 9, 12, 13, 15},
                     title="Table A.1: Consolidated IFRS Balance Sheet & Perpetual Hybrid Notes Schedule (FY2023A–FY2030E)",
                     source="TotalEnergies FY2025 Form 20-F, Q3 2026 Form 6-K Table 101, Balance Sheet tab (Base Case)")

    seg_hdrs = ["Segment & Geographic Sales ($M)"] + [ws_rev.cell(4, c).value for c in ann_cols]
    seg_rows = [
        ["Exploration & Production"] + [fmt_m(ws_rev.cell(14, c).value) for c in ann_cols],
        ["Integrated LNG"] + [fmt_m(ws_rev.cell(15, c).value) for c in ann_cols],
        ["Integrated Power"] + [fmt_m(ws_rev.cell(16, c).value) for c in ann_cols],
        ["Refining & Chemicals"] + [fmt_m(ws_rev.cell(17, c).value) for c in ann_cols],
        ["Marketing & Services"] + [fmt_m(ws_rev.cell(18, c).value) for c in ann_cols],
        ["Total Gross External Sales"] + [fmt_m(ws_rev.cell(20, c).value) for c in ann_cols],
        ["France"] + [fmt_m(ws_rev.cell(29, c).value) for c in ann_cols],
        ["Rest of Europe"] + [fmt_m(ws_rev.cell(30, c).value) for c in ann_cols],
        ["North America"] + [fmt_m(ws_rev.cell(31, c).value) for c in ann_cols],
        ["Africa"] + [fmt_m(ws_rev.cell(32, c).value) for c in ann_cols],
        ["Rest of the World"] + [fmt_m(ws_rev.cell(33, c).value) for c in ann_cols],
        ["Segment vs. Geo Check (= 0)"] + [fmt_m(ws_rev.cell(35, c).value) for c in ann_cols],
    ]
    add_styled_table(doc, seg_hdrs, seg_rows, font_size=7.4, highlight_rows={5, 11},
                     title="Table A.2: External Sales by Five IFRS Segments & Five Geographic Regions (FY2023A–FY2030E)",
                     source="TotalEnergies FY2025 Form 20-F Notes 3 & 4, Q3 2026 Form 6-K, Revenue Model tab")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary Filing References", level=1)
    sources_list = [
        ("TotalEnergies SE FY2025 Annual Report on Form 20-F (Filed March 27, 2026 — Consolidated Financial Statements, Notes 3, 4, 9, 10, 11, 15)",
         "https://www.sec.gov/Archives/edgar/data/879764/000110465926035876/tot-20251231x20f.htm"),
        ("TotalEnergies SE Q3 2026 & Nine Months 2026 Interim Results on Form 6-K, Exhibit 99.1 (Filed October 29, 2026)",
         "https://www.sec.gov/Archives/edgar/data/879764/000110465926119833/tm2628392d1_ex99-1.htm"),
        ("TotalEnergies SE H1 2026 Interim Financial Report on Form 6-K (Filed July 23, 2026)",
         "https://www.sec.gov/Archives/edgar/data/879764/000110465926086078/tot-20260630x6k.htm"),
        ("TotalEnergies SE October 2026 Recent Developments & Buyback Disclosures on Form 6-K (Filed November 2, 2026)",
         "https://www.sec.gov/Archives/edgar/data/879764/000110465926120831/tm2628570d1_6k.htm"),
        ("TotalEnergies SE NYSE Direct Ordinary Share Listing Announcement on Form 6-K (Filed December 8, 2025)",
         "https://www.sec.gov/Archives/edgar/data/879764/000110465925119004/tm2526657d2_6k.htm"),
        ("SEC EDGAR XBRL Company Facts JSON — TotalEnergies SE (CIK 0000879764, Accessed November 30, 2026)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000879764.json"),
        ("TotalEnergies SE Corporate Governance — Executive Committee & Performance Committee (As of September 1, 2026)",
         "https://totalenergies.com/fr/compagnie/identite/gouvernance/comite-executif-comite-performance"),
        ("TotalEnergies SE 2026 Strategy & Outlook Presentation (September 28, 2026)",
         "https://totalenergies.com/sites/g/files/nytnzq121/files/documents/totalenergies_strategy-and-outlook-presentation_2026_en.pdf"),
        ("TotalEnergies SE EUR 2040 Senior Notes Final Terms — Moody's Aa3 / S&P A+ Credit Ratings (July 1, 2025)",
         "https://totalenergies.com/sites/g/files/nytnzq121/files/documents/totalenergies_Final-Terms-EUR-2040-Senior-Notes-Series-144-10319829751.1_2025_en.pdf"),
    ]
    for idx_s, (label, url) in enumerate(sources_list, 1):
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(1)
        ps.paragraph_format.space_after = Pt(3)
        r_num = ps.add_run(f"{idx_s}. ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.8); r_num.font.bold = True; r_num.font.color.rgb = NAVY_RGB
        add_hyperlink(ps, label, url)
    add_rich_paragraph(doc, "10. Live Market & Peer Data: Yahoo Finance (yfinance) closing prices, yields (^TNX), commodity futures (BZ=F, CL=F, NG=F), FX rates (EURUSD=X, CAD=X), and 10 integrated peer financials as of Market Close November 27, 2026 (accessed November 30, 2026).", font_size=8.8, space_after=6.0)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has not been approved by a supervisory analyst or compliance officer and must not be distributed externally, published, or relied upon to execute securities transactions.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft report constitutes personalized investment advice, a fiduciary recommendation, or an offer or solicitation to buy or sell any security, financial instrument, or derivative of TotalEnergies SE or any comparable issuer mentioned herein.",
        "**Methodology, Assumptions & Unverified Data Disclosure:** Historical financial figures are extracted from primary SEC EDGAR filings (FY2025 Form 20-F, Q3 2026 Form 6-K, and XBRL Company Facts) and verified via deterministic automated coverage audits. All forward-looking projections, commodity price decks, WACC inputs, and scenario probabilities represent explicit analyst estimates tagged [ASSUMPTION] and carry material uncertainty. GAAP/IFRS metrics and Non-GAAP/Adjusted performance measures (Adjusted NOI, CFFO, DACF, Net Debt ex-leases) are explicitly separated and reconciled.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings are anchored solely to our fundamental valuation framework and do not reflect institutional portfolio suitability.",
    ]
    for dtxt in disclosures:
        add_rich_paragraph(doc, dtxt, font_size=8.5, space_after=3.5, color=GREY_RGB)

    # Sign-off Box
    so_tbl = doc.add_table(rows=2, cols=3)
    so_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(so_tbl)
    so_h = ["Prepared For Review By", "Supervisory Sign-Off Status", "Draft Staging Date"]
    so_v = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 30, 2026"]
    for i in range(3):
        ch, cv = so_tbl.cell(0, i), so_tbl.cell(1, i)
        shade_cell(ch, SUBHDR_HEX); shade_cell(cv, BANNER_RED_HEX if i == 1 else "FFFFFF")
        set_cell_margins(ch, top=40, bottom=40, left=60, right=60)
        set_cell_margins(cv, top=45, bottom=45, left=60, right=60)
        p = ch.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(so_h[i]); r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.bold = True; r.font.color.rgb = NAVY_RGB
        p2 = cv.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.CENTER; p2.paragraph_format.space_after = Pt(0)
        r2 = p2.add_run(so_v[i]); r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.bold = True; r2.font.color.rgb = RED_RGB if i == 1 else DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
