#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report Assembler (.docx)
Company: McCormick & Company, Incorporated (NYSE: MKC / MKC-V | Workspace Ticker: MKCv | CIK: 0000063754)
Report Date: November 30, 2026 (Market Close: November 27, 2026)
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Pulls ALL financial/valuation tables strictly from LibreOffice-recalculated MKCv_Financial_Model_2026-11-30.xlsx,
embeds all 23 300 DPI PNG charts (<= 6.0 in width), converts Task 1 & Task 3 markdown cleanly with ZERO raw
markdown tokens, and appends clickable SEC EDGAR Data Sources & mandatory Disclosures & Important Disclaimers.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from openpyxl import load_workbook

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/MKCv"
MODEL_PATH = COMP_DIR / "models/MKCv_Financial_Model_2026-11-30.xlsx"
TASK1_MD = COMP_DIR / "reports/MKCv_Research_Document_2026-11-30.md"
TASK3_MD = COMP_DIR / "reports/MKCv_Valuation_Analysis_2026-11-30.md"
CHART_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/MKCv_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_SUB = "D9E1F2"
HEX_ALT = "F5F7FA"
HEX_HI = "BDD7EE"
HEX_BANNER = "FFF2CC"
HEX_BORDER = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xA6, 0x1C, 0x00)
RGB_GREEN = RGBColor(0x27, 0x4E, 0x13)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = HEX_BORDER) -> None:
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


def add_field(run, instruction: str) -> None:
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


def strip_md_tokens(text: str) -> str:
    """Guarantee zero raw markdown syntax (**, *, `, #, markdown links) leaks into DOCX runs."""
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    text = text.replace("**", "").replace("__", "").replace("`", "")
    text = re.sub(r"(?<!\w)\*([^*]+)\*(?!\w)", r"\1", text)
    return text.strip()


def add_rich_paragraph(doc, text: str, *, size: float = 9.5, space_after: float = 5, bold_prefix: str | None = None, bullet: str | None = None) -> None:
    """Parse **bold** and *italic* inline segments cleanly into Word runs (zero raw markdown tokens)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12

    if bullet:
        rb = p.add_run(f"{bullet} ")
        rb.bold = True
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.font.color.rgb = RGB_NAVY

    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.bold = True
        rp.font.name = "Calibri"
        rp.font.size = Pt(size)
        rp.font.color.rgb = RGB_DARK

    # Clean markdown links and backticks first
    clean = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text).replace("`", "")
    # Split on **...** bold spans
    parts = re.split(r"(\*\*[^*]+\*\*)", clean)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**")
        inner = part[2:-2] if is_bold else part
        # Split inner on *...* italic spans
        subparts = re.split(r"(\*[^*]+\*)", inner)
        for sp in subparts:
            if not sp:
                continue
            is_ital = sp.startswith("*") and sp.endswith("*") and len(sp) > 2
            txt = sp[1:-1] if is_ital else sp
            txt = txt.replace("*", "")
            run = p.add_run(txt)
            run.bold = is_bold
            run.italic = is_ital
            run.font.name = "Calibri"
            run.font.size = Pt(size)
            run.font.color.rgb = RGB_DARK


def add_section_heading(doc, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        run = p.add_run(strip_md_tokens(text))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(14)
        run.font.color.rgb = RGB_NAVY
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(strip_md_tokens(text))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(11.5)
        run.font.color.rgb = RGB_NAVY
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(strip_md_tokens(text))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(10)
        run.font.color.rgb = RGB_DARK


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    font_size: float = 8.0,
    highlight_rows: set[int] | None = None,
    right_align_from: int = 1,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for c_idx, htext in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        shade_cell(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(strip_md_tokens(str(htext)))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for r_idx, row_vals in enumerate(rows):
        row = tbl.rows[1 + r_idx]
        is_hi = r_idx in highlight_rows
        bg = HEX_HI if is_hi else (HEX_ALT if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(strip_md_tokens(str(val)))
            r.bold = is_hi or (c_idx == 0 and str(val).startswith(("Total", "Net Sales", "Gross Profit", "Operating Income", "GAAP", "Blended", "12-Month", "Median", "McCormick", "Prob.")))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = RGB_GREY


def add_chart(doc, chart_filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    p_path = CHART_DIR / chart_filename
    if not p_path.exists():
        raise FileNotFoundError(f"Missing chart: {p_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = RGB_GREY


def render_markdown_section(doc, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, headings, lists, and tables into native DOCX elements with zero raw syntax."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("DRAFT —"):
            i += 1
            continue
        # Skip duplicate top title / TOC
        if ln.startswith("# "):
            i += 1
            continue
        if ln.startswith("## "):
            hdr = strip_md_tokens(ln[3:])
            add_section_heading(doc, hdr, level=2)
            # Trigger inline chart hook if section matches
            for key, (cfn, ccap, csrc) in list(chart_hooks.items()):
                if key.lower() in hdr.lower():
                    add_chart(doc, cfn, ccap, csrc)
                    del chart_hooks[key]
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, strip_md_tokens(ln[4:]), level=3)
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            add_styled_table(doc, hdrs, trows, font_size=7.8, right_align_from=2 if len(hdrs) > 4 else 1)
            continue
        # Bullet / numbered list
        if ln.startswith(("- ", "* ")):
            add_rich_paragraph(doc, ln[2:], size=9.2, space_after=3.5, bullet="▪")
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", ln)
        if m_num:
            add_rich_paragraph(doc, m_num.group(2), size=9.2, space_after=3.5, bold_prefix=f"{m_num.group(1)} ")
            i += 1
            continue
        # Italic source note
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(5)
            r = sp.add_run(strip_md_tokens(ln))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.color.rgb = RGB_GREY
            i += 1
            continue
        # Standard paragraph
        add_rich_paragraph(doc, ln, size=9.4, space_after=4.5)
        i += 1


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"{v * 100:.1f}%"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"{v:.1f}x"


def build_report() -> None:
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    curr_px = ws_dcf["C8"].value
    tgt_raw = ws_v["C10"].value
    tgt_rnd = ws_v["C11"].value
    imp_ret = ws_v["C13"].value
    rating = ws_v["C14"].value
    mcap = ws_dcf["C14"].value
    ev = ws_dcf["C20"].value
    wacc_v = ws_w["C30"].value
    tg_v = ws_dcf["C22"].value

    doc = Document()

    # Page Margins: 0.70 in left/right, 0.60 in top/bottom -> 7.10 in usable width (charts capped <= 6.0 in)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | McCormick & Company, Inc. (NYSE: MKC / MKC-V | MKCv) | Nov 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_GREY

        # Footer with DRAFT notice + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = RGB_GREY
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = RGB_GREY
        add_field(fp.add_run(), "NUMPAGES")

    # Set default Normal style font to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, HEX_BANNER)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = RGB_RED

    # Main Navy Masthead
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.rows[0].cells
    shade_cell(mc0, HEX_NAVY)
    shade_cell(mc1, HEX_NAVY)
    set_cell_margins(mc0, top=45, bottom=45, left=80, right=50)
    set_cell_margins(mc1, top=45, bottom=45, left=50, right=80)
    mc0.width = Inches(4.85)
    mc1.width = Inches(2.25)

    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(0)
    r0a = mp0.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    r0a.bold = True
    r0a.font.name = "Calibri"
    r0a.font.size = Pt(8.5)
    r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = mp0.add_run("McCormick & Company, Incorporated")
    r0b.bold = True
    r0b.font.name = "Calibri"
    r0b.font.size = Pt(14.5)
    r0b.font.color.rgb = RGB_WHITE

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(0)
    r1 = mp1.add_run("NYSE: MKC / MKC-V (MKCv)\nConsumer Staples — Spices & Flavors\nNovember 30, 2026")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGB_WHITE

    # Top Split Panel: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    lc, rc = top_tbl.rows[0].cells
    lc.width = Inches(2.75)
    rc.width = Inches(4.35)
    shade_cell(lc, HEX_ALT)
    set_cell_margins(lc, top=40, bottom=40, left=65, right=65)
    set_cell_margins(rc, top=15, bottom=15, left=40, right=15)

    lp = lc.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lp.paragraph_format.line_spacing = 1.08
    kv_items = [
        ("Rating: ", f"{rating.upper()}", RGB_GREEN, True),
        ("Price (Nov 27, 2026): ", f"${curr_px:.2f} (MKC-V: $49.84)", RGB_DARK, True),
        ("12M Price Target: ", f"${tgt_rnd:.2f} ({imp_ret*100:+.1f}%)", RGB_NAVY, True),
        ("Annualized Div. Yield: ", "3.87% ($1.92/sh; 40-Yr Streak)", RGB_DARK, False),
        ("Total Return Potential: ", f"{(imp_ret + 1.92/curr_px)*100:+.1f}%", RGB_GREEN, True),
        ("52-Week Range: ", "$43.25 – $72.41", RGB_DARK, False),
        ("Market Cap (TSM): ", f"${mcap/1000:.2f}B (269.8M sh)", RGB_DARK, False),
        ("Enterprise Value: ", f"${ev/1000:.2f}B (incl. $584M NCI)", RGB_DARK, False),
        ("Net Debt / FY26E Adj. EBITDA: ", f"{ws_bs['F47'].value:.2f}x", RGB_DARK, False),
        ("WACC / Terminal g / Exit: ", f"{wacc_v*100:.2f}% / {tg_v*100:.2f}% / 13.0x", RGB_DARK, False),
    ]
    for k, v, col_rgb, is_b in kv_items:
        rk = lp.add_run(k)
        rk.bold = True
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.font.color.rgb = RGB_DARK
        rv = lp.add_run(v + "\n")
        rv.bold = is_b
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.font.color.rgb = col_rgb

    lp2 = lc.add_paragraph()
    lp2.paragraph_format.space_before = Pt(2)
    lp2.paragraph_format.space_after = Pt(0)
    lp2.paragraph_format.line_spacing = 1.05
    ra = lp2.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nReview Date: 2026-11-30 | DRAFT — INTERNAL REVIEW ONLY")
    ra.font.name = "Calibri"
    ra.font.size = Pt(7.2)
    ra.font.color.rgb = RGB_GREY

    rp_c = rc.paragraphs[0]
    rp_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_c.paragraph_format.space_after = Pt(1)
    rp_c.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    rp_s = rc.add_paragraph()
    rp_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_s.paragraph_format.space_after = Pt(0)
    rs1 = rp_s.add_run("Figure 1: 24M Indexed Stock Performance vs. XLP & S&P 500 (Yahoo Finance, Nov 27, 2026).")
    rs1.italic = True
    rs1.font.name = "Calibri"
    rs1.font.size = Pt(7.1)
    rs1.font.color.rgb = RGB_GREY

    # Section Bar Headline
    hb = doc.add_table(rows=1, cols=1)
    hb.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hb.rows[0].cells[0]
    shade_cell(hc, HEX_SUB)
    set_cell_margins(hc, top=30, bottom=30, left=70, right=70)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(0)
    hr1 = hp1.add_run("INITIATING COVERAGE — BUY ($67.00 PT) | DEEP STANDALONE VALUE MISPRICED ON UNILEVER RMT OVERHANG")
    hr1.bold = True
    hr1.font.name = "Calibri"
    hr1.font.size = Pt(9.0)
    hr1.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets (tight dense tearsheet fit)
    p1_bullets = [
        ("Standalone Flavor Franchise Deeply Dislocated (-53.7% Off Peak): ",
         "We initiate coverage of McCormick & Company (MKCv / NYSE: MKC) with a Buy rating and $67.00 12M target (+34.9% price upside; +38.8% total return incl. 3.87% yield). At $49.66 (11.1x FY27E EV/EBITDA, 15.4x GAAP P/E vs. 26x–30x historical P/E), shares have been penalized on leverage/dilution anxiety around the pending March 31, 2026 Unilever Foods RMT ($15.7B cash; 35% MKC / 65% Unilever split) — pricing MKC near standalone Bear Case ($44.03)."),
        ("McCormick de Mexico 75% Consolidation Resets Revenue & Margin Base: ",
         "Closed Jan 2, 2026 ($750M cash), the incremental 25% buyout consolidated a >$1.2B Mexican leader (+$655.4M 9M FY26 sales; +190 bps Q3 gross margin). Despite $226.6M 9M special charges ($152M Unilever fees + $43.1M impairment) and an $866.8M remeasurement gain, underlying 9M Adjusted EBIT jumped +23.8% YoY to $962.5M, pacing FY26E revenue to $7,905M (+15.6%) and Adjusted EPS to $3.13 [ASSUMPTION]."),
        ("Flavor Solutions B2B Mix Shift Unrecognized in Multiple: ",
         "Representing ~40% of sales, Flavor Solutions expanded Adjusted EBIT margins +380 bps from 10.1% (FY23A) to 13.9% (9M FY26A) via technical flavors (FONA) and bulk pruning, yet MKC trades at 11.1x NTM EV/EBITDA vs. 14.1x 60/40 Food/Flavors peer mix (pure-play flavor peers GIVN.SW/SY1.DE/IFF at 20.9x median)."),
        ("Asymmetric Risk/Reward Anchored by 40-Year Dividend Aristocrat Cash Flow: ",
         "Our standalone blend (50% DCF Perp $70.10 / 25% DCF Exit $68.17 / 25% Comps $60.05) yields $67.11 ($67.00 rounded), supported by $68.06 probability-weighted expected value (Bear $44.03 / Base $67.11 / Bull $93.97) with SBC expensed and $583.8M NCI deducted."),
    ]
    for pref, body in p1_bullets:
        add_rich_paragraph(doc, body, size=7.9, space_after=2.0, bold_prefix=pref, bullet="■")

    # Page 1 Summary Financials Table (FY24A, FY25A, FY26E, FY27E, FY28E -> Cols 3, 4, 6, 7, 8)
    p1_cols = [3, 4, 6, 7, 8]
    p1_hdrs = ["Summary Financials ($M, except per-share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Net Sales ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBIT ($M)"] + [fmt_m(ws_is.cell(37, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M; SBC Expensed)"] + [fmt_m(ws_is.cell(35, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(29, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EPS ($)"] + [fmt_px(ws_is.cell(42, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(41, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (x, @ $49.66)"] + [fmt_x(ev / ws_is.cell(35, c).value) for c in p1_cols],
        ["P / Adjusted EPS (x, @ $49.66)"] + [fmt_x(curr_px / ws_is.cell(42, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, font_size=7.1, highlight_rows={0, 6, 9},
        source="FY2025 10-K, Q3 FY2026 10-Q, MKCv_Financial_Model_2026-11-30.xlsx. 'A' = Actual; 'E' = Standalone Draft Estimates [ASSUMPTION]."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')

    toc_roadmap = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating, Target Price, Figure 1 & Summary Financials"],
        ["Section 1", "Investment Thesis, Key Catalysts & Comprehensive Risk Assessment"],
        ["Section 2", "Company 101 — Business Overview, History, Management, Products, GTM, Industry & Competition"],
        ["Section 3", "Financial Analysis, Standalone Projections (FY2026E–FY2031E) & Scenario Analysis"],
        ["Section 4", "Valuation Analysis — WACC, DCF (Perpetuity & Exit), 10-Peer Comps & Football Field"],
        ["Appendix A", "Extended Consolidated Financial Model Statements (Balance Sheet & Cash Flow Statement)"],
        ["Appendix B", "Data Sources & Primary Filing References (Clickable SEC EDGAR Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft & Analyst Sign-Off Block)"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], toc_roadmap, font_size=8.8, right_align_from=2,
                     caption="Report Navigation & Coverage Roadmap")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)

    add_section_heading(doc, "1.1 Core Investment Thesis — Five Quantified Pillars", level=2)
    thesis_pillars = [
        ("Pillar 1 — Extreme Multi-Year Valuation Compression Creates Asymmetric Entry: ",
         "At $49.66 (November 27, 2026 close), McCormick has retreated 53.7% from its March 2022 peak ($107.35) and trades at 11.1x FY2027E GAAP EV/EBITDA and 15.4x FY2027E GAAP P/E — a massive de-rating from its 10-year pre-2023 historical average of 26x–30x forward P/E. Crucially, the market now values McCormick almost identically to slow-growth center-of-store packaged food peers (9.5x median EV/EBITDA), effectively pricing in a near-Bear-Case standalone scenario ($44.03) and offering a +34.9% capital appreciation pathway (+38.8% total return including the 3.87% dividend yield) to our $67.00 standalone target."),
        ("Pillar 2 — Highly Accretive 75% Consolidation of McCormick de Mexico: ",
         "On January 2, 2026, McCormick paid $750.0M in cash to Grupo Herdez for an incremental 25% interest in McCormick de Mexico, raising its stake from 50% to a 75% controlling interest (Q3 FY2026 Form 10-Q, Note 2). Previously accounted for via the equity method ($1,233.3M unconsolidated FY2025 sales; FY2025 10-K Note 4), full consolidation added $655.4M in 9M FY2026 revenue, lifted Q3 gross margin +190 bps YoY to 39.3%, and established a high-growth Latin American scale platform. Our standalone model projects FY2026E consolidated net sales of $7,905.0M (+15.6% YoY, squarely within management's 13%–17% guidance) and Adjusted EBIT of $1,319.3M (+20.6% YoY) [ASSUMPTION]."),
        ("Pillar 3 — Flavor Solutions Margin Engine Deserves Partial Specialty-Flavor Re-Rating: ",
         "McCormick's B2B Flavor Solutions segment (~40% of consolidated revenue) has delivered a textbook structural margin transformation, expanding Adjusted EBIT margins from 10.1% (FY2023A) to 12.4% (FY2025A) and 13.9% (9M FY2026A) through clean-label technical flavor growth (FONA International) and pruning of low-margin bulk coatings. Pure-play specialty flavor peers (Givaudan, Symrise, IFF) command a 20.9x median NTM EV/EBITDA; even applying a conservative 50/50 blend of overall 10-peer median (11.6x) and 60/40 segment-mix peer multiples (14.1x) implies 12.8x EV/EBITDA ($60.05/sh) — still well above current market pricing."),
        ("Pillar 4 — Standalone Deleveraging & 40-Year Dividend Aristocrat Cash Compounding: ",
         "Despite funding the $750M Mexico acquisition with short-term commercial paper ($5,018.2M Q3 FY2026 gross debt; 3.02x Net Debt / LTM Adjusted EBITDA), McCormick's highly cash-generative standalone model produces $986M–$1,317M in annual Levered FCF across FY2027E–FY2031E [ASSUMPTION]. This funds both McCormick's 40th consecutive annual dividend increase ($1.92/sh annualized, growing ~5.5%/yr) and rapid standalone deleveraging to 2.52x Net Debt/EBITDA in FY2027E and 1.34x by FY2031E."),
        ("Pillar 5 — Unilever Foods RMT Overhang Resolution Acts as Major H1 2027 Catalyst: ",
         "The primary driver of MKC's 2026 selloff is uncertainty around the March 31, 2026 Unilever Foods Reverse Morris Trust agreement ($15.7B cash payment; 35% MKC / 65% Unilever shareholder split; $171.2M 9M FY2026 deal fees). Because both MKC-V voting and MKC non-voting shareholders hold statutory voting rights on the merger (FY2025 10-K Note 13), upcoming Form S-4 disclosures and the H1 2027 shareholder vote create a favorable binary resolution: either audited financials confirm compelling cost synergies or shareholders reject dilutive terms, returning focus to our $67.00 standalone intrinsic value."),
    ]
    for pref, body in thesis_pillars:
        add_rich_paragraph(doc, body, size=9.3, space_after=4.5, bold_prefix=pref)

    add_chart(doc, "chart_15_scenarios_revenue_ebit.png",
              "Figure 15 - Bear / Base / Bull Scenario Valuation Comparison ($/Share)",
              "MKCv_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; verified Case 1/2/3 runs) [ASSUMPTION].")

    add_section_heading(doc, "1.2 Disconfirming Evidence & Principal Investment Risks", level=2)
    add_rich_paragraph(
        doc,
        "In accordance with institutional research objectivity standards, we weigh meaningful disconfirming evidence against our Buy thesis: (i) Consumer segment volume/mix slipped -1.1% YoY in Q3 FY2026 as +2.2% pricing met heightened retail price elasticity and private-label substitution; (ii) pending Unilever Foods RMT financing ($15.7B bridge commitment, $2.0B Term Loan) could push pro forma combined leverage above 4.0x–4.5x EBITDA if closed, risking credit-rating pressure and multi-year integration drag; and (iii) refinancing low-coupon legacy notes (3.40% due Aug 2027, 2.50% due 2030, 1.85% due 2031) at ~6.0% marginal yields creates an ongoing interest expense headwind. Full 12-risk assessment details appear in Section 2.9 below.",
        size=9.3, space_after=5
    )

    add_chart(doc, "chart_14_deleveraging_net_debt_ebitda.png",
              "Figure 14 - Standalone Net Debt & Deleveraging Trajectory (FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, MKCv_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Prose Verbatim Converted to DOCX Styles + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & COMPETITION", level=1)

    t1_text = TASK1_MD.read_text(encoding="utf-8")
    # Strip header block before "## 1. COMPANY OVERVIEW" and strip trailing Data Sources (placed in Appendix B)
    idx_start = t1_text.find("## 1. COMPANY OVERVIEW")
    idx_end = t1_text.find("## 10. DATA SOURCES")
    t1_body = t1_text[idx_start:idx_end if idx_end != -1 else len(t1_text)]

    # Inject inline Company 101 charts at relevant subsections
    t1_charts = {
        "3. MANAGEMENT TEAM": (
            "chart_18_ownership_voting_structure.png",
            "Figure 18 - Dual-Class Capital Structure & Voting Ownership (2026 DEF 14A)",
            "McCormick 2026 DEF 14A (filed Feb 18, 2026) & Q3 FY2026 Form 10-Q."
        ),
        "4. PRODUCTS": (
            "chart_06_product_category_mix_fy25.png",
            "Figure 6 - Disaggregated 8-Category Product Portfolio Mix (FY2025A)",
            "McCormick FY2025 Form 10-K Note 15."
        ),
        "5. CUSTOMERS": (
            "chart_05_segment_ebit_margin_trajectory.png",
            "Figure 5 - Segment Adjusted Operating Margin Expansion (FY2023A-9M FY2026A)",
            "McCormick FY2025 Form 10-K Note 15 & Q3 FY2026 Form 10-Q Note 12."
        ),
        "7. COMPETITIVE LANDSCAPE": (
            "chart_17_peer_margin_benchmarking.png",
            "Figure 17 - Profitability Benchmarking: MKCv vs. Global Food & Flavors Peers",
            "Yahoo Finance market close Nov 27, 2026 & MKCv_Financial_Model_2026-11-30.xlsx."
        ),
        "8. MARKET OPPORTUNITY": (
            "chart_16_global_flavor_tam.png",
            "Figure 16 - Global Flavor & Condiment Addressable Market vs. McCormick Scale",
            "Industry market-sizing estimates [ASSUMPTION] & MKC FY2026E draft model."
        ),
    }
    render_markdown_section(doc, t1_body, chart_hooks=t1_charts)

    # Also embed Figure 7 Dual-Class Parity right at end of Company 101
    add_chart(doc, "chart_07_voting_vs_nonvoting_parity.png",
              "Figure 7 - Dual-Class Share Price Parity (NYSE: MKC vs. MKC-V, 24 Months)",
              "Yahoo Finance daily closes for MKC & MKC-V (Nov 27, 2024 - Nov 27, 2026); Q3 FY2026 Form 10-Q.")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (Extracted from Excel)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_section_heading(doc, "3.1 Historical Performance & FY2026E Consolidation Bridge", level=2)
    add_rich_paragraph(
        doc,
        "Between FY2023A and FY2025A, McCormick navigated post-inflationary retail elasticity and global supply chain normalization, growing consolidated net sales at a steady +1.3% 2-year CAGR from $6,662.2M to $6,840.3M while expanding GAAP Operating Income +11.2% from $963.0M (14.5% margin) to $1,070.8M (15.7% margin) and GAAP Diluted EPS from $2.52 to $2.93 (FY2025 Form 10-K). In FY2026, two structural events reshape reported financials: (1) the January 2, 2026 consolidation of 75%-owned McCormick de Mexico lifts LTM Q3 FY2026A net sales to $7,685.7M (+12.4% vs. FY25A) and drives our Base Case FY2026E forecast of $7,905.0M (+15.6% YoY, squarely within management's 13%–17% guidance); and (2) $226.6M of 9M FY2026 special charges ($152.0M Unilever Foods deal costs + $43.1M Malaysia ag-tech impairment) depress FY2026E GAAP EBIT to $1,044.3M (13.2% margin), masking robust Non-GAAP Adjusted EBIT of $1,319.3M (16.7% margin, +20.6% YoY) and Adjusted Diluted EPS of $3.13 (top of management's $3.05–$3.13 guidance) [ASSUMPTION].",
        size=9.3, space_after=5
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Consolidated Net Sales & YoY Growth (FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, MKCv_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY23A..FY31E — 9 annual cols for dense clean fit!)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    is_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value for c in ann_cols]
    is_rows = [
        ["Net Sales"] + [fmt_m(ws_is.cell(5, c).value) for c in ann_cols],
        ["YoY Growth %"] + ["—" if c == 2 else fmt_pct(ws_is.cell(6, c).value) for c in ann_cols],
        ["Cost of Goods Sold"] + [fmt_m(ws_is.cell(7, c).value) for c in ann_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(8, c).value) for c in ann_cols],
        ["Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in ann_cols],
        ["SG&A Expense (incl. R&D & SBC)"] + [fmt_m(ws_is.cell(10, c).value) for c in ann_cols],
        ["Special Charges"] + [fmt_m(ws_is.cell(12, c).value) for c in ann_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(13, c).value) for c in ann_cols],
        ["GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(14, c).value) for c in ann_cols],
        ["Interest Expense"] + [fmt_m(ws_is.cell(15, c).value) for c in ann_cols],
        ["Other Income, Net"] + [fmt_m(ws_is.cell(16, c).value) for c in ann_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(18, c).value) for c in ann_cols],
        ["Income from Unconsolidated Ops."] + [fmt_m(ws_is.cell(21, c).value) for c in ann_cols],
        ["Less: Net Income to NCI (25% Mex.)"] + [fmt_m(ws_is.cell(23, c).value) for c in ann_cols],
        ["GAAP Net Income to McCormick"] + [fmt_m(ws_is.cell(24, c).value) for c in ann_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(29, c).value) for c in ann_cols],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(35, c).value) for c in ann_cols],
        ["Memo: Non-GAAP Adjusted EBIT"] + [fmt_m(ws_is.cell(37, c).value) for c in ann_cols],
        ["Memo: Non-GAAP Adjusted EBITDA"] + [fmt_m(ws_is.cell(39, c).value) for c in ann_cols],
        ["Memo: Non-GAAP Adjusted EPS ($)"] + [fmt_px(ws_is.cell(42, c).value) for c in ann_cols],
        ["Cash Dividends Paid / Share ($)"] + [fmt_px(ws_is.cell(30, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows, font_size=7.0, highlight_rows={0, 3, 7, 14, 15, 19},
        caption="Table 1 - Consolidated Income Statement & GAAP-to-Non-GAAP Reconciliation (FY2023A-FY2031E)",
        source="FY2025 Form 10-K, Q3 FY2026 Form 10-Q, MKCv_Financial_Model_2026-11-30.xlsx (Income Statement tab). D&A and SBC are embedded inside COGS/SG&A; SBC remains expensed in all EBIT/EBITDA lines [ASSUMPTION]."
    )

    add_section_heading(doc, "3.2 Projection Assumptions — Segments, Geography & Margin Expansion", level=2)
    add_rich_paragraph(
        doc,
        "Following FY2026E's Mexico-driven step-up ($7,905.0M), our Base Case projects standalone organic consolidated revenue compounding at +3.4% annually from FY2026E to FY2031E ($9,364.4M) — deliberately conservative relative to management's 4%–6% long-term algorithm (which assumes ~1/3 contribution from future bolt-on M&A) [ASSUMPTION]. Consumer grows +3.0%–3.3% annually on pricing discipline, digital brand marketing, and LATAM/APAC recovery, while Flavor Solutions grows +3.5%–4.0% on clean-label technical flavor wins. Gross margin expands gradually from 39.1% (FY2026E) to 40.6% (FY2031E) (+30 bps/year via CCI productivity and Flavor Solutions mix), while SG&A leverages -80 bps from 22.6% to 21.8% and special charges normalize to $15M–$20M/year standalone, lifting GAAP EBIT margin to 18.6% (GAAP EBITDA margin 22.1%) by FY2031E [ASSUMPTION].",
        size=9.3, space_after=5
    )

    # Revenue by Segment & Geography Table
    rev_hdrs = ["Segment & Geographic Mix ($M)"] + [ws_rev.cell(4, c).value for c in ann_cols]
    rev_rows = [
        ["Consumer Segment"] + [fmt_m(ws_rev.cell(6, c).value) for c in ann_cols],
        ["Flavor Solutions Segment"] + [fmt_m(ws_rev.cell(8, c).value) for c in ann_cols],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev.cell(10, c).value) for c in ann_cols],
        ["Americas (incl. U.S. & Mexico)"] + [fmt_m(ws_rev.cell(28, c).value) for c in ann_cols],
        ["EMEA"] + [fmt_m(ws_rev.cell(29, c).value) for c in ann_cols],
        ["APAC (incl. China)"] + [fmt_m(ws_rev.cell(30, c).value) for c in ann_cols],
        ["Geography Check (= 0.0)"] + [fmt_m(ws_rev.cell(32, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows, font_size=7.1, highlight_rows={2, 6},
        caption="Table 2 - Revenue Model by Operating Segment & Geographic Region (FY2023A-FY2031E)",
        source="FY2025 Form 10-K Note 15, Q3 FY2026 Form 10-Q Note 12, MKCv_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Operating Segment (Stacked Area, FY2023A-FY2031E) [CORE]",
              "FY2025 Form 10-K Note 15, Q3 FY2026 Form 10-Q Note 12, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Consolidated Net Sales by Geographic Region (Stacked Bar, FY2023A-FY2031E) [CORE]",
              "FY2025 Form 10-K Note 15, Q3 FY2026 Form 10-Q Note 12, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_08_gross_margin_trajectory.png",
              "Figure 8 - GAAP Gross Profit & Gross Margin Expansion (FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_ebit_ebitda_margins.png",
              "Figure 9 - GAAP vs. Adjusted EBIT & EBITDA Margins (SBC Expensed, FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_and_dividend_aristocrat.png",
              "Figure 10 - Adjusted Diluted EPS & Dividend Aristocrat DPS Trajectory (FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Income Statement tab [ASSUMPTION].")

    add_section_heading(doc, "3.3 Cash Flow Generation, Working Capital & Debt Maturity Profile", level=2)
    add_rich_paragraph(
        doc,
        "McCormick exhibits durable cash conversion anchored by low capital intensity (CapEx 3.2%–3.4% of revenue) and an active Supply Chain Financing (SCF) payables program ($447.7M at August 31, 2026 vs. $332.1M at FY2025; Q3 FY2026 10-Q Note 1) that keeps Cash Conversion Cycle near ~30–34 days despite long global spice inventory lead times (DIO ~103–110 days). After FY2026E's elevated deal costs and $729.9M net cash outflow for McCormick de Mexico, Levered FCF rebounds strongly from $604.7M (FY2026E) to $985.8M (FY2027E, 12.1% FCF margin) and $1,316.7M by FY2031E (14.1% FCF margin) [ASSUMPTION]. Standalone refinancing priorities center on retiring $1,340.2M of commercial paper and refinancing $750.0M of 3.40% Senior Notes due August 15, 2027.",
        size=9.3, space_after=5
    )

    add_chart(doc, "chart_11_fcf_and_conversion.png",
              "Figure 11 - Operating Cash Flow, CapEx & Levered Free Cash Flow (FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_12_working_capital_cycle.png",
              "Figure 12 - Working Capital Efficiency & Cash Conversion Cycle (FY2023A-FY2031E)",
              "FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_schedule.png",
              "Figure 13 - Standalone Debt Maturity Schedule (Post-Feb 2026 4.15% Issuance)",
              "FY2025 Form 10-K Note 5 & Q3 FY2026 Form 10-Q Note 4.")

    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    scen_hdrs = ["Scenario", "Prob.", "FY26-31 Rev CAGR", "FY31E EBIT Mgn", "DCF Perp ($)", "Blended Target ($)", "Weighted Contrib.", "Key Assumptions / Triggers"]
    scen_rows = []
    for r in range(22, 26):
        scen_rows.append([
            str(ws_v.cell(r, 1).value),
            fmt_pct(ws_v.cell(r, 2).value),
            "—" if r == 25 else fmt_pct(ws_v.cell(r, 3).value),
            "—" if r == 25 else fmt_pct(ws_v.cell(r, 4).value),
            fmt_px(ws_v.cell(r, 5).value),
            fmt_px(ws_v.cell(r, 6).value),
            fmt_pct(ws_v.cell(r, 7).value) if r == 25 else fmt_px(ws_v.cell(r, 7).value),
            str(ws_v.cell(r, 8).value),
        ])
    add_styled_table(
        doc, scen_hdrs, scen_rows, font_size=7.6, highlight_rows={1, 3},
        caption="Table 3 - Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value",
        source="MKCv_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; BS Check = $0.00 across all 3 cases) [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (WACC, DCF, 10-Peer Comps, Football Field)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "4.1 Gross-Capitalization WACC Build (7.59%)", level=2)
    wacc_hdrs = ["WACC Component", "Symbol", "Value", "Source / Institutional Methodology"]
    wacc_rows = []
    for r in [6, 7, 8, 9, 10, 13, 14, 15, 16, 20, 21, 23, 24, 25, 30]:
        val = ws_w.cell(r, 3).value
        unit = ws_w.cell(r, 4).value
        if unit == "%":
            vstr = f"{val*100:.2f}%"
        elif unit == "$M":
            vstr = fmt_m(val)
        else:
            vstr = f"{val:.4f}"
        wacc_rows.append([str(ws_w.cell(r, 1).value), str(ws_w.cell(r, 2).value), vstr, str(ws_w.cell(r, 5).value)])
    add_styled_table(
        doc, wacc_hdrs, wacc_rows, font_size=7.8, highlight_rows={4, 8, 11, 14}, right_align_from=2,
        caption="Table 4 - Gross-Capitalization WACC Build (As of Market Close November 27, 2026)",
        source="MKCv_Financial_Model_2026-11-30.xlsx (WACC tab), Yahoo Finance (^TNX, 5Y monthly beta), Q3 FY2026 Form 10-Q."
    )

    add_section_heading(doc, "4.2 Discounted Cash Flow (DCF) Valuation — EOY Discounting", level=2)
    add_rich_paragraph(
        doc,
        "Because McCormick's fiscal year closes November 30, 2026, our 5-year explicit DCF spans FY2027E–FY2031E using End-of-Year (EOY) discounting (t = 1.0 to 5.0) at our 7.59% WACC, keeping Stock-Based Compensation strictly expensed in GAAP EBIT and UFCF. Under Base Case Perpetuity Growth (g = 2.50%), PV of explicit 5Y UFCFs totals $4,932.3M and PV of Terminal Value totals $19,178.6M (79.5% of $24,110.9M EV). Consistent with institutional discipline, we explicitly disclose this 79.5% TV concentration (natural for a low-WACC perpetual staples franchise over a 5-year window) rather than tuning WACC or g, and cross-check directly against Exit Multiple DCF ($68.17 at 13.0x FY31E EBITDA; implied perpetuity exit multiple is 13.4x). Deducting $5,018.2M gross debt and $583.8M NCI (25% Grupo Herdez Mexico stake) and adding $331.1M cash and $71.4M remaining affiliate investments yields $18,911.4M equity value, or $70.10/sh (+41.2%) on 269.77M TSM diluted shares.",
        size=9.3, space_after=5
    )

    # DCF UFCF Table
    dcf_hdrs = ["DCF Explicit UFCF Schedule ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR"]
    dcf_rows = [
        ["Net Sales"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(2, 8)] + [fmt_pct(ws_dcf.cell(27, 8).value)],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(28, c).value) for c in range(2, 8)] + [fmt_pct(ws_dcf.cell(28, 8).value)],
        ["Less: Cash Taxes on EBIT"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(2, 8)] + ["—"],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(2, 8)] + ["—"],
        ["Plus: D&A"] + [fmt_m(ws_dcf.cell(33, c).value) for c in range(2, 8)] + ["—"],
        ["Less: Capital Expenditures"] + [fmt_m(ws_dcf.cell(35, c).value) for c in range(2, 8)] + ["—"],
        ["Plus/(Less): Working Capital CF"] + [fmt_m(ws_dcf.cell(36, c).value) for c in range(2, 8)] + ["—"],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(37, c).value) for c in range(2, 8)] + [fmt_m(ws_dcf.cell(37, 8).value)],
        ["EOY Discount Factor (@ 7.59%)"] + ["—"] + [f"{ws_dcf.cell(40, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["Present Value of Explicit UFCF"] + ["—"] + [fmt_m(ws_dcf.cell(41, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf.cell(41, 8).value)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows, font_size=7.4, highlight_rows={3, 7, 9},
        caption="Table 5 - 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E-FY2031E, EOY Discounting)",
        source="MKCv_Financial_Model_2026-11-30.xlsx (DCF tab, linked live to Income Statement & Cash Flow Statement) [ASSUMPTION]."
    )

    # DCF Bridge Table
    br_hdrs = ["Enterprise-to-Equity Valuation Bridge ($M except per-share)", "Perpetuity Growth (2.50% g)", "Exit Multiple (13.0x EBITDA)"]
    br_rows = []
    for r, fn in [
        (45, fmt_m), (46, fmt_m), (47, fmt_m), (48, fmt_m), (49, fmt_pct),
        (50, fmt_m), (52, fmt_m), (53, fmt_m), (54, fmt_m), (55, fmt_m),
        (56, fmt_px), (57, fmt_pct), (58, fmt_x), (59, fmt_x)
    ]:
        br_rows.append([str(ws_dcf.cell(r, 1).value), fn(ws_dcf.cell(r, 3).value), fn(ws_dcf.cell(r, 4).value)])
    add_styled_table(
        doc, br_hdrs, br_rows, font_size=7.8, highlight_rows={3, 9, 10, 11},
        caption="Table 6 - DCF Enterprise-to-Equity Value Bridge (Perpetuity Growth & Exit Multiple Cross-Check)",
        source="MKCv_Financial_Model_2026-11-30.xlsx (DCF tab; Q3 FY2026 10-Q bridge incl. $583.8M NCI) [ASSUMPTION]."
    )

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 - DCF Perpetuity Sensitivity Matrix: WACC vs. Terminal Growth g ($/sh) [CORE]",
              "MKCv_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity grid; center = $70.10) [ASSUMPTION].",
              width_in=5.5)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 20 - DCF Perpetuity Enterprise-to-Equity Value Bridge ($M)",
              "MKCv_Financial_Model_2026-11-30.xlsx (DCF tab) [ASSUMPTION].")

    add_section_heading(doc, "4.3 Comparable Company Analysis — Global Food & Specialty Flavors", level=2)
    # 10-Peer Table + Mandatory 5-Row Statistical Summary + Sub-Sector Medians + MKCv
    c_hdrs = ["Company", "Ticker", "Sub-Sector", "Mkt Cap ($M)", "EV ($M)", "Gross Mgn", "EBITDA Mgn", "EV/NTM Rev", "EV/NTM EBITDA", "NTM P/E"]
    c_rows = []
    for r in list(range(5, 15)) + [16, 17, 18, 19, 20, 22, 23, 24, 26]:
        is_stat = r >= 16 and r != 26
        c_rows.append([
            str(ws_c.cell(r, 1).value),
            "—" if is_stat else str(ws_c.cell(r, 2).value),
            "—" if is_stat else str(ws_c.cell(r, 3).value),
            "—" if is_stat else f"${ws_c.cell(r, 5).value:,.0f}",
            "—" if is_stat else f"${ws_c.cell(r, 6).value:,.0f}",
            fmt_pct(ws_c.cell(r, 8).value),
            fmt_pct(ws_c.cell(r, 9).value),
            fmt_x(ws_c.cell(r, 11).value),
            fmt_x(ws_c.cell(r, 12).value),
            fmt_x(ws_c.cell(r, 13).value),
        ])
    add_styled_table(
        doc, c_hdrs, c_rows, font_size=7.0, highlight_rows={12, 17, 18}, right_align_from=3,
        caption="Table 7 - Global Packaged Food & Specialty Flavors Trading Comparables (USD, Market Close Nov 27, 2026)",
        source="Yahoo Finance market close November 27, 2026 (EUR/USD 1.0972, CHF/USD 1.1983), SEC filings, MKCv_Financial_Model_2026-11-30.xlsx (Comparable Companies tab)."
    )

    add_chart(doc, "chart_30_comps_margin_vs_multiple_scatter.png",
              "Figure 21 - Peer Valuation Map: EBITDA Margin vs. NTM EV/EBITDA (Food vs. Flavors)",
              "Yahoo Finance market close Nov 27, 2026 & Comparable Companies tab.")
    add_chart(doc, "chart_31_peer_ev_ebitda_bar.png",
              "Figure 22 - NTM EV/EBITDA Peer Multiples: MKCv vs. Global Food & Flavors Universe",
              "Yahoo Finance market close Nov 27, 2026 & Comparable Companies tab.")

    add_section_heading(doc, "4.4 Blended Valuation Summary, Football Field & Catalysts", level=2)
    v_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Return vs. $49.66"]
    v_rows = []
    for r in [6, 7, 8, 9, 10, 11]:
        v_rows.append([
            str(ws_v.cell(r, 1).value),
            "—" if r == 11 else fmt_px(ws_v.cell(r, 2).value),
            fmt_px(ws_v.cell(r, 3).value),
            "—" if r == 11 else fmt_px(ws_v.cell(r, 4).value),
            "—" if r == 11 else fmt_pct(ws_v.cell(r, 5).value),
            fmt_px(ws_v.cell(r, 3).value if r == 11 else ws_v.cell(r, 6).value),
            fmt_pct(ws_v.cell(r, 7).value),
        ])
    add_styled_table(
        doc, v_hdrs, v_rows, font_size=7.8, highlight_rows={4, 5},
        caption="Table 8 - Blended 12-Month Price Target Reconciliation (50% DCF Perp / 25% DCF Exit / 25% Comps)",
        source="MKCv_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Rating: Buy >= +15.0% threshold) [ASSUMPTION]."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 23 - McCormick & Company (MKCv) Valuation Football Field ($/Share) [CORE]",
              "MKCv_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Current $49.66, Target $67.00) [ASSUMPTION].")

    # Key Catalysts from Task 3
    t3_text = TASK3_MD.read_text(encoding="utf-8")
    idx_cat = t3_text.find("## 7. KEY CATALYSTS")
    if idx_cat != -1:
        render_markdown_section(doc, t3_text[idx_cat:])

    # =========================================================================
    # APPENDIX A: EXTENDED CONSOLIDATED FINANCIAL STATEMENTS (BS & CF)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A — EXTENDED BALANCE SHEET & CASH FLOW MODEL", level=1)

    # Balance Sheet Table
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in ann_cols]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in ann_cols],
        ["Trade Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(7, c).value) for c in ann_cols],
        ["Inventories, Net"] + [fmt_m(ws_bs.cell(8, c).value) for c in ann_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in ann_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_m(ws_bs.cell(12, c).value) for c in ann_cols],
        ["Goodwill & Intangibles, Net"] + [fmt_m(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value) for c in ann_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(17, c).value) for c in ann_cols],
        ["Short-Term Borrowings & Curr. LTD"] + [fmt_m(ws_bs.cell(20, c).value + ws_bs.cell(21, c).value) for c in ann_cols],
        ["Trade Accounts Payable"] + [fmt_m(ws_bs.cell(22, c).value) for c in ann_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(24, c).value) for c in ann_cols],
        ["Long-Term Debt"] + [fmt_m(ws_bs.cell(26, c).value) for c in ann_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(30, c).value) for c in ann_cols],
        ["McCormick Shareholders' Equity"] + [fmt_m(ws_bs.cell(37, c).value) for c in ann_cols],
        ["Non-Controlling Interests (25% Mex.)"] + [fmt_m(ws_bs.cell(38, c).value) for c in ann_cols],
        ["TOTAL LIABILITIES & EQUITY"] + [fmt_m(ws_bs.cell(41, c).value) for c in ann_cols],
        ["Balance Sheet Check (= $0.0)"] + [fmt_m(ws_bs.cell(42, c).value) for c in ann_cols],
        ["Total Gross Debt"] + [fmt_m(ws_bs.cell(45, c).value) for c in ann_cols],
        ["Net Debt / Adjusted EBITDA (x)"] + [fmt_x(ws_bs.cell(47, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, font_size=6.9, highlight_rows={6, 11, 14, 15},
        caption="Table A1 - Consolidated Balance Sheet & Leverage Summary (FY2023A-FY2031E)",
        source="FY2025/FY2024 Form 10-Ks, Q3 FY2026 Form 10-Q, MKCv_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = $0.00 every year) [ASSUMPTION]."
    )

    # Cash Flow Table
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value for c in ann_cols]
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in ann_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in ann_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in ann_cols],
        ["Remeasurement Gain (Non-Cash)"] + [fmt_m(ws_cf.cell(9, c).value) for c in ann_cols],
        ["Net Working Capital & Other Op."] + [fmt_m(sum(ws_cf.cell(r, c).value or 0.0 for r in range(10, 17))) for c in ann_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(17, c).value) for c in ann_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(20, c).value) for c in ann_cols],
        ["Acquisitions, Net of Cash"] + [fmt_m(ws_cf.cell(21, c).value) for c in ann_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(23, c).value) for c in ann_cols],
        ["Net Debt Issuance / (Repayment)"] + [fmt_m(sum(ws_cf.cell(r, c).value or 0.0 for r in (26, 27, 28))) for c in ann_cols],
        ["Dividends Paid (MKC + NCI)"] + [fmt_m((ws_cf.cell(29, c).value or 0.0) + (ws_cf.cell(30, c).value or 0.0)) for c in ann_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf.cell(33, c).value) for c in ann_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(38, c).value) for c in ann_cols],
        ["Levered Free Cash Flow (CFO + CapEx)"] + [fmt_m(ws_cf.cell(41, c).value) for c in ann_cols],
        ["Levered FCF Margin %"] + [fmt_pct(ws_cf.cell(42, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, font_size=6.9, highlight_rows={5, 8, 11, 13},
        caption="Table A2 - Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2023A-FY2031E)",
        source="FY2025 Form 10-K, Q3 FY2026 Form 10-Q, MKCv_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION]."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable SEC EDGAR Hyperlinks)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX B — DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources_list = [
        ("McCormick & Company, Incorporated — FY2025 Form 10-K (Fiscal Year Ended Nov 30, 2025; filed Jan 22, 2026)",
         "https://www.sec.gov/Archives/edgar/data/63754/000006375426000037/mkc-20251130.htm"),
        ("McCormick & Company, Incorporated — FY2024 Form 10-K (Fiscal Year Ended Nov 30, 2024; filed Jan 23, 2025)",
         "https://www.sec.gov/Archives/edgar/data/63754/000006375425000005/mkc-20241130.htm"),
        ("McCormick & Company, Incorporated — Q3 FY2026 Form 10-Q (Nine Months Ended Aug 31, 2026; filed Oct 1, 2026)",
         "https://www.sec.gov/Archives/edgar/data/63754/000006375426000329/mkc-20260831.htm"),
        ("McCormick & Company, Incorporated — 2026 Definitive Proxy Statement (DEF 14A; filed Feb 18, 2026)",
         "https://www.sec.gov/Archives/edgar/data/63754/000006375426000140/mkc-20260217.htm"),
        ("McCormick & Company, Incorporated — Form 8-K (Unilever Foods Merger Agreement; filed Apr 1, 2026)",
         "https://www.sec.gov/Archives/edgar/data/63754/000199937126007382/mkcv_8k-033126.htm"),
        ("McCormick & Company, Incorporated — Form 8-K (Chief Integration Officer Appointment; filed Apr 17, 2026)",
         "https://www.sec.gov/Archives/edgar/data/63754/000006375426000212/mkc-20260415.htm"),
        ("McCormick & Company, Incorporated — Form 8-K ($2.0B Term Loan Facility & Bridge Reduction; filed May 1, 2026)",
         "https://www.sec.gov/Archives/edgar/data/63754/000199937126009633/apollo-8k_043026.htm"),
        ("SEC EDGAR Company Filings Portal — McCormick & Company, Incorporated (CIK 0000063754)",
         "https://www.sec.gov/edgar/browse/?CIK=0000063754"),
        ("Yahoo Finance Market & Comparable Peer Data (MKC, MKC-V, ^GSPC, XLP, ^TNX & 10 Food/Flavors Peers; Close Nov 27, 2026)",
         "https://finance.yahoo.com/quote/MKC"),
    ]
    for idx, (label, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        rn = p.add_run(f"{idx}. {label} — ")
        rn.font.name = "Calibri"
        rn.font.size = Pt(9.0)
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        ("Draft Status Notice: ",
         "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated analytical assistance as of November 30, 2026 and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally."),
        ("Not Investment Advice / No Solicitation: ",
         "This internal draft is provided solely for informational and analytical review purposes and does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security of McCormick & Company, Incorporated (NYSE: MKC / MKC-V) or any peer issuer mentioned herein."),
        ("Data Integrity & Assumption Disclosure: ",
         "All historical financial figures are sourced directly from McCormick & Company's primary SEC EDGAR filings (FY2025 Form 10-K, FY2024 Form 10-K, Q3 FY2026 Form 10-Q, 2026 DEF 14A, and 2026 Form 8-Ks) and verified Yahoo Finance market closes as of November 27, 2026. Forward financial projections, TAM estimates, WACC spreads, and valuation multiples represent illustrative analyst assumptions ([ASSUMPTION]) subject to human review. GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation is strictly expensed across GAAP EBIT and DCF Unlevered Free Cash Flow."),
        ("Rating System Definition: ",
         "Buy: 12-month expected price return >= +15.0%; Hold: -10.0% to +15.0%; Sell: <= -10.0%. Target price ($67.00) reflects standalone intrinsic value (including consolidated 75%-owned McCormick de Mexico) prior to any potential consummation of the pending Unilever Foods Reverse Morris Trust transaction."),
    ]
    for pref, body in disclaimers:
        add_rich_paragraph(doc, body, size=8.8, space_after=4.5, bold_prefix=pref)

    # Review Sign-Off Box
    sign_rows = [
        ["Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Report Draft Date", "November 30, 2026 (Market Close: November 27, 2026)"],
        ["Canonical Model Companion", "research/companies/MKCv/models/MKCv_Financial_Model_2026-11-30.xlsx"],
    ]
    add_styled_table(doc, ["Review Governance Field", "Status / Reference"], sign_rows, font_size=8.5, right_align_from=2)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
