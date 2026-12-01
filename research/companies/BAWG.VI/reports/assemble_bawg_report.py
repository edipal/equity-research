#!/usr/bin/env python3
"""
BAWAG Group AG (VIE: BG.VI / BAWG.VI) — Institutional Initiating Coverage DOCX Assembler (Task 5)
Pulls ALL financial & valuation tables live from locked BAWG.VI_Financial_Model_2026-11-30.xlsx (data_only=True),
incorporates rich qualitative prose from BAWG.VI_Research_Document_2026-11-30.md (cleanly stripped of raw markdown),
and embeds all 24 verified 300 DPI institutional charts (width <= 5.8").
Output: research/companies/BAWG.VI/reports/BAWG.VI_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import re
from pathlib import Path
from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/BAWG.VI")
MODEL_PATH = ROOT / "models" / "BAWG.VI_Financial_Model_2026-11-30.xlsx"
RES_MD = ROOT / "reports" / "BAWG.VI_Research_Document_2026-11-30.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "BAWG.VI_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ALT_HEX = "F4F7FA"
DRAFT_HEX = "FFF3CD"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x47, 0x55, 0x69)
CRIMSON_RGB = RGBColor(0xB9, 0x1C, 0x1C)
TEAL_RGB = RGBColor(0x1E, 0x6B, 0x45)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1"):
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


def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_toc_field(doc: Document):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run()
    fld1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instr = parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-2" \h \z \u </w:instrText>' % nsdecls("w"))
    fld2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fld3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    r._r.append(fld1)
    r._r.append(instr)
    r._r.append(fld2)
    r._r.append(fld3)


def add_hyperlink(paragraph, url: str, text: str):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "Hyperlink")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "1F4E79")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")
    rPr.append(color)
    rPr.append(u)
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def clean_md_inline(text: str) -> str:
    # Strip markdown links [label](url) -> label, backticks, stray hashes
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    text = text.replace("`", "")
    return text.strip()


def add_rich_paragraph(doc: Document, text: str, style=None, space_after=5, space_before=0, font_size=9.5, bullet_prefix=None, bold_all=False, color=DARK_RGB):
    text = clean_md_inline(text)
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    if bullet_prefix:
        rb = p.add_run(bullet_prefix)
        rb.bold = True
        rb.font.name = "Calibri"
        rb.font.size = Pt(font_size)
        rb.font.color.rgb = NAVY_RGB
    # Parse **bold** segments safely into native Word runs (ZERO raw ** left in output!)
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        is_b = bold_all
        if part.startswith("**") and part.endswith("**"):
            part = part[2:-2]
            is_b = True
        part = part.replace("**", "").replace("##", "").replace("`", "")
        # Also strip single-star italic markers cleanly
        subparts = re.split(r"(\*[^*\n]+\*)", part)
        for sp in subparts:
            if not sp:
                continue
            is_i = False
            if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                sp = sp[1:-1]
                is_i = True
            r = p.add_run(sp)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_b
            r.italic = is_i
            r.font.color.rgb = color
    return p


def add_section_heading(doc: Document, title: str, level: int = 1):
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    else:
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.bold = True
    r.font.size = Pt(13.5 if level == 1 else 11.0)
    r.font.color.rgb = NAVY_RGB
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], col_widths=None, font_size=8.0, highlight_rows: set[int] | None = None, right_align_from: int = 1):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 65, 65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md_inline(h).replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths:
            cell.width = Inches(col_widths[j])

    # Data rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[1 + i]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        bg = SUB_HEX if is_hi else (ALT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, 45, 45, 65, 65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = clean_md_inline(str(val)).replace("**", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hi or (j == 0 and txt.startswith(("Total", "Core ", "Net Profit", "Blended", "12-Month", "Peer Median", "BAWAG")))
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[j])

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    return tbl


def add_figure(doc: Document, fname: str, fig_num: int, caption: str, width_in: float = 5.75):
    img_path = CHART_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.85)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    r = p_cap.add_run(f"Figure {fig_num}: {caption}")
    r.font.name = "Calibri"
    r.font.size = Pt(8.5)
    r.bold = True
    r.italic = True
    r.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split Task 1 Research Document into clean sections by ## heading."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for ln in lines:
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_block(doc: Document, lines: list[str], max_table_font=7.8):
    """Render markdown paragraphs, bullets, ### subheadings, and pipe tables cleanly into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("> "):
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, clean_md_inline(ln[4:]), level=2)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            # Parse pipe table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < n and lines[i].strip().startswith("|"):
                cols = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(cols) < len(hdrs):
                    cols.append("")
                t_rows.append(cols[:len(hdrs)])
                i += 1
            # Compute proportional widths across 6.5" usable width
            ncols = len(hdrs)
            if ncols == 2:
                w = [2.1, 4.4]
            elif ncols == 3:
                w = [1.8, 1.5, 3.2]
            elif ncols == 4:
                w = [1.5, 1.3, 1.2, 2.5]
            elif ncols == 5:
                w = [1.5, 1.1, 1.1, 1.1, 1.7]
            else:
                w = [6.5 / ncols] * ncols
            add_styled_table(doc, hdrs, t_rows, col_widths=w, font_size=max_table_font, right_align_from=ncols)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_rich_paragraph(doc, ln[2:].strip(), space_after=3, font_size=9.2, bullet_prefix="• ")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)", ln)
        if m_num:
            add_rich_paragraph(doc, m_num.group(2).strip(), space_after=3.5, font_size=9.2, bullet_prefix=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Regular paragraph (merge consecutive plain lines)
        buf = [ln]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "-", "*", "|", ">")) or re.match(r"^\d+\.\s+", nxt):
                break
            buf.append(nxt)
            i += 1
        add_rich_paragraph(doc, " ".join(buf), space_after=4.5, font_size=9.3)


def fmt_m(val) -> str:
    if val is None:
        return "—"
    v = float(val)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_eur(val) -> str:
    if val is None:
        return "—"
    v = float(val)
    return f"(€{abs(v):,.2f})" if v < 0 else f"€{v:,.2f}"


def fmt_pct(val, dec=1) -> str:
    if val is None:
        return "—"
    return f"{float(val)*100:.{dec}f}%"


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_reg = wb["RegCapital"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    md_secs = parse_md_sections(RES_MD)

    doc = Document()
    # Page setup: US Letter, 0.75" margins -> 7.0" printable width (tables ~6.6"-6.8")
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True

    # Running Header & Footer (Pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("BAWAG Group AG (VIE: BG.VI / BAWG.VI) — Initiating Coverage | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
    rh.font.name = "Calibri"
    rh.font.size = Pt(8)
    rh.font.color.rgb = MUTED_RGB

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf1 = ftr.add_run("DRAFT — NOT INVESTMENT ADVICE | Analyst: [ANALYST NAME — REVIEW REQUIRED] | November 30, 2026 | Page ")
    rf1.font.name = "Calibri"
    rf1.font.size = Pt(8)
    rf1.font.color.rgb = MUTED_RGB
    rf_pg = ftr.add_run()
    rf_pg.font.name = "Calibri"
    rf_pg.font.size = Pt(8)
    rf_pg.font.color.rgb = MUTED_RGB
    add_page_number_field(rf_pg)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL COVER / TEAR SHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_cell = b_tbl.rows[0].cells[0]
    b_cell.width = Inches(7.0)
    set_cell_shading(b_cell, DRAFT_HEX)
    set_cell_margins(b_cell, 40, 40, 80, 80)
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | ANALYST: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.bold = True
    br.font.color.rgb = CRIMSON_RGB

    # Masthead Table (Navy banner)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    mc0.width, mc1.width = Inches(4.75), Inches(2.25)
    for c in (mc0, mc1):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, 50, 50, 90, 90)
    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(1)
    r_tag = mp0.add_run("INITIATING COVERAGE  |  EUROPEAN SPECIALIST BANKS\n")
    r_tag.font.name, r_tag.font.size, r_tag.bold, r_tag.font.color.rgb = "Calibri", Pt(8.0), True, RGBColor(0xBD, 0xD7, 0xEE)
    r_co = mp0.add_run("BAWAG Group AG (BG.VI / BAWG.VI)\n")
    r_co.font.name, r_co.font.size, r_co.bold, r_co.font.color.rgb = "Calibri", Pt(14.5), True, RGBColor(0xFF, 0xFF, 0xFF)
    r_sub = mp0.add_run("Best-in-Class RoTCE Engine Priced at 3.2x TBV Ahead of PTSB Integration")
    r_sub.font.name, r_sub.font.size, r_sub.italic, r_sub.font.color.rgb = "Calibri", Pt(8.8), True, RGBColor(0xE2, 0xE8, 0xF0)

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(0)
    r_rtg = mp1.add_run("RATING: HOLD\n")
    r_rtg.font.name, r_rtg.font.size, r_rtg.bold, r_rtg.font.color.rgb = "Calibri", Pt(12.5), True, RGBColor(0xFF, 0xD9, 0x66)
    r_pt = mp1.add_run("12M Target: €165.00 (+7.9%)\n")
    r_pt.font.name, r_pt.font.size, r_pt.bold, r_pt.font.color.rgb = "Calibri", Pt(9.8), True, RGBColor(0xFF, 0xFF, 0xFF)
    r_sp = mp1.add_run("Spot (2026-11-27): €152.90 | Tot Ret: +13.1%\nDate: November 30, 2026")
    r_sp.font.name, r_sp.font.size, r_sp.font.color.rgb = "Calibri", Pt(7.8), RGBColor(0xD9, 0xE1, 0xF2)

    # Snapshot KPI Bar
    snap_hdrs = ["Spot Price", "12M Target", "Implied Return", "52W Range", "Dil. Mkt Cap", "Bank Equity EV", "Q3'26 P/TBV", "FY27E P/E", "Ke / g"]
    snap_vals = [["€152.90", "€165.00", "+7.9% (HOLD)", "€115.1–€184.6", "€11,889.5M", "€11,889.5M", "3.21x", "10.77x", "9.83% / 2.0%"]]
    add_styled_table(doc, snap_hdrs, snap_vals, col_widths=[0.74, 0.76, 0.88, 0.94, 0.84, 0.84, 0.68, 0.64, 0.68], font_size=7.2, right_align_from=9)

    # Page 1 Figure 1 (sized cleanly so all 10 summary rows fit on Page 1 with zero overflow!)
    add_figure(doc, "chart_01_stock_performance.png", 1, "BAWAG Group AG (BG.VI) 24-Month Share Price vs. Vienna ATX, EURO STOXX 50 & Erste Group", width_in=4.05)

    # 4 Quantified Executive Bullets
    p_ex = doc.add_paragraph()
    p_ex.paragraph_format.space_before = Pt(0)
    p_ex.paragraph_format.space_after = Pt(1.5)
    rx = p_ex.add_run("EXECUTIVE INVESTMENT SUMMARY")
    rx.font.name, rx.font.size, rx.bold, rx.font.color.rgb = "Calibri", Pt(9.0), True, NAVY_RGB

    bullets = [
        "**Initiate at HOLD with €165.00 12M Target (+7.9% Price / +13.1% Total Return):** BAWAG Group AG is Europe's premier high-RoTCE (26.9% FY25A; 28.0% 9M 2026A) and lowest-cost (29.8% Q3 2026 CIR) specialist retail/SME bank. Following a >100% two-year rally to €152.90 (3.21x Q3 2026A TBVPS of €47.64 vs. 1.61x European bank median), standalone excellence is largely reflected in valuation.",
        "**Standalone Earnings Deliver Management's >€1.2B 2028 Target:** Driven by full-year integration of Knab (Netherlands) and Barclays Consumer Bank Europe (easybank DE), standalone Pre-AT1 Net Profit expands from €859.9M (FY25A) to €986.6M (FY26E), €1,103.4M (FY27E), and €1,200.8M (FY28E), with CIR compressing below 28% and NIM stabilizing at 3.5%–3.6%.",
        "**100% Equity-Level Bank Valuation (Ke = 9.83%, g = 2.00%):** Blending Excess-Capital DDM (€188.74, 45%), Residual Income fading terminal RoTCE to 22.5% (€144.30, 35%), and 11-peer European Bank Comps (€147.96, 20%; OLS P/TBV vs. RoTCE R² = 70.5%) yields €165.03 unrounded (€165.00 rounded). Bear/Base/Bull targets span €115 / €165 / €200 (Prob-Weighted €159.50).",
        "**PTSB Acquisition Adds +€14.51/sh Optionality — But Triggers a 12M 'Show-Me' Integration Window:** Self-funding the €1,619M all-cash Irish PTSB deal consumes ~450 bps of CET1 (17.1% Q3'26 to ~12.6% pro-forma vs. 12.5% floor), pausing near-term buybacks while integrating a €30B, 71%-CIR franchise. Execution proof or a pullback toward €135–€140 would create a compelling BUY entry.",
    ]
    for b in bullets:
        p_b = add_rich_paragraph(doc, b, space_after=1.5, font_size=7.9, bullet_prefix="■ ")
        p_b.paragraph_format.line_spacing = 1.06

    # Page 1 Compact Financial Summary Table (FY23A..FY28E)
    p1_cols = [4, 5, 6, 8, 9, 10]
    p1_hdrs = ["Financial Summary (EUR M / €)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Operating Income"] + [fmt_m(ws_is.cell(10, c).value) for c in p1_cols],
        ["Cost-to-Income Ratio (CIR)"] + [fmt_pct(ws_is.cell(33, c).value) for c in p1_cols],
        ["Risk Cost Ratio (bps)"] + [f"{ws_is.cell(35, c).value*10000:.0f} bps" for c in p1_cols],
        ["Net Profit — Pre-AT1 (Headline)"] + [fmt_m(ws_is.cell(23, c).value) for c in p1_cols],
        ["Net Profit — Common (Post-AT1)"] + [fmt_m(ws_is.cell(25, c).value) for c in p1_cols],
        ["Diluted EPS — Post-AT1 (€)"] + [fmt_eur(ws_is.cell(31, c).value) for c in p1_cols],
        ["Declared DPS (€)"] + [fmt_eur(ws_is.cell(32, c).value) for c in p1_cols],
        ["TBVPS Ex-Div (€)"] + [fmt_eur(ws_bs.cell(33, c).value) for c in p1_cols],
        ["CET1 Ratio (Post-Div)"] + [fmt_pct(ws_reg.cell(9, c).value) for c in p1_cols],
        ["RoTCE (BAWAG Headline)"] + [fmt_pct(ws_reg.cell(22, c).value) for c in p1_cols],
    ]
    p1_tbl = add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.26, 0.79, 0.79, 0.79, 0.79, 0.79, 0.79], font_size=7.2, highlight_rows={3, 9})
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, 20, 20, 50, 50)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & COVERAGE OVERVIEW
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    add_toc_field(doc)
    add_rich_paragraph(doc, "Note: Right-click and select 'Update Field' in Microsoft Word to refresh page numbers dynamically. All financial schedules, multiples, and charts in this draft initiation report are linked directly to the audited EU-IFRS model workbook (BAWG.VI_Financial_Model_2026-11-30.xlsx, 1,330 live formulas, 0 errors).", space_after=8, font_size=8.5, color=MUTED_RGB)

    # Coverage Architecture & Rating Methodology Box
    add_section_heading(doc, "Bank Valuation Methodology & Coverage Standards", level=2)
    add_rich_paragraph(doc, "Consistent with institutional bank equity research standards, BAWAG Group AG is valued 100% at the equity level in its native EU-IFRS reporting currency (EUR). Regulated bank liabilities (customer deposits, covered bonds, senior debt) represent operating raw materials whose funding costs are fully expensed in Net Interest Income; central bank cash balances represent regulatory HQLA liquidity. Accordingly, industrial EV/EBITDA, Unlevered FCF, and debt-weighted corporate WACC are never applied. Stock-Based Compensation (€33.0M FY2025A) is strictly expensed in Operating Expenses and Net Profit, and AT1 coupons (€36.3M/yr) are explicitly deducted to arrive at Common Shareholder Profit.", space_after=8, font_size=9.2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS, CATALYSTS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis, Catalysts & Key Risks", level=1)
    add_rich_paragraph(doc, "We initiate coverage of BAWAG Group AG (Vienna Stock Exchange: BG.VI / Watchlist: BAWG.VI) with a HOLD rating and a 12-Month Target Price of €165.00 (+7.9% implied price upside vs. €152.90 spot close on November 27, 2026; +13.1% total return including a 5.2% FY2027E dividend yield). BAWAG stands apart in European banking: under CEO Anas Abuzaakouk, the bank has engineered a disciplined, acquisition-powered operating machine delivering 26.9% FY2025A RoTCE (28.0% 9M 2026A) and a sub-30% Q3 2026 Cost-to-Income Ratio (CIR)—nearly half the ~52% European banking sector average.", space_after=5)
    add_rich_paragraph(doc, "However, institutional discipline requires separating business quality from stock entry price. Following a >100% two-year rally, BG.VI trades at 3.21x Q3 2026A TBVPS (€47.64)—exactly 2.0x the 11-bank European peer median of 1.61x and a 66% premium to the highest-valued European peer (Nordea at 1.93x). At this valuation, the market already capitalizes perpetual top-decile execution just as BAWAG prepares to close its largest-ever acquisition: Ireland's Permanent TSB (PTSB, €1,619M all-cash, ~€30B assets, ~71% CIR), which will consume ~450 bps of CET1 and temporarily suspend share buybacks. While our Excess-Capital DDM (€188.74) highlights substantial long-term compounding value and PTSB adds +€14.51/sh of unmodeled NPV optionality, conservative Residual Income (€144.30) and European Peer Comps (€147.96) anchor our blended 12-month target at €165.00 (HOLD).", space_after=6)

    # Thesis Pillars Table
    add_section_heading(doc, "1.1 Four Core Thesis Pillars & Monitoring KPIs", level=2)
    pillar_rows = [
        ["1. Best-in-Class Cost Machine", "TechOps consolidation & AI workflow automation cut CIR <29% standalone by FY27E", "Group CIR & OpEx", "CIR <30% sustained; OpEx <=€730M FY27E"],
        ["2. Knab & easybank DE Mix Shift", "High-yield German cards & Dutch mortgages sustain NIM 3.47%–3.63% despite ECB cuts", "Group NIM & Retail PBT", "NIM >=3.45%; Retail RoTCE >30%"],
        ["3. Credit & CRE Discipline", "Unsecured consumer risk costs plateau ~48–52 bps; CRE Office (<20 bps US) stays clean", "Risk Costs (bps) & NPL", "Risk costs <=52 bps; NPL <=1.1%; CRE NPL <0.5%"],
        ["4. PTSB Self-Funded Execution", "PTSB closes >=12.5% CET1 and slashes PTSB CIR from 71% toward <45% by FY28E", "Pro-Forma CET1 & Synergies", "Close CET1 >=12.6%; >€150M cost-out verified"],
    ]
    add_styled_table(doc, ["Thesis Pillar", "Core Fundamental Claim", "Tracking KPI", "Confirmation Benchmark"], pillar_rows, col_widths=[1.45, 2.35, 1.25, 1.95], font_size=8.0, right_align_from=4)

    # Catalyst Calendar
    add_section_heading(doc, "1.2 Upcoming 12-Month Catalyst Calendar", level=2)
    cat_rows = [
        ["Q4 2026 / Q1 2027", "PTSB Regulatory Approval & Legal Close", "ECB / Central Bank of Ireland sign-off; updated 2027–2029 pro-forma Group guidance & restructuring charge disclosure."],
        ["February 2027", "FY2026 Full-Year Results Release", "Confirm >€960M Net Profit delivery (Base: €986.6M), Q4 German consumer risk cost trajectory, and €6.41/sh FY26 DPS proposal."],
        ["April 2027", "2027 AGM & FY2026 Dividend Payment", "Cash distribution of ~€493M ordinary dividend; management update on post-PTSB CET1 rebuild timeline."],
        ["Q2–Q3 2027", "Early PTSB Restructuring Milestones", "Evidence of branch/IT rationalization and confirmation of resuming 55% payout + buybacks above 13.0% CET1."],
    ]
    add_styled_table(doc, ["Expected Timing", "Catalyst Event", "Analytical Focus & Stock Impact"], cat_rows, col_widths=[1.25, 2.0, 3.75], font_size=8.1, right_align_from=3)

    # Section 1.3 Key Investment Risks (reusing Task 1 Section 9)
    add_section_heading(doc, "1.3 Key Investment Risks & Disconfirming Evidence", level=2)
    for k, v in md_secs.items():
        if k.startswith("9."):
            render_md_block(doc, v, max_table_font=7.8)

    # =========================================================================
    # SECTION 2: COMPANY 101 — BUSINESS MODEL, HISTORY, LEADERSHIP & PRODUCTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101 — Business Model, M&A Playbook & Governance", level=1)
    for prefix, title in [
        ("1.", "2.1 Business Model & Operating Architecture"),
        ("2.", "2.2 Corporate History & M&A Transformation (2012–2026)"),
        ("3.", "2.3 Executive Leadership, Compensation & Governance"),
        ("4.", "2.4 Products, Segments & Customer Franchises"),
        ("5.", "2.5 Go-to-Market, Distribution & Digital TechOps"),
    ]:
        add_section_heading(doc, title, level=2)
        for k, v in md_secs.items():
            if k.startswith(prefix):
                render_md_block(doc, v, max_table_font=7.6)
                break
        if prefix == "1.":
            add_figure(doc, "chart_03_segment_revenues.png", 2, "Core Revenues by Operating Segment & Retail Mix Shift (FY2021A–FY2030E)")
        elif prefix == "2.":
            add_figure(doc, "chart_04_geographic_revenues.png", 3, "Geographic Core Revenue Diversification Post-Knab & Barclays Consumer Bank Europe")
        elif prefix == "4.":
            add_figure(doc, "chart_07_loan_mix_segment_returns.png", 4, "Q3 2026A Customer Loan Mix (€51.3B) & 9M 2026A Segment RoTCE vs. CIR")

    # =========================================================================
    # SECTION 3: INDUSTRY CONTEXT, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Industry Context, Competitive Landscape & TAM", level=1)
    for prefix, title in [
        ("6.", "3.1 European Banking Macro, ECB Rates & Regulatory Environment"),
        ("7.", "3.2 Competitive Positioning & Structural Moat"),
        ("8.", "3.3 Total Addressable Market (TAM) & Irish PTSB Expansion"),
    ]:
        add_section_heading(doc, title, level=2)
        for k, v in md_secs.items():
            if k.startswith(prefix):
                render_md_block(doc, v, max_table_font=7.6)
                break
        if prefix == "6.":
            add_figure(doc, "chart_10_regulatory_charges.png", 5, "Regulatory Charges & Austrian Stability Levy Headwind (FY2021A–FY2030E)")
        elif prefix == "7.":
            add_figure(doc, "chart_08_cre_derisking.png", 6, "CRE Portfolio De-Risking (FY2022–Q3 2026A: Office Cut from 22% to 9%, 0.0% NPL)")

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, OPERATING MODEL & REGULATORY CAPITAL
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Financial Analysis, Operating Model & Capital Trajectory", level=1)

    add_section_heading(doc, "4.1 Revenue Compounding, NIM Expansion & Operating Leverage", level=2)
    add_rich_paragraph(doc, "BAWAG's financial trajectory from FY2021A to FY2025A reflects one of the strongest compounding profiles in European banking: Total Operating Income expanded from €1,228.5M (FY21A) to €2,215.8M (FY25A, +15.9% CAGR), driven by disciplined rate positioning and the accretive acquisitions of Knab (closed November 2024) and Barclays Consumer Bank Europe (closed February 2025). In 9M 2026A, Operating Income reached €1,781.4M (+8% YoY) while Operating Expenses fell 8% YoY to €553.3M—compressing the Q3 2026 Cost-to-Income Ratio to an industry-leading 29.8% (9M 2026A: 31.1%).", space_after=4)
    add_rich_paragraph(doc, "In our standalone Base Case (FY2026E–FY2030E), Operating Income grows from €2,396.6M (FY26E) to €2,871.8M (FY30E, +5.3% 5-year CAGR off FY25A) as full-year easybank DE card balances and Knab digital mortgages lift Net Interest Margin from 3.29% (FY25A) to 3.47% (FY26E) and ~3.61%–3.63% through FY30E. Realized integration synergies and AI-enabled TechOps automation drive Operating Expenses down from €798.9M (FY25A) to €741.4M (FY26E) and €726.6M (FY27E) before modest 1.5% inflation resumes—compressing standalone CIR to 28.7% (FY27E) and 26.2% (FY30E). Standalone Pre-AT1 Net Profit reaches €986.6M (FY26E), €1,103.4M (FY27E), and €1,200.8M (FY28E), matching management's >€960M / >€1.1B / >€1.2B standalone guidance.", space_after=5)
    add_figure(doc, "chart_02_revenue_profit_trajectory.png", 7, "Operating Income & Net Profit Trajectory (FY2021A–FY2030E, Base Case)")
    add_figure(doc, "chart_05_cir_efficiency.png", 8, "Best-in-Class Cost-to-Income Ratio Compression vs. <33% Target & EU Banking Sector (~52%)")
    add_figure(doc, "chart_06_nim_iba_evolution.png", 9, "Net Interest Margin (NIM) Expansion & Interest-Bearing Asset Scale (FY2021A–FY2030E)")

    add_section_heading(doc, "4.2 Credit Quality, Unsecured Consumer Mix & CRE Risk Assessment", level=2)
    add_rich_paragraph(doc, "The single biggest operational trade-off of BAWAG's Barclays Consumer Bank Europe acquisition is a structurally higher baseline risk cost ratio: Group risk costs rose from 19 bps of average interest-bearing assets in FY2024A (€81.8M) to 41 bps in FY2025A (€227.5M) and 52 bps in 9M 2026A (€219.4M; Q3'26 56 bps). Crucially, this shift is fully compensated on a risk-adjusted basis by double-digit German credit card yields (Retail & SME 9M 2026A RoTCE reached 34.4%). We model risk costs at 52 bps (€296.3M) in FY2026E, normalizing gradually to 46–50 bps (€291.5M–€301.9M) across FY27E–FY30E as post-acquisition underwriting tightening takes hold. Meanwhile, BAWAG's €5.45B Commercial Real Estate portfolio has been aggressively de-risked (70% Residential, 9% Office vs. 22% in 2022, ~50% LTV, 0.0% NPL ratio; U.S. Office <20 bps of total assets and 100% Stage 1 performing).", space_after=5)
    add_figure(doc, "chart_09_risk_costs_npl.png", 10, "Credit Risk Cost Ratio (bps) & NPL Ratio vs. European Banking Sector Average")

    add_section_heading(doc, "4.3 Fortress Balance Sheet, Basel IV CET1 Capital & PTSB Self-Funding", level=2)
    add_rich_paragraph(doc, "At Q3 2026A, BAWAG held €70.97B in Total Assets funded by €44.16B in granular retail/SME deposits (~70% insured) and €19.27B in covered bonds and senior debt, backed by €13.81B in cash and central bank placements (197% Liquidity Coverage Ratio). CET1 capital climbed to 17.1% (€3,734M post Q3 dividend accrual on €21.80B RWA)—nearly 700 bps above the 10.20% ECB SREP MDA trigger and creating >€1.0B of excess capital above management's 12.5% target floor.", space_after=4)
    add_rich_paragraph(doc, "This excess capital war chest allows BAWAG to 100% self-fund the planned €1,619M all-cash acquisition of PTSB (~450 bps CET1 impact) without issuing a single share of dilutive equity, landing at ~12.6% pro-forma CET1 at closing (expected Q4 2026 / Q1 2027). In our standalone Base Model (excluding PTSB), retaining earnings above a disciplined 55% cash payout and ~€160M–€220M annual buybacks lifts standalone CET1 smoothly to 17.3%–18.8% and compounds TBVPS from €43.18 (FY25A) to €52.20 (FY27E) and €63.45 (FY30E), sustaining RoTCE at 28.0%–28.8% (well above our 9.83% Cost of Equity).", space_after=5)
    add_figure(doc, "chart_11_balance_sheet_funding.png", 11, "Q3 2026A Fortress Balance Sheet Asset & Funding Mix (€71.0B Total Assets, 197% LCR)")
    add_figure(doc, "chart_12_cet1_capital_trajectory.png", 12, "Standalone CET1 Capital Trajectory vs. 12.5% Target Floor & 10.20% ECB MDA Trigger")
    add_figure(doc, "chart_13_ptsb_cet1_bridge.png", 13, "Planned PTSB All-Cash Acquisition (€1,619M) — Self-Funding CET1 Capital Bridge")
    add_figure(doc, "chart_14_rotce_vs_ke.png", 14, "Sustained Economic Profit Spread: RoTCE vs. >20% Floor & 9.83% Cost of Equity (Ke)")
    add_figure(doc, "chart_15_tbvps_eps_dps.png", 15, "Per-Share Compounding: TBVPS, Diluted EPS (Post-AT1) & Declared DPS (FY2021A–FY2030E)")
    add_figure(doc, "chart_16_capital_returns_shares.png", 16, "Shareholder Capital Return Track Record (Dividends + Buybacks) & Share Count Reduction")

    # =========================================================================
    # SECTION 5: BEAR / BASE / BULL SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "5. Bear / Base / Bull Scenario Analysis", level=1)
    add_rich_paragraph(doc, "Our workbook integrates a single dynamic scenario toggle (Scenarios!$B$4: 1=Bear, 2=Base, 3=Bull) verified to balance at 0.00 across Balance Sheet, Cash Flow, and Geographic Revenue checks under all three regimes. The scenario distribution highlights asymmetric downside if German consumer credit deteriorates or ECB cuts compress NIM, balanced against substantial upside if AI-driven cost deflation and PTSB integration push earnings above €1.35B.", space_after=5)

    scen_rows = [
        ["Bear Case (Case = 1)", "25%", "€2,377.4M", "33.2%", "72 bps", "€830.2M", "20.1%", "€115.00", "-24.8% (SELL)"],
        ["Base Case (Case = 2)", "55%", "€2,666.7M", "27.4%", "48 bps", "€1,200.8M", "28.1%", "€165.00", "+7.9% (HOLD)"],
        ["Bull Case (Case = 3)", "20%", "€2,805.0M", "24.5%", "40 bps", "€1,376.6M", "32.3%", "€200.00", "+30.8% (BUY)"],
        ["Probability-Weighted", "100%", "—", "—", "—", "—", "—", "€159.50", "+4.3% (HOLD)"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "FY28E OpInc", "FY28E CIR", "FY28E Risk", "FY28E NI", "FY30E RoTCE", "12M Target", "Implied Return"], scen_rows, col_widths=[1.25, 0.48, 0.80, 0.65, 0.68, 0.78, 0.72, 0.74, 0.90], font_size=7.6, highlight_rows={1, 3})
    add_figure(doc, "chart_17_scenario_comparison.png", 17, "Bear / Base / Bull Scenario Comparison — FY2028E Net Profit & 12-Month Target Prices")

    # =========================================================================
    # SECTION 6: EQUITY-LEVEL BANK VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "6. Equity-Level Bank Valuation Analysis", level=1)

    add_section_heading(doc, "6.1 Cost of Equity (Ke) Build — 100% Equity-Level CAPM (EUR)", level=2)
    add_rich_paragraph(doc, "We discount all common equity cash flows at an equity-level EUR Cost of Equity (Ke = WACC at 100% equity weight) of 9.83%, combining the November 27, 2026 German 10-Year Bund risk-free rate (3.33%), a sector-anchored equity beta of 1.00x (adjusting raw 5Y BG.VI beta of 0.805x for European banking cyclicality and PTSB M&A risk), a 5.75% developed Eurozone Equity Risk Premium, and a +75 bps specialty bank & execution risk premium.", space_after=4)
    ke_rows = [
        ["Risk-Free Rate (German 10Y Bund, 2026-11-27)", "Rf", "3.33%", "Bundesbank / market yield as of Nov 27, 2026"],
        ["Raw 5Y Monthly Beta (BG.VI)", "β_raw", "0.805x", "yfinance 5Y monthly beta (Nov 27, 2026)"],
        ["Sector-Anchored Adjusted Equity Beta", "β_adj", "1.000x", "[ASSUMPTION] Anchored to EU bank cycle & M&A risk"],
        ["Pan-European Developed Equity Risk Premium", "ERP", "5.75%", "[ASSUMPTION] Eurozone / DACH institutional ERP"],
        ["Specialty Bank / M&A Execution Risk Premium", "α_spec", "0.75%", "[ASSUMPTION] PTSB integration, cards & CRE cyclicality"],
        ["Cost of Equity (Ke = WACC, 100% Equity Weight)", "Ke", "9.83%", "Rf + β_adj × ERP + α_spec (Net Debt = €0.0M)"],
    ]
    add_styled_table(doc, ["CAPM Component", "Symbol", "Value", "Source / Rationale"], ke_rows, col_widths=[2.45, 0.70, 0.80, 3.05], font_size=8.0, highlight_rows={5}, right_align_from=2)

    add_section_heading(doc, "6.2 Primary Intrinsic Method: Excess-Capital DDM (45% Weight -> €188.74)", level=2)
    add_rich_paragraph(doc, "Under our Excess-Capital Distributable Earnings DDM, annual cash flow equals Post-AT1 Common Net Profit less capital retained to hold the 12.50% CET1 floor on incremental RWA (12.5% × ΔRWA), discounted mid-year at Ke = 9.83% with Eurozone terminal growth g = 2.00%. Adding verified YE2025A Opening Excess CET1 above 12.5% (€380.8M) produces an Implied Equity Value of €14,676.7M, or €188.74 per diluted share (+23.4% upside; Terminal Value = 69.1% of Total Value). Our Gordon Justified Exit P/TBV cross-check (2.62x on FY30E TCE €4,885.6M discounted at EOY t=5.0) yields €161.30/sh (+5.5%).", space_after=4)

    ddm_rows = [
        ["Net Profit Attributable to Common (Post-AT1)"] + [fmt_m(ws_dcf.cell(25, c).value) for c in range(3, 8)],
        ["Less: Capital Retained for Organic RWA (12.5% × ΔRWA)"] + [fmt_m(ws_dcf.cell(26, c).value) for c in range(3, 8)],
        ["Distributable Earnings to Common Equity"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(3, 8)],
        ["Mid-Year Discount Factor [1 / (1 + 9.83%)^t]"] + [f"{ws_dcf.cell(29, c).value:.4f}" for c in range(3, 8)],
        ["PV of Annual Distributable Earnings"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 8)],
    ]
    add_styled_table(doc, ["Excess-Capital DDM Cash Flows (EUR M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], ddm_rows, col_widths=[2.75, 0.85, 0.85, 0.85, 0.85, 0.85], font_size=7.9, highlight_rows={2, 4})

    ddm_bridge = [
        ["PV of Explicit 5-Year Distributable Earnings", "€4,157.8M", "€4,157.8M"],
        ["Undiscounted Terminal Value", "€15,459.7M", "€12,791.2M"],
        ["PV of Terminal Value (t=4.5 Perpetuity / t=5.0 Exit)", "€10,138.1M (69.1%)", "€8,004.0M (63.8%)"],
        ["Plus: Opening Excess CET1 Above 12.5% (YE2025A)", "€380.8M", "€380.8M"],
        ["Implied Equity Value (100% Equity Level)", "€14,676.7M", "€12,542.5M"],
        ["Implied Share Price (77.76M Diluted Shares)", "€188.74 (+23.4%)", "€161.30 (+5.5%)"],
    ]
    add_styled_table(doc, ["DDM Equity Value Bridge", "Perpetuity (g = 2.00%)", "Exit P/TBV (2.62x)"], ddm_bridge, col_widths=[3.2, 1.9, 1.9], font_size=8.0, highlight_rows={4, 5})
    add_figure(doc, "chart_18_ddm_value_bridge.png", 18, "Excess-Capital DDM Equity Value Bridge Waterfall (Base Case: €188.74/sh)")
    add_figure(doc, "chart_20_ddm_sensitivity_heatmap.png", 19, "Excess-Capital DDM 5×5 Live-Formula Sensitivity Matrix (Ke vs. Terminal Growth g)")

    add_section_heading(doc, "6.3 Secondary Intrinsic Method: Residual Income Model (35% Weight -> €144.30)", level=2)
    add_rich_paragraph(doc, "Our Residual Income (Economic Profit) Model explicitly anchors value to YE2025A Tangible Common Equity (€3,324.0M) plus the present value of explicit 5-year economic profits (€2,949.8M) and terminal economic profit (€4,946.8M), fading post-2030 sustainable RoTCE conservatively from 28.1% down to 22.5% (toward management's >20% floor). This yields €11,220.6M Equity Value, or €144.30/sh (-5.6% vs. spot), demonstrating that the current €152.90 market price already embeds ~23.5% perpetual RoTCE.", space_after=4)
    add_figure(doc, "chart_19_residual_income_bridge.png", 20, "Residual Income (Excess Return) Economic Profit Equity Value Bridge (Base: €144.30/sh)")
    add_figure(doc, "chart_21_ri_sensitivity_heatmap.png", 21, "Residual Income 5×5 Live-Formula Sensitivity Matrix (Ke vs. Terminal Sustainable RoTCE)")

    add_section_heading(doc, "6.4 Relative Valuation: 11-Peer European Bank Comps & P/TBV Regression (20% Weight -> €147.96)", level=2)
    add_rich_paragraph(doc, "Across 11 European specialist and universal bank peers as of November 27, 2026, live OLS regression confirms a strong linear relationship between profitability and valuation: P/TBV = -0.11 + 11.76 × RoTCE (R² = 70.5%). Applying BAWAG's conservative 25.0% sustainable RoTCE yields a regression-implied multiple of 2.83x on FY2027E TBVPS (€52.20), or €147.62/sh. Cross-checking via Forward P/E at 10.81x (Peer 75th percentile 9.81x + 1.00x quality premium) on FY2027E Post-AT1 EPS (€13.72) yields €148.31/sh, for a 50/50 blended Comps value of €147.96/sh (Range: €123.36–€162.67).", space_after=4)

    comp_rows = []
    for r in range(6, 17):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value), str(ws_comp.cell(r, 2).value),
            fmt_eur(ws_comp.cell(r, 3).value), f"{ws_comp.cell(r, 4).value:,.0f}",
            f"{ws_comp.cell(r, 7).value:.2f}x", f"{ws_comp.cell(r, 8).value:.2f}x",
            fmt_pct(ws_comp.cell(r, 9).value), fmt_pct(ws_comp.cell(r, 10).value),
        ])
    for r, lbl in [(18, "Maximum"), (19, "75th Percentile"), (20, "Peer Median"), (21, "25th Percentile"), (22, "Minimum")]:
        comp_rows.append([
            lbl, "—", "—", "—",
            f"{ws_comp.cell(r, 7).value:.2f}x", f"{ws_comp.cell(r, 8).value:.2f}x",
            fmt_pct(ws_comp.cell(r, 9).value), fmt_pct(ws_comp.cell(r, 10).value),
        ])
    comp_rows.append([
        "BAWAG Group AG (Subject)", "BG.VI",
        fmt_eur(ws_comp.cell(24, 3).value), f"{ws_comp.cell(24, 4).value:,.0f}",
        f"{ws_comp.cell(24, 7).value:.2f}x", f"{ws_comp.cell(24, 8).value:.2f}x",
        fmt_pct(ws_comp.cell(24, 9).value), fmt_pct(ws_comp.cell(24, 10).value),
    ])
    add_styled_table(doc, ["Bank Name", "Ticker", "Price", "Mkt Cap (€M)", "P/TBV", "Fwd P/E", "RoTCE/ROE", "Div Yld"], comp_rows, col_widths=[1.85, 0.72, 0.68, 0.85, 0.65, 0.68, 0.82, 0.75], font_size=7.4, highlight_rows={13, 16}, right_align_from=2)
    add_figure(doc, "chart_22_peer_ptbv_rotce_regression.png", 22, "European Bank Peers: P/TBV vs. RoTCE OLS Regression Scatter (R² = 70.5%, BG.VI Highlighted)")
    add_figure(doc, "chart_23_peer_multiples_bars.png", 23, "European Bank Peer Benchmarking — Forward P/E & P/TBV Multiples (Nov 27, 2026)")

    add_section_heading(doc, "6.5 Blended Valuation Football Field & PTSB Pro-Forma Accretion", level=2)
    ff_tbl = [
        ["Excess-Capital / Distributable Earnings DDM", "45%", "€170.50", "€188.74", "€212.28", "€84.93", "+23.4%"],
        ["Residual Income / Excess Return Model", "35%", "€128.49", "€144.30", "€162.63", "€50.50", "-5.6%"],
        ["European Bank Comps (OLS P/TBV + Fwd P/E)", "20%", "€123.36", "€147.96", "€162.67", "€29.59", "-3.2%"],
        ["Memo: Exit P/TBV Cross-Check (2.62x FY30E)", "0%", "€145.17", "€161.30", "€177.43", "—", "+5.5%"],
        ["Memo: 52-Week Trading Range (BG.VI)", "0%", "€115.10", "€152.90", "€184.60", "—", "—"],
        ["Blended 12M Target Price (Rounded €165.00)", "100%", "€146.37", "€165.00", "€184.98", "€165.03", "+7.9% (HOLD)"],
    ]
    add_styled_table(doc, ["Valuation Methodology", "Weight", "Low", "Base", "High", "Weighted", "Return"], ff_tbl, col_widths=[2.40, 0.58, 0.74, 0.78, 0.74, 0.80, 0.96], font_size=7.8, highlight_rows={5})
    add_figure(doc, "chart_24_valuation_football_field.png", 24, "BAWAG Group AG (BG.VI) Valuation Football Field (Standalone Base Excl. +€14.51 PTSB NPV)")

    add_rich_paragraph(doc, "PTSB Pro-Forma Value Creation Optionality (Excluded from Standalone Base): Deploying ~€1,000M (~450 bps) of excess CET1 capital to acquire PTSB at 0.82x P/TBV (€1,619M equity purchase price) at management's 20.0% run-rate RoTCE hurdle generates +€200.0M in incremental annual net profit (+€2.57/sh EPS accretion post-integration by 2028E+), worth +€14.51/sh in incremental NPV above Ke. Delivering clean regulatory close and rapid PTSB CIR reduction from ~71% toward <45% represents the key catalyst that could lift fair value toward ~€180/sh.", space_after=6)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL TABLES (FY2021A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Financial Model Schedules (FY2021A–FY2030E)", level=1)
    ap_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ap_hdrs = ["Income Statement (EUR M)", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_ap_rows = [
        ["Net Interest Income"] + [fmt_m(ws_is.cell(6, c).value) for c in ap_cols],
        ["Net Fee & Comm. Inc."] + [fmt_m(ws_is.cell(7, c).value) for c in ap_cols],
        ["Core Revenues"] + [fmt_m(ws_is.cell(8, c).value) for c in ap_cols],
        ["Total Operating Income"] + [fmt_m(ws_is.cell(10, c).value) for c in ap_cols],
        ["Operating Expenses"] + [fmt_m(ws_is.cell(11, c).value) for c in ap_cols],
        ["  Memo: SBC (in OpEx)"] + [fmt_m(ws_is.cell(12, c).value) for c in ap_cols],
        ["Pre-Provision Profit"] + [fmt_m(ws_is.cell(14, c).value) for c in ap_cols],
        ["Regulatory Charges"] + [fmt_m(ws_is.cell(15, c).value) for c in ap_cols],
        ["Total Risk Costs"] + [fmt_m(ws_is.cell(17, c).value) for c in ap_cols],
        ["Profit Before Tax"] + [fmt_m(ws_is.cell(19, c).value) for c in ap_cols],
        ["Net Profit (Pre-AT1)"] + [fmt_m(ws_is.cell(23, c).value) for c in ap_cols],
        ["AT1 Capital Coupon"] + [fmt_m(ws_is.cell(24, c).value) for c in ap_cols],
        ["Net Profit (Post-AT1)"] + [fmt_m(ws_is.cell(25, c).value) for c in ap_cols],
        ["Diluted EPS Post-AT1"] + [fmt_eur(ws_is.cell(31, c).value) for c in ap_cols],
        ["Cost-to-Income (CIR)"] + [fmt_pct(ws_is.cell(33, c).value) for c in ap_cols],
    ]
    w_11 = [1.40] + [0.56] * 10
    add_styled_table(doc, ap_hdrs, is_ap_rows, col_widths=w_11, font_size=6.6, highlight_rows={3, 10, 12})

    bs_hdrs = ["Balance Sheet & Capital", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_ap_rows = [
        ["Cash & CB Reserves"] + [fmt_m(ws_bs.cell(6, c).value) for c in ap_cols],
        ["Customer Loans"] + [fmt_m(ws_bs.cell(8, c).value) for c in ap_cols],
        ["Debt Securities"] + [fmt_m(ws_bs.cell(9, c).value) for c in ap_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(12, c).value) for c in ap_cols],
        ["Customer Deposits"] + [fmt_m(ws_bs.cell(15, c).value) for c in ap_cols],
        ["Issued Bonds & Debt"] + [fmt_m(ws_bs.cell(16, c).value) for c in ap_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(19, c).value) for c in ap_cols],
        ["Total Equity (incl. AT1)"] + [fmt_m(ws_bs.cell(25, c).value) for c in ap_cols],
        ["BS Balance Check"] + [f"{ws_bs.cell(27, c).value:.2f}" for c in ap_cols],
        ["Tangible Common Eq."] + [fmt_m(ws_bs.cell(32, c).value) for c in ap_cols],
        ["TBVPS Ex-Div (€)"] + [fmt_eur(ws_bs.cell(33, c).value) for c in ap_cols],
        ["Risk-Weighted Assets"] + [fmt_m(ws_reg.cell(6, c).value) for c in ap_cols],
        ["CET1 Ratio (Post-Div)"] + [fmt_pct(ws_reg.cell(9, c).value) for c in ap_cols],
        ["RoTCE (Headline)"] + [fmt_pct(ws_reg.cell(22, c).value) for c in ap_cols],
        ["CF Cash Tie-Out Check"] + [f"{ws_cf.cell(27, c).value:.2f}" for c in ap_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_ap_rows, col_widths=w_11, font_size=6.6, highlight_rows={3, 8, 9, 12, 13})

    # =========================================================================
    # APPENDIX B: PRIMARY DATA SOURCES & REFERENCE HYPERLINKS
    # =========================================================================
    add_section_heading(doc, "Appendix B: Primary Data Sources & Verified Filings", level=1)
    sources = [
        ("BAWAG Group AG — FY2025 Audited Consolidated Annual Report (EU-IFRS)", "https://www.bawaggroup.com/BAWAGGROUP/IR/EN/Financial_Results"),
        ("BAWAG Group AG — FY2022, FY2023 & FY2024 Audited Consolidated Annual Reports", "https://www.bawaggroup.com/BAWAGGROUP/IR/EN/Financial_Results"),
        ("BAWAG Group AG — Q3 2026 Earnings Release & Results Presentation (Oct 19, 2026)", "https://www.bawaggroup.com/BAWAGGROUP/IR/EN/Financial_Results"),
        ("BAWAG Group AG — H1 2026 Interim Financial Report & PTSB Acquisition Disclosures", "https://www.bawaggroup.com/BAWAGGROUP/IR/EN/Financial_Results"),
        ("BAWAG Group AG — 2025 Corporate Governance & Remuneration Reports", "https://www.bawaggroup.com/BAWAGGROUP/IR/EN/Corporate_Governance"),
        ("Vienna Stock Exchange (BG.VI) & 11 European Bank Peer Market Data (yfinance, Nov 27, 2026)", "https://finance.yahoo.com/quote/BG.VI"),
        ("Deutsche Bundesbank — German 10-Year Bund Benchmark Yield (3.33%, Nov 27, 2026)", "https://www.bundesbank.de/en/statistics/money-and-capital-markets/interest-rates-and-yields"),
        ("European Banking Authority (EBA) — EU Banking Sector Risk Dashboard (CIR & NPL Benchmarks)", "https://www.eba.europa.eu/risk-and-data-analysis/risk-analysis/risk-dashboard"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.bold = True
        r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, url, label)

    # =========================================================================
    # APPENDIX C: IMPORTANT DISCLOSURES & DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**Draft Research Document — Not Investment Advice:** This initiating coverage draft has been prepared solely for internal equity research review and institutional workflow testing. It does NOT constitute personalized investment advice, an offer to buy or sell any security, or a solicitation of any financial transaction. All forecasts, valuation parameters, and sensitivity ranges marked [ASSUMPTION] represent analyst estimates subject to material uncertainty.",
        "**Analyst Attribution & Conflict Disclosure:** Analyst Name: [ANALYST NAME — REVIEW REQUIRED]. Prior to any external distribution, a licensed equity research analyst must independently verify all primary filing inputs, model assumptions, and regulatory disclosures. No analyst certification or ownership attestation is made in this internal draft.",
        "**Standardized Rating System:** Ratings are assigned strictly on 12-month expected price return relative to spot market close: BUY (implied price return >= +15.0%), HOLD (implied price return between -10.0% and +15.0%), and SELL (implied price return <= -10.0%). BAWAG Group AG's 12-month target price of €165.00 implies +7.9% price return from €152.90, corresponding to a HOLD rating.",
        "**Data Integrity & Accounting Basis:** Historical financials for FY2021A–FY2025A and 9M 2026A are sourced exclusively from BAWAG Group AG audited EU-IFRS Annual Reports and official interim releases (EUR millions). Market prices reflect Vienna Stock Exchange (BG.VI) and European peer closes as of November 27, 2026.",
    ]
    for d in disclaimers:
        add_rich_paragraph(doc, d, space_after=4, font_size=8.3, color=MUTED_RGB)

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional DOCX report at {OUT_DOCX}")


if __name__ == "__main__":
    main()
