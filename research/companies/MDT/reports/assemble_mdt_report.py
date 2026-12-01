#!/usr/bin/env python3
"""
Task 5: Programmatic Institutional DOCX Report Assembler for Medtronic plc (NYSE: MDT).
Assembles research/companies/MDT/reports/MDT_Initiation_Report_2026-11-30.docx
combining Task 1 prose, Task 2/3 audited Excel tables (data_only=True), all 23 Task 4 300-DPI PNG charts,
clickable SEC EDGAR hyperlinks, TOC & PAGE/NUMPAGES XML fields, and mandatory Disclosures Appendix.
Zero raw markdown tokens permitted in rendered output.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MDT_DIR = REPO_ROOT / "research" / "companies" / "MDT"
MODEL_XLSX = MDT_DIR / "models" / "MDT_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = MDT_DIR / "reports" / "MDT_Research_Document_2026-11-30.md"
VALUATION_MD = MDT_DIR / "reports" / "MDT_Valuation_Analysis_2026-11-30.md"
THESIS_MD = MDT_DIR / "thesis.md"
CHARTS_DIR = MDT_DIR / "reports" / "charts"
OUT_DOCX = MDT_DIR / "reports" / "MDT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
HILITE_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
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
    sz.set(qn("w:val"), "17")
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


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB, base_italic=False):
    """Parse inline **bold**, *italic*, and `code` spans cleanly with ZERO raw markdown tokens left."""
    # Strip any stray backticks first (keep inner text cleanly)
    cleaned = text.replace("`", "")
    # Split on **bold** or *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(cleaned)
    for part in parts:
        if not part:
            continue
        is_bold = False
        is_it = base_italic
        content = part
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            is_bold = True
            content = part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            is_it = True
            content = part[1:-1]
        # Remove any stray single markdown symbols if unmatched
        content = content.replace("**", "")
        r = p.add_run(content)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = is_bold
        r.italic = is_it


def add_body_para(doc, text: str, space_after=4, size=9.5, italic=False, color=DARK_RGB):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size, base_color=color, base_italic=italic)
    return p


def add_bullet_para(doc, text: str, glyph="▪ ", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rg = p.add_run(glyph)
    rg.font.name = "Calibri"
    rg.font.size = Pt(size)
    rg.font.color.rgb = NAVY_RGB
    rg.bold = True
    add_formatted_runs(p, text, base_size=size)
    return p


def add_heading_styled(doc, text: str, level: int = 1):
    h = doc.add_heading("", level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else (7 if level == 2 else 5))
    h.paragraph_format.space_after = Pt(4 if level == 1 else 2.5)
    h.paragraph_format.keep_with_next = True
    r = h.add_run(text.replace("**", "").replace("`", ""))
    r.font.name = "Calibri"
    r.font.color.rgb = NAVY_RGB
    r.bold = True
    r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.2))
    if level == 1:
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        h._p.get_or_add_pPr().append(pBdr)
    return h


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None,
                     font_size=8.0, highlight_rows=None, align_right_from=1, source_note=None):
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt).replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB
        r.bold = True

    # Data rows
    for i, rvals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        row_obj._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        bg = HILITE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rvals):
            cell = row_obj.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "").replace("*", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB
            r.bold = is_hl or (j == 0 and any(k in txt for k in ("Total", "Blended", "Medtronic", "Median", "Net Sales", "Gross Profit", "Operating Profit", "Recurring GAAP", "Net Income", "Unlevered", "Implied Share Price", "Levered Free Cash")))

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_inches: float = 5.8):
    img_path = CHARTS_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src = doc.add_paragraph()
    src.alignment = WD_ALIGN_PARAGRAPH.LEFT
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = GREY_RGB


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract body under a `## N. ...` heading up to the next `## ` heading."""
    lines = md_text.splitlines()
    start = None
    for i, l in enumerate(lines):
        if l.strip().startswith(heading_prefix):
            start = i + 1
            break
    if start is None:
        return ""
    out = []
    for l in lines[start:]:
        if l.strip().startswith("## "):
            break
        out.append(l)
    return "\n".join(out).strip()


def render_md_block(doc, md_block: str):
    """Convert markdown paragraphs, subheadings, bullets, and tables cleanly into native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_heading_styled(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            add_heading_styled(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = []
            for tl in tbl_lines:
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if all(re.match(r"^:?-{2,}:?$", c) for c in cells):
                    continue
                parsed.append(cells)
            if len(parsed) >= 2:
                headers = parsed[0]
                rows = parsed[1:]
                hl = [idx for idx, r in enumerate(rows) if any(k in r[0] for k in ("Total", "Median", "Blended", "Probability-Weighted", "Medtronic"))]
                add_styled_table(doc, headers, rows, font_size=7.8, highlight_rows=hl, align_right_from=1)
            continue
        if line.startswith("* ") or line.startswith("- "):
            add_bullet_para(doc, line[2:].strip())
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            add_bullet_para(doc, m_num.group(2).strip(), glyph=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Regular paragraph (skip pure italic *Source:* handled nicely)
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            add_body_para(doc, line.strip("*"), space_after=4, size=8.5, italic=True, color=GREY_RGB)
        else:
            add_body_para(doc, line, space_after=4.5, size=9.5)
        i += 1


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v):
    return "—" if v is None else f"{float(v)*100:.1f}%"


def fmt_usd(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_x(v):
    return "—" if v is None else f"{float(v):.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_md = RESEARCH_MD.read_text(encoding="utf-8")
    val_md = VALUATION_MD.read_text(encoding="utf-8")
    ths_md = THESIS_MD.read_text(encoding="utf-8")

    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C15"].value)
    tgt_raw = float(ws_val["C11"].value)
    ret_pct = float(ws_val["C16"].value) * 100
    div_yld = float(ws_val["C17"].value) * 100
    tsr_pct = float(ws_val["C18"].value) * 100
    rating = str(ws_val["C19"].value)
    mcap_b = float(ws_dcf["C12"].value) / 1e3
    ev_b = float(ws_dcf["C19"].value) / 1e3
    dil_sh = float(ws_dcf["C11"].value)
    wacc_pct = float(ws_wacc["C30"].value) * 100
    tg_pct = float(ws_dcf["G21"].value) * 100
    exit_x = float(ws_dcf["G22"].value)

    doc = Document()

    # Page setup: Letter, 0.65" margins (usable width = 7.2", charts capped <= 5.8")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Medtronic plc (NYSE: MDT) — Initiating Coverage | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = GREY_RGB

        # Footer with Draft Notice + Dynamic Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = ban_tbl.cell(0, 0)
    shade_cell(c0, RED_HEX)
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    bp = c0.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.8)
    br.bold = True
    br.font.color.rgb = WHITE_RGB

    # Masthead Table (INITIATING COVERAGE + Rating Box)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width, c_right.width = Inches(4.75), Inches(2.45)
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, SUB_HEX)
    set_cell_margins(c_left, top=65, bottom=65, left=95, right=80)
    set_cell_margins(c_right, top=55, bottom=55, left=80, right=80)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH")
    r.font.name, r.font.size, r.bold, r.font.color.rgb = "Calibri", Pt(9.0), True, RGBColor(0xBD, 0xD7, 0xEE)

    pl2 = c_left.add_paragraph()
    pl2.paragraph_format.space_after = Pt(2)
    r2 = pl2.add_run("Medtronic plc (NYSE: MDT)")
    r2.font.name, r2.font.size, r2.bold, r2.font.color.rgb = "Calibri", Pt(18.0), True, WHITE_RGB

    pl3 = c_left.add_paragraph()
    pl3.paragraph_format.space_after = Pt(0)
    r3 = pl3.add_run("Post-MiniMed Inflection: PFA Surge, Hugo FDA Clearance & Margin Expansion Unlock Re-Rating")
    r3.font.name, r3.font.size, r3.italic, r3.font.color.rgb = "Calibri", Pt(9.5), True, WHITE_RGB

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_after = Pt(2)
    rr1 = pr.add_run(f"RATING: {rating.upper()}")
    rr1.font.name, rr1.font.size, rr1.bold, rr1.font.color.rgb = "Calibri", Pt(13.5), True, NAVY_RGB

    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_after = Pt(1)
    rr2 = pr2.add_run(f"12M Target: ${tgt_px:.2f}  ({ret_pct:+.1f}%)")
    rr2.font.name, rr2.font.size, rr2.bold, rr2.font.color.rgb = "Calibri", Pt(10.5), True, DARK_RGB

    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr3.paragraph_format.space_after = Pt(0)
    rr3 = pr3.add_run(f"Price (11/27/26): ${curr_px:.2f} | TSR: {tsr_pct:+.1f}%\nReport Date: 2026-11-30\n[ANALYST NAME — REVIEW REQUIRED]")
    rr3.font.name, rr3.font.size, rr3.font.color.rgb = "Calibri", Pt(7.8), GREY_RGB

    # Key Market & Valuation Strip
    strip_hdrs = ["Market Cap (PF)", "Enterprise Value", "Diluted Shares (PF)", "52-Week Range", "Div. Yield ($2.88)", "WACC / Term g / Exit"]
    strip_vals = [[f"${mcap_b:.1f}B", f"${ev_b:.1f}B", f"{dil_sh:,.1f}M", f"${float(ws_dcf['C9'].value):.2f}–${float(ws_dcf['C10'].value):.2f}", f"{div_yld:.2f}%", f"{wacc_pct:.2f}% / {tg_pct:.2f}% / {exit_x:.1f}x"]]
    add_styled_table(doc, strip_hdrs, strip_vals, font_size=8.0, align_right_from=0)

    # Page 1 Executive Bullets (4 crisp quantified bullets)
    p1_bullets = [
        "**Initiate Buy with $113.00 12-Month Target (+18.4% Price Return / +21.5% TSR):** Blended 50% DCF Perpetuity ($116.59), 25% DCF Exit Multiple ($115.91 at 14.0x), and 25% Large-Cap MedTech Comps ($100.91 across 10 peers) yields $112.50 unrounded ($113.00 rounded) vs. $95.41 NYSE close (2026-11-27), supported by a 3.02% Dividend Aristocrat yield (49 consecutive annual hikes).",
        "**MiniMed Split-Off (Completed Oct 15, 2026) Permanently Upgrades Margin & Share Count:** Exchanging all 252.8M remaining MiniMed shares retired 55.03M MDT shares (4.3% share reduction; 0% retained stake) and exited a 3.3% operating-margin segment vs. 26.8% core portfolio margins — driving +200 bps Gross Margin (65.0% to 67.0%) and +540 bps Recurring GAAP EBIT Margin expansion through FY2031E.",
        "**Synchronized High-Growth Clinical Catalysts Driving ~6% Core Compounding:** Cardiac Ablation Solutions (Affera/PulseSelect PFA) surged +58% globally (+80% U.S., +7 pts share) in Q2 FY2027 with Sphere-360 fully enrolled; Hugo RAS & LigaSure RAS secured U.S. FDA general surgery clearances (Nov 2026); and both Symplicity Spyral and Altaviva earned Category I CPT codes effective January 2028.",
        "**Compelling Relative Discount & Balanced Risk/Reward ($80 Bear / $113 Base / $146 Bull):** At 14.3x LTM Recurring GAAP EBITDA (13.8x FY27E) and 16.1x FY27E Non-GAAP EPS ($5.92 vs. $5.94–$6.00 guidance), MDT trades below the 10-peer MedTech median (14.8x / 16.6x) and well below SYK (18.2x) and ABT (18.4x), creating asymmetric upside as clean post-MiniMed quarters print.",
    ]
    for b in p1_bullets:
        add_bullet_para(doc, b, glyph="■ ", size=8.3)

    # Page 1 Figure 1 (compact so entire Page 1 + Summary Financials fit cleanly on Page 1!)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — Medtronic plc (MDT) 24-Month Share Price Performance vs. S&P 500",
        "Yahoo Finance daily closing prices through 2026-11-27 ($95.41); 12M Target $113.00.",
        width_inches=4.45,
    )

    # Page 1 Headline Financial Summary Table (FY24A - FY28E)
    p1_cols = [3, 4, 5, 7, 8]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Summary Financials ($M, ex-EPS)"] + [str(ws_is.cell(4, c).value) for c in p1_cols]
    p1_rows = [
        ["Consolidated Net Sales"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Core Continuing Portfolios Sales"] + [fmt_m(ws_rev.cell(9, c).value) for c in p1_cols],
        ["Core Continuing YoY Growth (%)"] + [fmt_pct(ws_rev.cell(17, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["Recurring GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(19, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_usd(ws_is.cell(43, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_usd(ws_is.cell(32, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(22, c).value) for c in p1_cols],
        ["Net Debt / Recurring EBITDA (x)"] + [fmt_x(ws_bs.cell(41, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, font_size=7.4, highlight_rows={0, 5, 7},
        source_note="Medtronic FY24/FY26 Form 10-K, Q2 FY27 Form 8-K, and MDT Financial Model (Base Case, SBC expensed) [ASSUMPTION]."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_after = Pt(6)
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_para(doc, "Note: Right-click and select 'Update Field' in Microsoft Word to refresh dynamic page numbers; LibreOffice PDF export populates page references automatically.", size=8.2, italic=True, color=GREY_RGB)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. Investment Thesis, Pillars & Key Risks", level=1)
    render_md_block(doc, parse_md_section(ths_md, "## Core Investment Thesis"))
    add_heading_styled(doc, "1.1 Five Investment Pillars & Living Scorecard", level=2)
    render_md_block(doc, parse_md_section(ths_md, "## Thesis Pillars"))
    add_heading_styled(doc, "1.2 Disconfirming Evidence & Thesis Invalidation Triggers", level=2)
    render_md_block(doc, parse_md_section(ths_md, "## Disconfirming Evidence"))
    render_md_block(doc, parse_md_section(ths_md, "## Stop-Loss"))
    add_heading_styled(doc, "1.3 Comprehensive Risk Assessment (12 Quantified Risks Across 4 Categories)", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 9. Risk Assessment"))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. Company 101 — Business Model, History, Management & Industry", level=1)

    add_heading_styled(doc, "2.1 Company Overview", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 1. Company Overview"))
    add_chart(doc, "chart_05_segment_margin_profile.png",
              "Figure 5 — FY2026 Segment Operating Margins: Structural Margin Uplift Post-MiniMed Separation",
              "Medtronic FY2026 Form 10-K Note 19 Segment Operating Profit.")

    add_heading_styled(doc, "2.2 Company History & Strategic Transformation", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 2. Company History"))
    add_chart(doc, "chart_06_corporate_milestones_timeline.png",
              "Figure 6 — Medtronic Corporate Evolution & 2026 Portfolio Transformation Timeline",
              "Medtronic SEC Filings (FY2026 10-K, Q1 FY2027 10-Q, Form 425 & Form 8-K through 2026-11-24).")

    add_heading_styled(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 3. Management Team"))

    add_heading_styled(doc, "2.4 Products & Services Architecture", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 4. Products & Services"))

    add_heading_styled(doc, "2.5 Customers & Go-to-Market Model", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 5. Customers & Go-to-Market"))

    add_heading_styled(doc, "2.6 Global MedTech Industry Overview", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 6. Industry Overview"))

    add_heading_styled(doc, "2.7 Competitive Landscape & Economic Moat", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 7. Competitive Landscape"))
    add_chart(doc, "chart_16_competitive_positioning_matrix.png",
              "Figure 13 — Large-Cap MedTech Competitive Positioning Matrix (Growth vs. EBITDA Margin)",
              "Comparable Companies Tab (Yahoo Finance peer LTM data 2026-11-30; MDT Core FY27E growth).")
    add_chart(doc, "chart_18_peer_margin_benchmarking.png",
              "Figure 14 — Gross Margin & EBITDA Margin Benchmarking vs. Large-Cap MedTech Peers",
              "Comparable Companies Tab (Yahoo Finance live feed 2026-11-30; MDT highlighted).")

    add_heading_styled(doc, "2.8 Market Opportunity & Addressable TAM Sizing", level=2)
    render_md_block(doc, parse_md_section(res_md, "## 8. Market Opportunity"))
    add_chart(doc, "chart_15_tam_addressable_markets.png",
              "Figure 12 — Core Addressable Market Sizing (~$146B → ~$198B by 2031E)",
              "MDT FY2026 Form 10-K Note 19 & Analyst TAM Estimates [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. Financial Analysis, Projection Assumptions & Scenario Modeling", level=1)

    add_body_para(
        doc,
        "Our integrated 3-statement financial model (MDT_Financial_Model_2026-11-30.xlsx) anchors on four full audited historical fiscal years (FY2023A–FY2026A per SEC Form 10-K filings) plus an LTM Q2 FY2027 stub (six months ended October 30, 2026 per Form 8-K filed November 24, 2026; Q1 FY2027 Form 10-Q Balance Sheet as of July 31, 2026), projecting five forward fiscal years (FY2027E–FY2031E) across Bear, Base, and Bull scenarios via a single workbook-wide Case selector. All historical and projected balance sheets reconcile with zero balance check discrepancy ($0.00 across all 10 periods and all 3 cases), and Stock-Based Compensation (~1.3% of sales) is strictly expensed inside GAAP operating profit and DCF Unlevered Free Cash Flow."
    )

    # 3.1 Revenue Build & Portfolio Dynamics
    add_heading_styled(doc, "3.1 Revenue Model — Continuing Portfolios vs. MiniMed Separation", level=2)
    add_body_para(
        doc,
        "Modeling Medtronic's FY2027E–FY2028E top-line trajectory requires cleanly separating ongoing core performance from the October 15, 2026 MiniMed split-off. In H1 FY2027 (including the 53rd-week calendar benefit of ~$570M in Q1 FY2027), consolidated net sales rose +9.0% reported (+10.2% organic) to $19,120M, led by Cardiovascular (+14.7% to $7,713M; Electrophysiology Therapies +23.7% on Affera/PulseSelect PFA), Neuroscience (+7.7% to $5,383M), and Medical Surgical (+6.9% to $4,524M). Because MiniMed product sales cease after October 15, 2026, our Base Case projects Other revenue dropping from $3,286M in FY2026A to $1,600M in FY2027E ($1,500M actual H1 plus ~$100M H2 TSA) and $180M–$100M in FY2028E–FY2031E (minimal TSA only; zero double-counting of divested Diabetes revenue). Meanwhile, Medtronic's three Core Continuing Portfolios expand +7.7% in FY2027E (directly aligned with management's reiterated 7.25%–7.75% organic guidance) and compound at +5.9% annually over FY2028E–FY2031E, lifting consolidated revenue to $44,905M by FY2031E [ASSUMPTION]."
    )

    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    rev_hdrs = ["Revenue Model ($M)"] + [str(ws_rev.cell(4, c).value) for c in ann_cols]
    rev_rows = [
        ["Cardiovascular Portfolio"] + [fmt_m(ws_rev.cell(6, c).value) for c in ann_cols],
        ["Neuroscience Portfolio"] + [fmt_m(ws_rev.cell(7, c).value) for c in ann_cols],
        ["Medical Surgical Portfolio"] + [fmt_m(ws_rev.cell(8, c).value) for c in ann_cols],
        ["Total Core Continuing Portfolios"] + [fmt_m(ws_rev.cell(9, c).value) for c in ann_cols],
        ["  Core Continuing YoY Growth (%)"] + ["—"] + [fmt_pct(ws_rev.cell(17, c).value) for c in ann_cols[1:]],
        ["Other (MiniMed thru Oct 15, 2026 & TSA)"] + [fmt_m(ws_rev.cell(10, c).value) for c in ann_cols],
        ["Total Consolidated Net Sales"] + [fmt_m(ws_rev.cell(11, c).value) for c in ann_cols],
        ["United States Revenue"] + [fmt_m(ws_rev.cell(26, c).value) for c in ann_cols],
        ["Rest of World (ex-Ireland)"] + [fmt_m(ws_rev.cell(28, c).value) for c in ann_cols],
        ["Ireland (Domicile)"] + [fmt_m(ws_rev.cell(27, c).value) for c in ann_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, font_size=7.2, highlight_rows={3, 6},
                     source_note="Medtronic FY24/FY26 Form 10-K Note 19, Q2 FY27 Form 8-K, and MDT Financial Model (Revenue Model tab) [ASSUMPTION].")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated vs. Core Continuing Revenue & Growth Trajectory (FY23A–FY31E)",
              "MDT Financial Model (Revenue Model Tab); FY27E includes 53rd week (~$570M) and H2 MiniMed deconsolidation [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue by Operating Portfolio Stacked Area: Post-MiniMed Mix Evolution",
              "MDT Financial Model (Revenue Model Tab) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Revenue by Geography Stacked Bar (United States, Rest of World, Ireland)",
              "Medtronic FY24/FY26 Form 10-K Note 19 & MDT Financial Model [ASSUMPTION].")

    # 3.2 Profitability, GAAP vs. Non-GAAP Bridge & Tax
    add_heading_styled(doc, "3.2 Margin Expansion, GAAP-to-Non-GAAP Reconciliation & Pillar Two Tax Dynamics", level=2)
    add_body_para(
        doc,
        "Shedding MiniMed (3.3% FY2026 segment operating margin vs. 26.8% core portfolio margin) combined with rapid mix shift toward high-margin Affera PFA catheters, Symplicity/Altaviva therapies, and Hugo RAS consumables drives +200 bps of Base Case GAAP Gross Margin expansion from 65.0% in FY2026A to 67.0% by FY2031E [ASSUMPTION]. We model sustained R&D investment at 7.9%–8.0% of sales ($2.98B growing to $3.55B) to defend innovation leadership, while disciplined SG&A leverage (-150 bps from 32.4% FY2026A to 30.9% FY2031E) and gradual roll-off of legacy Covidien intangible amortization ($1,850M in FY2027E stepping down to $1,380M by FY2031E) expand Recurring GAAP EBIT margin from 17.8% in FY2026A to 24.0% by FY2031E (Non-GAAP operating margin rising from 24.4% to 28.0%). In FY2027E, GAAP Operating Profit includes the actual one-time non-cash $1,983M Gain on MiniMed Separation recognized in Q2 FY2027, which is explicitly isolated and excluded from Recurring GAAP EBIT, DCF cash flows, and Non-GAAP EPS ($5.92 Base Case vs. $5.94–$6.00 reiterated guidance). Reflecting OECD Pillar Two 15% Global Minimum Tax enacted in Ireland and Q2 FY2027's 19.9% Non-GAAP tax rate, we model a conservative 18.5%–19.0% recurring effective tax rate [ASSUMPTION]."
    )

    is_hdrs = ["Income Statement ($M, ex-EPS)"] + [str(ws_is.cell(4, c).value) for c in ann_cols]
    is_rows = [
        ["Net Sales"] + [fmt_m(ws_is.cell(6, c).value) for c in ann_cols],
        ["Cost of Products Sold (ex-Amort.)"] + [fmt_m(ws_is.cell(8, c).value) for c in ann_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in ann_cols],
        ["  GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in ann_cols],
        ["R&D Expense"] + [fmt_m(ws_is.cell(11, c).value) for c in ann_cols],
        ["SG&A Expense (incl. SBC)"] + [fmt_m(ws_is.cell(12, c).value) for c in ann_cols],
        ["Intangible Amortization"] + [fmt_m(ws_is.cell(13, c).value) for c in ann_cols],
        ["Restructuring, Litigation & Other OpEx"] + [fmt_m(ws_is.cell(14, c).value) for c in ann_cols],
        ["Gain on MiniMed Separation (One-Time)"] + [fmt_m(ws_is.cell(15, c).value) for c in ann_cols],
        ["Operating Profit (GAAP EBIT)"] + [fmt_m(ws_is.cell(16, c).value) for c in ann_cols],
        ["Recurring GAAP EBIT (ex-MiniMed Gain)"] + [fmt_m(ws_is.cell(18, c).value) for c in ann_cols],
        ["  Recurring GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(19, c).value) for c in ann_cols],
        ["Interest Expense, net"] + [fmt_m(ws_is.cell(21, c).value) for c in ann_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(23, c).value) for c in ann_cols],
        ["Net Income Attributable to Medtronic"] + [fmt_m(ws_is.cell(27, c).value) for c in ann_cols],
        ["Diluted Weighted Avg. Shares (M)"] + [f"{float(ws_is.cell(30, c).value):,.1f}" for c in ann_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_usd(ws_is.cell(32, c).value) for c in ann_cols],
        ["Recurring GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(38, c).value) for c in ann_cols],
        ["Non-GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(41, c).value) for c in ann_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_usd(ws_is.cell(43, c).value) for c in ann_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, font_size=7.0, highlight_rows={2, 10, 14, 17, 19},
                     source_note="Medtronic FY24/FY26 Form 10-K, Q4 FY26 & Q2 FY27 Form 8-K, and MDT Financial Model (Income Statement tab) [ASSUMPTION].")

    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 7 — GAAP Gross Margin Expansion Trajectory (FY23A–FY31E)",
              "MDT Financial Model (Income Statement Tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 8 — GAAP EBIT, Non-GAAP Operating & Recurring GAAP EBITDA Margin Progression",
              "MDT Financial Model (Income Statement Tab; SBC strictly expensed in GAAP EBIT & EBITDA) [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_gaap_vs_nongaap.png",
              "Figure 10 — GAAP vs. Non-GAAP Diluted EPS Bridge & Multi-Year Convergence",
              "MDT Financial Model (Income Statement Tab) [ASSUMPTION].")

    # 3.3 Cash Flow, Balance Sheet & Capital Allocation
    add_heading_styled(doc, "3.3 Cash Flow Generation, Balance Sheet Integrity & Capital Allocation", level=2)
    add_body_para(
        doc,
        "Medtronic's free cash flow conversion inflected sharply upward in H1 FY2027, with 6M Levered FCF surging +152% YoY to $2,621M (LTM Q2 FY2027 FCF = $7,006M vs. $5,426M in FY2026A) on stronger operating profitability and lower cash tax payments ($783M vs. $1,394M prior year; Q2 FY2027 Form 8-K). In our Base Case, Levered Free Cash Flow grows from $6,980M in FY2027E (18.8% margin) to $9,537M by FY2031E (21.2% margin), generating $41.3B of cumulative 5-year Levered FCF [ASSUMPTION]. This cash engine comfortably funds: (i) Medtronic's 49-year Dividend Aristocrat payout (~$3.59B/yr at $2.88/sh growing ~2.5% annually, actually saving ~$158M/yr in cash dividends immediately thanks to the 55.03M share MiniMed retirement); (ii) $1.0B–$2.2B/yr of ordinary share buybacks; (iii) disciplined <$1B tuck-in M&A ($1.55B in FY2027E covering Scientia Vascular, SPR Therapeutics, and Contego Medical, followed by $500M/yr); and (iv) steady net deleveraging from 2.0x Net Debt/EBITDA down to 0.4x by FY2031E."
    )

    cf_hdrs = ["Cash Flow & Balance Sheet ($M)"] + [str(ws_cf.cell(4, c).value) for c in ann_cols]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(16, c).value) for c in ann_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(18, c).value) for c in ann_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(22, c).value) for c in ann_cols],
        ["  Levered FCF Margin (%)"] + [fmt_pct(ws_cf.cell(23, c).value) for c in ann_cols],
        ["Acquisitions, net of Cash"] + [fmt_m(ws_cf.cell(19, c).value) for c in ann_cols],
        ["Dividends Paid to Shareholders"] + [fmt_m(ws_cf.cell(26, c).value) for c in ann_cols],
        ["Ordinary Share Repurchases"] + [fmt_m(ws_cf.cell(27, c).value) for c in ann_cols],
        ["Cash & Short-Term Investments (BS)"] + [fmt_m(ws_bs.cell(38, c).value) for c in ann_cols],
        ["Total Gross Debt (BS)"] + [fmt_m(ws_bs.cell(37, c).value) for c in ann_cols],
        ["Net Debt (BS)"] + [fmt_m(ws_bs.cell(39, c).value) for c in ann_cols],
        ["Total Assets (BS)"] + [fmt_m(ws_bs.cell(17, c).value) for c in ann_cols],
        ["Total Equity (BS)"] + [fmt_m(ws_bs.cell(32, c).value) for c in ann_cols],
        ["Balance Check (Assets - L&E = 0)"] + [f"{float(ws_bs.cell(34, c).value):.2f}" for c in ann_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, font_size=7.0, highlight_rows={0, 2, 9, 12},
                     source_note="Medtronic FY24/FY26 Form 10-K, Q1 FY27 10-Q, Q2 FY27 8-K, and MDT Financial Model (CF & BS tabs) [ASSUMPTION].")

    add_chart(doc, "chart_12_fcf_and_conversion.png",
              "Figure 9 — Operating Cash Flow, Levered FCF & FCF Margin (FY23A–FY31E)",
              "MDT Financial Model (Cash Flow Statement Tab) [ASSUMPTION].")
    add_chart(doc, "chart_23_rd_and_capex_intensity.png",
              "Figure 15 — Innovation & Capital Reinvestment Intensity: R&D and CapEx",
              "MDT Financial Model (Income Statement & Cash Flow Statement Tabs) [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_cycle.png",
              "Figure 16 — Working Capital Efficiency & Cash Conversion Cycle (DSO/DIO/DPO)",
              "MDT Financial Model (Balance Sheet Tab; DIO reflects hospital consignment inventory) [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_and_leverage.png",
              "Figure 17 — Senior Notes Debt Maturity Wall (10-K Note 6) & Net Leverage Path",
              "Medtronic FY2026 Form 10-K Note 6 ($28,131M principal) & Balance Sheet Tab [ASSUMPTION].")
    add_chart(doc, "chart_27_capital_allocation_shareholder_returns.png",
              "Figure 18 — Capital Allocation (Dividends + Buybacks) & Post-MiniMed Share Reduction",
              "Medtronic Form 10-K, Oct 2026 Form 425 (55.03M shares retired), & MDT Financial Model [ASSUMPTION].")

    # 3.4 Bear / Base / Bull Scenarios
    add_heading_styled(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 6. Bear / Base / Bull"))
    add_chart(doc, "chart_14_bear_base_bull_revenue_ebitda.png",
              "Figure 11 — Bear / Base / Bull Scenario Operating Trajectory & Implied Valuation Range",
              "MDT Financial Model Scenarios & Valuation Summary Tabs [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. Valuation Analysis — WACC, DCF, Trading Comps & Price Target", level=1)

    add_heading_styled(doc, "4.1 Executive Valuation Summary & Methodology Weighting", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 1. Executive Valuation Summary"))
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 23 — Medtronic plc (MDT) Valuation Football Field Summary ($95.41 Current vs. $113.00 Target)",
              "MDT Financial Model (Valuation Summary Tab: 50% DCF Perp / 25% DCF Exit / 25% MedTech Comps).")

    add_heading_styled(doc, "4.2 Pro Forma Post-MiniMed Capital Structure & Enterprise Bridge", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 2. Pro Forma Post-MiniMed"))

    add_heading_styled(doc, "4.3 Weighted Average Cost of Capital (WACC = 7.77%)", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 3. Weighted Average Cost of Capital"))

    add_heading_styled(doc, "4.4 Discounted Cash Flow (DCF) Valuation, TV Diagnostic & Sensitivities", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 4. Discounted Cash Flow"))
    add_chart(doc, "chart_29_dcf_ev_to_equity_bridge.png",
              "Figure 20 — Base Case DCF Enterprise-to-Equity Value Waterfall Bridge ($116.59/sh Perpetuity)",
              "MDT Financial Model (DCF Tab: WACC 7.77%, g 2.75%, EOY discounting, 1,235.4M pro forma diluted shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 — DCF Perpetuity Growth Sensitivity 5x5 Heatmap (WACC vs. Terminal Growth Rate g)",
              "MDT Financial Model (DCF Tab Table 4A live SUMPRODUCT sensitivity grid; center $116.59 highlighted).")

    add_heading_styled(doc, "4.5 Comparable Company Analysis (10 Large-Cap MedTech Peers)", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 5. Comparable Company Analysis"))
    add_chart(doc, "chart_30_comps_growth_vs_ev_ebitda.png",
              "Figure 21 — Large-Cap MedTech Valuation vs. Growth Regression (LTM EV/EBITDA)",
              "Comparable Companies Tab (Yahoo Finance live market data 2026-11-30; MDT Core FY27E growth).")
    add_chart(doc, "chart_31_peer_valuation_multiples_bar.png",
              "Figure 22 — Large-Cap MedTech Peer Trading Multiples Ranked (LTM EV/EBITDA & Forward P/E)",
              "Comparable Companies Tab (Yahoo Finance live market data 2026-11-30; peer medians marked).")

    add_heading_styled(doc, "4.6 Upcoming Catalysts & Valuation Downside Risks", level=2)
    render_md_block(doc, parse_md_section(val_md, "## 7. Key Upcoming Catalysts"))

    # =========================================================================
    # APPENDICES (A: Catalyst Calendar, B: Hyperlinked Sources, C: Mandatory Disclosures)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix A: Coverage Catalyst Calendar & Model Audit Summary", level=1)
    render_md_block(doc, parse_md_section(ths_md, "## Upcoming Catalyst Calendar"))
    add_body_para(
        doc,
        "Automated Spreadsheet & Verification Audit Summary: MDT_Financial_Model_2026-11-30.xlsx contains 1,246 live Excel formulas across 9 canonical tabs with zero formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #NULL!), zero uncached formulas, zero Excel What-If data tables, and $0.00 Balance Sheet check discrepancy across all 10 historical/projected periods and all 3 scenarios (Bear, Base, Bull). Both validate_dcf.py (PASS, 0 errors; informational TV 80.3% of EV disclosed explicitly without assumption tuning) and live SEC EDGAR + Yahoo Finance verify_coverage.py pass with zero FAILs.",
        size=9.0,
    )

    add_heading_styled(doc, "Appendix B: Data Sources & Primary SEC References", level=1)
    sources_links = [
        ("Medtronic plc FY2026 Annual Report (Form 10-K, filed 2026-06-18, Acc. 0001628280-26-044354)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000162828026044354/mdt-20260424.htm"),
        ("Medtronic plc Q1 FY2027 Quarterly Report (Form 10-Q, filed 2026-09-03, Acc. 0001628280-26-060473)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000162828026060473/mdt-20260731.htm"),
        ("Medtronic plc Q2 FY2027 Earnings Release (Form 8-K Ex. 99.1, filed 2026-11-24, Acc. 0001628280-26-075604)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000162828026075604/exhibit991-fy27q2earningsr.htm"),
        ("Medtronic plc Completion of MiniMed Group, Inc. Separation (Form 8-K Ex. 99.1, filed 2026-10-19)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000162828026066291/exhibit991-statementdatedo.htm"),
        ("Medtronic plc Final Results of MiniMed Exchange Offer (Form 425, filed 2026-10-14)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000162828026065819/a425-finalresultsofexchang.htm"),
        ("Medtronic plc 2026 Definitive Proxy Statement (DEF 14A, filed 2026-08-17)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000161310326000010/mdt-20260816.htm"),
        ("Medtronic plc Q4 & Full-Year FY2026 Earnings Release (Form 8-K Ex. 99.1, filed 2026-06-03)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000162828026040034/exhibit991-fy26q4earningsr.htm"),
        ("Medtronic plc FY2024 Annual Report (Form 10-K, filed 2024-06-20)",
         "https://www.sec.gov/Archives/edgar/data/1613103/000161310324000072/mdt-20240426.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001613103, accessed 2026-11-30)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001613103.json"),
    ]
    for label, url in sources_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name, r_b.font.size = "Calibri", Pt(8.5)
        add_hyperlink(p, label, url)
    add_body_para(
        doc,
        "Market Data: Yahoo Finance (yfinance) daily equity closes (MDT close $95.41 on 2026-11-27), 10-Year U.S. Treasury Yield (^TNX: 4.936%), S&P 500 (^GSPC), and 10 Large-Cap MedTech peer LTM/forward consensus feeds (ABT, SYK, BSX, ISRG, EW, BDX, ZBH, GEHC, BAX, STE) accessed 2026-11-30.",
        size=8.5, italic=True, color=GREY_RGB
    )

    add_heading_styled(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)
    disclosures = [
        "**Draft Status Notice:** This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared as an internal institutional equity research draft and must undergo full supervisory review and human analyst sign-off before any external distribution.",
        "**Not Investment Advice / No Solicitation:** Nothing in this report constitutes personalized investment advice, a fiduciary recommendation, or an offer or solicitation to buy, sell, or hold any security (including Medtronic plc or MiniMed Group, Inc.). Investors should conduct independent due diligence and consult qualified financial, tax, and legal advisors.",
        "**Forward Estimates & Methodology Disclosure:** Historical financial data are extracted directly from primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, Form 425, DEF 14A). All forward projections, TAM estimates, market shares, WACC inputs, terminal growth rates, and peer multiple weightings represent analytical estimates tagged [ASSUMPTION] and are subject to substantial clinical, regulatory, competitive, tax, and macroeconomic uncertainties. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is strictly retained as an expense in GAAP EBIT and DCF UFCF.",
        "**Rating Definitions (12-Month Expected Price Return):** Buy = Expected 12-month price return >= +15.0%; Hold = Expected 12-month price return between -10.0% and +15.0%; Sell = Expected 12-month price return <= -10.0%.",
        "**Analyst Review Sign-Off Block:** Primary Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-30.",
    ]
    for d in disclosures:
        add_bullet_para(doc, d, glyph="▪ ", size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
