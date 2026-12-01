#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage Report Assembler (.docx) for Gartner, Inc. (NYSE: IT)
Reads directly from:
  - research/companies/IT/models/IT_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice-recalculated)
  - research/companies/IT/reports/IT_Research_Document_2026-11-30.md
  - research/companies/IT/reports/IT_Valuation_Analysis_2026-11-30.md
  - research/companies/IT/reports/charts/*.png (23 300-DPI charts)
Produces:
  - research/companies/IT/reports/IT_Initiation_Report_2026-11-30.docx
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
from openpyxl import load_workbook

REPO_ROOT = Path(__file__).resolve().parents[4]
BASE_DIR = REPO_ROOT / "research/companies/IT"
MODEL_PATH = BASE_DIR / "models/IT_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports/IT_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports/IT_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/IT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
RED_BANNER_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)


def set_cell_shading(cell, color_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(color); r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly into Word runs — zero raw markdown tokens left!"""
    text = text.replace("\\$", "$").replace("`", "")
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = token_re.split(text)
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
            r = p.add_run(part)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_heading(doc, text: str, level: int = 1):
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(12 if level == 1 else (8 if level == 2 else 5))
    p.paragraph_format.space_after = Pt(4 if level == 1 else 2)
    r = p.add_run(text.replace("`", "").replace("**", ""))
    r.font.name = "Calibri"
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB if level <= 2 else DARK_RGB
    r.font.size = Pt(13.5 if level == 1 else (11.0 if level == 2 else 10.0))
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p


def add_body(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, bullet_char: str = "•", size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.1
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.bold = True
    rb.font.size = Pt(size)
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *, col_widths=None, bold_rows=None, align_right_from: int = 1, font_size: float = 8.2, footnote: str | None = None):
    bold_rows = set(bold_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("`", "").replace("**", ""))
        r.font.name = "Calibri"; r.font.bold = True; r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_b = i in bold_rows
        bg = MED_BLUE_HEX if is_b else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.bold = is_b; r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if footnote:
        fp = doc.add_paragraph()
        fp.paragraph_format.space_before = Pt(2); fp.paragraph_format.space_after = Pt(6)
        fr = fp.add_run(footnote)
        fr.font.name = "Calibri"; fr.font.italic = True; fr.font.size = Pt(7.8); fr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, filename: str, caption: str, source: str, width_inches: float = 5.9):
    img_path = CHARTS_DIR / filename
    assert img_path.exists(), f"Missing chart: {img_path}"
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.keep_with_next = True
    cap_p.paragraph_format.space_before = Pt(6); cap_p.paragraph_format.space_after = Pt(2)
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"; cr.font.bold = True; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.keep_with_next = True
    img_p.paragraph_format.space_before = Pt(0); img_p.paragraph_format.space_after = Pt(2)
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0); src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"; sr.font.italic = True; sr.font.size = Pt(8.0); sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into sections keyed by ## Heading."""
    sections: dict[str, list[str]] = {}
    cur = "_TOP"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str], *, sub_level: int = 3):
    """Render markdown prose, ###/#### headings, bullet lists, and pipe tables into native Word elements."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_heading(doc, ln[5:].strip(), level=3)
            i += 1; continue
        if ln.startswith("### "):
            add_heading(doc, ln[4:].strip(), level=2)
            i += 1; continue
        if ln.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_before = Pt(3); p.paragraph_format.space_after = Pt(5)
            add_rich_runs(p, ln[2:].strip(), base_size=9.2, base_color=NAVY_RGB)
            i += 1; continue
        # Pipe table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            trows = []
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if len(cells) == len(hdrs):
                    trows.append(cells)
                i += 1
            bold_idx = [k for k, r in enumerate(trows) if "**" in r[0] or "Total" in r[0] or "Median" in r[0] or "Blended" in r[0]]
            add_styled_table(doc, hdrs, trows, bold_rows=bold_idx, align_right_from=2 if len(hdrs) > 4 else 1, font_size=7.8)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(\-|\d+\.)\s+", "", ln)
            bchar = "•" if ln.startswith("- ") else ln.split(".")[0] + "."
            add_bullet(doc, txt, bullet_char=bchar)
            i += 1; continue
        # Italic footnote line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            fp = doc.add_paragraph()
            fp.paragraph_format.space_before = Pt(1); fp.paragraph_format.space_after = Pt(5)
            add_rich_runs(fp, ln, base_size=8.0, base_color=MUTED_RGB)
            i += 1; continue
        # Standard paragraph
        add_body(doc, ln)
        i += 1


def fmt_num(val, kind="usd"):
    if val is None or isinstance(val, str):
        return str(val or "-")
    v = float(val)
    if kind == "usd":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if kind == "usd_int":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "eps":
        return f"${v:,.2f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct_sign":
        return f"{v*100:+.1f}%"
    if kind == "mult":
        return f"{v:.1f}x"
    if kind == "sh":
        return f"{v:.1f}"
    return f"{v:.2f}"


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    # Page setup: Letter, 0.70" top/bottom, 0.75" left/right -> 7.0" printable width (charts <= 6.0" sit cleanly!)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)

    # Set default Normal font to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)

    # Running Header & Footer (Mandatory Draft Disclaimer + Page X of Y)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("GARTNER, INC. (NYSE: IT) — INITIATING COVERAGE | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
    hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = MUTED_RGB

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Report Date: 2026-11-30   |   Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = MUTED_RGB
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = MUTED_RGB
    add_field(r_pg, "PAGE")
    fr2 = ftr.add_run(" of ")
    fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = MUTED_RGB
    r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = MUTED_RGB
    add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE (Dense Institutional Tearsheet)
    # =========================================================================
    # Draft Banner Box
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = btbl.rows[0].cells[0]
    set_cell_shading(bc, RED_BANNER_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.bold = True; br.font.size = Pt(9.0); br.font.color.rgb = RED_RGB

    # Main Title Banner
    ttbl = doc.add_table(rows=1, cols=2)
    ttbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = ttbl.rows[0].cells[0], ttbl.rows[0].cells[1]
    c0.width = Inches(4.7); c1.width = Inches(2.3)
    for c in (c0, c1):
        set_cell_shading(c, NAVY_HEX); set_cell_margins(c, top=80, bottom=80, left=100, right=100)
    p0 = c0.paragraphs[0]; p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE\n"); r0a.font.name = "Calibri"; r0a.font.bold = True; r0a.font.size = Pt(9.5); r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Gartner, Inc. (NYSE: IT)\n"); r0b.font.name = "Calibri"; r0b.font.bold = True; r0b.font.size = Pt(16.5); r0b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r0c = p0.add_run("Post-DOGE Stabilization & Subscription Float Mispriced by GenAI Fear"); r0c.font.name = "Calibri"; r0c.font.italic = True; r0c.font.size = Pt(9.5); r0c.font.color.rgb = RGBColor(0xEA, 0xF1, 0xFB)

    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING: BUY\n"); r1a.font.name = "Calibri"; r1a.font.bold = True; r1a.font.size = Pt(14.0); r1a.font.color.rgb = RGBColor(0x92, 0xD0, 0x50)
    r1b = p1.add_run(f"12M Target: ${ws_val['C11'].value:.2f} (+{ws_val['C17'].value*100:.1f}%)\n"); r1b.font.name = "Calibri"; r1b.font.bold = True; r1b.font.size = Pt(10.5); r1b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r1c = p1.add_run(f"Close (2026-11-27): ${ws_dcf['C7'].value:.2f}\nReport Date: 2026-11-30"); r1c.font.name = "Calibri"; r1c.font.size = Pt(8.5); r1c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Key Statistics Strip Table
    strip_rows = [[
        f"Market Cap: ${ws_dcf['C12'].value:,.1f}M",
        f"Enterprise Value: ${ws_dcf['C19'].value:,.1f}M",
        f"Diluted Shares: {ws_dcf['C11'].value:.3f}M",
        "52W Range: $124.25 – $256.90",
    ], [
        f"Net Debt: ${ws_dcf['C18'].value:,.1f}M (0.9x EBITDA)",
        "LTM EV/EBITDA: 8.9x | FY27E: 8.5x",
        "Consensus Fwd P/E: 11.2x | FCF Yield: 10.9%",
        "Analyst: [ANALYST NAME — REVIEW REQUIRED]",
    ]]
    stbl = doc.add_table(rows=2, cols=4)
    stbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(stbl)
    for r_i, row_vals in enumerate(strip_rows):
        for c_i, txt in enumerate(row_vals):
            cell = stbl.rows[r_i].cells[c_i]
            set_cell_shading(cell, LT_BLUE_HEX if r_i == 0 else ZEBRA_HEX)
            set_cell_margins(cell, top=35, bottom=35, left=50, right=50)
            p = cell.paragraphs[0]; p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt); r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.bold = (r_i == 0); r.font.color.rgb = DARK_RGB

    # Page 1 Core Investment Bullets (4 quantified ■ bullets)
    p_th = doc.add_paragraph(); p_th.paragraph_format.space_before = Pt(5); p_th.paragraph_format.space_after = Pt(2)
    r_th = p_th.add_run("INVESTMENT THESIS SUMMARY"); r_th.font.name = "Calibri"; r_th.font.bold = True; r_th.font.size = Pt(9.5); r_th.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Severe De-Rating Prices In Permanent GenAI Contraction Despite 3-Quarter CV Acceleration:** Down -68.1% from its February 2025 high ($584.01) to $186.56, Gartner trades at 8.9x LTM GAAP EBITDA (8.5x FY27E) and a 10.9% FCF yield — below distressed peer Forrester (10.3x) and systems integrator Accenture (10.8x). Yet Q3 2026 filings show total Contract Value accelerated for the third straight quarter to $5.3B (+2.5% YoY FX-neutral; +2.8% ex-U.S. Federal), with global wallet retention rebounding to 99.0% and CV/enterprise rising +13.5% YoY to $421k.",
        "**DOGE Federal Shock Largely Scrubbed & Portfolio Upgraded via Digital Markets Divestiture:** U.S. Federal/DOGE cancellations dragged FY2025 CV growth by ~300 bps (+1% total vs. ~+4% ex-Fed) but have already narrowed to a 30 bps headwind in Q3 2026. Concurrently, selling Digital Markets to G2 in Feb 2026 ($99.8M net cash) removed a structurally declining 30%-margin drag, structurally lifting GAAP Gross Margin from 68.4% (FY25A) to 70.2% (LTM Q3 2026) and 70.8%–71.8% projected.",
        "**Prepaid Subscription Float & Shrink-the-Float Capital Allocation Power Mid-Teens EPS Compounding:** Core Insights (80%+ of revenue, 77.6% Q3 contribution margin) bills upfront, creating a $2.58B–$2.81B Deferred Revenue negative working-capital float and $1.29B LTM FCF. Management retired $3.21B of shares in FY25–9M26 (-19% share count to 63.08M) while keeping Net Debt at just 0.9x GAAP EBITDA (0.8x Adj.) with full investment-grade ratings (Moody's Baa3, S&P BBB-, Fitch BBB).",
        "**Conservative Base Case Yields $277.00 Target (+48.5%) with 2.2:1 Base/Bear Skew:** Modeling conservative +3.4% 5Y GAAP revenue CAGR (+4.1% core — under half historical 10%+ targets) with Stock-Based Compensation strictly expensed in GAAP EBIT/UFCF, our 50/25/25 blend ($297.74 DCF PG / $265.21 DCF Exit / $247.34 Comps) supports $277.00/sh vs. Bear $145.72 (-21.9%) and Bull $398.48 (+113.6%).",
    ]
    for b in p1_bullets:
        p_b = add_bullet(doc, b, bullet_char="■", size=8.1)
        p_b.paragraph_format.space_after = Pt(1.8)
        p_b.paragraph_format.line_spacing = 1.05

    # Embedded Figure 1 on Page 1 (compact 4.2" so the full Financial Summary Table fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — Gartner, Inc. (IT) 24-Month Share Price Performance vs. S&P 500", "Yahoo Finance (2024-11-27 to 2026-11-27 close); Equity Research Estimates.", width_inches=4.15)

    # Page 1 Financial Summary Table (FY2023A–FY2027E)
    p1_cols = [4, 5, 6, 8, 9]
    p1_hdrs = ["Financial Summary ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Total Consolidated Revenue ($M)", *[fmt_num(ws_is.cell(6, c).value, "usd") for c in p1_cols]],
        ["GAAP Gross Margin %", *[fmt_num(ws_is.cell(10, c).value, "pct") for c in p1_cols]],
        ["GAAP EBITDA (SBC Expensed, $M)", *[fmt_num(ws_is.cell(36, c).value, "usd") for c in p1_cols]],
        ["GAAP EBITDA Margin %", *[fmt_num(ws_is.cell(37, c).value, "pct") for c in p1_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_num(ws_is.cell(32, c).value, "eps") for c in p1_cols]],
        ["Levered Free Cash Flow ($M)", *[fmt_num(ws_cf.cell(33, c).value, "usd") for c in p1_cols]],
        ["Net Debt / GAAP EBITDA", *[fmt_num(ws_bs.cell(47, c).value, "mult") for c in p1_cols]],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows=[0, 2, 4, 5], align_right_from=1, font_size=7.4,
                     footnote="Source: Gartner FY2025 Form 10-K, Q3 2026 Form 10-Q; IT_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "Note: Table of Contents page numbers populate automatically upon LibreOffice / Microsoft Word field update.", size=8.2)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    res_sections = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    val_sections = parse_md_sections(VALUATION_MD.read_text(encoding="utf-8"))

    add_heading(doc, "1. Investment Thesis & Key Risks", level=1)
    add_heading(doc, "1.1 Core Investment Thesis & Market Dislocation", level=2)
    add_body(doc, "We initiate coverage of **Gartner, Inc. (NYSE: IT)** with a **Buy** rating and a **12-Month Price Target of $277.00** (+48.5% upside vs. the November 27, 2026 close of $186.56). Few high-quality compounding franchises in the S&P 500 have experienced as dramatic a valuation reset as Gartner over the past 22 months: shares fell -68.1% from their February 4, 2025 all-time high of $584.01 to a 52-week low of $124.25 in June 2026 before stabilizing near $186.56. At current levels, investors can acquire the dominant global C-suite research and advisory platform at **8.9x LTM GAAP EBITDA** (8.5x FY2027E GAAP EBITDA), **11.2x consensus forward P/E**, and a **10.9% LTM Free Cash Flow yield** — multiples normally reserved for structurally shrinking legacy media or low-margin IT staffing firms.")
    add_body(doc, "Our deep-dive review of Gartner's FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 Proxy Statement, and Q3 2026 Earnings Supplement demonstrates that the selloff conflated a **quantifiable, largely transitory U.S. Federal/DOGE contract shock** (~300 bps CV drag in FY2025, already shrunk to just 30 bps in Q3 2026) with a **bear-case GenAI obsolescence narrative** that is contradicted by improving enterprise retention and expanding wallet size ($421,000 average CV per enterprise in Q3 2026, +13.5% YoY). Even without assuming Gartner returns to its historical 10%+ double-digit Contract Value algorithm, conservative mid-single-digit core growth (+4.1% 5Y Core Revenue CAGR), post-Digital Markets gross margin uplift (+240–340 bps), prepaid negative-NWC float cash generation, and aggressive buybacks (-19% share count in FY25–9M26) generate compelling risk-adjusted upside.")

    add_heading(doc, "1.2 Four Pillars of the Investment Case", level=2)
    add_bullet(doc, "**Pillar 1 — Inflecting Contract Value Momentum as DOGE Headwinds Anniversary:** Total FX-neutral Contract Value accelerated sequentially for the third consecutive quarter in Q3 2026 to $5.3B (+2.5% YoY; +2.8% ex-U.S. Federal). Global Business Sales (GBS, $1.3B CV) grew +3.7% YoY with Sales and Finance practices growing high single digits, while GTS ($4.0B CV) improved +90 bps sequentially to +2.1% YoY (+2.5% ex-Fed).")
    add_bullet(doc, "**Pillar 2 — Proprietary Non-Public Data, Decision Insurance & AskGartner Defend the Moat:** Open-web LLMs cannot replicate Gartner's confidential software contract-pricing benchmarks, private CIO peer networks, Magic Quadrant procurement gravity, or live Executive Partner counsel. Rolling out AskGartner to 100% of clients in October 2025 — paired with a 50% active library expansion and 75% faster report cycle times — embeds GenAI inside Gartner's walled garden while enterprise AI ROI failures (78% failing to scale AI per Sept 2026 survey) fuel advisory demand.")
    add_bullet(doc, "**Pillar 3 — Post-Divestiture Margin Upgrade & Prepaid Subscription Float:** Divesting Digital Markets to G2 on February 5, 2026 ($99.8M net cash proceeds) permanently removed a -39% shrinking, 30.2%-margin drag, lifting GAAP Gross Margin to 70.2% LTM (70.8%–71.8% projected) while Insights delivers 77.6% contribution margins and a $2.58B–$2.81B Deferred Revenue prepaid float.")
    add_bullet(doc, "**Pillar 4 — Counter-Cyclical Share Shrinkage Backed by Investment-Grade Credit:** Retiring $3.21B of shares in FY2025–9M2026 at depressed valuations (9M26 avg $152.32/sh) shrank shares from 77.97M to 63.08M, yet Net Debt remains just $1,347.5M (0.9x GAAP EBITDA / 0.8x Adj.) with $1,633.1M cash, $1.0B undrawn revolver, zero debt maturities until July 2028, and investment-grade ratings (Moody's Baa3, S&P BBB-, Fitch BBB).")

    add_heading(doc, "1.3 Comprehensive Risk Assessment (Company, Industry, Financial & Macro)", level=2)
    render_md_lines(doc, res_sections.get("9. Comprehensive Risk Assessment", []))

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Prose + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "2. Company 101: Business, History, Management & Industry", level=1)

    company_map = [
        ("1. Company Overview", "2.1 Company Overview", None),
        ("2. Company History", "2.2 Company History & Strategic Evolution", ("chart_07_segment_contribution_margins.png", "Figure 7 — Segment Gross Contribution Margins & Digital Markets Mix Upgrade", "Gartner FY2025 10-K Note 16 & Q3 2026 10-Q MD&A.")),
        ("3. Management Team & Corporate Governance", "2.3 Management Team & Corporate Governance", ("chart_27_ownership_structure.png", "Figure 27 — Institutional & Insider Beneficial Ownership Structure", "Gartner 2026 DEF 14A (filed 2026-04-15, p. 58).")),
        ("4. Products & Services", "2.4 Products & Services Portfolio", ("chart_05_contract_value_gts_gbs.png", "Figure 5 — Insights Contract Value (CV): GTS vs. GBS Growth Trajectory", "Gartner FY23–FY25 10-K, Q3 2026 Earnings Release; Base Case [ASSUMPTION].")),
        ("5. Customers & Go-to-Market Strategy", "2.5 Customers & Go-to-Market Strategy", ("chart_06_retention_wallet_client.png", "Figure 6 — GTS & GBS Wallet Retention and Client Retention Stabilization", "Gartner FY2023–FY2025 Form 10-K & Q3 2026 Form 10-Q MD&A.")),
        ("6. Industry Overview", "2.6 Industry Overview & The GenAI Debate", None),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Moat Assessment", ("chart_16_competitive_positioning_matrix.png", "Figure 16 — Competitive Margin Positioning (Bubble = Enterprise Value)", "Yahoo Finance (2026-11-27 close); Comparable Companies tab.")),
        ("8. Market Opportunity (TAM / SAM / SOM)", "2.8 Market Opportunity (TAM / SAM / SOM)", ("chart_15_tam_sam_penetration.png", "Figure 15 — Enterprise Insights Market Opportunity vs. Current Penetration", "Gartner FY2025 10-K & Investor Presentations; Analyst SAM [ASSUMPTION].")),
    ]
    for src_key, nice_hdr, chart_spec in company_map:
        add_heading(doc, nice_hdr, level=2)
        render_md_lines(doc, res_sections.get(src_key, []))
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_inches=5.8)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "3. Financial Analysis, Projections & Scenario Analysis", level=1)

    add_heading(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 2026)", level=2)
    add_body(doc, "From FY2022A through FY2025A, Gartner grew consolidated GAAP revenue from **$5,475.8M** to **$6,497.2M** (+5.9% 3-year CAGR), driven by resilient expansion in Business and Technology Insights ($4,516.0M FY2023A to $5,072.6M FY2025A) and post-pandemic acceleration in destination Conferences ($389.3M FY2022A to $644.7M FY2025A). On an LTM Q3 2026 basis, GAAP revenue dipped -0.8% to **$6,444.3M** solely due to the February 5, 2026 divestiture of Digital Markets (Other revenue fell from $227.4M in FY2025A to $69.4M LTM and $0.0M in Q3 2026). Excluding divested operations, core Q3 2026 revenue grew +2.4% YoY (+2.6% FX-neutral), while GAAP Gross Margin expanded +180 bps to **70.2%** and LTM GAAP Operating Income rebounded to **$1,310.0M (20.3% EBIT margin)** following the roll-off of FY2025's $150.0M Digital Markets goodwill impairment.")
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2030E)", "Gartner FY23/FY25 10-K, Q3 2026 10-Q; IT_Financial_Model_2026-11-30.xlsx [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Reportable Segment (FY2022A–FY2030E, Stacked Area)", "Gartner FY23/FY25 10-K Note 16 & Q3 2026 10-Q; Base Case [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Primary Geographic Market (FY2022A–FY2030E, Stacked Bar)", "Gartner FY23/FY25 10-K Note 9 & Q3 2026 10-Q Note 4; Base Case [ASSUMPTION].", width_inches=5.8)

    add_heading(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body(doc, "Our Base Case (`Case = 2`) anchors FY2026E strictly to management's raised November 3, 2026 guidance (Core Adjusted Revenue >= $6,405M, Adjusted EBITDA >= $1,615M, Free Cash Flow >= $1,235M) while modeling a disciplined, deliberately conservative medium-term recovery that accounts for GenAI seat scrutiny and QBH/analyst reinvestment:")
    add_bullet(doc, "**Segment Revenue Build:** Insights grows +2.3% in FY2026E ($5,189.2M vs. $5,180M guidance floor), gradually accelerating as U.S. Federal/DOGE anniversaries to +3.8% (FY27E), +4.8% (FY28E), +5.2% (FY29E), and +5.0% (FY30E) — reaching $6,238.1M (+4.2% 5Y CAGR, less than half Gartner's pre-2025 10%+ target). Conferences rises +10.3% in FY2026E ($711.2M across 55 destination conferences) before moderating to +4.0%–5.0%/yr ($847.2M FY30E). Consulting bottoms at -6.6% in FY2026E ($516.0M) and recovers +2.5%–3.5%/yr ($581.9M FY30E) supported by Q3 2026's +8.8% backlog rebound. Consolidated revenue reaches **$7,667.1M** in FY2030E (+3.4% 5Y GAAP CAGR; +4.1% Core CAGR ex-Digital Markets).")
    add_bullet(doc, "**Gross Margin & Operating Expense Discipline (SBC Strictly Expensed):** Shedding Digital Markets permanently lifts GAAP Gross Margin from 68.4% (FY25A) to **70.8% in FY2026E** and **71.8% by FY2030E** (+100 bps operating leverage). GAAP SG&A (inclusive of ~$161M–$188M/yr Stock-Based Compensation, ~2.5% of revenue) holds elevated at 47.8% in FY2026E and 47.6% in FY2027E to fund QBH sales and research analyst capacity additions before leveraging modestly to 46.8% by FY2030E. Intangible amortization follows Q3 2026 10-Q Note 3 exactly ($80.1M FY26E stepping down to $20.3M FY30E). GAAP EBITDA margin expands conservatively from **23.1% (FY26E)** to **25.0% (FY30E)** (Non-GAAP Adjusted EBITDA ex-SBC: 25.5% to 27.5%).")
    add_bullet(doc, "**Prepaid Negative-NWC Float, CapEx & Buybacks:** Capital expenditures remain asset-light at 1.5%–1.6% of revenue ($96.5M–$122.7M/yr). Ending Deferred Revenue scales at 55.5%–56.8% of Insights revenue ($2,880M FY26E → $3,542M FY30E), generating recurring positive working-capital cash inflows ($85M–$132M/yr) and lifting Levered FCF from **$1,214.0M (FY26E)** to **$1,657.3M (FY30E)** (21.6% FCF margin). We model organic FCF-funded share repurchases of $1,370M in FY26E ($1,220M 9M actual + $150M Q4E) and $950M–$1,100M/yr in FY27E–FY30E, reducing diluted shares to 49.3M and driving GAAP Diluted EPS from **$14.03 (FY26E)** to **$26.73 (FY30E)** (+17.5% 4Y EPS CAGR) while transitioning the balance sheet to **$668.4M net cash** by FY2030E.")

    add_chart(doc, "chart_10_gross_margin_trajectory.png", "Figure 10 — GAAP Gross Profit & Margin Expansion Post-Digital Markets Sale", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_11_ebitda_gaap_vs_nongaap.png", "Figure 11 — GAAP EBITDA (SBC Expensed) vs. Non-GAAP Adjusted EBITDA", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_08_deferred_revenue_float.png", "Figure 8 — Prepaid Subscription Float: Deferred Revenues vs. Fees Receivable", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png", "Figure 12 — Levered Free Cash Flow (CFO - CapEx) & FCF Margin Trajectory", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx [ASSUMPTION].", width_inches=5.8)

    add_heading(doc, "3.3 Capital Structure, Liquidity & Capital Allocation", level=2)
    add_body(doc, "Gartner's capital structure combines investment-grade balance-sheet durability with high-velocity equity shrinkage. As of September 30, 2026, Gartner held **$1,633.1M in cash and cash equivalents** (66% international; ~$500M required operationally, leaving ~$1.1B deployable) plus **$1.0B in undrawn capacity** on its March 2029 senior unsecured revolving credit facility (4.0x maximum leverage covenant vs. 1.5x actual consolidated leverage; Q3 2026 10-Q Note 8). All **$3,000.0M of debt principal** ($2,980.6M net carrying value) is 100% fixed-rate across five staggered Senior Note tranches maturing from **2028 to 2035** at an attractive **4.34% weighted-average coupon**, with zero maturities until July 2028 and investment-grade ratings from all three agencies (**Moody's Baa3, S&P BBB-, Fitch BBB**). Although GAAP Stockholders' Equity turned modestly negative (-$34.7M at Q3 2026) due to -$10.24B in cumulative Treasury Stock buybacks, this is an accounting artifact of returning >100% of historical cumulative earnings rather than balance-sheet distress.")
    add_chart(doc, "chart_13_share_buybacks_and_count.png", "Figure 13 — Aggressive Share Shrinkage: Buybacks ($M) & Diluted Share Count", "Gartner FY23/FY25 10-K, Q3 2026 10-Q; Base Case [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_25_net_debt_and_leverage.png", "Figure 25 — Balance Sheet Liquidity, Gross Debt & Net Leverage Trajectory", "Gartner FY23/FY25 10-K, Q3 2026 10-Q; Base Case [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_26_debt_maturity_schedule.png", "Figure 26 — Fixed-Rate Investment-Grade Senior Notes Maturity Schedule", "Gartner Q3 2026 Form 10-Q Note 8 & Q3 2026 Earnings Slides.", width_inches=5.8)

    add_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body(doc, "Our workbook integrates a single workbook-wide scenario switch (`Scenarios!C4`: Case 1 = Bear, Case 2 = Base, Case 3 = Bull) that dynamically drives all three financial statements and DCF cash flows with exact 0.0000 Balance Sheet reconciliation in every case. In our **Bear Case (25% probability)**, GenAI research agents drive -1.0% to -2.0% annual Insights contraction, compressing GAAP EBITDA margin from 23.2% LTM to 17.5% by FY2030E and reversing the negative-NWC float into a cash drag ($126.07 DCF PG / $119.99 DCF Exit / $145.72 Blended). In our **Bull Case (20% probability)**, AI governance complexity accelerates Insights growth to +7.0%–9.0%, expanding GAAP EBITDA margin to 29.2% ($444.50 DCF PG / $420.98 DCF Exit / $398.48 Blended).")
    add_chart(doc, "chart_14_scenario_revenue_ebitda.png", "Figure 14 — Bear / Base / Bull Financial Scenario Trajectories (FY2025A–FY2030E)", "IT_Financial_Model_2026-11-30.xlsx (Scenarios tab — Case 1/2/3 [ASSUMPTION]).", width_inches=5.9)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    val_map = [
        ("1. Executive Valuation Summary & Rating", "4.1 Executive Valuation Reconciliation", ("chart_32_valuation_football_field.png", "Figure 32 — Gartner (IT) Multi-Methodology Valuation Football Field", "IT_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Yahoo Finance.")),
        ("2. Weighted Average Cost of Capital (WACC) Build", "4.2 Weighted Average Cost of Capital (WACC)", None),
        ("3. Discounted Cash Flow (DCF) Valuation", "4.3 Discounted Cash Flow (DCF) & Sensitivity Analysis", None),
        ("4. Comparable Company Analysis (10 Enterprise Info Services & Research Peers)", "4.4 Comparable Company Analysis (10 Peers)", None),
        ("5. Scenario Analysis & Probability-Weighted Expected Value", "4.5 Probability-Weighted Scenario Cross-Check", None),
        ("6. Key Catalysts & Risk Triggers (12–18 Months)", "4.6 Key Catalysts & Thesis-Breaker Triggers", None),
    ]
    for src_key, nice_hdr, chart_spec in val_map:
        add_heading(doc, nice_hdr, level=2)
        render_md_lines(doc, val_sections.get(src_key, []))
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_inches=5.9)
        if src_key == "3. Discounted Cash Flow (DCF) Valuation":
            add_chart(doc, "chart_29_dcf_value_bridge.png", "Figure 29 — Base Case DCF Enterprise-to-Equity Value Bridge", "IT_Financial_Model_2026-11-30.xlsx (DCF tab; 63.881M TSM Diluted Shares).", width_inches=5.8)
            add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF Sensitivity Matrix: WACC vs. Terminal Growth ($/share)", "IT_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity grid).", width_inches=5.5)
        if src_key.startswith("4. Comparable Company"):
            add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 30 — Peer Valuation: LTM Revenue Growth vs. EV / LTM EBITDA", "Yahoo Finance (2026-11-27 close); Comparable Companies tab.", width_inches=5.8)
            add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 31 — Comparable Company Valuation Multiples (EV/EBITDA & Fwd P/E)", "Yahoo Finance (2026-11-27 close); Comparable Companies tab.", width_inches=5.9)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Extracted Directly from Excel)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix A: Extended Financial Model Statements (FY2022A–FY2030E)", level=1)
    ext_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ext_hdrs = ["Line Item ($M)"] + [ws_is.cell(4, c).value.replace("FY20", "FY") for c in ext_cols]

    add_heading(doc, "A.1 Consolidated Income Statement (Base Case)", level=2)
    is_table_rows = []
    for r, lbl, kind in [
        (6, "Total Consolidated Revenue", "usd"), (7, "YoY Revenue Growth %", "pct"),
        (8, "Cost of Services & Product Dev", "usd"), (9, "GAAP Gross Profit", "usd"),
        (10, "GAAP Gross Margin %", "pct"), (11, "SG&A Expense (incl. SBC)", "usd"),
        (12, "Depreciation", "usd"), (13, "Amortization of Intangibles", "usd"),
        (18, "Operating Income (GAAP EBIT)", "usd"), (19, "GAAP EBIT Margin %", "pct"),
        (23, "Pre-Tax Income (EBT)", "usd"), (24, "Income Tax Provision", "usd"),
        (26, "GAAP Net Income", "usd"), (30, "Diluted Shares (M)", "sh"),
        (32, "GAAP Diluted EPS ($)", "eps"), (36, "GAAP EBITDA (SBC Expensed)", "usd"),
        (37, "GAAP EBITDA Margin %", "pct"), (38, "Memo: Stock-Based Comp (SBC)", "usd"),
        (40, "Non-GAAP Adjusted EBITDA", "usd"),
    ]:
        is_table_rows.append([lbl] + [fmt_num(ws_is.cell(r, c).value, kind) for c in ext_cols])
    add_styled_table(doc, ext_hdrs, is_table_rows, bold_rows=[0, 3, 8, 12, 14, 15, 18], align_right_from=1, font_size=7.0,
                     footnote="Source: Gartner FY23/FY25 Form 10-K, Q3 2026 Form 10-Q; IT_Financial_Model_2026-11-30.xlsx (Income Statement tab [ASSUMPTION]).")

    add_heading(doc, "A.2 Consolidated Cash Flow Statement (Base Case)", level=2)
    cf_table_rows = []
    for r, lbl, kind in [
        (6, "GAAP Net Income", "usd"), (7, "Depreciation & Amortization", "usd"),
        (8, "Stock-Based Compensation", "usd"), (14, "Change in Deferred Revenues", "usd"),
        (16, "Cash from Operations (CFO)", "usd"), (18, "Capital Expenditures (CapEx)", "usd"),
        (20, "Cash from Investing (CFI)", "usd"), (23, "Net Debt Issuances / (Repay)", "usd"),
        (24, "Share Repurchases (Treasury)", "usd"), (25, "Cash from Financing (CFF)", "usd"),
        (29, "Ending Cash & Equivalents", "usd"), (33, "Levered Free Cash Flow", "usd"),
        (34, "FCF Margin %", "pct"),
    ]:
        cf_table_rows.append([lbl] + [fmt_num(ws_cf.cell(r, c).value, kind) for c in ext_cols])
    add_styled_table(doc, ext_hdrs, cf_table_rows, bold_rows=[4, 6, 9, 10, 11], align_right_from=1, font_size=7.0,
                     footnote="Source: Gartner FY23/FY25 Form 10-K, Q3 2026 Form 10-Q; IT_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab [ASSUMPTION]).")

    add_heading(doc, "A.3 Consolidated Balance Sheet Highlights (Base Case)", level=2)
    bs_table_rows = []
    for r, lbl, kind in [
        (6, "Cash and Cash Equivalents", "usd"), (7, "Fees Receivable, Net", "usd"),
        (11, "Total Current Assets", "usd"), (13, "Net PP&E", "usd"),
        (15, "Goodwill", "usd"), (16, "Intangible Assets, Net", "usd"),
        (19, "TOTAL ASSETS", "usd"), (21, "AP & Accrued Liabilities", "usd"),
        (23, "Deferred Revenues (Current)", "usd"), (25, "Total Current Liabilities", "usd"),
        (27, "Long-Term Debt, Net", "usd"), (31, "TOTAL LIABILITIES", "usd"),
        (39, "Total Stockholders' Equity", "usd"), (41, "Balance Sheet Check (= 0.00)", "usd"),
        (45, "Net Debt / (Net Cash)", "usd"),
    ]:
        bs_table_rows.append([lbl] + [fmt_num(ws_bs.cell(r, c).value, kind) for c in ext_cols])
    add_styled_table(doc, ext_hdrs, bs_table_rows, bold_rows=[2, 6, 9, 11, 12, 13, 14], align_right_from=1, font_size=7.0,
                     footnote="Source: Gartner FY23/FY25 Form 10-K, Q3 2026 Form 10-Q; IT_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = 0.00 every period).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix B: Data Sources & Primary Filing References", level=1)
    refs = [
        ("Gartner, Inc. FY2025 Form 10-K (Period Ended Dec 31, 2025; filed Feb 12, 2026; Accession 0000749251-26-000112)", "https://www.sec.gov/Archives/edgar/data/749251/000074925126000112/it-20251231.htm"),
        ("Gartner, Inc. Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; filed Nov 3, 2026; Accession 0000749251-26-000307)", "https://www.sec.gov/Archives/edgar/data/749251/000074925126000307/it-20260930.htm"),
        ("Gartner, Inc. Q3 2026 Earnings Release (Form 8-K, Ex. 99.1; filed Nov 3, 2026; Accession 0000749251-26-000305)", "https://www.sec.gov/Archives/edgar/data/749251/000074925126000305/it-09302026xex991.htm"),
        ("Gartner, Inc. 2026 Definitive Proxy Statement (DEF 14A; filed Apr 15, 2026; Accession 0000749251-26-000159)", "https://www.sec.gov/Archives/edgar/data/749251/000074925126000159/it-20260415.htm"),
        ("Gartner, Inc. FY2023 Form 10-K (Historical FY2021–FY2023; filed Feb 15, 2024; Accession 0000749251-24-000006)", "https://www.sec.gov/Archives/edgar/data/749251/000074925124000006/it-20231231.htm"),
        ("Gartner, Inc. Form 8-K — $800M Senior Notes Issuance (2031 & 2035 Notes; filed Nov 20, 2025)", "https://www.sec.gov/Archives/edgar/data/749251/000119312525289854/d98932d8k.htm"),
        ("Gartner, Inc. Form 8-K — CLO Departure (filed Oct 8, 2026) & NEO Comp Update (filed Nov 19, 2026)", "https://www.sec.gov/Archives/edgar/data/749251/000119312526467771/d188671d8k.htm"),
        ("Gartner Investor Relations — 2025 Annual Report & Q3 2026 Earnings Supplement (Nov 3, 2026)", "https://investor.gartner.com/"),
        ("Yahoo Finance Market Data — NYSE: IT, S&P 500 (^GSPC), 10Y Treasury (^TNX) & 10 Peers (2026-11-27 close)", "https://finance.yahoo.com/quote/IT"),
    ]
    for idx, (label, url) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(3)
        r_num = p.add_run(f"{idx}. {label} — ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.8); r_num.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved by a Supervisory Analyst or Compliance Officer and may not be distributed externally, published, or relied upon to execute securities transactions without formal human analyst verification and sign-off.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to purchase or sell Gartner, Inc. (`NYSE: IT`) or any comparable issuer mentioned herein.",
        "**Methodology, Assumptions & Source Provenance:** All historical financial figures are sourced from Gartner, Inc.'s primary SEC EDGAR filings (FY2023 & FY2025 Form 10-K, Q1–Q3 2026 Form 10-Q, 2026 DEF 14A, and 2025–2026 Form 8-K filings) and verified market close feeds as of November 27, 2026. Forward financial projections, scenario weights, ERP, credit spread, terminal growth rates, exit multiples, and peer-discount assumptions represent explicit analyst estimates tagged `[ASSUMPTION]`. Non-disclosed private competitor metrics are explicitly tagged `[ASSUMPTION]` or `[UNSOURCED]`. GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-Month Expected Total Return thresholds: **Buy** (`>= +15.0%`), **Hold** (`-10.0%` to `+15.0%`), **Sell** (`<= -10.0%`).",
        "**Analyst Review & Sign-Off Block:** Prepared for Review By: **[ANALYST NAME — REVIEW REQUIRED]** | Supervisory Review: **[SUPERVISORY REVIEW — PENDING]** | Report Date: **2026-11-30** | Market Data As Of: **2026-11-27**.",
    ]
    for d_txt in disclaimers:
        add_body(doc, d_txt, size=8.5, space_after=4.0)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
