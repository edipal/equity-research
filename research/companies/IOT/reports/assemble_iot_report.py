#!/usr/bin/env python3
"""Programmatically assemble institutional Initiating Coverage DOCX report for Samsara Inc. (NYSE: IOT).

Reads cached values directly from LibreOffice-recalculated IOT_Financial_Model_2026-11-30.xlsx,
embeds all 22 300 DPI PNG charts (<= 6.0" width), converts Task 1 & Task 3 prose cleanly with
ZERO raw markdown tokens, adds Word XML TOC / PAGE / NUMPAGES fields, clickable SEC hyperlinks,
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

REPO = Path("/home/antigravity/edipal/equity-research")
IOT_DIR = REPO / "research/companies/IOT"
MODEL_XLSX = IOT_DIR / "models/IOT_Financial_Model_2026-11-30.xlsx"
RES_MD = IOT_DIR / "reports/IOT_Research_Document_2026-11-30.md"
VAL_MD = IOT_DIR / "reports/IOT_Valuation_Analysis_2026-11-30.md"
CHART_DIR = IOT_DIR / "reports/charts"
OUT_DOCX = IOT_DIR / "reports/IOT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LT_GREY_HEX = "F2F2F2"
CRIMSON_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
CRIMSON_RGB = RGBColor(0xC0, 0x00, 0x00)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF") -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, u])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text: str, size_pt: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly so ZERO raw markdown tokens remain."""
    # Strip markdown links [label](url) -> label (url)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(size_pt)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(size_pt)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(size_pt)
        r.font.color.rgb = base_color


def add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading(level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.bold = True
    r.font.size = Pt(13.5 if level == 1 else (11.5 if level == 2 else 10.5))
    r.font.color.rgb = NAVY_RGB
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)


def add_body_p(doc: Document, text: str, space_after: float = 4.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, size_pt=9.5)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "• ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.5)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, size_pt=9.5)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     highlight_rows: set[int] | None = None, font_size: float = 8.0,
                     col_widths: list[float] | None = None, source_note: str | None = None) -> None:
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Repeat header row across page breaks
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, 45, 45, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for r_idx, row_vals in enumerate(rows):
        is_hl = r_idx in highlight_rows
        fill_hex = MED_BLUE_HEX if is_hl else (LT_GREY_HEX if r_idx % 2 == 1 else "FFFFFF")
        trPr_r = tbl.rows[r_idx + 1]._tr.get_or_add_trPr()
        trPr_r.append(OxmlElement("w:cantSplit"))
        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx + 1, c_idx)
            set_cell_shading(cell, fill_hex)
            set_cell_margins(cell, 35, 35, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (c_idx == 0 and str(val).startswith("**"))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row.cells[c_idx].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / fname
    if not img_path.is_file():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(1)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def render_md_section(doc: Document, md_text: str, heading_pattern: str,
                      next_heading_pattern: str | None = None,
                      chart_injections: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Extract a markdown section and render headings, paragraphs, bullets, and tables cleanly."""
    lines = md_text.splitlines()
    start_idx = None
    end_idx = len(lines)
    for i, l in enumerate(lines):
        if start_idx is None and re.match(heading_pattern, l.strip()):
            start_idx = i + 1
            continue
        if start_idx is not None and next_heading_pattern and re.match(next_heading_pattern, l.strip()):
            end_idx = i
            break
    if start_idx is None:
        return

    chart_injections = chart_injections or {}
    sec_lines = lines[start_idx:end_idx]
    i = 0
    while i < len(sec_lines):
        l = sec_lines[i].strip()
        if not l or l == "---":
            i += 1
            continue
        # Subheading ###
        if l.startswith("### "):
            sub_t = l[4:].strip()
            add_heading_styled(doc, sub_t, level=2)
            if sub_t in chart_injections:
                fn, cap, src = chart_injections[sub_t]
                add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Markdown table
        if l.startswith("|") and i + 1 < len(sec_lines) and sec_lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in l.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(sec_lines) and sec_lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in sec_lines[i].strip().strip("|").split("|")])
                i += 1
            add_styled_table(doc, hdrs, t_rows, font_size=7.6)
            continue
        # Bullet or numbered list
        if re.match(r"^[-*•]\s+", l):
            add_bullet_p(doc, re.sub(r"^[-*•]\s+", "", l))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", l):
            m = re.match(r"^(\d+\.\s+)(.*)", l)
            add_bullet_p(doc, m.group(2), bullet_char=m.group(1))
            i += 1
            continue
        # Normal paragraph
        add_body_p(doc, l)
        i += 1


def fmt_m(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    return f"${val:,.1f}" if val >= 0 else f"(${abs(val):,.1f})"


def fmt_p(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    return f"{val*100:.1f}%"


def fmt_eps(val) -> str:
    if val is None or isinstance(val, str):
        return str(val or "-")
    return f"${val:.2f}" if val >= 0 else f"(${abs(val):.2f})"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_text = RES_MD.read_text(encoding="utf-8")

    doc = Document()
    # Margins: 0.7" left/right, 0.65" top/bottom -> 7.1" usable width (charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Institutional Footer with Draft Notice + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Samsara Inc. (NYSE: IOT)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(8)
        r1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(8)
        r2.font.color.rgb = GREY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8)
        r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Prominent Draft Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = ban_tbl.cell(0, 0)
    set_cell_shading(bc, CRIMSON_HEX)
    set_cell_margins(bc, 40, 40, 80, 80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(9.5)
    br.font.bold = True
    br.font.color.rgb = WHITE_RGB

    # Header Block (Left: INITIATING COVERAGE + Company | Right: Rating Box)
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = hdr_tbl.cell(0, 0), hdr_tbl.cell(0, 1)
    c_left.width = Inches(4.8)
    c_right.width = Inches(2.3)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, LT_BLUE_HEX)
    set_cell_margins(c_left, 70, 70, 100, 80)
    set_cell_margins(c_right, 70, 70, 80, 80)

    lp1 = c_left.paragraphs[0]
    lp1.paragraph_format.space_after = Pt(2)
    lr1 = lp1.add_run("INITIATING COVERAGE   |   EQUITY RESEARCH")
    lr1.font.name = "Calibri"; lr1.font.size = Pt(9); lr1.font.bold = True; lr1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    lp2 = c_left.add_paragraph()
    lp2.paragraph_format.space_after = Pt(2)
    lr2 = lp2.add_run("Samsara Inc. (NYSE: IOT)")
    lr2.font.name = "Calibri"; lr2.font.size = Pt(18); lr2.font.bold = True; lr2.font.color.rgb = WHITE_RGB
    lp3 = c_left.add_paragraph()
    lp3.paragraph_format.space_after = Pt(0)
    lr3 = lp3.add_run("Category-Leading Connected Operations Platform Overextended on SBC-Adjusted Cash Flows\nReport Date: November 30, 2026 | Market Close: November 27, 2026 | [ANALYST NAME — REVIEW REQUIRED]")
    lr3.font.name = "Calibri"; lr3.font.size = Pt(8.2); lr3.font.color.rgb = WHITE_RGB

    curr_px = float(ws_val["C5"].value)
    tgt_px = float(ws_val["C7"].value)
    tgt_raw = float(ws_val["C6"].value)
    imp_ret = float(ws_val["C8"].value)
    rating_s = str(ws_val["C9"].value)

    rp1 = c_right.paragraphs[0]
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(2)
    rr1 = rp1.add_run(f"RATING: {rating_s}")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.bold = True; rr1.font.color.rgb = CRIMSON_RGB
    rp2 = c_right.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run(
        f"12M Target Price: ${tgt_px:.2f} (Raw: ${tgt_raw:.2f})\n"
        f"Current Price (11/27): ${curr_px:.2f}\n"
        f"Implied 12M Return: {imp_ret*100:+.1f}%\n"
        f"52-Week Range: ${ws_val['C11'].value:.2f} – ${ws_val['D11'].value:.2f}"
    )
    rr2.font.name = "Calibri"; rr2.font.size = Pt(8.5); rr2.font.bold = True; rr2.font.color.rgb = DARK_RGB

    # Key Market & Valuation Data Strip
    snap_rows = [[
        f"Diluted Mkt Cap: ${ws_val['G6'].value:,.1f}M",
        f"Enterprise Value: ${ws_val['G10'].value:,.1f}M",
        f"TSM Shares: {ws_val['G5'].value:.2f}M",
        f"Cash & Mkt Sec: ${ws_val['G8'].value + ws_val['G9'].value:,.1f}M ($0 Debt)",
        f"WACC / g: {ws_wacc['C27'].value*100:.2f}% / {ws_dcf['C20'].value*100:.2f}%",
    ]]
    stbl = doc.add_table(rows=1, cols=5)
    stbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, txt in enumerate(snap_rows[0]):
        c = stbl.cell(0, idx)
        set_cell_shading(c, LT_GREY_HEX)
        set_cell_margins(c, 35, 35, 45, 45)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(txt)
        r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.bold = True; r.font.color.rgb = NAVY_RGB

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3)
    p_sp.paragraph_format.space_after = Pt(2)
    r_k = p_sp.add_run("KEY INVESTMENT HIGHLIGHTS")
    r_k.font.name = "Calibri"; r_k.font.size = Pt(9.5); r_k.font.bold = True; r_k.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating at SELL — $25.00 Target Price (-37.7% vs. $40.12 Close):** Blending 50% 10Y DCF Perpetuity ($19.20 at 11.07% WACC, 3.25% g, EOY), 25% DCF Exit Multiple ($29.15 at 18.0x FY36E GAAP EBITDA), and 25% Trading Comps ($33.68 at 8.0x NTM Rev) yields $25.31 unrounded ($25.00 rounded; Prob-Wt: $25.37).",
        "**Elite Franchise Priced Beyond Perfection:** Samsara reached $2.125B ARR (+30% YoY), 3,605 $100K+ accounts, >$500M ARR from $1M+ customers (>50% YoY), 4 consecutive GAAP-profitable quarters, and $1.33B net cash ($0 debt). Yet at $23.20B EV (11.3x FY27E / 9.6x NTM rev), Reverse DCF implies $18.45B FY36E sales (27.6% 10Y CAGR; 2.88x Base UFCF).",
        "**The SBC Chasm Drives Valuation Dislocation:** Management touts 20.9% FY27E Non-GAAP EBIT margins and 13.8% LTM FCF margins (50.4% Non-GAAP Rule of 40), yet $330.6M LTM SBC (17.9% rev; $659.7M unrecognized RSUs) leaves LTM GAAP EBIT at +1.0% (31.2% GAAP Rule of 40) and Economic FCF ex-SBC negative at -$75.1M (-4.1%).",
        "**Deceleration & Structural Headwinds Skew Risk/Reward Down:** Q3 FY27 guidance ($514M–$516M, +24% YoY) signals a -600 bps growth step-down vs. Q2. Lowest-in-peer FCF margin (13.8% vs. 26.4% median), Asian JDM tariff exposure, Motive/Geotab/OEM competition, and 84.4% Class B founder control cap valuation support.",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.05
        rb = p.add_run("■ ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        add_rich_runs(p, b, size_pt=8.4)

    # Figure 1 Stock Chart on Page 1 (compact 5.05" width so full summary table stays on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: Samsara Inc. (NYSE: IOT) — 1-Year Daily Share Price vs. Moving Averages & $25.00 Target",
              "Yahoo Finance Closing Prices through November 27, 2026 & Analyst Estimates [ASSUMPTION].",
              width_in=5.05)

    # Page 1 Financial Summary Table (FY24A–FY28E extracted LIVE from Excel!)
    p1_cols = [3, 4, 5, 6, 7, 8]
    p1_hdrs = ["Financial Summary ($M, ex. EPS)", "FY2024A", "FY2025A", "FY2026A", "LTM Q2 FY27A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["Non-GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(34, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(43, c).value) for c in p1_cols],
        ["GAAP Levered FCF (CFO - CapEx)"] + [fmt_m(ws_cf.cell(32, c).value) for c in p1_cols],
        ["Economic FCF ex-SBC (FCF - SBC)"] + [fmt_m(ws_cf.cell(34, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 3, 5, 8}, font_size=7.4,
                     source_note="FY2026 10-K (2026-03-16), Q2 FY2027 10-Q (2026-09-08), Analyst Model (IOT_Financial_Model_2026-11-30.xlsx) [ASSUMPTION for FY27E–FY28E].")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "(Table of Contents automatically populates upon opening in Microsoft Word or LibreOffice PDF export.)", space_after=8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_body_p(doc,
        "We initiate coverage of Samsara Inc. (NYSE: IOT) with a **SELL** rating and a **12-Month Target Price of $25.00** "
        "(rounded from $25.31 unrounded blended fair value), implying **-37.7% downside** from the November 27, 2026 closing price of **$40.12**. "
        "Our stance reflects a disciplined institutional distinction between **business quality** and **equity valuation**. Samsara has built an "
        "unquestionably impressive Connected Operations Platform serving the physical economy—growing Ending ARR 30% YoY to $2.125 billion, expanding "
        "$100K+ enterprise customers to 3,605 (+30.1% YoY), processing more than 25 trillion annual IoT data points, and achieving four consecutive "
        "quarters of GAAP profitability with $1.33 billion in debt-free liquidity. However, at a **$24.53 billion diluted market capitalization** "
        "(611.35 million Treasury Stock Method diluted shares) and **$23.20 billion Enterprise Value** (11.3x FY2027E revenue; 9.6x calendarized NTM "
        "revenue), the equity discounts a decade of flawless hypergrowth while overlooking $330.6 million in annual Stock-Based Compensation (17.9% of "
        "LTM revenue) and structural hardware fulfillment working-capital drag."
    )

    add_heading_styled(doc, "Four Core Pillars Underpinning Our SELL Rating", level=2)
    thesis_pillars = [
        "**1. The Stock-Based Compensation (SBC) Chasm Conceals Weak Economic Cash Flow:** Management highlights 20.2% LTM Non-GAAP operating margins (21% FY2027E guidance) and 13.8% LTM GAAP Levered FCF margins ($255.5 million), generating a headline Non-GAAP Rule of 40 score of 50.4%. Yet GAAP Stock-Based Compensation totaled $315.0 million (19.5% of revenue) in FY2026A and $330.6 million (17.9%) in LTM Q2 FY2027—leaving LTM GAAP EBIT margin at just +1.0% ($19.4 million), LTM GAAP Rule of 40 at 31.2%, and **true Economic FCF ex-SBC negative at -$75.1 million (-4.1% margin)**. With $659.7 million of unrecognized RSU expense vesting over just 1.5 years (Q2 FY2027 10-Q, Note 10) and 29.04 million new evergreen shares added to the 2021 Equity Incentive Plan in FY2027, SBC remains a formidable real economic claim on shareholders.",
        "**2. Reverse DCF Proves $40.12 Prices In Impossible Multi-Decade Hypergrowth:** Discounting true economic Unlevered Free Cash Flow (ZERO SBC add-back!) at an **11.07% WACC** (4.94% 10-Year U.S. Treasury yield + 1.23 Blume-adjusted Beta × 5.00% ERP), our 10-Year Base Case—which generously models revenue quadrupling from $1.62 billion (FY26A) to **$6.44 billion (FY36E)** and GAAP EBIT margins expanding +3,320 bps to **30.0%** ($1.47 billion FY36E UFCF)—yields only **$19.20/share** on Perpetuity Growth (3.25% g, EOY) and **$29.15/share** on Exit Multiple (18.0x FY36E GAAP EBITDA). To justify $40.12 today, Reverse DCF math shows Samsara would need to generate **$4.24 billion in FY2036E UFCF (2.88x our Base Case)** and **$18.45 billion in FY2036E revenue**—a blistering **27.6% 10-year revenue CAGR**!",
        "**3. Trading Multiple Premium Exceeds Operating Cash-Conversion Quality:** Across our 10-peer vertical/industrial and cloud SaaS comparable group (GWRE, PCOR, BSY, TRMB, DDOG, NOW, CRM, NET, TYL, MANH), the peer median trades at **6.3x EV/NTM Revenue** with a **20.1% LTM GAAP EBITDA margin** and **26.4% LTM FCF margin**. Samsara trades at **9.6x EV/NTM Revenue**—a +53% premium to median—despite posting the **lowest LTM FCF margin (13.8%)** in the entire 10-peer cohort and trailing median GAAP EBITDA margin by -1,740 bps (2.7% vs. 20.1%). Even granting Samsara an **8.0x growth-adjusted multiple** (+27% above peer median) implies **$33.68/share (-16.0%)**.",
        "**4. Deceleration Catalysts, Hardware Fulfillment Friction & Dual-Class Governance:** Management's Q3 FY2027 revenue guidance ($514M–$516M, +24% YoY) already signals a 600 bps growth step-down from Q2's +30% pace. Structurally, scaling physical devices requires heavy capitalized Connected Device Costs ($489.5M carrying balance; -$113.1M LTM cash outflow) and Asian JDM supply-chain/tariff exposure, while intense AI-camera competition (Motive, Geotab, Netradyne, Platform Science OEM embeds) and **84.4% Class B founder super-voting control** (Sanjit Biswas 39.6% + John Bicket 38.4%) cap strategic M&A floor optionality.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp)

    add_chart(doc, "chart_02_relative_performance_indexed.png",
              "Figure 2: 3-Year Relative Performance — Samsara (IOT) vs. S&P 500 & IGV Software ETF",
              "Yahoo Finance Daily Closing Prices (November 27, 2023 – November 27, 2026).")

    add_heading_styled(doc, "Key Risks & Disconfirming Evidence (What Could Prove Our SELL Wrong)", level=2)
    add_body_p(doc,
        "Intellectual honesty requires highlighting the credible bull case that could invalidate our SELL recommendation. First, Samsara's emerging "
        "**Operational AI Agents** (AI Safety Coach, automated DVIR/compliance orchestration), **Asset Tags**, and pure-software **Connected Forms/Maintenance** "
        "could trigger an ARPU and gross-margin super-cycle (>80% GAAP GM), keeping ARR growth above 25%–28% past $4 billion scale. Second, management "
        "initiated RSU net-share settlement ($70.4M cash in H1 FY27); if Samsara pairs aggressive RSU grant reductions (<10% of revenue by FY29E) with "
        "a formal share buyback deployed from its $1.33 billion liquidity balance, per-share economic FCF could inflect sharply ahead of our Base Case. "
        "Third, a macro decline in the 10-Year U.S. Treasury yield below 3.75% would expand long-duration SaaS multiples across the board. A full "
        "12-factor risk matrix across Company, Industry, Financial, and Macroeconomic dimensions is detailed in Section 2.9."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Prose + Embedded Charts!)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. COMPANY 101 — BUSINESS, STRATEGY, MANAGEMENT & COMPETITIVE LANDSCAPE", level=1)

    company_sections = [
        ("2.1 Company Overview", r"^## 1\. COMPANY OVERVIEW", r"^## 2\. COMPANY HISTORY", {}),
        ("2.2 Company History & Evolution", r"^## 2\. COMPANY HISTORY", r"^## 3\. MANAGEMENT TEAM", {}),
        ("2.3 Management Team & Corporate Governance", r"^## 3\. MANAGEMENT TEAM", r"^## 4\. PRODUCTS", {}),
        ("2.4 Products & Services", r"^## 4\. PRODUCTS", r"^## 5\. CUSTOMERS", {}),
        ("2.5 Customers & Go-to-Market Strategy", r"^## 5\. CUSTOMERS", r"^## 6\. INDUSTRY OVERVIEW", {}),
        ("2.6 Industry Overview", r"^## 6\. INDUSTRY OVERVIEW", r"^## 7\. COMPETITIVE LANDSCAPE", {}),
        ("2.7 Competitive Landscape", r"^## 7\. COMPETITIVE LANDSCAPE", r"^## 8\. MARKET OPPORTUNITY", {}),
        ("2.8 Market Opportunity (TAM / SAM)", r"^## 8\. MARKET OPPORTUNITY", r"^## 9\. RISK ASSESSMENT", {}),
        ("2.9 Comprehensive Risk Assessment", r"^## 9\. RISK ASSESSMENT", r"^## 10\. DATA SOURCES", {}),
    ]
    for sec_title, start_pat, end_pat, inj in company_sections:
        add_heading_styled(doc, sec_title, level=2)
        render_md_section(doc, res_text, start_pat, end_pat, inj)
        if sec_title == "2.4 Products & Services":
            add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
                      "Figure 3: Revenue by Type — Subscription Platform (~98% Recurring) vs. Other Revenue (FY24A–FY31E)",
                      "FY2026 Form 10-K Note 7 & Analyst Base Model [ASSUMPTION].")
        elif sec_title == "2.5 Customers & Go-to-Market Strategy":
            add_chart(doc, "chart_06_enterprise_customer_expansion.png",
                      "Figure 4: Enterprise Penetration — $100K+ ARR Customers & Implied Average ARR per Account",
                      "FY2026 Form 10-K, Q2 FY2027 10-Q & Analyst Base Model [ASSUMPTION].")
        elif sec_title == "2.8 Market Opportunity (TAM / SAM)":
            add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
                      "Figure 5: Revenue by Geography — United States vs. International Mix Expansion (FY24A–FY31E)",
                      "FY2026 Form 10-K Note 14, Q2 FY2027 10-Q Note 12 & Analyst Base Model [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_heading_styled(doc, "3.1 Revenue Trajectory, ARR Momentum & Geographic Mix Assumptions", level=2)
    add_body_p(doc,
        "Samsara has delivered best-in-class top-line durability across its public tenure, compounding revenue from $428.4 million in FY2022A to "
        "$1,618.6 million in FY2026A (39.4% 4-year CAGR) and $1,847.6 million in LTM Q2 FY2027A (+30.2% H1 FY27 YoY). Ending ARR crossed "
        "**$2,124.7 million** in Q2 FY2027 (+30% YoY for the third consecutive quarter), supported by $134.1 million in Q2 Net New ARR (+28% YoY) "
        "and a record **$4,285.2 million in Remaining Performance Obligations (RPO)** ($1,838.9 million current RPO recognized over the next 12 months; "
        "Q2 FY2027 10-Q, Note 7). In our Base Case (`Case = 2`, `[ASSUMPTION]`), we model FY2027E revenue of **$2,055.2 million (+27.0% YoY)**—slightly "
        "above management's $2,043M–$2,047M guidance range to reflect Samsara's historical beat cadence—before moderating organically to **22.9% in FY2028E "
        "($2,525.5M)**, **19.8% in FY2029E ($3,026.6M)**, **17.4% in FY2030E ($3,552.0M)**, and **15.4% in FY2031E ($4,097.4M)** (20.4% 5-year CAGR). "
        "International markets (Western Europe, Canada, Mexico) grow at a 28.7% 5-year CAGR in Base Case, expanding from 14.4% of FY26A revenue ($233.1M) "
        "to 20.2% by FY31E ($825.9M)."
    )

    add_chart(doc, "chart_05_arr_and_nnarr_trajectory.png",
              "Figure 6: Ending ARR, Annual Net New ARR (NNARR) & YoY Growth Deceleration (FY24A–FY31E)",
              "FY2025/FY2026 Form 10-K, Q2 FY2027 Form 8-K & Analyst Base Model [ASSUMPTION].")
    add_chart(doc, "chart_07_quarterly_revenue_momentum.png",
              "Figure 7: Quarterly Revenue & YoY Growth Cadence Including Q3 FY27 Guidance Deceleration",
              "Samsara Form 10-Q/10-K Filings & Q2 FY2027 Earnings Release Guidance (September 3, 2026).")

    # Full Revenue & KPI Table from Excel
    all_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    stmt_hdrs = ["Revenue & KPIs ($M)", "FY24A", "FY25A", "FY26A", "LTM Q2'27", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_tbl_rows = [
        ["United States Revenue"] + [fmt_m(ws_rev.cell(6, c).value) for c in all_cols],
        ["International Revenue"] + [fmt_m(ws_rev.cell(9, c).value) for c in all_cols],
        ["Total Revenue"] + [fmt_m(ws_rev.cell(12, c).value) for c in all_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_rev.cell(13, c).value) for c in all_cols],
        ["Subscription Revenue"] + [fmt_m(ws_rev.cell(16, c).value) for c in all_cols],
        ["  Subscription Mix (%)"] + [fmt_p(ws_rev.cell(17, c).value) for c in all_cols],
        ["Ending ARR"] + [fmt_m(ws_rev.cell(24, c).value) for c in all_cols],
        ["Net New ARR (NNARR)"] + [fmt_m(ws_rev.cell(26, c).value) for c in all_cols],
        ["Customers > $100K ARR"] + [f"{int(round(ws_rev.cell(27, c).value)):,}" for c in all_cols],
        ["Remaining Perf. Oblig. (RPO)"] + [fmt_m(ws_rev.cell(31, c).value) for c in all_cols],
    ]
    add_styled_table(doc, stmt_hdrs, rev_tbl_rows, highlight_rows={2, 6, 8}, font_size=7.0,
                     source_note="FY2026 10-K, Q2 FY2027 10-Q/8-K & Analyst Model (Revenue Model Tab) [ASSUMPTION for FY27E–FY31E].")

    add_heading_styled(doc, "3.2 Gross Margin, Operating Leverage & The SBC Chasm", level=2)
    add_body_p(doc,
        "Samsara has achieved substantial gross margin expansion—rising +580 bps from 70.9% in FY2022A to **76.7% in FY2026A** and **77.2% in Q2 FY2027A** "
        "—driven by cloud-hosting optimization, lower per-unit cellular/hardware costs, and higher pure-software attach (Connected Forms, Maintenance, AI Agents). "
        "We model Base GAAP gross margin expanding gradually by +180 bps over five years to **78.5% by FY2031E** `[ASSUMPTION]`, reflecting ongoing mix shift "
        "toward software applications tempered by Asian JDM tariff and AI compute/memory cost inflation. On the operating expense line, GAAP S&M declines from "
        "42.2% of revenue in FY2026A to **33.5% by FY2031E**, R&D from 21.3% to **15.5%**, and G&A from 16.5% to **9.5%**—propelling **GAAP Operating Margin "
        "from -3.2% (FY26A) to +2.5% (FY27E) and +20.0% ($819.5M) by FY2031E** (and Non-GAAP operating margin from 17.4% to **31.0%**)."
    )
    add_body_p(doc,
        "Crucially, however, investors must confront the **SBC Chasm**: GAAP Stock-Based Compensation totaled **$315.0 million (19.5% of revenue) in FY2026A** "
        "and **$330.6 million (17.9%) in LTM Q2 FY2027**, explaining almost 100% of the ~19-percentage-point spread between Non-GAAP EBIT (20.2% LTM) and "
        "GAAP EBIT (+1.0% LTM). Even as we model SBC stepping down by -900 bps over five years to **10.5% of revenue ($430.2M) in FY2031E** `[ASSUMPTION]`, "
        "cumulative FY2027E–FY2031E SBC still totals **$2.02 billion**, expanding weighted-average diluted shares from **590.5M (Q2 FY27A)** to **650.0M (FY31E)** "
        "(even after accounting for ~$605M of cumulative cash outflows for RSU net-share tax withholding!). Consequently, Samsara's **GAAP Operating Rule of 40** "
        "stands at just **29.5% in FY2027E** and **35.4% in FY2031E**—far below management's 46%–50% Non-GAAP optics."
    )

    add_chart(doc, "chart_08_gross_margin_and_opex_leverage.png",
              "Figure 8: GAAP Gross Margin & Functional Operating Expense Leverage (FY24A–FY31E)",
              "FY2026 Form 10-K & Analyst Base Model (D&A and SBC embedded in functional GAAP lines) [ASSUMPTION].")
    add_chart(doc, "chart_09_gaap_vs_nongaap_ebit_chasm.png",
              "Figure 9: The SBC Chasm — GAAP Operating Margin vs. Management Non-GAAP Operating Margin",
              "FY2026 Form 10-K, Form 8-K Reconciliations & Analyst Base Model [ASSUMPTION].")
    add_chart(doc, "chart_10_sbc_expense_and_dilution_bridge.png",
              "Figure 10: Stock-Based Compensation Expense ($M & % Rev) vs. Diluted Share Count (FY24A–FY31E)",
              "FY2026 Form 10-K, Q2 FY2027 Form 10-Q Note 10 & Analyst Base Model [ASSUMPTION].")
    add_chart(doc, "chart_11_rule_of_40_gaap_vs_nongaap.png",
              "Figure 11: Rule of 40 Reality Check — Non-GAAP vs. GAAP EBIT vs. Economic FCF ex-SBC",
              "FY2026 Form 10-K, Q2 FY2027 Form 8-K & Analyst Base Model [ASSUMPTION].")

    # Full Consolidated Income Statement Table from Excel
    is_tbl_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in all_cols],
        ["Cost of Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in all_cols],
        ["GAAP Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in all_cols],
        ["  GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in all_cols],
        ["Research & Development"] + [fmt_m(ws_is.cell(11, c).value) for c in all_cols],
        ["Sales & Marketing"] + [fmt_m(ws_is.cell(13, c).value) for c in all_cols],
        ["General & Administrative"] + [fmt_m(ws_is.cell(15, c).value) for c in all_cols],
        ["Lease Impairment & Legal"] + [fmt_m(ws_is.cell(17, c).value) for c in all_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(20, c).value) for c in all_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in all_cols],
        ["GAAP EBITDA (incl. SBC)"] + [fmt_m(ws_is.cell(23, c).value) for c in all_cols],
        ["Interest & Other Income, Net"] + [fmt_m(ws_is.cell(25, c).value) for c in all_cols],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(27, c).value) for c in all_cols],
        ["GAAP Net Income (Loss)"] + [fmt_m(ws_is.cell(29, c).value) for c in all_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(34, c).value) for c in all_cols],
        ["Memo: SBC Expense ($M)"] + [fmt_m(ws_is.cell(37, c).value) for c in all_cols],
        ["Memo: Non-GAAP EBIT ($M)"] + [fmt_m(ws_is.cell(40, c).value) for c in all_cols],
        ["Memo: Non-GAAP Diluted EPS"] + [fmt_eps(ws_is.cell(43, c).value) for c in all_cols],
    ]
    add_styled_table(doc, ["Income Statement ($M, ex. EPS)"] + stmt_hdrs[1:], is_tbl_rows,
                     highlight_rows={0, 2, 8, 13, 14, 17}, font_size=6.8,
                     source_note="FY2026 Form 10-K, Q2 FY2027 Form 10-Q & Analyst Base Model (Income Statement Tab) [ASSUMPTION for FY27E–FY31E].")

    add_heading_styled(doc, "3.3 Cash Flow Quality, Contract Fulfillment Accounting & Fortress Balance Sheet", level=2)
    add_body_p(doc,
        "Samsara's balance sheet is among the cleanest in enterprise software: as of Q2 FY2027 (August 1, 2026), the company held **$291.4 million in cash "
        "and cash equivalents**, **$537.5 million in short-term investments**, and **$496.8 million in liquid available-for-sale long-term fixed-income "
        "securities** (commercial paper, U.S. government/agency debt, and investment-grade corporate bonds; Q2 FY2027 10-Q, Note 3)—totaling **$1,325.7 million "
        "in cash and marketable securities with $0.0 million in financial debt** ($69.5M ASC 842 operating lease liabilities excluded from debt/EV). "
        "While GAAP Operating Cash Flow rose impressively to $236.2M in FY2026A ($288.4M LTM Q2 FY27A) and GAAP Levered FCF reached $207.4M ($255.5M LTM), "
        "cash flow quality must be adjusted for two critical realities: (1) GAAP CFO adds back **$330.6M of non-cash SBC**, meaning **true Economic FCF ex-SBC "
        "was -$107.5M in FY2026A and -$75.1M in LTM Q2 FY27**, only inflecting modestly positive to **+$119.6M (5.8% margin) in FY2027E**; and (2) physical "
        "device deployments and sales commissions required -$180.5M of combined LTM cash outflows ($489.5M Connected Device Costs + $294.3M Deferred Commissions "
        "on balance sheet), partially financed by $852.8M of customer Deferred Revenue."
    )

    add_chart(doc, "chart_12_fcf_vs_economic_fcf_ex_sbc.png",
              "Figure 12: Cash Flow Quality — GAAP Levered FCF vs. True Economic FCF ex-SBC (FY24A–FY31E)",
              "FY2026 Form 10-K, Q2 FY2027 Form 10-Q & Analyst Base Model [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_liquidity_and_rpo.png",
              "Figure 13: Debt-Free Cash & Marketable Securities vs. Contracted RPO Backlog (FY24A–FY31E)",
              "FY2026 Form 10-K, Q2 FY2027 Form 10-Q Note 3 & Note 7 & Analyst Base Model [ASSUMPTION].")
    add_chart(doc, "chart_14_connected_device_and_commissions_wc.png",
              "Figure 14: Hardware-Enabled SaaS Contract Accounting — Deferred Revenue vs. Capitalized Costs",
              "FY2025/FY2026 Form 10-K & Q2 FY2027 Form 10-Q Consolidated Balance Sheets.")

    # Cash Flow & Balance Sheet Summary Table
    cf_bs_rows = [
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(19, c).value) for c in all_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(21, c).value) for c in all_cols],
        ["GAAP Levered FCF (CFO - CapEx)"] + [fmt_m(ws_cf.cell(32, c).value) for c in all_cols],
        ["  GAAP FCF Margin (%)"] + [fmt_p(ws_cf.cell(33, c).value) for c in all_cols],
        ["Economic FCF ex-SBC (FCF - SBC)"] + [fmt_m(ws_cf.cell(34, c).value) for c in all_cols],
        ["  Economic FCF ex-SBC Margin (%)"] + [fmt_p(ws_cf.cell(35, c).value) for c in all_cols],
        ["Total Cash & Marketable Sec."] + [fmt_m(ws_bs.cell(42, c).value) for c in all_cols],
        ["Total Financial Debt ($0)"] + [fmt_m(ws_bs.cell(43, c).value) for c in all_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(21, c).value) for c in all_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(36, c).value) for c in all_cols],
        ["Balance Sheet Check (= $0.0)"] + [fmt_m(ws_bs.cell(38, c).value) for c in all_cols],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + stmt_hdrs[1:], cf_bs_rows,
                     highlight_rows={2, 4, 6, 10}, font_size=6.8,
                     source_note="FY2026 Form 10-K, Q2 FY2027 Form 10-Q & Analyst Base Model (CF & BS Tabs) [ASSUMPTION for FY27E–FY31E].")

    add_heading_styled(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc,
        "Our workbook integrates a single dynamic scenario toggle (`Case = 1/2/3` on `Scenarios`) driving all 3-statement and 10-year DCF projections: "
        "**Bear Case (25% probability, $15.88 blended fair value)** models freight/industrial capex contraction and intensified Motive/Geotab price competition "
        "compressing 5-year revenue CAGR to 15.0% ($3.26B FY31E), stalling GAAP gross margins at 76.5%, and capping FY31E GAAP EBIT margin at 12.5% (19.5% FY36E). "
        "**Base Case (50% probability, $25.31 blended fair value)** reflects disciplined 20.4% 5-year revenue CAGR ($4.10B FY31E; $6.44B FY36E), 78.5% FY31E GM, "
        "and 20.0% FY31E GAAP EBIT margin (30.0% FY36E). **Bull Case (25% probability, $34.98 blended fair value)** assumes an AI Agents & international "
        "adoption super-cycle driving 23.9% 5-year CAGR ($4.73B FY31E; $8.29B FY36E), 79.8% FY31E GM, and 24.5% FY31E GAAP EBIT margin (35.0% FY36E). Notably, "
        "**even our Bull Case blended fair value ($34.98) sits -12.8% below the current $40.12 market price** (only Bull Case Exit Multiple alone at 22x FY36E "
        "EBITDA reaches $49.03)."
    )
    add_chart(doc, "chart_15_scenario_revenue_and_ebit.png",
              "Figure 15: Bear / Base / Bull Scenario Comparison — FY31E Scale, GAAP EBIT Margin & Blended Value",
              "Samsara Integrated Financial Model (Scenarios & Valuation Summary Tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. MULTI-METHODOLOGY VALUATION ANALYSIS", level=1)

    add_heading_styled(doc, "4.1 WACC & Discounted Cash Flow (DCF) Valuation", level=2)
    add_body_p(doc,
        "We derive Samsara's intrinsic value using a **10-Year Explicit DCF (FY2027E–FY2036E)** discounted under the **End-of-Year (EOY)** convention at an "
        "**11.07% gross-capitalization WACC** (`4.94%` spot 10-Year U.S. Treasury yield `^TNX` on Nov 27, 2026 + `1.23` Blume-adjusted Beta from 59-month "
        "regression vs. S&P 500 × `5.00%` Equity Risk Premium; 100% equity weight given $0.0M financial debt). Crucially, Stock-Based Compensation is "
        "**100% expensed inside GAAP EBIT and UFCF (ZERO SBC add-back!)**. Under our Base Case, PV of explicit 10-year UFCFs totals **$3,598.1 million** "
        "(34.6% of EV), while Perpetuity Terminal Value (`g = 3.25%`) contributes **$6,811.1 million** (65.4% of EV—squarely within the 50%–70% institutional "
        "diagnostic band), yielding **$10,409.2 million EV**. Adding $828.9M Cash & ST Investments and $496.8M Long-Term AFS Fixed-Income Investments ($0 debt) "
        "produces **$11,734.9 million Equity Value**, or **$19.20/share** across 611.35M TSM diluted shares (-52.2%). Cross-checking via an **18.0x FY2036E "
        "GAAP EBITDA Exit Multiple** yields **$16,497.7M EV** and **$29.15/share** (-27.3%)."
    )

    # WACC & DCF Bridge Summary Table
    dcf_sum_rows = [
        ["Risk-Free Rate (^TNX, 11/27/2026)", "4.94%", "PV of Explicit 10Y UFCF (EOY)", fmt_m(ws_dcf["C44"].value)],
        ["Raw Beta (59M) / Blume-Adjusted Beta", "1.34 / 1.23", "PV of Perpetuity TV (g = 3.25%)", f"{fmt_m(ws_dcf['C46'].value)} (65.4% EV)"],
        ["Equity Risk Premium (ERP)", "5.00%", "Implied EV (Perpetuity / Exit 18x)", f"{fmt_m(ws_dcf['C47'].value)} / {fmt_m(ws_dcf['G47'].value)}"],
        ["Gross-Cap Weights (Equity / Debt)", "100.0% / 0.0%", "Plus: Cash, ST & LT Fixed-Income Inv.", fmt_m(ws_dcf["C16"].value + ws_dcf["C17"].value)],
        ["Weighted Average Cost of Capital", "11.07%", "Implied Equity (Perp. / Exit 18x)", f"{fmt_m(ws_dcf['C52'].value)} / {fmt_m(ws_dcf['G52'].value)}"],
        ["TSM Diluted Shares (Basic+RSU+Opt)", "611.35M", "Implied Price (Perp. / Exit 18x)", f"${ws_dcf['C54'].value:.2f} / ${ws_dcf['G54'].value:.2f}"],
    ]
    add_styled_table(doc, ["WACC Parameter", "Value", "DCF Valuation Bridge ($M)", "Base Output"], dcf_sum_rows,
                     highlight_rows={4, 5}, font_size=7.8,
                     source_note="Samsara Financial Model (WACC & DCF Tabs) & Yahoo Finance (Nov 27, 2026) [ASSUMPTION].")

    add_chart(doc, "chart_16_10y_dcf_ufcf_and_pv_waterfall.png",
              "Figure 16: 10-Year Explicit UFCF (Zero SBC Add-Back) & EOY Present Value Composition",
              "Samsara Financial Model (DCF Tab — 11.07% WACC, EOY Discounting) [ASSUMPTION].")
    add_chart(doc, "chart_17_dcf_ev_to_equity_bridge.png",
              "Figure 17: DCF Perpetuity Growth Enterprise-to-Equity Valuation Bridge ($19.20/sh Base)",
              "Samsara Financial Model (DCF Tab) & Q2 FY2027 Form 10-Q Balance Sheet [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18: DCF Perpetuity 5x5 Sensitivity Heatmap — WACC vs. Terminal Growth Rate ($/sh)",
              "Samsara Financial Model (DCF Tab — Live SUMPRODUCT Matrix, Center = $19.20) [ASSUMPTION].")

    add_heading_styled(doc, "4.2 Comparable Company Analysis (10 Vertical/Industrial & Cloud Peers)", level=2)
    add_body_p(doc,
        "We benchmark Samsara against 10 public vertical/industrial software, geospatial/fleet, and cloud SaaS peers (`GWRE`, `PCOR`, `BSY`, `TRMB`, `DDOG`, "
        "`NOW`, `CRM`, `NET`, `TYL`, `MANH`) as of November 27, 2026 close. While Samsara's 30.2% LTM revenue growth outperforms the 13.8% peer median by "
        "+1,640 bps, its **2.7% LTM GAAP EBITDA margin** and **13.8% LTM FCF margin** sit sharply below the 20.1% and 26.4% peer medians, respectively. "
        "Applying a disciplined **8.0x EV / NTM Revenue multiple** (+27% growth premium over the 6.3x peer median, capped below the 9.5x 75th percentile due "
        "to heavy SBC dilution and hardware working-capital intensity) to Samsara's $2,408.0M NTM revenue yields **$19,263.6M EV** and **$33.68/share** "
        "(-16.0%; Peer Median 6.3x = **$27.01**; 75th Percentile 9.5x = **$39.60**)."
    )

    # Full 10-Peer Comps Table + Mandatory Stats from Excel
    comp_hdrs = ["Company", "Ticker", "Price", "EV ($M)", "LTM Rev", "Growth", "GM %", "EBITDA %", "FCF %", "EV/LTM", "EV/NTM"]
    comp_rows = []
    for r in list(range(6, 16)) + [17, 18, 19, 20, 21, 23]:
        nm = str(ws_comp.cell(r, 1).value)
        tk = str(ws_comp.cell(r, 2).value or "—")
        px_v = f"${ws_comp.cell(r, 3).value:.2f}" if isinstance(ws_comp.cell(r, 3).value, (int, float)) else "—"
        ev_v = f"${ws_comp.cell(r, 7).value:,.0f}" if isinstance(ws_comp.cell(r, 7).value, (int, float)) else "—"
        rv_v = f"${ws_comp.cell(r, 8).value:,.0f}" if isinstance(ws_comp.cell(r, 8).value, (int, float)) else "—"
        gr_v = fmt_p(ws_comp.cell(r, 10).value)
        gm_v = fmt_p(ws_comp.cell(r, 11).value)
        eb_v = fmt_p(ws_comp.cell(r, 12).value)
        fc_v = fmt_p(ws_comp.cell(r, 13).value)
        ml_v = f"{ws_comp.cell(r, 15).value:.1f}x" if isinstance(ws_comp.cell(r, 15).value, (int, float)) else "NM"
        mn_v = f"{ws_comp.cell(r, 16).value:.1f}x" if isinstance(ws_comp.cell(r, 16).value, (int, float)) else "NM"
        comp_rows.append([nm, tk, px_v, ev_v, rv_v, gr_v, gm_v, eb_v, fc_v, ml_v, mn_v])
    add_styled_table(doc, comp_hdrs, comp_rows, highlight_rows={12, 15}, font_size=6.8,
                     source_note="Yahoo Finance (November 27, 2026 Close) & Samsara Model (Comparable Companies Tab). Stats exclude IOT.")

    add_chart(doc, "chart_18_peers_ev_ntm_rev_vs_growth.png",
              "Figure 19: Relative Valuation Scatter — EV / NTM Revenue vs. LTM Revenue Growth (10 Peers + IOT)",
              "Yahoo Finance Closing Prices (November 27, 2026) & Samsara Comparable Companies Tab.")
    add_chart(doc, "chart_19_peers_margin_and_fcf_benchmark.png",
              "Figure 20: Peer Operating Quality Benchmark — LTM FCF Margin & GAAP EBITDA Margin",
              "Yahoo Finance LTM Financials (November 27, 2026) & Samsara Q2 FY2027 Form 10-Q.")

    add_heading_styled(doc, "4.3 Valuation Reconciliation, Football Field & Reverse DCF", level=2)
    add_body_p(doc,
        "Weighting our standalone methodologies **50% DCF Perpetuity Growth ($19.20)** / **25% DCF Exit Multiple ($29.15)** / **25% Trading Comps ($33.68)** "
        "—with Precedent M&A excluded (0% weight) given 84.4% Class B founder voting control—yields an unrounded fair value of **$25.31/share** and a "
        "rounded **12-Month Target Price of $25.00 (-37.7%, SELL)**. Our Reverse DCF diagnostic underscores the magnitude of embedded market optimism: "
        "at $40.12 ($23.20B EV), investors are implicitly pricing in **$18.45 billion of FY2036E revenue (27.6% 10-year CAGR)** and **$4.24 billion of "
        "FY2036E UFCF (2.88x our Base Case)**—a hurdle that leaves negligible margin of safety if ARR growth continues moderating from 30% toward 20%."
    )

    val_rec_rows = [
        ["DCF — Perpetuity Growth (11.07% WACC, 3.25% g)", "50%", f"${ws_val['C15'].value:.2f}", f"${ws_val['D15'].value:.2f}", f"${ws_val['E15'].value:.2f}", f"${ws_val['G15'].value:.2f}"],
        ["DCF — Exit Multiple (18.0x FY36E GAAP EBITDA)", "25%", f"${ws_val['C16'].value:.2f}", f"${ws_val['D16'].value:.2f}", f"${ws_val['E16'].value:.2f}", f"${ws_val['G16'].value:.2f}"],
        ["Trading Comps — EV / NTM Revenue (8.0x Applied)", "25%", f"${ws_val['C17'].value:.2f}", f"${ws_val['D17'].value:.2f}", f"${ws_val['E17'].value:.2f}", f"${ws_val['G17'].value:.2f}"],
        ["52-Week Trading Range (Reference Only)", "0%", f"${ws_val['C18'].value:.2f}", f"${ws_val['D18'].value:.2f}", f"${ws_val['E18'].value:.2f}", "$0.00"],
        ["Blended 12-Month Fair Value (Unrounded)", "100%", f"${ws_val['C20'].value:.2f}", f"${ws_val['D20'].value:.2f}", f"${ws_val['E20'].value:.2f}", f"${ws_val['G20'].value:.2f}"],
        ["Rounded 12-Month Target Price (SELL, -37.7%)", "", "", f"${ws_val['C7'].value:.2f}", "", "Prob-Wt: $25.37"],
    ]
    add_styled_table(doc, ["Valuation Methodology", "Weight", "Low", "Base", "High", "Weighted"], val_rec_rows,
                     highlight_rows={4, 5}, font_size=7.8,
                     source_note="Samsara Financial Model (Valuation Summary Tab) [ASSUMPTION].")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 21: Valuation Football Field — Multi-Methodology Range vs. Current ($40.12) & Target ($25.00)",
              "Samsara Financial Model (Valuation Summary Tab) & Yahoo Finance (November 27, 2026) [ASSUMPTION].")
    add_chart(doc, "chart_20_reverse_dcf_implied_hurdle.png",
              "Figure 22: Reverse DCF Diagnostic — Market-Implied FY36E Revenue ($18.45B) & UFCF ($4.24B) vs. Base/Bull",
              "Samsara Financial Model (Valuation Summary Tab — 11.07% WACC, 3.25% g) [ASSUMPTION].")

    # =========================================================================
    # APPENDIX A: EXTENDED 10-YEAR DCF & EXIT MULTIPLE SENSITIVITY TABLES
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A: EXTENDED 10-YEAR DCF & SENSITIVITY TABLES", level=1)

    dcf_hdrs = ["10-Year Base DCF ($M)"] + [f"FY{y}E" for y in range(27, 37)]
    dcf_cols = list(range(3, 13))
    dcf_ext_rows = [
        ["Revenue"] + [fmt_m(ws_dcf.cell(25, c).value) for c in dcf_cols],
        ["  YoY Growth (%)"] + [fmt_p(ws_dcf.cell(26, c).value) for c in dcf_cols],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(27, c).value) for c in dcf_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_dcf.cell(28, c).value) for c in dcf_cols],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(31, c).value) for c in dcf_cols],
        ["GAAP EBITDA"] + [fmt_m(ws_dcf.cell(33, c).value) for c in dcf_cols],
        ["UFCF (Zero SBC Add-Back)"] + [fmt_m(ws_dcf.cell(36, c).value) for c in dcf_cols],
        ["PV of UFCF (EOY @ 11.07%)"] + [fmt_m(ws_dcf.cell(40, c).value) for c in dcf_cols],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_ext_rows, highlight_rows={0, 2, 6, 7}, font_size=6.6,
                     source_note="Samsara Financial Model (DCF Tab — Base Case, Case = 2) [ASSUMPTION].")

    # 5x5 Exit Multiple Sensitivity Matrix
    ex_hdrs = ["WACC \\ Exit Mult (EBITDA)"] + [f"{ws_dcf.cell(67, c).value:.1f}x" for c in range(3, 8)]
    ex_rows = []
    for r in range(68, 73):
        ex_rows.append([f"{ws_dcf.cell(r, 2).value*100:.2f}%"] + [f"${ws_dcf.cell(r, c).value:.2f}" for c in range(3, 8)])
    add_styled_table(doc, ex_hdrs, ex_rows, highlight_rows={2}, font_size=8.0,
                     source_note="Samsara Financial Model (DCF Tab — Live 5x5 Exit Multiple Sensitivity Matrix; Center = $29.15) [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_styled(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    links = [
        ("Samsara Inc. FY2026 Form 10-K (FY Ended Jan 31, 2026; Filed March 16, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000162828026018167/iot-20260131.htm"),
        ("Samsara Inc. FY2025 Form 10-K (FY Ended Feb 1, 2025; Filed March 25, 2025)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000164289625000022/iot-20250201.htm"),
        ("Samsara Inc. Q2 FY2027 Form 10-Q (Period Ended Aug 1, 2026; Filed September 8, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000162828026060909/iot-20260801.htm"),
        ("Samsara Inc. Q1 FY2027 Form 10-Q (Period Ended May 2, 2026; Filed June 9, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000162828026041893/iot-20260502.htm"),
        ("Samsara Inc. FY2027 Proxy Statement — DEF 14A (Filed June 1, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000162828026039492/iot-20260601.htm"),
        ("Samsara Inc. Q2 FY2027 Earnings Release — Form 8-K Ex. 99.1 (Filed September 3, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000162828026060438/samsaraepr-q22027.htm"),
        ("Samsara Inc. Q4 / FY2026 Earnings Release — Form 8-K Ex. 99.1 (Filed March 5, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1642896/000162828026015170/samsaraepr-q42026.htm"),
        ("SEC EDGAR XBRL Company Facts API — CIK 0001642896",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001642896.json"),
        ("Yahoo Finance Market Pricing, Peer Comparables & 10Y Treasury Yield (^TNX) — Close Nov 27, 2026",
         "https://finance.yahoo.com/quote/IOT"),
    ]
    for title_l, url_l in links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title_l, url_l)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading_styled(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has been prepared for internal institutional workflow review and has not been approved by a supervisory analyst or compliance officer for external publication, client distribution, or trade execution.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft report constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to engage in any securities transaction. Past performance is not indicative of future results. All financial projections involve significant assumptions, forward-looking estimates, and market risks.",
        "**Methodology, Tagging & Integrity Disclosure:** All historical financial figures are sourced from primary SEC EDGAR filings (`10-K`, `10-Q`, `8-K`, `DEF 14A`) for Samsara Inc. (`CIK 0001642896`), and market data reflects verified closing prices as of November 27, 2026 (`yfinance`). Forward estimates and model drivers are explicitly tagged `[ASSUMPTION]`, and any third-party private-competitor estimates lacking audited disclosures are tagged `[UNSOURCED]`. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating Definitions:** **Buy** = 12-month expected return `>= +15.0%`; **Hold** = `-10.0%` to `+15.0%`; **Sell** = `<= -10.0%`. Ratings reflect relative risk-adjusted valuation versus fundamental cash-flow expectations and do not reflect personal investment objectives.",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.0)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for idx, (h, v) in enumerate([
        ("Lead Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Supervisory / Compliance Review", "[SUPERVISORY REVIEW — PENDING]"),
        ("Draft Staging Date", "2026-11-30 ([DATE] Final Approval)"),
    ]):
        c0 = sign_tbl.cell(0, idx)
        c1 = sign_tbl.cell(1, idx)
        set_cell_shading(c0, LT_BLUE_HEX)
        set_cell_margins(c0, 40, 40, 60, 60)
        set_cell_margins(c1, 50, 50, 60, 60)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(h); r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
        p1 = c1.paragraphs[0]; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) successfully!")


if __name__ == "__main__":
    main()
