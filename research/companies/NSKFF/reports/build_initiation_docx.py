#!/usr/bin/env python3
"""
Task 5: Institutional Initiation Report DOCX Assembler for Kongsberg Gruppen ASA (KOG.OL / NSKFF)
Reads verified cached values from the recalculated 9-tab Excel model (data_only=True),
incorporates Task 1 Company Research prose verbatim (converted cleanly to native Word styles),
Task 3 Valuation Analysis, all 20 300 DPI PNG charts (<= 6.0" width), clickable hyperlinks,
Word TOC + PAGE/NUMPAGES fields, and Mandatory Disclosures & Disclaimers Appendix.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
BASE_DIR = REPO_ROOT / "research/companies/NSKFF"
MODEL_PATH = BASE_DIR / "models/NSKFF_Financial_Model_2026-11-28.xlsx"
MARKET_PATH = BASE_DIR / "data/market_data.json"
RESEARCH_MD = BASE_DIR / "reports/NSKFF_Research_Document_2026-11-28.md"
VALUATION_MD = BASE_DIR / "reports/NSKFF_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/NSKFF_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F7F9FC"
TOTAL_HEX = "BDD7EE"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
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
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True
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


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_aligns: list[str] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.5,
) -> None:
    highlight_rows = highlight_rows or set()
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
        set_cell_margins(cell, top=60, bottom=60, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        align = (col_aligns[j] if col_aligns else ("left" if j == 0 else "right"))
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if align == "left" else (WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.RIGHT)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            align = (col_aligns[j] if col_aligns else ("left" if j == 0 else "right"))
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if align == "left" else (WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.RIGHT)
            txt = str(val)
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and txt.startswith(("Total", "TOTAL", "BLENDED", "KONGSBERG", "Prob", "EBITDA", "EBIT", "Net Income", "Unlevered", "Implied Share")))
            r.font.color.rgb = DARK_RGB

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(caption)
    r_cap.font.name = "Calibri"
    r_cap.font.size = Pt(9.5)
    r_cap.font.bold = True
    r_cap.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    r_src = p_src.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(8)
    r_src.font.italic = True
    r_src.font.color.rgb = GREY_RGB


def add_rich_runs(p, text: str, base_size: float = 9.5) -> None:
    """Convert markdown inline **bold**, *italic*, `code` into clean native Word runs (zero raw markdown)."""
    # Strip backticks first
    text = text.replace("`", "")
    # Split on **...** and *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = DARK_RGB


def add_heading_styled(doc, text: str, level: int = 1) -> None:
    h = doc.add_heading(text, level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(3)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(13 if level == 1 else (11 if level == 2 else 10))


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet_p(doc, text: str, symbol: str = "•", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{symbol} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)


def render_markdown_section(doc, md_text: str, chart_injections: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word styles."""
    chart_injections = chart_injections or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Skip markdown tables? No, parse them into styled Word tables!
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in tl.strip("|").split("|")]
                    if len(cells) == len(headers):
                        rows.append(cells)
                if rows:
                    add_styled_table(doc, headers, rows, font_size=8.0)
            continue
        if line.startswith("### "):
            title = line[4:].strip().replace("**", "")
            add_heading_styled(doc, title, level=2)
            if title in chart_injections:
                fn, cap, src = chart_injections[title]
                add_chart(doc, fn, cap, src)
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip().replace("**", "")
            add_heading_styled(doc, title, level=1)
            i += 1
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            clean = re.sub(r"^(\-\s+|\d+\.\s+)", "", line)
            add_bullet_p(doc, clean)
            i += 1
            continue
        if line.startswith("> "):
            clean = line[2:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(4)
            add_rich_runs(p, clean, base_size=9.0)
            i += 1
            continue
        add_body_p(doc, line)
        i += 1


def extract_md_section(full_md: str, start_header: str, end_header: str | None = None) -> str:
    idx1 = full_md.find(start_header)
    if idx1 == -1:
        return ""
    sub = full_md[idx1:]
    if end_header:
        idx2 = sub.find(end_header)
        if idx2 != -1:
            sub = sub[:idx2]
    # Remove the top heading line itself (caller adds formatted heading)
    return "\n".join(sub.splitlines()[1:]).strip()


def fmt_n(v, dec=0) -> str:
    if v is None:
        return "-"
    if isinstance(v, str):
        return v
    if dec == 0:
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    return f"({abs(v):,.{dec}f})" if v < 0 else f"{v:,.{dec}f}"


def fmt_p(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return "-" if v is None else v
    return f"{v*100:.{dec}f}%"


def build_report() -> Path:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    with open(MARKET_PATH, encoding="utf-8") as f:
        md = json.load(f)

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    usdnok = float(md["fx"]["NOK=X"])
    curr_nok = float(ws_val["B15"].value)
    curr_usd_par = float(ws_val["C15"].value)
    curr_otc = float(ws_val["D15"].value)
    tgt_nok = float(ws_val["B16"].value)
    tgt_usd = float(ws_val["C16"].value)
    cap_ret = float(ws_val["B17"].value)
    div_yld = float(ws_val["B18"].value)
    tot_ret = float(ws_val["B19"].value)
    rating = str(ws_val["B20"].value)
    mcap_bnok = float(ws_wacc["B19"].value) / 1000.0
    ev_bnok = float(ws_comps["D19"].value) / 1000.0
    wacc_val = float(ws_wacc["B24"].value)
    tg_val = float(ws_dcf["B6"].value)
    lo52 = float(ws_val["B10"].value)
    hi52 = float(ws_val["D10"].value)

    research_text = RESEARCH_MD.read_text(encoding="utf-8")

    doc = docx.Document()
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)

        # Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r_h = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Kongsberg Gruppen ASA (KOG.OL / NSKFF) | Initiating Coverage")
        r_h.font.name = "Calibri"
        r_h.font.size = Pt(8)
        r_h.font.color.rgb = GREY_RGB

        # Footer with Draft notice + Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r_f = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   2026-11-28   |   Page ")
        r_f.font.name = "Calibri"
        r_f.font.size = Pt(8)
        r_f.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r_of = ftr.add_run(" of ")
        r_of.font.name = "Calibri"; r_of.font.size = Pt(8); r_of.font.color.rgb = GREY_RGB
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.rows[0].cells[0]
    set_cell_shading(c0, RED_HEX)
    set_cell_margins(c0, top=40, bottom=40, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(9); r0.font.bold = True; r0.font.color.rgb = WHITE_RGB

    c1 = b_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=55, bottom=55, left=80, right=80)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("INITIATING COVERAGE | Kongsberg Gruppen ASA (Oslo Børs: KOG.OL / OTC: NSKFF) | 2026-11-28")
    r1.font.name = "Calibri"; r1.font.size = Pt(11.2); r1.font.bold = True; r1.font.color.rgb = WHITE_RGB

    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(2)

    # Top two-column tearsheet layout: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    top_tbl._tbl.tblPr.append(tblLayout)
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_w_dxa, right_w_dxa = int(2.90 * 1440), int(4.10 * 1440)
    left_c.width = Inches(2.90); right_c.width = Inches(4.10)
    left_c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{left_w_dxa}" w:type="dxa"/>'))
    right_c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{right_w_dxa}" w:type="dxa"/>'))
    set_cell_shading(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=40, bottom=40, left=65, right=65)
    set_cell_margins(right_c, top=15, bottom=15, left=55, right=15)

    meta_lines = [
        ("Rating:", f"{rating} (Standardized Scale)", True, RED_RGB),
        ("KOG.OL Close (2026-11-27):", f"NOK {curr_nok:,.2f} (USD {curr_usd_par:,.2f})", True, DARK_RGB),
        ("NSKFF OTC Print (Thin Vol.):", f"USD {curr_otc:,.2f} (874 sh/day)", False, GREY_RGB),
        ("12M Price Target:", f"NOK {tgt_nok:,.0f} (USD {tgt_usd:,.2f})", True, NAVY_RGB),
        ("Implied 12M Return:", f"{cap_ret*100:+.1f}% Cap / {tot_ret*100:+.1f}% Total", True, RED_RGB),
        ("52-Week Range (KOG.OL):", f"NOK {lo52:,.2f} – NOK {hi52:,.2f}", False, DARK_RGB),
        ("Market Cap (KOG.OL):", f"NOK {mcap_bnok:,.1f}B (USD {mcap_bnok/usdnok:,.2f}B)", False, DARK_RGB),
        ("Enterprise Value (Net):", f"NOK {ev_bnok:,.1f}B (USD {ev_bnok/usdnok:,.2f}B)", False, DARK_RGB),
        ("FX Spot (USD/NOK):", f"{usdnok:.4f} (2026-11-28)", False, GREY_RGB),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", True, NAVY_RGB),
        ("Status / Review Date:", "DRAFT | [DATE]", False, GREY_RGB),
    ]
    for idx_m, (k, v, bld, col_) in enumerate(meta_lines):
        pm = left_c.paragraphs[0] if idx_m == 0 else left_c.add_paragraph()
        pm.paragraph_format.space_before = Pt(0); pm.paragraph_format.space_after = Pt(1.2)
        rk = pm.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.9); rk.font.bold = True; rk.font.color.rgb = DARK_RGB
        rv = pm.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(7.9); rv.font.bold = bld; rv.font.color.rgb = col_

    pr_cap = right_c.paragraphs[0]
    pr_cap.paragraph_format.space_before = Pt(0); pr_cap.paragraph_format.space_after = Pt(1.5)
    rr_c = pr_cap.add_run("Figure 1 — KOG.OL 2-Year Indexed Performance vs. OBX & STOXX 600")
    rr_c.font.name = "Calibri"; rr_c.font.size = Pt(8.2); rr_c.font.bold = True; rr_c.font.color.rgb = NAVY_RGB
    pr_img = right_c.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
    pr_s = right_c.add_paragraph()
    pr_s.paragraph_format.space_before = Pt(0); pr_s.paragraph_format.space_after = Pt(0)
    rr_s = pr_s.add_run("Source: Yahoo Finance (split/demerger adjusted), as of 2026-11-27.")
    rr_s.font.name = "Calibri"; rr_s.font.size = Pt(7.2); rr_s.font.italic = True; rr_s.font.color.rgb = GREY_RGB

    # Section Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(4); p_bar.paragraph_format.space_after = Pt(2.5)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUBHDR_HEX}"/>'))
    r_bar = p_bar.add_run(f"  INITIATING COVERAGE — {rating} | WORLD-CLASS PURE-PLAY DEFENCE MOAT PRICED BEYOND PERFECTION (PT: NOK {tgt_nok:.0f} / USD {tgt_usd:.2f})")
    r_bar.font.name = "Calibri"; r_bar.font.size = Pt(8.8); r_bar.font.bold = True; r_bar.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1 (compact so entire financial table stays intact on Page 1)
    p1_bullets = [
        "**Initiating with a SELL Rating and NOK 315 (USD 32.11) 12M Price Target (-11.6% Cap / -10.7% Total Return).** Post-23 Apr 2026 demerger of Kongsberg Maritime (KMAR), KONGSBERG is Europe's premier pure-play defence, missile, subsea, and space compounder (Q3 26 APM rev MNOK 11,328, +50% YoY; record MNOK 174,243 backlog = 4.26x LTM rev). Yet at NOK 356.30, shares trade at 38.8x LTM EV/EBITDA, 25.1x FY27E EV/EBITDA, and 35.5x FY27E P/E—skewing 12M risk/reward negatively.",
        "**Unrivaled NATO Standard Moats & Prepayment-Funded Growth.** Category leadership across NASAMS (18 nations after Belgium's NOK 9.8B Q3 26 order), NSM (14+ nations), JSM (sole internal F-35 strike missile, 6 nations), PROTECTOR RWS (~80% share), HUGIN AUVs, and 50% KSAT. 2026 U.S. acquisitions (90% Zone 5 affordable mass missiles / USAF FAMM-ERAM; 100% Sonatech) broaden TAM while MNOK 36.8B customer prepayments drive structural negative NWC (MNOK -12.9B).",
        "**Base Case Underwrites ~88% of Stretch CMD 2029 Ambition Yet Trails Current Price.** Our Base Case [ASSUMPTION] models IFRS continuing revenue rising from MNOK 31,562 (FY25A) to MNOK 59,227 (FY27E, +36.5%) and MNOK 84,613 (FY29E; MNOK 88.0B APM vs. NOK 100B CMD), with EBITDA margins expanding from 18.6% to 21.8% by FY31E (EBIT 18.1%). Perpetuity DCF (7.84% WACC, 3.00% g) implies NOK 301.85 (-15.3%); Nordic high-growth 21.5x NTM EV/EBITDA yields NOK 306.10 (-14.1%).",
        "**Await Valuation Reset Toward NOK 260–275 (USD 26.50–28.00); Key Upside Risks Monitored.** Near-term drags include elevated 2026–2028 CapEx (6.5%–7.5% of rev for Poland, Virginia, Australia plants), Zone 5 margin dilution (M&A Q3 26 EBIT margin 11.6%), and peace-dividend multiple compression. Key upside risks: full NOK 100B 2029 CMD delivery (Bull Case NOK 444) and fair-value crystallization of 49.9% Patria / 24.95% indirect Nammo (~NOK 9.5/sh unreflected).",
    ]
    for b in p1_bullets:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Inches(0.18)
        p_b.paragraph_format.first_line_indent = Inches(-0.12)
        p_b.paragraph_format.space_before = Pt(0.5)
        p_b.paragraph_format.space_after = Pt(2.0)
        p_b.paragraph_format.line_spacing = 1.05
        rb0 = p_b.add_run("■ ")
        rb0.font.name = "Calibri"; rb0.font.size = Pt(8.0); rb0.font.bold = True; rb0.font.color.rgb = NAVY_RGB
        add_rich_runs(p_b, b, base_size=8.0)

    # Bottom Financial Summary Table on Page 1 (compact padding so all 10 rows stay on Page 1)
    p1_cols = [2, 3, 5, 6, 7]
    p1_hdrs = ["IFRS Continuing Metric (MNOK)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["IFRS Consolidated Revenue"] + [fmt_n(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + ["-", fmt_p(ws_is.cell(7, 3).value)] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols[2:]],
        ["APM Revenue (Incl. 50/50 JVs)"] + [fmt_n(ws_rev.cell(14, c).value) for c in p1_cols],
        ["IFRS EBITDA"] + [fmt_n(ws_is.cell(9, c).value) for c in p1_cols],
        ["  IFRS EBITDA Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in p1_cols],
        ["IFRS Operating Profit (EBIT)"] + [fmt_n(ws_is.cell(15, c).value) for c in p1_cols],
        ["  IFRS EBIT Margin (%)"] + [fmt_p(ws_is.cell(16, c).value) for c in p1_cols],
        ["Diluted Continuing EPS (NOK)"] + [f"NOK {ws_is.cell(28, c).value:.2f}" for c in p1_cols],
        ["Implied P/E @ NOK 356.30 (x)"] + [f"{curr_nok/ws_is.cell(28, c).value:.1f}x" for c in p1_cols],
        ["Implied EV/EBITDA @ Current (x)"] + [f"{ev_bnok*1000/ws_is.cell(9, c).value:.1f}x" for c in p1_cols],
    ]
    p1_tbl = doc.add_table(rows=1 + len(p1_rows), cols=len(p1_hdrs))
    p1_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(p1_tbl)
    p1_hl = {0, 3, 7}
    for j, h in enumerate(p1_hdrs):
        cell = p1_tbl.rows[0].cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=28, bottom=28, left=45, right=45)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(7.6); r.font.bold = True; r.font.color.rgb = WHITE_RGB
    for i, rv_list in enumerate(p1_rows):
        is_hl = i in p1_hl
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rv_list):
            cell = p1_tbl.rows[i + 1].cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=20, bottom=20, left=45, right=45)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(7.5); r.font.bold = is_hl; r.font.color.rgb = DARK_RGB
    p_fn = doc.add_paragraph()
    p_fn.paragraph_format.space_before = Pt(2); p_fn.paragraph_format.space_after = Pt(0)
    r_fn = p_fn.add_run("Note: 'A' = Actual continuing operations per audited FY2025 AR & Q3 2026 IFRS Report (ex-Kongsberg Maritime demerged 23 Apr 2026); 'E' = Draft Model Estimates [ASSUMPTION]. Share count: 879.61M post 5-for-1 split (Jun 2025). Source: Kongsberg IR, Yahoo Finance (2026-11-27), internal draft model.")
    r_fn.font.name = "Calibri"; r_fn.font.size = Pt(7.0); r_fn.font.italic = True; r_fn.font.color.rgb = GREY_RGB

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("(Table of Contents populates automatically upon LibreOffice PDF conversion / Word field update.)")
    r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8); r_tn.font.italic = True; r_tn.font.color.rgb = GREY_RGB

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. Investment Thesis & Key Risks", level=1)
    add_heading_styled(doc, "1.1 Core Investment Thesis: Exceptional Moat, Unforgiving Valuation", level=2)
    add_body_p(
        doc,
        "We initiate coverage of **Kongsberg Gruppen ASA (Oslo Børs: KOG.OL / U.S. OTC: NSKFF)** with a **SELL** rating and a 12-month blended price target of **NOK 315.00 per share (USD 32.11 at live USD/NOK 9.8090)**, representing **-11.6% capital downside (-10.7% total return including a 0.9% forward dividend yield)** relative to the 27 November 2026 Oslo Børs close of **NOK 356.30 (USD 36.32 Oslo parity)**. U.S. OTC shares (`NSKFF`) last printed at **USD 33.44** on extremely thin liquidity (30-day average volume of 874 shares vs. 1.27 million shares/day on Oslo Børs), creating a 7.9% illiquidity discount to Oslo parity; institutional capital should anchor execution and valuation strictly on the primary Oslo Børs listing.",
    )
    add_body_p(
        doc,
        "Our SELL recommendation is purely **valuation-driven** and should not be misconstrued as a negative assessment of business quality. On fundamental durability, post-demerger KONGSBERG ranks among the highest-moat defence technology franchises globally. Following the 23 April 2026 spin-off of commercial marine division Kongsberg Maritime ASA (`KMAR`), KONGSBERG is now a focused, high-margin defence, missile, ocean-sensing, and space powerhouse delivering **+35.1% YoY IFRS continuing revenue growth in 9M 2026** (Q3 2026 +48.4% IFRS / +50% APM), **20.1% LTM IFRS EBITDA margins**, and an all-time record **MNOK 174,243 APM order backlog** (4.26x LTM revenue). Yet equity markets have already capitalized years of flawless execution: even after our Base Case models revenue tripling from MNOK 31.6B (FY25A) to MNOK 94.4B (FY30E) with 21.7% EBITDA margins, both intrinsic Perpetuity DCF (**NOK 301.85**) and Nordic high-growth Trading Comps (**NOK 306.10** at 21.5x FY27E EV/EBITDA) sit meaningfully below current trading levels.",
    )
    add_bullet_p(doc, "**Pillar 1 — Pure-Play Re-Rating Already Complete (April 2026 Demerger):** Removing cyclical commercial shipping unlocked a pure-play defence multiple, propelling KOG.OL to 38.8x LTM / 25.1x FY27E EV/EBITDA vs. 14.2x NTM EV/EBITDA for European and U.S. defence peers. Further multiple expansion from here requires beating rather than merely meeting stretch CMD ambitions.")
    add_bullet_p(doc, "**Pillar 2 — Unmatched NATO Niche Dominance & Backlog Coverage:** 18 NASAMS nations, 14+ NSM nations, 6 JSM nations (sole internal F-35 strike missile), ~80% RWS market share, #1 deep-water AUV (HUGIN), and #1 polar satellite ground network (KSAT) underpin NOK 52B of already-contracted 2027 deliveries and NOK 110B for 2028+.")
    add_bullet_p(doc, "**Pillar 3 — U.S. Channel Expansion via Zone 5 & Sonatech (Near-Term Margin Trade-Off):** Deploying MNOK 5,092 in 9M 2026 M&A secured entry into U.S. 'affordable mass' missiles (Zone 5's FAMM/ERAM & Rusty Dagger) and U.S. Navy seabed acoustics (Sonatech), expanding long-term TAM while temporarily depressing Missiles & Aerostructures Q3 2026 EBIT margin to 11.6%.")
    add_bullet_p(doc, "**Pillar 4 — Elevated 2026–2028 CapEx Cycle & Peak Book-to-Bill Risk:** Simultaneous factory builds in Norway, Poland (2027), Virginia (2028), and Australia (2028) require elevated CapEx (6.5%–7.5% of revenue through 2028), moderating near-term FCF conversion precisely as investors monitor whether 2.06x quarterly book-to-bill ratios have peaked.")

    add_chart(doc, "chart_15_allied_defence_tam_2024_2030.png", "Figure 14 — Allied Defence Equipment Procurement TAM (2024 vs. 2030E)", "Janes Information Services (2025) as disclosed in Kongsberg Company Presentation (2026-02-06, Slide 12).")

    add_heading_styled(doc, "1.2 Categorized Risk Assessment (11 Key Risks Across 4 Categories)", level=2)
    risks_md = extract_md_section(research_text, "## 9. RISK ASSESSMENT", "## 10. DATA SOURCES")
    render_markdown_section(doc, risks_md)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 WITH INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. Company Overview & Business Analysis (Company 101)", level=1)

    add_heading_styled(doc, "2.1 Company Overview & Post-Demerger Architecture", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 1. COMPANY OVERVIEW", "## 2. COMPANY HISTORY"))
    add_chart(doc, "chart_06_backlog_delivery_and_division_mix.png", "Figure 6 — Q3 2026 Record Order Backlog Decomposition (MNOK 174,243 APM)", "Kongsberg Q3 2026 Report (2026-10-28, pp. 4, 7–9) & Investor Presentation Slide 9.")

    add_heading_styled(doc, "2.2 Corporate History & 2024–2026 Strategic Transformation", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 2. COMPANY HISTORY", "## 3. MANAGEMENT TEAM"))

    add_heading_styled(doc, "2.3 Executive Management Team & Corporate Governance", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 3. MANAGEMENT TEAM", "## 4. PRODUCTS & SERVICES"))

    add_heading_styled(doc, "2.4 Products, Technology & Strategic Associates (Patria / KSAT / KTA)", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 4. PRODUCTS & SERVICES", "## 5. CUSTOMERS & GO-TO-MARKET"))
    add_chart(doc, "chart_16_patria_associate_growth.png", "Figure 15 — Patria Oyj (49.9% Equity Associate) Revenue & Profit Inflection", "Kongsberg Q3 2026 Investor Presentation (2026-10-29, Slide 12).")

    add_heading_styled(doc, "2.5 Customers, Contracting Economics & Go-to-Market", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 5. CUSTOMERS & GO-TO-MARKET", "## 6. INDUSTRY OVERVIEW"))
    add_chart(doc, "chart_05_order_backlog_and_book_to_bill.png", "Figure 5 — Order Backlog, Annual Order Intake & Book-to-Bill Trajectory (FY2024A–FY2031E)", "Kongsberg Q3 2026 Report (p. 11), internal draft model [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity", level=1)
    add_heading_styled(doc, "3.1 European Rearmament Supercycle & Industry Dynamics", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 6. INDUSTRY OVERVIEW", "## 7. COMPETITIVE LANDSCAPE"))

    add_heading_styled(doc, "3.2 Competitive Positioning vs. European & U.S. Defence Peers", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 7. COMPETITIVE LANDSCAPE", "## 8. MARKET OPPORTUNITY"))

    add_heading_styled(doc, "3.3 Total Addressable Market (TAM / SAM / SOM)", level=2)
    render_markdown_section(doc, extract_md_section(research_text, "## 8. MARKET OPPORTUNITY", "## 9. RISK ASSESSMENT"))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. Financial Analysis, Projection Assumptions & Scenarios", level=1)

    add_heading_styled(doc, "4.1 Historical Performance & Q3 2026 Inflection (IFRS vs. APM Reconciliation)", level=2)
    add_body_p(
        doc,
        "Following the 23 April 2026 demerger of Kongsberg Maritime, KONGSBERG's continuing operations have delivered accelerating top-line growth and operating leverage across all three reportable divisions. Statutory IFRS continuing revenue grew **+28.1% in FY2025A to MNOK 31,562** (vs. MNOK 24,648 in FY2024A) and surged **+35.1% YoY in 9M 2026 to MNOK 29,670** (with Q3 2026 alone expanding +48.4% YoY to MNOK 10,842), lifting LTM Q3 2026 IFRS continuing revenue to **MNOK 39,263** and LTM APM revenue (including 50% of KSAT and KTA Naval Systems) to **MNOK 40,905** (Q3 2026 Report, pp. 11 & 14).",
    )
    add_body_p(
        doc,
        "Profitability expanded concurrently: LTM Q3 2026 IFRS EBITDA reached **MNOK 7,903 (20.1% margin, +310 bps vs. FY2024A)** and IFRS EBIT reached **MNOK 6,483 (16.5% margin, +350 bps vs. FY2024A)**—already surpassing management's >16% Capital Markets Day EBIT margin benchmark. At the divisional level, **Defence Systems** led profitability with a **20.6% Q3 2026 EBIT margin** (19.2% 9M 2026) driven by NASAMS/RWS volume and positive project risk releases, while **Missiles & Aerostructures** posted +87% Q3 revenue growth alongside temporary margin compression to 11.6% from Zone 5 Technologies' production scale-up. **Discovery** delivered 14.6% Q3 EBIT margin (17.5% adjusted for one-off relocation costs into the new 45,000 m² Horten Horizon hub).",
    )
    add_chart(doc, "chart_07_quarterly_momentum_ramp.png", "Figure 7 — Quarterly APM Revenue Inflection & EBIT Margin Expansion (Q1 2024–Q3 2026)", "Kongsberg Q3 2026 Report (2026-10-28, p. 11).")
    add_chart(doc, "chart_08_divisional_ebit_margins.png", "Figure 8 — Divisional EBIT Margin Comparison (FY2024A–Q3 2026A)", "Kongsberg Q3 2026 Report (2026-10-28, pp. 11–12).")

    add_heading_styled(doc, "4.2 Divisional & Geographic Revenue Model Assumptions (FY2026E–FY2031E)", level=2)
    add_body_p(
        doc,
        "Our Base Case `[ASSUMPTION]` revenue build anchors directly on KONGSBERG's verified **MNOK 174,243 Q3 2026 APM backlog** (7% / NOK 12.2B delivering in Q4 2026, 30% / NOK 52.3B contracted for FY2027, and 63% / NOK 109.8B for FY2028+) and applies disciplined capacity-adjusted conversion curves rather than blindly extrapolating management's stretch NOK 100B 2029 CMD target. Specifically, we model **FY2026E APM revenue of MNOK 45,108 (+37.7%; IFRS MNOK 43,394)**, **FY2027E APM revenue of MNOK 61,567 (+36.5%; IFRS MNOK 59,227)**, **FY2029E APM revenue of MNOK 87,955 (~88% of CMD; IFRS MNOK 84,613)**, and **FY2031E APM revenue of MNOK 106,820 (IFRS MNOK 102,761)**—reflecting a **18.8% 5-year revenue CAGR (FY26E–FY31E)**. We explicitly maintain the **-3.8% 50/50 JV elimination ratio** (KSAT & KTA) to reconcile APM divisional totals cleanly to statutory IFRS consolidated revenue, and model international sales expanding gradually from the disclosed ~80% outside Norway (Company Presentation, p. 6) to 84% by FY2031E.",
    )

    # Divisional Revenue Table (Extracted Live from Excel)
    rev_cols = [2, 3, 4, 5, 6, 7, 8, 10]  # 24A, 25A, LTM, 26E, 27E, 28E, 29E, 31E
    rev_hdrs = ["Division / Line Item (MNOK)"] + [ws_rev.cell(5, c).value for c in rev_cols]
    rev_rows = [
        ["Defence Systems (APM)"] + [fmt_n(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Missiles & Aerostructures (APM)"] + [fmt_n(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Discovery (APM)"] + [fmt_n(ws_rev.cell(11, c).value) for c in rev_cols],
        ["Other / Falkor & Elim."] + [fmt_n(ws_rev.cell(13, c).value) for c in rev_cols],
        ["Total APM Revenue (Incl. 50/50 JVs)"] + [fmt_n(ws_rev.cell(14, c).value) for c in rev_cols],
        ["Less: 50/50 JV Adj. (KSAT, KTA)"] + [fmt_n(ws_rev.cell(17, c).value) for c in rev_cols],
        ["Total IFRS Consolidated Revenue"] + [fmt_n(ws_rev.cell(18, c).value) for c in rev_cols],
        ["  IFRS YoY Growth (%)"] + ["-", fmt_p(ws_rev.cell(19, 3).value), fmt_p(ws_rev.cell(19, 4).value)] + [fmt_p(ws_rev.cell(19, c).value) for c in rev_cols[3:]],
        ["Ending Order Backlog (APM)"] + [fmt_n(ws_rev.cell(38, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, highlight_rows={4, 6}, font_size=7.4)

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Statutory IFRS Consolidated Revenue & YoY Growth (FY2024A–FY2031E)", "Kongsberg AR 2025, Q3 2026 Report, CMD 2026, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Business Division (APM Stacked Area, FY2024A–FY2031E)", "Kongsberg Q3 2026 Report pp. 11–12, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — IFRS Revenue by Geography: Norway vs. International (FY2024A–FY2031E)", "Kongsberg Company Presentation (2026-02-06, p. 6), internal draft model [ASSUMPTION].")

    add_heading_styled(doc, "4.3 Margin Bridge, CapEx Cycle & Working Capital Mechanics", level=2)
    add_body_p(
        doc,
        "In our Base Case `[ASSUMPTION]`, statutory IFRS EBITDA margins expand gradually by **+170 bps from 20.1% (LTM Q3 26A) to 21.8% by FY2031E**, lifting IFRS EBIT margin from **16.5% to 18.1%** as fixed overhead leverages across doubling volumes and Zone 5 moves out of early-stage scale-up dilution. Total D&A (PP&E depreciation, IFRS 16 lease depreciation, and PPA/R&D amortization) averages 3.7%–3.9% of revenue. Below EBIT, equity-method income from **49.9%-owned Patria and 50/50 JVs (KSAT/KTA/KTDC)** compounds from MNOK 905 (LTM Q3 26A) to MNOK 1,720 by FY2031E, while Norway's 22.0% statutory corporate tax rate applies strictly to pre-tax profit excluding already-after-tax equity-method earnings (yielding a 19.8%–20.2% effective tax rate, matching 9M 2026's actual 19.8%). Diluted continuing EPS compounds from **NOK 4.74 (FY25A)** and **NOK 6.96 (FY26E)** to **NOK 10.03 (FY27E)** and **NOK 19.00 (FY31E)**.",
    )
    add_body_p(
        doc,
        "On cash conversion, management explicitly emphasized at CMD 2026 and in the Q3 2026 Report (p. 10) that 2026–2028 represents a peak capacity-investment cycle (Poland C-UAS/USV factory, Virginia and Australia missile plants, Horten Horizon, and self-funded 3SM/FSAD R&D). We therefore model **total CapEx (PP&E + capitalized internal development) at 7.5% of IFRS revenue in FY2026E, 7.0% in FY2027E, and 6.5% in FY2028E**, tapering toward **4.2% by FY2031E** once facilities are commissioned. Meanwhile, we conservatively model customer contract liabilities (prepayments) moderating from **93.6% of LTM revenue (Q3 2026A) to 59.5% by FY2031E**, preserving KONGSBERG's structurally negative operating NWC moat (`MNOK -16,647` by FY31E) while preventing unrealistic infinite working-capital cash windfalls. Even after funding MNOK 21.7B of cumulative FY27E–FY31E CapEx and a 45% continuing-earnings dividend payout, KONGSBERG accumulates **MNOK 35.9B in net cash by FY2031E**, providing ample dry powder for bolt-on defence-tech M&A or special dividends.",
    )

    add_chart(doc, "chart_10_ebitda_and_ebit_margin_trajectory.png", "Figure 9 — Consolidated IFRS Profitability Trajectory (FY2024A–FY2031E)", "Kongsberg AR 2025, Q3 2026 Report, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_and_dividend_growth.png", "Figure 10 — Diluted Continuing EPS & Dividend Per Share Trajectory (FY2024A–FY2031E)", "Kongsberg AR 2025, Q3 2026 Report, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_capex_cycle.png", "Figure 11 — Operating Cash Flow, Unlevered FCF & CapEx Normalization (FY2027E–FY2031E)", "Internal draft model (Cash Flow Statement & DCF tabs) [ASSUMPTION].")
    add_chart(doc, "chart_13_working_capital_and_net_cash.png", "Figure 12 — Customer-Funded Negative Working Capital & Net Cash Accumulation", "Kongsberg Q3 2026 Report p. 15, internal draft model [ASSUMPTION].")

    add_heading_styled(doc, "4.4 Scenario Analysis (Bear / Base / Bull — Single Workbook Case Selector)", level=2)
    add_body_p(
        doc,
        "Our integrated model features a single workbook-wide `Scenarios!Case` selector (`1=Bear, 2=Base, 3=Bull`) controlling divisional revenue growth, EBITDA margins, CapEx intensity, terminal growth `g`, and exit EV/EBITDA multiples simultaneously across all statements and DCF tabs:",
    )
    scen_hdrs = ["Scenario (Probability)", "FY29E APM Rev", "FY31E EBITDA %", "Term. g / Exit Mult.", "Perp DCF (NOK)", "Blended Target (NOK / USD)", "Key Catalyst / Trigger"]
    scen_rows = [
        ["Bear Case (25%)", fmt_n(ws_val["C24"].value), fmt_p(ws_val["D24"].value), "2.50% / 14.0x", f"NOK {ws_val['E24'].value:.2f}", f"NOK {ws_val['F24'].value:.0f} (${ws_val['G24'].value:.2f})", "Ukraine ceasefire / budget moderation; Zone 5 margin drag"],
        ["Base Case (50% — Active)", fmt_n(ws_val["C25"].value), fmt_p(ws_val["D25"].value), "3.00% / 17.0x", f"NOK {ws_val['E25'].value:.2f}", f"NOK {ws_val['F25'].value:.0f} (${ws_val['G25'].value:.2f})", "Steady backlog conversion (~88% CMD); 21.8% EBITDA"],
        ["Bull Case (25%)", fmt_n(ws_val["C26"].value), fmt_p(ws_val["D26"].value), "3.50% / 19.5x", f"NOK {ws_val['E26'].value:.2f}", f"NOK {ws_val['F26'].value:.0f} (${ws_val['G26'].value:.2f})", "Exceeds NOK 100B 2029 CMD; Zone 5/3SM upside"],
        ["Prob-Weighted EV (100%)", fmt_n(ws_val["C27"].value), fmt_p(ws_val["D27"].value), "Blended", f"NOK {ws_val['E27'].value:.2f}", f"NOK {ws_val['F27'].value:.2f} (${ws_val['G27'].value:.2f})", "-10.4% vs. current KOG.OL NOK 356.30"],
    ]
    add_styled_table(doc, scen_hdrs, scen_rows, highlight_rows={1, 3}, font_size=7.8)
    add_chart(doc, "chart_14_scenario_comparison_revenue_ebitda.png", "Figure 13 — Bear / Base / Bull Scenario Revenue & Blended Price Targets", "Internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "5. Valuation Analysis & 12-Month Price Target", level=1)

    add_heading_styled(doc, "5.1 Gross-Debt WACC Build (7.84% NOK Basis)", level=2)
    add_body_p(
        doc,
        "We derive KONGSBERG's **7.84% native NOK WACC** on a gross-capitalization basis (`E + D + P = MNOK 316,882`, excluding non-controlling interests which are deducted separately in the equity bridge). Anchoring on Norway's 10-year sovereign bond yield of **4.13%** (as of 2026-11-28), a mature AAA Nordic equity risk premium of **5.00%** `[ASSUMPTION]`, and a fundamental defence-technology equity beta of **0.75** `[ASSUMPTION]` (correcting for raw 2-year beta 0.17 distorted by counter-cyclical European defence rallies) yields a **7.88% Cost of Equity**. Pre-tax cost of debt is **5.15%** (`4.13% Rf + 102 bps` credit spread consistent with Nordic Credit Rating's `A-` issuer rating / `BBB+` standalone), or **4.02% after-tax** at Norway's 22.0% statutory tax rate. With equity comprising 98.90% of gross capitalization and gross debt (loans + IFRS 16 leases = MNOK 3,477) comprising 1.10%, WACC equals **7.84%**.",
    )
    wacc_rows = [
        ["Risk-Free Rate (Norway 10Y Govt Bond Yield, 2026-11-28)", fmt_p(ws_wacc["B6"].value, 2), "World Government Bonds / Investing.com"],
        ["Equity Risk Premium (Mature AAA Nordic Market)", fmt_p(ws_wacc["B7"].value, 2), "Damodaran / Institutional [ASSUMPTION]"],
        ["Fundamental Re-Levered Equity Beta", f"{ws_wacc['B8'].value:.2f}x", "Adjusted defence-tech beta [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", fmt_p(ws_wacc["B9"].value, 2), "98.90% Gross Capitalization Weight"],
        ["After-Tax Cost of Debt (5.15% × (1 - 22.0%))", fmt_p(ws_wacc["B14"].value, 2), "1.10% Gross Debt Weight (A- Credit Rating)"],
        ["Weighted Average Cost of Capital (DCF_WACC)", fmt_p(ws_wacc["B24"].value, 2), "Gross-Capitalization (E + D + P = 100%)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows, col_aligns=["left", "right", "left"], highlight_rows={3, 5}, font_size=8.3)

    add_heading_styled(doc, "5.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    add_body_p(
        doc,
        "Discounting our 5-year explicit Base Case UFCFs (`FY2027E–FY2031E`, total MNOK 54,593) at mid-year periods (`0.5..4.5`) yields **MNOK 44,450** in explicit PV. Our primary **Perpetuity Growth Terminal Value (`g = 3.00%`, discounted mid-year at `t = 4.5`)** contributes **MNOK 214,104**, yielding an implied Enterprise Value of **MNOK 258,554**. Adding Q3 2026 cash (`MNOK 6,365`) and equity-method investments (`MNOK 5,235` carrying value for 49.9% Patria + 50% KSAT/KTA), and deducting gross interest-bearing debt (`MNOK 3,477` incl. IFRS 16 leases) and NCI (`MNOK 1,188`), produces an Implied Equity Value of **MNOK 265,489**, or **NOK 301.85 / share (USD 30.77, -15.3% vs. KOG.OL)**. Cross-checking via an **Exit Multiple of 17.0x FY2031E EBITDA** (strictly end-of-year discounted at `t = 5.0`) yields **NOK 355.31 / share (USD 36.22, -0.3%)**.",
    )
    add_body_p(
        doc,
        "**Diagnostic Disclosure — Terminal Value Proportion (82.8% of EV) & Patria Fair Value Cushion:** Because KONGSBERG's 2027–2028 factory expansion front-loads CapEx while multi-decade missile cash flows compound post-2029, PV of Terminal Value represents **82.8% of Enterprise Value** (above the 50%–70% mature-company diagnostic benchmark). Per institutional standards, we retain fundamental assumptions rather than tuning WACC or `g` and verify that our Perpetuity TV implies a conservative **13.4x FY2031E EV/EBITDA** (below peer medians). Separately, our equity bridge links conservatively to Balance Sheet carrying value (`MNOK 5,235`) for Patria and 50/50 JVs; valuing their **MNOK 905 LTM net income** at 15x P/E (`~MNOK 13.6B`) would add **+NOK 9.48/share** of hidden fair value—still leaving Perpetuity DCF (~NOK 311) well below NOK 356.30.",
    )

    # DCF Sensitivity Matrix Table (5x5 Perpetuity extracted live)
    sens_hdrs = ["WACC \\ Term. g"] + [fmt_p(ws_dcf.cell(43, c).value, 2) for c in range(2, 7)]
    sens_rows = []
    for r in range(44, 49):
        row_s = [fmt_p(ws_dcf.cell(r, 1).value, 2)] + [f"NOK {ws_dcf.cell(r, c).value:.1f}" for c in range(2, 7)]
        sens_rows.append(row_s)
    add_styled_table(doc, sens_hdrs, sens_rows, highlight_rows={2}, font_size=8.3)

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 16 — DCF Perpetuity 5×5 Sensitivity Heatmap (NOK / Share)", "Internal draft DCF model (DCF tab, live SUMPRODUCT sensitivity) [ASSUMPTION].", width_in=5.4)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 17 — DCF Enterprise-to-Equity Value Bridge Waterfall (Base Case = NOK 301.85)", "Internal draft DCF model (DCF tab; Q3 2026A balance sheet bridge) [ASSUMPTION].")

    add_heading_styled(doc, "5.3 Comparable Companies Analysis (8 Pure-Play Defence Peers)", level=2)
    add_body_p(
        doc,
        "We benchmark KONGSBERG against **8 pure-play European and U.S. defence primes and subsystem specialists** (`SAAB-B.ST`, `RHM.DE`, `BA.L`, `HO.PA`, `LDO.MI`, `HAG.DE`, `LMT`, `RTX`). While KONGSBERG merits a substantial premium over the **14.2x peer median NTM EV/EBITDA** and **19.7x median Forward P/E** due to its sector-leading +36.5% FY27E revenue growth and 20.1% LTM EBITDA margin, even applying a **21.5x Nordic high-growth NTM EV/EBITDA multiple** (between Hensoldt 21.1x and Saab 22.9x) yields **NOK 306.10 / share (-14.1%)**, and applying the **75th-percentile Forward P/E (`26.5x`)** yields **NOK 266.17 / share (-25.3%)**. Precedent M&A transactions are assigned **0% weight** given the Norwegian State's permanent 50.004% controlling stake.",
    )

    # Comps Table extracted live from Comparable Companies tab (rows 6..19)
    cc_hdrs = ["Company (Ticker)", "Mkt Cap (BNOK)", "EV (BNOK)", "Rev Growth", "EBITDA %", "LTM EV/EBITDA", "NTM EV/EBITDA", "Fwd P/E"]
    cc_rows = []
    for r in range(6, 20):
        nm = str(ws_comps.cell(r, 1).value)
        cc_rows.append([
            nm,
            f"{ws_comps.cell(r, 3).value/1000:,.1f}",
            f"{ws_comps.cell(r, 4).value/1000:,.1f}",
            fmt_p(ws_comps.cell(r, 9).value),
            fmt_p(ws_comps.cell(r, 10).value),
            f"{ws_comps.cell(r, 11).value:.1f}x",
            f"{ws_comps.cell(r, 12).value:.1f}x",
            f"{ws_comps.cell(r, 13).value:.1f}x",
        ])
    add_styled_table(doc, cc_hdrs, cc_rows, highlight_rows={10, 13}, font_size=7.6)

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 18 — Defence Peer Valuation: Growth vs. NTM EV/EBITDA Scatter", "Yahoo Finance (2026-11-27), internal draft model (Comparable Companies tab).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 19 — European & U.S. Defence Peer Multiples Horizontal Comparison", "Yahoo Finance (2026-11-27), internal draft model (Comparable Companies tab).")

    add_heading_styled(doc, "5.4 Valuation Reconciliation, Football Field & Upcoming Catalysts", level=2)
    val_hdrs = ["Valuation Methodology", "Low (NOK)", "Base (NOK)", "High (NOK)", "Weight", "Weighted (NOK)", "Base (USD)", "vs. KOG.OL"]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            f"{ws_val.cell(r, 2).value:.2f}",
            f"{ws_val.cell(r, 3).value:.2f}",
            f"{ws_val.cell(r, 4).value:.2f}",
            fmt_p(ws_val.cell(r, 5).value, 0),
            f"{ws_val.cell(r, 6).value:.2f}",
            f"${ws_val.cell(r, 7).value:.2f}",
            f"{ws_val.cell(r, 8).value*100:+.1f}%",
        ])
    add_styled_table(doc, val_hdrs, val_rows, highlight_rows={5}, font_size=7.8)
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20 — Valuation Football Field: Multi-Methodology Summary (NOK / Share)", "Internal draft model (Valuation Summary tab; live USD/NOK 9.8090) [ASSUMPTION].")

    add_body_p(
        doc,
        "**Key Upcoming Catalysts (Next 12 Months):** (1) **Early February 2027 (FY2026 Full-Year Results):** First full-year standalone post-demerger disclosure, verification of Q4 2026 NOK 12B backlog conversion, Zone 5 margin progression, and standalone ordinary dividend policy; (2) **H1–H2 2027 (Poland C-UAS Factory Commissioning & NATO Tenders):** Book-to-bill trajectory vs. peak Q3 2026 2.06x will test sustainability of >25x NTM EV/EBITDA multiples; (3) **FY2027–2028 U.S. NDAA Awards:** Potential multi-hundred-million-USD follow-on contracts for Zone 5 FAMM/ERAM, USAF JSM, USMC NMESIS, and Sonatech; (4) **2027 3SM & KTDC Milestones:** Next-generation German-Norwegian supersonic missile and Thales tactical communications ramp.",
    )

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (IS, CF, BS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix A: Extended Financial Model Extracts (MNOK)", level=1)

    add_heading_styled(doc, "Table A.1 — Statutory IFRS Consolidated Income Statement (Continuing Operations)", level=2)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    is_hdrs = ["Income Statement (MNOK)"] + [ws_is.cell(5, c).value for c in is_cols]
    is_pick = [6, 8, 9, 10, 14, 15, 16, 17, 18, 19, 20, 21, 23, 26, 28]
    is_rows = []
    for r in is_pick:
        lbl = str(ws_is.cell(r, 1).value)
        is_pct = r in (10, 16)
        is_eps = r == 28
        vals = [fmt_p(ws_is.cell(r, c).value) if is_pct else (f"{ws_is.cell(r, c).value:.2f}" if is_eps else fmt_n(ws_is.cell(r, c).value)) for c in is_cols]
        is_rows.append([lbl] + vals)
    add_styled_table(doc, is_hdrs, is_rows, highlight_rows={0, 2, 5, 12, 14}, font_size=6.8)

    add_heading_styled(doc, "Table A.2 — Consolidated Balance Sheet & Accounting Checks (IFRS)", level=2)
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 10]
    bs_hdrs = ["Balance Sheet (MNOK)"] + [ws_bs.cell(5, c).value for c in bs_cols]
    bs_pick = [6, 7, 8, 9, 11, 12, 13, 14, 15, 19, 20, 26, 27, 33, 38, 39, 40, 43, 45, 46]
    bs_rows = []
    for r in bs_pick:
        lbl = str(ws_bs.cell(r, 1).value)
        vals = [f"{ws_bs.cell(r, c).value:.2f}" if r == 40 else fmt_n(ws_bs.cell(r, c).value) for c in bs_cols]
        bs_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdrs, bs_rows, highlight_rows={10, 15, 16, 19}, font_size=6.8)

    add_heading_styled(doc, "Table A.3 — Consolidated Cash Flow Statement (IFRS)", level=2)
    cf_cols = [3, 4, 5, 6, 7, 8, 9, 10]
    cf_hdrs = ["Cash Flow (MNOK)"] + [ws_cf.cell(5, c).value for c in cf_cols]
    cf_pick = [6, 7, 8, 9, 10, 12, 13, 16, 17, 18, 19, 20, 22, 23, 25, 27, 28, 32]
    cf_rows = []
    for r in cf_pick:
        lbl = str(ws_cf.cell(r, 1).value)
        vals = [fmt_n(ws_cf.cell(r, c).value) for c in cf_cols]
        cf_rows.append([lbl] + vals)
    add_styled_table(doc, cf_hdrs, cf_rows, highlight_rows={6, 11, 16, 17}, font_size=6.8)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (WITH CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("Kongsberg Gruppen ASA — Q3 2026 Interim Report (IFRS & APMs, published 2026-10-28)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/4.-reports-and-presentations/quarterly-reports/2026/q3/kongsberg-quarterly-report-english-q3-2026.pdf"),
        ("Kongsberg Gruppen ASA — Q3 2026 Investor Presentation (Eirik Lie & Martin Wien Fjell, 2026-10-29)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/4.-reports-and-presentations/quarterly-reports/2026/q3/investor-presentation-q3-2026.pdf"),
        ("Oslo Børs NewsWeb — Q3 2026 Results Release (Message #685054, 2026-10-28)", "https://newsweb.oslobors.no/message/685054"),
        ("Kongsberg Gruppen ASA — Q2 2026 Interim Report (published 2026-07-13)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/4.-reports-and-presentations/quarterly-reports/2026/q2/kog-quarterly-report-english.pdf"),
        ("Kongsberg Gruppen ASA — Q1 2026 Interim Report (published 2026-05-06)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/4.-reports-and-presentations/quarterly-reports/2026/q1/kongsberg-quarterly-report-english-060526.pdf"),
        ("Kongsberg Gruppen ASA — Audited Annual Report 2025 (IFRS, published March 2026)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/4.-reports-and-presentations/annual-report/annual-report-2025/annual-report-english-2025-v2.pdf"),
        ("Kongsberg Gruppen ASA — Capital Markets Day 2026 Ambitions Release (2026-06-10)", "https://www.kongsberg.com/news/news-archive/2026/kongsberg-launches-revenue-ambitions-of-nok-100-billion-in-2029-and-nok-150-bn-in-2033/"),
        ("Kongsberg Gruppen ASA — Post-Demerger Company Presentation (2026-02-06)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/4.-reports-and-presentations/quarterly-reports/2025/q4/kongsberg-company-presentation-2026.pdf"),
        ("Kongsberg Gruppen ASA — Kongsberg Maritime Demerger Proposal (2025-10-30)", "https://www.kongsberg.com/news/news-archive/2025/kongsberg-proposes-stock-exchange-listing-of-its-maritime-business-and-consolidation-of-defence--aerospace-and-discovery-into-a-technology--and-defence-company/"),
        ("Kongsberg Gruppen ASA — Zone 5 Technologies Acquisition Closing Release (2026-06-10)", "https://www.kongsberg.com/news/news-archive/2026/kongsberg-completes-acquisition-of-zone-5/"),
        ("Kongsberg Gruppen ASA — Executive Leadership Team & Governance", "https://www.kongsberg.com/about-us/management-and-organisation/"),
        ("Kongsberg Gruppen ASA — Martin Wien Fjell Appointed CFO (2025-11-21)", "https://www.kongsberg.com/news/news-archive/2025/martin-fjell-will-be-the-new-cfo-of-kongsberg/"),
        ("Kongsberg Gruppen ASA — 2025 AGM Minutes (5-for-1 Share Split, 2025-05-07)", "https://www.kongsberg.com/globalassets/kongsberg/5.-investor-relations/6.-general-meetings/documents-gm/2025/eng-2025/minutes-agm-kongsberg-gruppen-asa-2025.pdf"),
        ("Patria Group — FY2025 Financial Review (2026-02-06)", "https://www.patriagroup.com/newsroom/news/2026/patria-groups-financial-review-for-2025-preliminary-data"),
        ("Kongsberg Satellite Services (KSAT) — Annual & Sustainability Report 2025", "https://www.ksat.no/globalassets/ksat/documents/annual-report-2025.pdf"),
        ("Norwegian Ministry of Trade, Industry & Fisheries — State Ownership Report 2025 (2026-10-20)", "https://www.regjeringen.no/contentassets/144ee91c5ccd44c590517c891d44d513/eng/284746-statens-eierrapport-2025-engelsk-oppslag.pdf"),
        ("Norway 10-Year Government Bond Yield (4.13% as of 2026-11-28) — World Government Bonds", "http://www.worldgovernmentbonds.com/country/norway/"),
    ]
    for title, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9); r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)
    add_body_p(doc, "Equity market prices, 2-year historical return series, live FX rates (USD/NOK 9.8090), and peer consensus forward multiples sourced via Yahoo Finance (`yfinance`) as of 2026-11-27 / 2026-11-28. Peer forward EBITDA estimates reflect consensus FY2027 revenue multiplied by trailing EBITDA margins where institutional consensus feeds (FactSet / S&P Capital IQ — subscription required) are not connected.", size=8.5)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_styled(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        ("Draft Status Notice:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be published, emailed externally, or distributed to clients."),
        ("Not Investment Advice:", "This draft does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, including Kongsberg Gruppen ASA (Oslo Børs: KOG.OL / U.S. OTC: NSKFF). Any investment decision must be made independently in consultation with qualified financial and legal advisors."),
        ("Data Sources, GAAP/IFRS Separation & Assumption Notice:", "Historical financial figures are sourced from Kongsberg Gruppen ASA's primary EU-IFRS reports and investor presentations cited herein. Statutory IFRS consolidated figures (equity-accounting 50/50 joint ventures and 49.9% associate Patria) are explicitly separated from management's Alternative Performance Measures (APMs including proportionate 50/50 JVs). Forward financial projections, scenario weights, beta, and target multiples represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review. Any non-disclosed data point is marked [UNSOURCED]."),
        ("Rating Scale Definition:", "Standardized 12-Month Expected Total Return Rating Scale: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%), anchored on primary Euronext Oslo Børs listing KOG.OL (NOK 356.30 as of 2026-11-27)."),
    ]
    for hdr_d, txt_d in disclaimers:
        add_bullet_p(doc, f"**{hdr_d}** {txt_d}", symbol="▪", size=8.5)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Lead Coverage Analyst", "Supervisory Review", "Draft Date"]):
        c = sign_tbl.rows[0].cells[j]
        set_cell_shading(c, SUBHDR_HEX)
        set_cell_margins(c, top=45, bottom=45, left=60, right=60)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-28 ([DATE])"]):
        c = sign_tbl.rows[1].cells[j]
        set_cell_margins(c, top=55, bottom=55, left=60, right=60)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")
    return OUT_DOCX


if __name__ == "__main__":
    build_report()
