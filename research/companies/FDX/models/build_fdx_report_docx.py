#!/usr/bin/env python3
"""
FedEx Corporation (NYSE: FDX) — Task 5 Institutional Initiation Report DOCX Builder
Programmatically assembles research/companies/FDX/reports/FDX_Initiation_Report_2026-11-30.docx
from verified Excel cached values (data_only=True), Task 1 & Task 3 markdown prose, and all 22 300-DPI PNG charts.
Zero raw markdown tokens (#, **, `) survive in rendered text.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
FDX_DIR = REPO_ROOT / "research" / "companies" / "FDX"
MODEL_PATH = FDX_DIR / "models" / "FDX_Financial_Model_2026-11-30.xlsx"
RES_MD = FDX_DIR / "reports" / "FDX_Research_Document_2026-11-30.md"
VAL_MD = FDX_DIR / "reports" / "FDX_Valuation_Analysis_2026-11-30.md"
CHART_DIR = FDX_DIR / "reports" / "charts"
OUT_DOCX = FDX_DIR / "reports" / "FDX_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)


def set_cell_bg(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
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
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_sz = OxmlElement("w:sz"); r_sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u"); underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, r_sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly without leaving any raw markdown tokens."""
    # Strip backticks cleanly first while preserving text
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
        r.font.color.rgb = base_color


def add_h1(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text.upper())
    r.font.name = "Calibri"; r.font.size = Pt(13); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, text: str):
    clean = text.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean)
    r.font.name = "Calibri"; r.font.size = Pt(11); r.bold = True; r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text: str):
    clean = text.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean)
    r.font.name = "Calibri"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, symbol: str = "•", size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(f"{symbol} ")
    rs.font.name = "Calibri"; rs.font.size = Pt(size); rs.bold = True; rs.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHART_DIR / fname
    if not img_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8); rs.italic = True; rs.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.0,
                     right_align_from: int = 1):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        bg = MBLUE_HEX if is_hi else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, 40, 40, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(4)
    return tbl


def parse_md_sections(md_text: str) -> dict[str, str]:
    """Split Task 1 markdown into numbered top-level sections cleanly."""
    sections: dict[str, str] = {}
    parts = re.split(r"\n##\s+", md_text)
    for part in parts[1:]:
        lines = part.splitlines()
        title = lines[0].strip()
        body = "\n".join(lines[1:]).strip()
        sections[title] = body
    return sections


def render_md_block(doc, md_block: str, skip_tables: bool = False):
    """Convert markdown subsections, paragraphs, bullets, and tables into native Word styles."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
        elif ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
            i += 1
        elif ln.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if skip_tables or len(tbl_lines) < 3:
                continue
            headers = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            for tl in tbl_lines[2:]:
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if len(cells) == len(headers):
                    data_rows.append(cells)
            if data_rows:
                add_styled_table(doc, headers, data_rows, font_size=7.8, right_align_from=2 if len(headers) > 5 else 1)
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip(), symbol="•")
            i += 1
        elif re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^\d+\.\s+", "", ln)
            num = ln.split(".")[0]
            add_bullet(doc, txt, symbol=f"{num}.")
            i += 1
        else:
            # Italic footnote or regular paragraph
            if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(4)
                r = p.add_run(ln.strip("*").replace("`", "").replace("**", ""))
                r.font.name = "Calibri"; r.font.size = Pt(8.2); r.italic = True; r.font.color.rgb = MUTED_RGB
            else:
                add_body(doc, ln)
            i += 1


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Page setup: Letter, 0.75" margins -> 7.0" usable width (charts capped at <= 5.95" cleanly!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = False

        # Running header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("FEDEX CORPORATION (NYSE: FDX) | INITIATING COVERAGE — DRAFT FOR INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = MUTED_RGB

        # Running footer with PAGE / NUMPAGES XML fields
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8); fr1.font.color.rgb = MUTED_RGB
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"; fr_pg.font.size = Pt(8); fr_pg.font.color.rgb = MUTED_RGB
        add_field(fr_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8); fr2.font.color.rgb = MUTED_RGB
        fr_np = fp.add_run()
        fr_np.font.name = "Calibri"; fr_np.font.size = Pt(8); fr_np.font.color.rgb = MUTED_RGB
        add_field(fr_np, "NUMPAGES")

    # Helper formatting
    def fv(ws, cell_ref):
        return float(ws[cell_ref].value)

    spot = fv(ws_val, "C7")
    tgt_raw = fv(ws_val, "C8")
    tgt = fv(ws_val, "C9")
    ret = fv(ws_val, "C10") * 100
    rating = str(ws_val["C11"].value)
    mcap = fv(ws_val, "C12")
    ev = fv(ws_val, "C13")
    wacc_v = fv(ws_wacc, "C25") * 100
    tg_v = fv(ws_dcf, "C22") * 100
    exit_m = fv(ws_dcf, "C23")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(3)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.bold = True; rd.font.color.rgb = RED_RGB

    # Navy Header Banner Table
    t_ban = doc.add_table(rows=1, cols=2)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = t_ban.rows[0].cells
    set_cell_bg(c0, NAVY_HEX); set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c0, 80, 80, 100, 80); set_cell_margins(c1, 80, 80, 80, 100)
    c0.width = Inches(4.6); c1.width = Inches(2.4)
    p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(1)
    r0a = p0.add_run("INITIATING COVERAGE\n"); r0a.font.name = "Calibri"; r0a.font.size = Pt(10); r0a.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("FedEx Corporation (NYSE: FDX)"); r0b.font.name = "Calibri"; r0b.font.size = Pt(16); r0b.bold = True; r0b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(1)
    r1a = p1.add_run("November 30, 2026\n"); r1a.font.name = "Calibri"; r1a.font.size = Pt(10); r1a.bold = True; r1a.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r1b = p1.add_run("Industrials | Global Parcel & Air Express\nSEC CIK: 0001048911"); r1b.font.name = "Calibri"; r1b.font.size = Pt(8.2); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_gap = doc.add_paragraph(); p_gap.paragraph_format.space_before = Pt(0); p_gap.paragraph_format.space_after = Pt(3)

    # Top Two-Column Grid: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    tl, tr = t_top.rows[0].cells
    tl.width = Inches(2.65); tr.width = Inches(4.35)
    set_cell_bg(tl, LGREY_HEX)
    set_cell_margins(tl, 60, 60, 80, 80); set_cell_margins(tr, 20, 20, 60, 20)

    pl = tl.paragraphs[0]; pl.paragraph_format.space_after = Pt(2)
    rl_h = pl.add_run(f"RATING: {rating.upper()}  |  TARGET: ${tgt:.2f}\n")
    rl_h.font.name = "Calibri"; rl_h.font.size = Pt(11); rl_h.bold = True; rl_h.font.color.rgb = NAVY_RGB

    rating_lines = [
        ("Current Price (2026-11-30):", f"${spot:.2f}"),
        ("12M Target Price:", f"${tgt:.2f} ({ret:+.1f}%)"),
        ("52-Week Range:", "$210.77 – $342.73"),
        ("Market Cap (TSM Diluted):", f"${mcap/1000:.1f}B"),
        ("Pro Forma Enterprise Value:", f"${ev/1000:.1f}B"),
        ("FY27E EV/EBITDA / Fwd P/E:", f"{fv(ws_comp,'K24'):.1f}x / {fv(ws_comp,'L24'):.1f}x"),
        ("Dividend Yield (Annualized):", "1.57% ($4.88/sh)"),
        ("Bear / Base / Bull Targets:", "$259 / $351 / $428"),
        ("WACC / Terminal g / Exit:", f"{wacc_v:.2f}% / {tg_v:.2f}% / {exit_m:.1f}x"),
    ]
    for k, v in rating_lines:
        p_kv = tl.add_paragraph()
        p_kv.paragraph_format.space_before = Pt(0); p_kv.paragraph_format.space_after = Pt(1.5)
        rk = p_kv.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.bold = True; rk.font.color.rgb = DARK_RGB
        rv = p_kv.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = NAVY_RGB

    p_an = tl.add_paragraph()
    p_an.paragraph_format.space_before = Pt(4); p_an.paragraph_format.space_after = Pt(0)
    ran = p_an.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: DRAFT")
    ran.font.name = "Calibri"; ran.font.size = Pt(7.6); ran.italic = True; ran.font.color.rgb = MUTED_RGB

    pr = tr.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr.paragraph_format.space_after = Pt(1)
    pr.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.2))
    pr_s = tr.add_paragraph(); pr_s.paragraph_format.space_before = Pt(0); pr_s.paragraph_format.space_after = Pt(0)
    r_ps = pr_s.add_run("Figure 1: 24M FDX Stock Price vs. S&P 500 & UPS. Source: Yahoo Finance (2026-11-30).")
    r_ps.font.name = "Calibri"; r_ps.font.size = Pt(7.4); r_ps.italic = True; r_ps.font.color.rgb = MUTED_RGB

    # Section Bar
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(5); p_bar.paragraph_format.space_after = Pt(4)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{LBLUE_HEX}"/>'))
    r_bar = p_bar.add_run("  INITIATING COVERAGE — HOLD ($351.00 TARGET) | POST-SPIN FCF INFLECTION BALANCED BY 4.92% UST & EUROPE EXECUTION")
    r_bar.font.name = "Calibri"; r_bar.font.size = Pt(9.2); r_bar.bold = True; r_bar.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Historic 2026 Portfolio Simplification Complete; Pure-Play Global Integrator Emerges.** Between June and October 2026, FedEx completed the tax-free spin-off of 80.1% of FedEx Freight (NYSE: FDXF, retaining a 19.9% stake carried at $3,254M for 12M monetization), divested FedEx Supply Chain to CMA CGM for $1.4B net cash, acquired a 37% strategic equity stake in European parcel-locker leader InPost S.A. for $2,501M (EUR 2.2B), shifted its fiscal year-end to December 31, ratified a 4.5-year ALPA pilot CBA through Dec 2030, and installed former AutoZone CFO Jamere Jackson effective Nov 30, 2026.",
        "**DRIVE & Network 2.0 Unlock Structural Margin Expansion Toward 2029 Targets.** Having delivered $4.0B in DRIVE structural savings (FY23–FY25), management targets $2.0B in cumulative Network 2.0/One FedEx savings by end-CY2027, $220M in annualized international restructuring savings, and a +5.9% parcel GRI effective Jan 4, 2027. Continuing 9M CY2026 revenue grew +12.4% YoY to $66.6B with GAAP EBIT up +26.5% YoY; our Base Case models GAAP EBIT margin expanding from 5.9% (CY26E PF) to 7.8% ($8.04B) by FY2029E [ASSUMPTION], closely tracking Investor Day targets (~8% margin / $8B EBIT).",
        "**CapEx Intensity Collapse Drives Surging FCF & Aggressive Buybacks.** Capital intensity has fallen from 7.2% of revenue ($6.76B) in FY2022 to 4.0% ($3.81B) in FY2026 and ~4.2% ($3.9B) in CY2026E as widebody aircraft spend moderates to ~$1.0B/yr. We project post-spin Levered FCF inflecting from $4.72B (FY27E, 6.3% FCF yield) to $6.37B (FY29E) and $7.35B (FY31E), combining with $3.25B in pending FDXF monetization and $4.3B remaining repurchase authorization to shrink diluted shares ~18% by FY31E.",
        "**Initiate at Hold ($351.00 Target, +11.1% Upside); Balanced Risk/Reward After 50% Rally.** Backing out non-operating stakes ($3.25B FDXF + $3.08B InPost/equity securities) and $2.70B of custodial IEEPA customer tariff refunds, core operating FDX ($81.2B PF EV) trades at an attractive 7.9x FY27E EBITDA vs. UPS (9.9x) and DHL (10.1x). However, a 4.92% 10Y Treasury yield (10.01% WACC) anchors our primary Perpetuity DCF at $326.67/sh (blended 60% DCF / 40% Comps = $351.37 -> $351.00; Bear $259 / Bull $428), placing upside within our Hold band (-10% to +15%) pending Express International margin inflection (>5%) and IEEPA litigation clarity."
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=8.0, space_after=1.8)

    # Page 1 Bottom Financial & Valuation Summary Table (FY2024A - FY2029E)
    p1_cols = [5, 6, 7, 8, 9, 10, 11]  # FY24A, FY25A, FY26A, CY26PF, FY27E, FY28E, FY29E
    p1_hdr = ["Financial Summary ($M, except EPS)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["**Total Revenue**"] + [f"{ws_is.cell(6, c).value:,.0f}" for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [f"{ws_is.cell(7, c).value*100:+.1f}%" for c in p1_cols],
        ["**Operating Income (EBIT)**"] + [f"{ws_is.cell(17, c).value:,.0f}" for c in p1_cols],
        ["Operating Margin (%)"] + [f"{ws_is.cell(18, c).value*100:.1f}%" for c in p1_cols],
        ["**EBITDA (GAAP EBIT + D&A)**"] + [f"{ws_is.cell(19, c).value:,.0f}" for c in p1_cols],
        ["EBITDA Margin (%)"] + [f"{ws_is.cell(20, c).value*100:.1f}%" for c in p1_cols],
        ["**Net Income**"] + [f"{ws_is.cell(29, c).value:,.0f}" for c in p1_cols],
        ["**Diluted EPS ($)**"] + [f"${ws_is.cell(33, c).value:.2f}" for c in p1_cols],
        ["**Levered Free Cash Flow**"] + [f"{ws_cf.cell(20, c).value:,.0f}" for c in p1_cols],
        ["Implied P/E / PF EV-to-EBITDA"] + [f"{spot/ws_is.cell(33, c).value:.1f}x / {ev/ws_is.cell(19, c).value:.1f}x" for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(doc, p1_hdr, p1_rows, font_size=7.0, highlight_rows={0, 4, 7, 8},
                              col_widths=[1.95, 0.72, 0.72, 0.72, 0.73, 0.72, 0.72, 0.72])
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, 20, 20, 40, 40)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc_note = add_body(doc, "Automated Word Table of Contents (refreshed upon LibreOffice PDF export) followed by structured report directory:", size=8.8)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    toc_dir = [
        ("Page 1", "Initiating Coverage Tearsheet — Rating, Target Price, Figure 1 & Summary Financials"),
        ("Section 1", "Investment Thesis & Comprehensive Risk Matrix"),
        ("Section 2", "Company 101 — Business Overview, History, Management, Products & GTM"),
        ("Section 3", "Industry Overview, Competitive Landscape & TAM Opportunity"),
        ("Section 4", "Financial Analysis, Post-Spin Perimeter Bridge, Projections & Scenarios"),
        ("Section 5", "Valuation Analysis — Gross-Cap WACC, DCF, Sensitivities, Comps & Football Field"),
        ("Appendix A", "Extended Financial Model Extracts (Recast Continuing Ops & Balance Sheet)"),
        ("Appendix B", "Data Sources & References (Primary SEC EDGAR & Market Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft & Analyst Review Notice)"),
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_dir, font_size=8.8, right_align_from=99, col_widths=[1.3, 5.7])

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Key Risks")

    add_h2(doc, "1.1 Five-Pillar Investment Thesis")
    thesis_pillars = [
        "**Pillar 1 — Portfolio Simplification Unlocks Pure-Play Parcel Focus & $6.3B Non-Operating Value:** Completing the June 1, 2026 tax-free spin-off of 80.1% of FedEx Freight (NYSE: FDXF) and the October 1, 2026 $1.4B divestiture of FedEx Supply Chain to CMA CGM removes two capital- and management-intensive non-core distractions. Simultaneously, FedEx's September 30, 2026 balance sheet retains $3,254M in FDXF shares (19.9% stake slated for monetization within 12 months; live value ~$3.60–$3.74B) and $2,501M for its newly closed 37% stake in European automated parcel locker leader InPost S.A. Backing out these non-operating stakes alongside $2.7B in custodial IEEPA customer tariff refunds isolates an operating parcel enterprise value of $81.2B—just 7.9x FY27E EBITDA vs. UPS (9.9x) and DHL (10.1x).",
        "**Pillar 2 — DRIVE, Network 2.0 & Tricolor Drive +190–240 bps of Structural EBIT Margin Expansion:** Following $4.0B of permanent DRIVE cost-out (FY23–FY25) and the September 2024 exit from the unprofitable USPS domestic air contract, FedEx is executing Network 2.0 physical U.S. station consolidation under career FedEx Ground leader Scott Ray ($1.0B savings by end-CY26; $2.0B cumulative by end-CY27), Tricolor three-tier air network optimization, and $220M in annualized international domestic restructuring starting CY2027. Combined with a disciplined +5.9% parcel GRI effective January 4, 2027, we model GAAP EBIT margin expanding from 5.9% (CY26E PF) to 7.8% ($8.04B) in FY2029E and 8.3% ($9.20B) in FY2031E [ASSUMPTION].",
        "**Pillar 3 — Structural CapEx Collapse Converts Earnings Into $4.7B–$7.4B Annual Free Cash Flow:** Annual CapEx has fallen by ~$3.0B from peak FY2022 ($6,763M, 7.2% of revenue) to $3,809M (4.0%) in FY2026 and $3.9B (4.2%) in CY2026E as Boeing 767F/777F fleet modernization matures (aircraft spend now capped near ~$1.0B/yr). Holding CapEx near management's 4.0% Investor Day target drives Levered FCF from $4.72B in FY27E to $6.37B in FY29E (surpassing management's $6.0B Adjusted FCF target) and $7.35B by FY31E [ASSUMPTION].",
        "**Pillar 4 — Elite Capital Allocation Reinforcements Under CFO Jamere Jackson:** The November 30, 2026 arrival of permanent EVP & CFO Jamere Jackson (former CFO of AutoZone, famous for best-in-class ROIC and buyback discipline) adds immediate institutional credibility. With $4.3B remaining under FedEx's 2026 repurchase authorization, $6.66B in pro forma unrestricted cash (post-Supply Chain proceeds), and $3.25B of expected FY2027 FDXF monetization proceeds, we model $18.0B in cumulative FY27E–FY31E share repurchases ($3.5B–$4.0B/yr) alongside steady deleveraging (Gross Debt/EBITDA falling from 1.9x to 1.1x) [ASSUMPTION].",
        "**Pillar 5 — Why Hold ($351.00 Target) Rather Than Buy Today:** Despite impressive operational execution, shares have rallied ~50% off their 52-week low ($210.77) to $316.04 while 10-year U.S. Treasury yields sit elevated at 4.92% (driving a 10.01% gross-cap WACC). At 10.01% WACC and 2.50% perpetuity growth, our primary DCF yields $326.67/sh (+3.4%), blending with Exit Multiple DCF ($371.44) and Parcel Comps ($383.32 EV/EBITDA; $337.25 Fwd P/E) to $351.00 (+11.1%). We see a more asymmetric entry below $305/sh or once Express International demonstrates sustained >5% operating margins and IEEPA tariff refund litigation clears."
    ]
    for tp in thesis_pillars:
        add_bullet(doc, tp, symbol="■")

    add_chart(doc, "chart_06_transformation_milestones.png",
              "Figure 2 - FedEx 2022–2029 Transformation & Portfolio Simplification Roadmap",
              "FedEx SEC Form 10-K/10-Q/8-K filings (2022–2026) and February 12, 2026 Investor Day.")

    # Parse Task 1 markdown sections so Company 101 & Risks reuse verified prose verbatim!
    res_sections = parse_md_sections(RES_MD.read_text(encoding="utf-8"))

    add_h2(doc, "1.2 Comprehensive Investment Risk Matrix")
    if "9. RISK ASSESSMENT" in res_sections:
        render_md_block(doc, res_sections["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company Overview & Business Foundation (Company 101)")

    add_h2(doc, "2.1 Company Overview")
    render_md_block(doc, res_sections.get("1. COMPANY OVERVIEW", ""), skip_tables=True)
    add_chart(doc, "chart_05_post_spin_service_mix.png",
              "Figure 3 - Q3 CY2026 Post-Spin Continuing Operations Disaggregated Service Revenue ($22,855M)",
              "FedEx Q3 CY2026 Form 10-Q Note 9 (three months ended September 30, 2026).")

    add_h2(doc, "2.2 Company History & Strategic Evolution")
    render_md_block(doc, res_sections.get("2. COMPANY HISTORY", ""))

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_block(doc, res_sections.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", ""))

    add_h2(doc, "2.4 Products, Services & Pricing Architecture")
    render_md_block(doc, res_sections.get("4. PRODUCTS & SERVICES", ""))

    add_h2(doc, "2.5 Customers & Go-to-Market Strategy")
    render_md_block(doc, res_sections.get("5. CUSTOMERS & GO-TO-MARKET", ""))

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity")

    add_h2(doc, "3.1 Global Parcel & Air Express Industry Overview")
    render_md_block(doc, res_sections.get("6. INDUSTRY OVERVIEW", ""))

    add_h2(doc, "3.2 Competitive Landscape & Moat Assessment")
    render_md_block(doc, res_sections.get("7. COMPETITIVE LANDSCAPE", ""))
    add_chart(doc, "chart_16_competitive_margin_vs_ev_ebitda.png",
              "Figure 4 - Competitive Positioning: EV/EBITDA vs. EBITDA Margin Across Global Transport Peers",
              "Yahoo Finance peer data (2026-11-30); FDX post-spin FY27E PF EV/EBITDA.")

    add_h2(doc, "3.3 Total Addressable Market (TAM / SAM) & Growth Strategy")
    render_md_block(doc, res_sections.get("8. MARKET OPPORTUNITY (TAM)", ""))
    add_chart(doc, "chart_15_tam_and_sam_positioning.png",
              "Figure 5 - Global Express Parcel & Air Cargo TAM / SAM Positioning (2026E) [ASSUMPTION]",
              "Industry sizing synthesis [ASSUMPTION] and FedEx CY2026E Pro Forma continuing revenue ($91.8B).")

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Financial Analysis, Projections & Scenario Modeling")

    add_h2(doc, "4.1 Historical Financial Performance & Post-Spin Perimeter Bridge")
    add_body(doc,
             "Evaluating FedEx across 2022–2026 requires strict perimeter discipline. Audited Form 10-K results for FY2022A–FY2026A (fiscal years ended May 31) include FedEx Freight ($8,795M–$9,632M annual revenue) prior to its June 1, 2026 spin-off. Over FY2022A–FY2025A, post-pandemic freight normalization lowered consolidated revenue from $93,512M to $87,926M, yet $4.0B in DRIVE structural cost savings protected GAAP operating margins near 5.9%–6.3% and slashed CapEx by 40% from $6,763M to $4,055M. In FY2026A (ended May 31, 2026), consolidated revenue rebounded +7.7% to $94,720M, GAAP net income rose +8.3% to $4,433M ($18.55 diluted EPS), CapEx fell further to $3,809M (4.0% of revenue), and Levered FCF surged +71.6% YoY to $5,116M (FY2026 Form 10-K, filed 2026-07-20).")
    add_body(doc,
             "Following the June 1, 2026 FedEx Freight spin-off and fiscal year-end change to December 31, FedEx recast continuing operations on a calendar-year basis (Form 8-K Exhibit 99.1, filed 2026-07-21): continuing revenue grew +4.2% from $79,130M (CY2024A) to $82,463M (CY2025A), with continuing GAAP EBIT surging +39.2% from $3,272M (4.1% margin) to $4,554M (5.5% margin). Acceleration continued in 9M CY2026 (ended September 30, 2026), with continuing revenue up +12.4% YoY to $66,573M (Express U.S. Domestic +11.8% to $43,190M; Express International +15.5% to $21,371M) and continuing GAAP EBIT up +26.5% YoY to $3,313M—prompting management to raise full-year CY2026 continuing revenue growth guidance to ~12% and Adjusted Diluted EPS to $18.00–$18.60 (Q3 CY2026 Earnings Release, 2026-10-28).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 6 - Historical Consolidated & Post-Spin Continuing Revenue Trajectory (FY22A–FY31E)",
              "FedEx Form 10-Ks (FY22A–FY26A), Q3 CY26 10-Q, and Base Case Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 - Revenue Disaggregation by Reportable Segment (FY22A–FY31E)",
              "FedEx Form 10-K Note 13, Q3 CY26 10-Q Note 9, and Base Case Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 - Revenue by Geography: United States vs. International (FY22A–FY31E)",
              "FedEx Form 10-K Note 13 Geographic Information and Base Case Revenue Model [ASSUMPTION].")

    # Full Income Statement Table (FY22A - FY31E split cleanly into Historical + Post-Spin Projections!)
    add_h2(doc, "4.2 Integrated Income Statement & Projection Assumptions (FY2022A–FY2031E)")
    add_body(doc,
             "Our 5-year explicit Base Case forecast (FY2027E–FY2031E, calendar years ended December 31) models strictly post-spin continuing operations ex-FedEx Freight and ex-FedEx Supply Chain (rebased -$850M in FY2027E Corporate/Other following the October 1, 2026 CMA CGM closing). Key Base Case assumptions [ASSUMPTION]: (1) Express U.S. Domestic grows 3.5%–4.4% annually driven by the +5.9% January 2027 GRI and B2B share gains; (2) Express International grows 3.8%–4.5% on cross-border e-commerce, Tricolor air freight, and European recovery; (3) GAAP EBIT margin expands +160 bps across FY27E–FY31E from 6.7% to 8.3% (reaching 7.8% / $8,039M in FY29E, closely matching Investor Day's $8.0B target) via Network 2.0 labor productivity while keeping SBC (~0.20% of revenue) strictly expensed; (4) Normalized effective tax rate of 23.5% (matching FY2026 10-K Note 11); and (5) Annual share repurchases of $3.5B–$4.0B funded by FCF and FDXF stake monetization.")

    # Table: Full Post-Spin & Historical IS (9 key periods: FY23A..FY31E so table fits 7.0" crisply!)
    is_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12, 13]  # FY23A..FY31E (10 cols)
    is_hdr = ["Income Statement ($M)"] + [ws_is.cell(5, c).value.replace("CY2026E PF", "CY26PF") for c in is_cols]
    is_row_map = [
        (6, "**Total Revenue**", "num"),
        (7, "  YoY Growth (%)", "pct"),
        (8, "Salaries & Benefits", "num"),
        (9, "Purchased Transp.", "num"),
        (10, "Rentals & Landing", "num"),
        (11, "D&A", "num"),
        (12, "Fuel", "num"),
        (13, "Maintenance", "num"),
        (14, "Opt./Sep./Impair.", "num"),
        (15, "Other OpEx", "num"),
        (17, "**Operating Income**", "num"),
        (18, "  EBIT Margin (%)", "pct"),
        (19, "**EBITDA (GAAP)**", "num"),
        (20, "  EBITDA Margin (%)", "pct"),
        (25, "Other Inc/(Exp), Net", "num"),
        (26, "Pre-Tax Income", "num"),
        (27, "Income Taxes", "num"),
        (29, "**Net Income**", "num"),
        (32, "Diluted Shares (M)", "dec1"),
        (33, "**Diluted EPS ($)**", "eps"),
    ]
    is_tbl_rows = []
    for r_idx, lbl, kind in is_row_map:
        vals = []
        for c in is_cols:
            v = ws_is.cell(r_idx, c).value
            if v is None:
                vals.append("—")
            elif kind == "num":
                vals.append(f"{v:,.0f}")
            elif kind == "pct":
                vals.append(f"{v*100:.1f}%")
            elif kind == "dec1":
                vals.append(f"{v:.1f}")
            elif kind == "eps":
                vals.append(f"${v:.2f}")
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, is_hdr, is_tbl_rows, font_size=6.8, highlight_rows={0, 10, 12, 17, 19},
                     col_widths=[1.45] + [0.555]*10)

    add_chart(doc, "chart_07_operating_margin_bridge.png",
              "Figure 9 - GAAP Operating (EBIT) & EBITDA Margin Expansion vs. CY2029 Investor Day Target",
              "FedEx Form 10-Ks, Base Case Income Statement [ASSUMPTION], Feb 12, 2026 Investor Day.")
    add_chart(doc, "chart_08_segment_margin_comparison.png",
              "Figure 10 - Post-Spin Segment Margins (Express U.S. Domestic vs. International) vs. CY2029 Targets",
              "FedEx Form 8-K EX-99.1 (2026-07-21), Q3 CY26 Earnings Release (2026-10-28), Feb 2026 Investor Day.")
    add_chart(doc, "chart_09_cost_structure_evolution.png",
              "Figure 11 - Operating Cost Structure Evolution (% of Revenue, FY22A–FY31E)",
              "FedEx Form 10-Ks and Base Case Income Statement [ASSUMPTION].")

    # 4.3 Cash Flow, CapEx Collapse & Balance Sheet
    add_h2(doc, "4.3 Cash Flow Inflection, CapEx Discipline & Balance Sheet Strength")
    add_body(doc,
             "Cash generation is the centerpiece of the post-spin FedEx investment case. Capital expenditures declined from $6,763M (7.2% of revenue) in FY2022 to $3,809M (4.0%) in FY2026 and are guided at $3.9B for CY2026E (including ~$1.0B aircraft spend, down more than half from prior cycles). As Network 2.0 EBIT expansion flows through a 4.0% CapEx intensity envelope, Base Case Levered Free Cash Flow expands from $4,718M (FY27E) to $6,367M (FY29E) and $7,354M (FY31E)—a 10.6% 5-year FCF CAGR. Crucially, our Balance Sheet rolls forward cleanly with zero plugs (Assets − L&E = $0.00 across all 11 historical and projected periods and across all three scenarios), reflecting the FY2027E monetization of FedEx's $3,254M retained 19.9% FDXF stake and $3.5B–$4.0B/yr share buybacks alongside $3.5B of cumulative gross debt reduction.")

    cf_row_map = [
        (6, "Net Income", "num"),
        (7, "Depreciation & Amortization", "num"),
        (8, "Stock-Based Compensation", "num"),
        (14, "**Operating Cash Flow (CFO)**", "num"),
        (17, "Capital Expenditures", "num"),
        (20, "**Levered Free Cash Flow**", "num"),
        (21, "  FCF Margin (% Rev)", "pct"),
        (18, "Investments / FDXF Sale", "num"),
        (22, "Net Debt Issuance/(Repay)", "num"),
        (24, "Dividends Paid", "num"),
        (25, "Share Repurchases", "num"),
        (29, "**Ending Cash Balance**", "num"),
    ]
    cf_hdr = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value.replace("CY2026E PF", "CY26PF") for c in is_cols]
    cf_tbl_rows = []
    for r_idx, lbl, kind in cf_row_map:
        vals = [f"{ws_cf.cell(r_idx, c).value*100:.1f}%" if kind == "pct" else f"{ws_cf.cell(r_idx, c).value:,.0f}" for c in is_cols]
        cf_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, cf_hdr, cf_tbl_rows, font_size=6.8, highlight_rows={3, 5, 11}, col_widths=[1.45] + [0.555]*10)

    add_chart(doc, "chart_10_capex_intensity_collapse.png",
              "Figure 12 - Capital Expenditure Intensity Collapse (FY22A–FY31E, $B & % of Revenue)",
              "FedEx Form 10-Ks, CY26E CapEx Guidance ($3.9B), Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_11_fcf_and_conversion.png",
              "Figure 13 - Operating Cash Flow, CapEx & Levered Free Cash Flow Trajectory (FY22A–FY31E)",
              "FedEx Form 10-Ks and Base Case Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_12_eps_and_buyback_accretion.png",
              "Figure 14 - Diluted EPS Compounding & Share Count Reduction (FY22A–FY31E)",
              "FedEx Form 10-Ks and Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_allocation_waterfall.png",
              "Figure 15 - Pro Forma Unrestricted Cash & FDXF Stake Monetization Bridge (Sep 30, 2026)",
              "FedEx Q3 CY2026 Form 10-Q (Note 4 & Note 14) and Q3 CY2026 Earnings Release (2026-10-28).")
    add_chart(doc, "chart_19_balance_sheet_leverage_leases.png",
              "Figure 16 - Gross Financial Debt, ASC 842 Operating Leases & Leverage Ratio (FY22A–FY31E)",
              "FedEx Form 10-Ks, Q3 CY2026 Form 10-Q, and Base Case Balance Sheet [ASSUMPTION].")

    # 4.4 Bear / Base / Bull Scenario Analysis
    add_h2(doc, "4.4 Bear / Base / Bull Scenario Analysis")
    add_body(doc,
             "Our workbook integrates a single master Case selector (Scenarios!C4) toggling all three financial statements and DCF valuation simultaneously while maintaining exact $0.00 balance checks in every case:")
    sc_hdr = ["Metric / Output", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    sc_rows = [
        ["Scenario Probability Weight", "20%", "60%", "20%"],
        ["FY27E–FY31E Revenue CAGR", "+1.9%", "+4.0%", "+5.5%"],
        ["FY29E Revenue ($M)", "$95,762", "$103,063", "$108,279"],
        ["FY29E GAAP EBIT ($M) / Margin", "$6,033 (6.3%)", "$8,039 (7.8%)", "$9,529 (8.8%)"],
        ["FY29E Levered FCF ($M)", "$4,675", "$6,367", "$7,516"],
        ["FY31E CapEx % of Revenue", "4.3%", "4.0%", "3.8%"],
        ["Terminal Growth (g) / Exit Multiple", "2.00% / 7.5x", "2.50% / 8.5x", "3.00% / 9.5x"],
        ["**DCF Perpetuity Value / Share**", "**$206.55**", "**$326.67**", "**$431.16**"],
        ["**DCF Exit Multiple Value / Share**", "**$250.03**", "**$371.44**", "**$480.63**"],
        ["**Blended 12M Target Price ($)**", "**$259.00 (-18.0%)**", "**$351.00 (+11.1%)**", "**$428.00 (+35.4%)**"],
    ]
    add_styled_table(doc, sc_hdr, sc_rows, font_size=8.2, highlight_rows={7, 9}, col_widths=[2.5, 1.5, 1.5, 1.5])
    add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png",
              "Figure 17 - Bear / Base / Bull Scenario Projections: Revenue & Operating Income (FY27E–FY31E)",
              "FDX Financial Model Scenarios tab (Case 1 Bear / Case 2 Base / Case 3 Bull) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (TASK 3 TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "5. Valuation Analysis & 12-Month Target Price")

    val_sections = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))
    add_h2(doc, "5.1 Executive Valuation Summary & Multi-Methodology Reconciliation")
    render_md_block(doc, val_sections.get("1. EXECUTIVE VALUATION THESIS", ""))
    render_md_block(doc, val_sections.get("2. MULTI-METHODOLOGY VALUATION SUMMARY (FOOTBALL FIELD)", ""))
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 18 - FedEx Corporation (FDX) Valuation Football Field ($ per Share)",
              "FDX Financial Model Valuation Summary tab (Spot $316.04, Blended 12M Target $351.00 = Hold).")

    add_h2(doc, "5.2 Discounted Cash Flow (DCF) Analysis & Sensitivity Matrices")
    render_md_block(doc, val_sections.get("3. DISCOUNTED CASH FLOW (DCF) ANALYSIS", ""))
    add_chart(doc, "chart_29_dcf_ev_to_equity_bridge.png",
              "Figure 19 - Base Case Perpetuity DCF: Enterprise Value to Implied Equity Value Bridge ($B)",
              "FDX Financial Model DCF tab (WACC 10.01%, g 2.50%, 236.82M TSM diluted shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 20 - DCF Sensitivity Analysis Heatmap ($/share): WACC vs. Perpetuity Growth (g)",
              "FDX Financial Model DCF tab (live SUMPRODUCT 5x5 sensitivity; center cell = $326.67).")

    add_h2(doc, "5.3 Comparable Company Analysis")
    render_md_block(doc, val_sections.get("4. COMPARABLE COMPANY ANALYSIS", ""))
    add_chart(doc, "chart_17_peer_multiples_ev_ebitda.png",
              "Figure 21 - Comparable Companies EV / EBITDA Benchmarking (10 Peers + FDX FY27E PF)",
              "Yahoo Finance (2026-11-30) and FDX Comparable Companies tab.")
    add_chart(doc, "chart_18_peer_multiples_fwd_pe_fcf.png",
              "Figure 22 - Global Parcel & Logistics Forward P/E and FCF Yield Benchmarks",
              "Yahoo Finance (2026-11-30) and FDX Comparable Companies tab.")

    add_h2(doc, "5.4 Probability-Weighted Expected Value, Catalysts & Risks to Target")
    render_md_block(doc, val_sections.get("5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE", ""))
    render_md_block(doc, val_sections.get("6. KEY CATALYSTS & RISKS TO TARGET PRICE", ""))

    # =========================================================================
    # APPENDIX A: EXTENDED BALANCE SHEET & RECAST CONTINUING OPS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Model Extracts")

    add_h2(doc, "A.1 Balance Sheet Summary (FY2023A–FY2031E, $M)")
    bs_row_map = [
        (6, "Cash & Cash Equivalents"),
        (7, "Short-Term Inv (FDXF 19.9%)"),
        (8, "Receivables, Net"),
        (11, "**Total Current Assets**"),
        (12, "Property & Equipment, Net"),
        (13, "Operating Lease ROU Assets"),
        (15, "Equity Method Inv (InPost)"),
        (18, "**TOTAL ASSETS**"),
        (23, "**Total Current Liabilities**"),
        (24, "Long-Term Debt (Ex-Curr)"),
        (25, "Operating Lease Liab (LT)"),
        (28, "**TOTAL LIABILITIES**"),
        (33, "**TOTAL EQUITY**"),
        (35, "**Balance Check (A-L-E)**"),
        (37, "Gross Financial Debt"),
        (40, "Gross Debt / EBITDA (x)"),
    ]
    bs_hdr = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value.replace("CY2026E PF", "CY26PF") for c in is_cols]
    bs_tbl_rows = []
    for r_idx, lbl in bs_row_map:
        vals = [f"{ws_bs.cell(r_idx, c).value:.1f}x" if r_idx == 40 else (f"{ws_bs.cell(r_idx, c).value:.2f}" if r_idx == 35 else f"{ws_bs.cell(r_idx, c).value:,.0f}") for c in is_cols]
        bs_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdr, bs_tbl_rows, font_size=6.8, highlight_rows={7, 11, 12, 13}, col_widths=[1.45] + [0.555]*10)

    add_h2(doc, "A.2 Recast Post-Spin Continuing Operations Actuals (SEC 8-K EX-99.1 & Q3 CY2026 ER)")
    rc_hdr = ["Continuing Operations Metric ($M)", "CY2024A", "CY2025A", "9M CY2025A", "9M CY2026A", "9M YoY %", "Q3 CY2026A"]
    rc_rows = []
    for r in range(31, 37):
        rc_rows.append([
            str(ws_rev.cell(r, 2).value),
            f"{ws_rev.cell(r, 3).value:,.0f}",
            f"{ws_rev.cell(r, 4).value:,.0f}",
            f"{ws_rev.cell(r, 5).value:,.0f}",
            f"{ws_rev.cell(r, 6).value:,.0f}",
            f"{ws_rev.cell(r, 7).value*100:+.1f}%",
            f"{ws_rev.cell(r, 8).value:,.0f}",
        ])
    add_styled_table(doc, rc_hdr, rc_rows, font_size=8.0, highlight_rows={0, 4}, col_widths=[2.5, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75])

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_h1(doc, "Appendix B: Data Sources & References")
    sources_list = [
        ("FedEx Corp. FY2026 Form 10-K (FY Ended May 31, 2026; filed 2026-07-20)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000104891126000105/fdx-20260531.htm"),
        ("FedEx Corp. Q3 CY2026 Form 10-Q (Period Ended Sep 30, 2026; filed 2026-10-28)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000104891126000131/fdx-20260930.htm"),
        ("FedEx Corp. Q3 CY2026 Earnings Release & CY2026 Guidance (Form 8-K EX-99.1; filed 2026-10-28)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000104891126000128/fdx-earningsreleasety2026q3.htm"),
        ("FedEx Corp. Supplemental Recast Continuing Ops Historicals (Form 8-K EX-99.1; filed 2026-07-21)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000104891126000108/fedexrecastexhibit991.htm"),
        ("FedEx Corp. 2026 Definitive Proxy Statement (DEF 14A; filed 2026-08-17)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000110465926097836/tm2531093-3_def14a.htm"),
        ("FedEx Corp. Form 8-K — Appointment of EVP & CFO Jamere Jackson (filed 2026-10-26)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000110465926118604/tm2628225d1_8k.htm"),
        ("FedEx Corp. Form 8-K — InPost S.A. 37% Consortium Acquisition (filed 2026-02-09)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000110465926012106/tm265575d1_8k.htm"),
        ("FedEx Corp. Form 8-K — Election of Katherine M. Boyle to Board (filed 2026-11-09)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000110465926124508/tm2629226d1_8k.htm"),
        ("FedEx Corp. FY2024 Form 10-K (FY2022–FY2024 Audited Financials; filed 2024-07-15)",
         "https://www.sec.gov/Archives/edgar/data/1048911/000095017024083577/fdx-20240531.htm"),
        ("FedEx Corp. 2026 Investor Day 2029 Financial Targets Press Release (2026-02-12)",
         "https://investors.fedex.com/news-and-events/investor-news/investor-news-details/2026/FedEx-Corporation-Hosts-2026-Investor-Day/default.aspx"),
        ("FedEx Corp. Completion of Sale of FedEx Supply Chain to CMA CGM Group (2026-10-01)",
         "https://investors.fedex.com/news-and-events/investor-news/investor-news-details/2026/FedEx-Completes-Sale-of-FedEx-Supply-Chain-to-CMA-CGM-Group/default.aspx"),
        ("SEC EDGAR Company Filings Portal — FedEx Corporation (CIK 0001048911)",
         "https://www.sec.gov/edgar/browse/?CIK=0001048911"),
    ]
    for i, (label, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2); p.paragraph_format.space_after = Pt(2.5)
        r_idx = p.add_run(f"{i}. "); r_idx.font.name = "Calibri"; r_idx.font.size = Pt(8.8); r_idx.bold = True
        add_hyperlink(p, label, url)
    add_body(doc, "Market Data & Peer Comps: Live closing share prices, 52-week ranges, betas, Treasury yields (^TNX), EUR/USD FX rates, and peer trading multiples sourced via Yahoo Finance as of November 30, 2026.", size=8.5)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions prior to independent human review.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results. Investing in public equities involves substantial risk of principal loss.",
        "**Data Integrity & Assumption Disclosure:** All historical financial statements are extracted directly from primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, DEF 14A for CIK 0001048911) and cross-verified deterministically against SEC XBRL ground truth. Forward projections, WACC parameters, terminal assumptions, and TAM estimates represent illustrative analyst assumptions ([ASSUMPTION]) subject to revision. GAAP and Non-GAAP metrics are explicitly separated; stock-based compensation is strictly treated as an operating expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-month price-return rating thresholds apply throughout this draft: Buy (>= +15.0% expected 12-month return), Hold (-10.0% to +15.0%), and Sell (<= -10.0%).",
    ]
    for d in disclaimers:
        add_body(doc, d, size=8.5, space_after=4.0)

    sign_tbl = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Date: 2026-11-30"],
    ]
    add_styled_table(doc, ["Review Role", "Assignee / Placeholder", "Sign-Off Status"], sign_tbl, font_size=8.3, right_align_from=99, col_widths=[2.0, 3.2, 1.8])

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully generated {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
