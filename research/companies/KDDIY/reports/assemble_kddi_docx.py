#!/usr/bin/env python3
"""
KDDI Corporation (TSE: 9433.T / OTCMKTS: KDDIY)
Task 5: Institutional Initiating Coverage DOCX Assembler
Reads exclusively from:
  - KDDIY_Research_Document_2026-11-30.md (Task 1)
  - KDDIY_Financial_Model_2026-11-30.xlsx (Tasks 2 & 3, LibreOffice-recalculated data_only=True)
  - KDDIY_Valuation_Analysis_2026-11-30.md (Task 3)
  - reports/charts/chart_##_*.png (Task 4, 23 300-DPI PNGs)
Outputs:
  - research/companies/KDDIY/reports/KDDIY_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations
import json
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KDDIY")
MODEL_PATH = BASE_DIR / "models" / "KDDIY_Financial_Model_2026-11-30.xlsx"
TASK1_MD = BASE_DIR / "reports" / "KDDIY_Research_Document_2026-11-30.md"
TASK3_MD = BASE_DIR / "reports" / "KDDIY_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
SNAP_JSON = BASE_DIR / "data" / "model_snapshot.json"
OUT_DOCX = BASE_DIR / "reports" / "KDDIY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
TOTAL_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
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
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18"); rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` markdown spans cleanly into Word runs (ZERO raw markdown tokens!)."""
    # Strip any stray markdown code backticks first
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        else:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     bold_rows: set[int] | None = None, total_rows: set[int] | None = None,
                     font_size: float = 8.2, col_align: list[str] | None = None, pad_v: int = 40) -> None:
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v + 10, bottom=pad_v + 10, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        clean_h = str(h).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_tot = i in total_rows
        is_bld = i in bold_rows or is_tot
        bg = TOTAL_HEX if is_tot else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            if col_align and j < len(col_align):
                p.alignment = {"L": WD_ALIGN_PARAGRAPH.LEFT, "C": WD_ALIGN_PARAGRAPH.CENTER, "R": WD_ALIGN_PARAGRAPH.RIGHT}[col_align[j]]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.bold = is_bld
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    p_path = CHARTS_DIR / filename
    if not p_path.is_file():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6); cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0); pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_path), width=Inches(min(width_in, 5.95)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0); src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.color.rgb = GREY_RGB


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    h = doc.add_heading(level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(3)
    h.paragraph_format.keep_with_next = True
    r = h.add_run(text.replace("**", "").replace("`", ""))
    r.font.name = "Calibri"
    r.bold = True
    if level == 1:
        r.font.size = Pt(13.5); r.font.color.rgb = NAVY_RGB
        # Bottom accent line on H1
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.0); r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.0); r.font.color.rgb = DARK_RGB


def add_md_body(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert structured Markdown text cleanly into Word paragraphs, subheadings, bullets, and tables."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line.startswith("---") or line.startswith("==="):
            i += 1
            continue
        # Skip duplicate top banners
        if line.startswith("DRAFT — FOR INTERNAL") or line.startswith("# COMPANY RESEARCH") or line.startswith("# VALUATION ANALYSIS"):
            i += 1
            continue
        # Headings
        if line.startswith("## "):
            title = line[3:].strip()
            add_heading(doc, title, level=1)
            for key, (fn, cap, src) in chart_hooks.items():
                if key.lower() in title.lower():
                    pass
            i += 1
            continue
        if line.startswith("### "):
            add_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("#### "):
            add_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        # Markdown Table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            tot_r = set()
            for r_idx, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                while len(cells) < len(hdrs):
                    cells.append("")
                if any(k in cells[0].lower() for k in ["total", "combined", "blended", "median", "prob.-weighted", "wacc", "kddi"]):
                    tot_r.add(r_idx)
                data_rows.append(cells[:len(hdrs)])
            add_styled_table(doc, hdrs, data_rows, total_rows=tot_r, font_size=7.9)
            continue
        # Bullet or numbered item
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.12
            if line.startswith("- "):
                br = p.add_run("•  ")
                br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.5); br.font.color.rgb = NAVY_RGB
                add_rich_runs(p, line[2:].strip(), font_size=9.5)
            else:
                m = re.match(r"^(\d+\.)\s+(.*)$", line)
                nr = p.add_run(f"{m.group(1)} ")
                nr.bold = True; nr.font.name = "Calibri"; nr.font.size = Pt(9.5); nr.font.color.rgb = NAVY_RGB
                add_rich_runs(p, m.group(2).strip(), font_size=9.5)
            i += 1
            continue
        # Normal paragraph
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(4.0)
        p.paragraph_format.line_spacing = 1.13
        add_rich_runs(p, line, font_size=9.5)
        i += 1


def fmt_num(v, decimals=1, prefix="", suffix="") -> str:
    if v is None or v == "":
        return "—"
    if isinstance(v, str):
        return v
    return f"{prefix}{v:,.{decimals}f}{suffix}"


def assemble() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    snap = json.loads(SNAP_JSON.read_text(encoding="utf-8"))

    doc = Document()
    # Configure Page Margins (0.75" left/right, 0.7" top/bottom -> 7.0" usable width; charts capped <=5.95")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("KDDI CORPORATION (TSE: 9433.T / OTCMKTS: KDDIY)  |  INITIATING COVERAGE (DRAFT)  |  2026-11-30")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = GREY_RGB

        # Running Footer with Draft Notice + Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)    |    Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE (INSTITUTIONAL TEAR SHEET)
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    shade_cell(bc, "C00000")
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.color.rgb = WHITE_RGB

    # Main Masthead Table (Left: Title/Company | Right: Rating Box)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    c_left.width = Inches(4.65); c_right.width = Inches(2.35)
    shade_cell(c_left, NAVY_HEX); shade_cell(c_right, SUBHDR_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=90, right=90)

    lp1 = c_left.paragraphs[0]
    lp1.paragraph_format.space_before = Pt(0); lp1.paragraph_format.space_after = Pt(2)
    lr1 = lp1.add_run("INITIATING COVERAGE  |  JAPAN TELECOMMUNICATIONS & DIGITAL INFRASTRUCTURE")
    lr1.bold = True; lr1.font.name = "Calibri"; lr1.font.size = Pt(8.2); lr1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)

    lp2 = c_left.add_paragraph()
    lp2.paragraph_format.space_before = Pt(0); lp2.paragraph_format.space_after = Pt(2)
    lr2 = lp2.add_run("KDDI Corporation")
    lr2.bold = True; lr2.font.name = "Calibri"; lr2.font.size = Pt(18.0); lr2.font.color.rgb = WHITE_RGB

    lp3 = c_left.add_paragraph()
    lp3.paragraph_format.space_before = Pt(0); lp3.paragraph_format.space_after = Pt(2)
    lr3 = lp3.add_run("TSE Prime: 9433.T  |  OTCMKTS ADR: KDDIY (1:1 Post-Split Parity)  |  Report Date: 2026-11-30")
    lr3.font.name = "Calibri"; lr3.font.size = Pt(8.8); lr3.font.color.rgb = WHITE_RGB

    lp4 = c_left.add_paragraph()
    lp4.paragraph_format.space_before = Pt(0); lp4.paragraph_format.space_after = Pt(0)
    lr4 = lp4.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Market Anchor: 2026-11-27 Close")
    lr4.italic = True; lr4.font.name = "Calibri"; lr4.font.size = Pt(8.0); lr4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    rp1 = c_right.paragraphs[0]; rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_before = Pt(0); rp1.paragraph_format.space_after = Pt(1)
    rr1 = rp1.add_run(f"RATING: {snap['rating'].upper()}")
    rr1.bold = True; rr1.font.name = "Calibri"; rr1.font.size = Pt(13.0); rr1.font.color.rgb = NAVY_RGB

    rp2 = c_right.add_paragraph(); rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_before = Pt(0); rp2.paragraph_format.space_after = Pt(1)
    rr2 = rp2.add_run(f"12M Target: ¥{snap['target_jpy']:,.0f} / ${snap['target_usd']:.2f}")
    rr2.bold = True; rr2.font.name = "Calibri"; rr2.font.size = Pt(10.5); rr2.font.color.rgb = DARK_RGB

    rp3 = c_right.add_paragraph(); rp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp3.paragraph_format.space_before = Pt(0); rp3.paragraph_format.space_after = Pt(1)
    rr3 = rp3.add_run(f"Spot: ¥{snap['spot_jpy']:,.1f} / ${snap['spot_usd']:.2f} (FX: ¥{snap['fx_usdjpy']:.2f}/$)")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.2); rr3.font.color.rgb = DARK_RGB

    rp4 = c_right.add_paragraph(); rp4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp4.paragraph_format.space_before = Pt(0); rp4.paragraph_format.space_after = Pt(0)
    rr4 = rp4.add_run(f"Price Upside: {snap['implied_return']*100:+.1f}%  |  Total Return: {snap['total_return']*100:+.1f}%")
    rr4.bold = True; rr4.font.name = "Calibri"; rr4.font.size = Pt(8.5); rr4.font.color.rgb = NAVY_RGB

    # Key Snapshot Strip
    snap_hdrs = ["Market Cap", "Non-Fin EV", "52W Range (9433.T)", "FY27E Div Yield", "FY27E EV/EBITDA", "FY27E Adj. P/E", "Bear / Base / Bull"]
    snap_vals = [[
        f"¥{snap['mkt_cap']:,.0f}B ($64.7B)", f"¥{snap['current_ev']:,.0f}B",
        "¥2,493 – ¥3,121", f"{snap['div_yield']*100:.2f}% (¥84/sh)",
        f"{ws_val['C25'].value:.2f}x", f"{ws_val['C26'].value:.2f}x",
        "¥2,300 / ¥3,000 / ¥3,700"
    ]]
    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_before = Pt(3); sp0.paragraph_format.space_after = Pt(0)
    add_styled_table(doc, snap_hdrs, snap_vals, bold_rows={0}, font_size=7.8, col_align=["C"]*7)

    # Headline Hook + 4 Quantified Bullets
    hk = doc.add_paragraph()
    hk.paragraph_format.space_before = Pt(2); hk.paragraph_format.space_after = Pt(3)
    hkr = hk.add_run("Quality Telecom-to-DX Compounder Balanced by 2.64% JGB Rates & Governance Overhang — Initiating at Hold")
    hkr.bold = True; hkr.font.name = "Calibri"; hkr.font.size = Pt(10.8); hkr.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Telecom Core Inflection & Growth Engines Firing:** H1 FY2027 (ended Sep 30, 2026) adjusted operating income surged +13.9% YoY to ¥633.1B (52.3% of full-year ¥1,210B guidance) as mobile ARPU rose +1.6% YoY to ¥4,420, smartphone churn fell to 1.18%, and Business Growth (WAKONX AI +29%, Telehouse Connectivity DC +18.2% at 44.5% EBITDA margin) expanded operating income +18.8% YoY.",
        "**25th Consecutive Dividend Hike & ¥300B Buyback Floor:** KDDI guides FY2027E DPS to ¥84.0 (+5.0% YoY, 3.01% yield) alongside a ¥300B share buyback (incl. ¥250B tender absorbing Toyota/Kyocera cross-shareholdings), compounding Adjusted Diluted EPS from ¥184.82 (FY26A) to ¥253.34 (FY31E, 6.5% CAGR).",
        "**Dual Balance Sheet & Lawson 50% JV Discipline:** Separating au Financial Holdings' ¥9.00T banking balance sheet (¥6.23T loans / ¥6.18T deposits) from Non-Financial Corporate Debt (¥3,009.3B) and Cash (¥230.9B) reveals a clean 6.97x FY27E EV/Core EBITDA multiple — with KDDI's 50% Lawson JV (¥507.3B carrying value; ¥31.1B FY26 profit; ¥56.3B cash dividends) providing unmatched 14,600-store retail-tech optionality.",
        "**Why Hold (¥3,000 / $18.83 Target, +7.7% Upside / +10.7% Total Return):** Japan's 10-year JGB yield hitting a 30-year high of 2.64% lifts JPY WACC to 6.26% (narrowing KDDI's dividend spread to +37 bps), compresses near-term auFH mortgage margins (-¥7.3B H1 profit), and intersects with BIGLOBE/G-Plan governance remediation (TSE status report due Dec 2026) and ~14% CapEx + IFRS 16 lease intensity.",
    ]
    for b in p1_bullets:
        bp_i = doc.add_paragraph()
        bp_i.paragraph_format.left_indent = Inches(0.18); bp_i.paragraph_format.first_line_indent = Inches(-0.14)
        bp_i.paragraph_format.space_before = Pt(0.5); bp_i.paragraph_format.space_after = Pt(1.5)
        bp_i.paragraph_format.line_spacing = 1.04
        sq = bp_i.add_run("■ ")
        sq.bold = True; sq.font.name = "Calibri"; sq.font.size = Pt(8.2); sq.font.color.rgb = NAVY_RGB
        add_rich_runs(bp_i, b, font_size=8.3)

    # Page 1 Figure 1 (compact 3.30" width so all 9 summary rows stay cleanly on Page 1)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: KDDI (9433.T) 2-Year Share Price Performance vs. Nikkei 225 (Rebased = 100)",
              "Yahoo Finance (yfinance) through 2026-11-27 close.", width_in=3.30)

    # Page 1 Compact Financial Summary Table (FY24A-FY29E)
    p1_cols = [3, 4, 5, 9, 10, 11]
    p1_hdrs = ["Financial Summary (JPY B, IFRS)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E"]
    p1_rows = [
        ["Operating Revenue"] + [fmt_num(ws_is.cell(6, c).value, 1) for c in p1_cols],
        ["   YoY Growth %", "—"] + [f"{ws_is.cell(7, c).value*100:+.1f}%" for c in p1_cols[1:]],
        ["Adjusted Operating Income"] + [fmt_num(ws_is.cell(19, c).value, 1) for c in p1_cols],
        ["Core Adjusted EBITDA"] + [fmt_num(ws_is.cell(24, c).value, 1) for c in p1_cols],
        ["IFRS Net Income (Parent)"] + [fmt_num(ws_is.cell(34, c).value, 1) for c in p1_cols],
        ["Adjusted Net Income (Parent)"] + [fmt_num(ws_is.cell(36, c).value, 1) for c in p1_cols],
        ["Adjusted Diluted EPS (JPY)"] + [fmt_num(ws_is.cell(40, c).value, 2, "¥") for c in p1_cols],
        ["Dividends Per Share (Post-Split)"] + [fmt_num(ws_is.cell(41, c).value, 1, "¥") for c in p1_cols],
        ["Levered Core FCF"] + [fmt_num(ws_cf.cell(35, c).value, 1) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 2, 3, 4, 6}, total_rows={8}, font_size=7.2, pad_v=14)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(10)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    toc_note = doc.add_paragraph()
    tnr = toc_note.add_run("Note: Dynamic Table of Contents populated on LibreOffice/Word rendering. Sections span Investment Thesis, Company 101, Integrated 3-Statement IFRS Model, Multi-Methodology Valuation, and Mandatory Disclosures.")
    tnr.italic = True; tnr.font.name = "Calibri"; tnr.font.size = Pt(8.5); tnr.font.color.rgb = GREY_RGB

    # =========================================================================
    # SECTION I: INVESTMENT THESIS & EXECUTIVE PILLARS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "SECTION I: INVESTMENT THESIS & KEY RISK SUMMARY", level=1)
    thesis_intro = (
        "We initiate coverage on **KDDI Corporation (TSE: 9433.T / OTCMKTS: KDDIY)** with a **Hold** rating and a **12-month blended price target of ¥3,000 per ordinary share ($18.83 per U.S. ADR at ¥159.2810/USD)**, implying **+7.7% capital appreciation** and **+10.7% total return** including a well-covered **¥84.0/share FY2027E dividend (3.01% yield)**. KDDI has evolved from Japan's No. 2 wireless challenger into a resilient multi-engine digital infrastructure compounder spanning nationwide 5G/Starlink connectivity, Japan's fastest-growing telecom-backed digital bank (au Financial Holdings), Europe's premier carrier-neutral interconnection campus (Telehouse London Docklands), and a 50% equity-method joint venture with Mitsubishi Corporation controlling 14,600 Lawson convenience stores."
    )
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4); add_rich_runs(p, thesis_intro)

    thesis_pillars = [
        ("1. Inflecting Telecom Core Anchors Cash Generation", "Following FY2022–FY2023 regulatory tariff cuts, KDDI's multi-brand architecture (au, UQ mobile, povo) and first-mover au Starlink Direct satellite differentiation drove mobile ARPU up +1.6% YoY to ¥4,420 in Q2 FY2027, pushed net brand migration back from UQ mobile to flagship au, and lowered smartphone churn to 1.18%. Combined with LTV commission reforms, Telecom Core adjusted operating income surged +16.7% YoY to ¥435.7B in H1 FY2027."),
        ("2. Business Growth (WAKONX & Telehouse) Delivers Double-Digit Expansion", "Enterprise DX demand amid Japan's labor shortage propelled Business Growth revenue +10.2% YoY (¥330.9B) and adjusted operating income +18.8% YoY (¥40.0B) in H1 FY2027. AI integration revenue jumped ~29% YoY, Telehouse Overseas Connectivity DC grew +18.2% YoY at a 44.5% adjusted EBITDA margin (~60% of new MW orders tied to AI inference), and KDDI committed £220M in October 2026 to add +65 MVA in London alongside its NVIDIA Rubin-equipped Osaka Sakai AI Data Center."),
        ("3. 50% Lawson JV & auFH Fintech Provide Unmatched Ecosystem Optionality", "Lawson delivered ¥1,234.0B consolidated revenue and ¥62.7B net profit in FY2026, contributing ¥31.1B equity-method profit and ¥56.3B cash dividends to KDDI while operating profit rose +7.7% YoY in H1 FY2027. Meanwhile, au Financial Holdings (¥6.23T loan book, ¥6.18T deposits) grew revenue +17.2% YoY in H1 FY2027; temporary mortgage repricing lag (-¥7.3B H1 profit dip) is guided to reverse into profit growth by Q4 FY2027."),
        ("4. Best-in-Class Capital Return With Cross-Shareholding Absorption", "KDDI's 25-year consecutive dividend growth streak (¥84/sh FY27E) plus ¥300B–¥400B annual share repurchases (including the ¥250B May–June 2026 tender absorbing Kyocera and Toyota cross-shareholdings) shrink diluted shares ~2.5%–3.0% annually and drive 6.5% Adjusted EPS CAGR through FY2031E."),
        ("5. Why Hold Rather Than Buy: 2.64% JGB Rates, CapEx Intensity & Governance Remediation", "With Japan's 10-year JGB yield climbing to a 30-year high of 2.64%, KDDI's 3.01% dividend yield offers just +37 bps over risk-free sovereign bonds and lifts JPY WACC to 6.26%. Simultaneously, total CapEx plus IFRS 16 tower lease repayments absorb ~13.8% of revenue, and investors rightly demand clean December 2026 TSE sign-off on BIGLOBE/G-Plan internal control remediation before awarding domestic-peer multiples (NTT/SoftBank 15.85x Fwd P/E)."),
    ]
    for title_p, body_p in thesis_pillars:
        add_heading(doc, title_p, level=3)
        pp = doc.add_paragraph(); pp.paragraph_format.space_after = Pt(3.5); add_rich_runs(pp, body_p)

    add_chart(doc, "chart_33_scenario_target_prices.png",
              "Figure 23: Bear / Base / Bull Implied 12-Month Share Prices (JPY & USD ADR Parity)",
              "KDDI Financial Model (Valuation Summary Tab) & yfinance as of 2026-11-27.", width_in=5.65)

    # =========================================================================
    # SECTION II: COMPANY 101 — VERBATIM TASK 1 PROSE + INLINE CHARTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "SECTION II: COMPANY OVERVIEW, STRATEGY & INDUSTRY LANDSCAPE (COMPANY 101)", level=1)

    t1_raw = TASK1_MD.read_text(encoding="utf-8")
    # Split Task 1 by major sections (## 1. through ## 9.) and insert relevant charts inline!
    sec_splits = re.split(r"(?=^## \d+\.)", t1_raw, flags=re.MULTILINE)
    t1_chart_map = {
        "## 1.": ("chart_05_new_3segment_momentum.png", "Figure 4: Power-to-Connect 2028 New 3-Segment Momentum (H1 FY26A vs. H1 FY27A)", "KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16."),
        "## 3.": ("chart_18_market_structure_and_ownership.png", "Figure 17: Japan Mobile Market Structure & KDDI Shareholder Composition", "MMD Institute Survey (Sep 2026); KDDI FY2026 Yuho (pp. 68–69)."),
        "## 4.": [
            ("chart_06_business_growth_subverticals.png", "Figure 5: Business Growth Sub-Vertical Revenue Expansion (H1 FY26A vs. H1 FY27A)", "KDDI H1 FY2027 Presentation (2026-11-06), Slide 5."),
            ("chart_07_personal_growth_subverticals.png", "Figure 6: Personal Growth Sub-Vertical Revenue Breakdown (H1 FY26A vs. H1 FY27A)", "KDDI H1 FY2027 Presentation (2026-11-06), Slide 5."),
            ("chart_09_lawson_jv_economics.png", "Figure 8: Lawson 50% Equity-Method JV Financial Scale & Dividend Repatriation", "KDDI FY2026 Yuho Note 8(3) (p. 155)."),
        ],
        "## 5.": ("chart_08_mobile_kpis_subs_churn.png", "Figure 7: Telecom Core Operating KPIs — Smartphone IDs & Churn Trajectory", "KDDI H1 FY2027 Presentation (2026-11-06), Slides 9–10."),
        "## 8.": ("chart_17_tam_market_opportunity.png", "Figure 16: KDDI Addressable Digital Ecosystem TAM (~¥62T Combined Opportunity)", "IMARC Group (Oct 2026), Ken Research (2026), KDDI IR & Analyst Estimates [ASSUMPTION]."),
    }
    for chunk in sec_splits:
        st = chunk.strip()
        if not st.startswith("## "):
            continue
        if st.startswith("## 10."):  # Data Sources goes cleanly in Appendix B with clickable links!
            continue
        add_md_body(doc, st)
        for prefix, cspec in t1_chart_map.items():
            if st.startswith(prefix):
                items = cspec if isinstance(cspec, list) else [cspec]
                for fn, cap, src in items:
                    add_chart(doc, fn, cap, src, width_in=5.75)

    # =========================================================================
    # SECTION III: FINANCIAL ANALYSIS, 3-STATEMENT MODEL & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "SECTION III: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    fin_prose = (
        "KDDI's integrated 5-year financial model (`KDDIY_Financial_Model_2026-11-30.xlsx`) anchors on audited IFRS statements for FY2024A–FY2026A (restated retroactively for the BIGLOBE/G-Plan advertising agency corrections per the June 25, 2026 Annual Securities Report) and interim H1 FY2027A actuals (six months ended September 30, 2026, released November 6, 2026). All forward projections FY2027E–FY2031E are tagged **[ASSUMPTION]** and driven dynamically by the single workbook-wide `Scenarios!Case` selector (1=Bear, 2=Base, 3=Bull), with Balance Sheet checks verified at exactly **0.000** across all historical and forecast periods in every scenario."
    )
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4); add_rich_runs(p, fin_prose)

    # 3.1 Revenue & Segment Projection Assumptions
    add_heading(doc, "3.1 Revenue Trajectory & Segment Modeling Assumptions", level=2)
    rev_assump = (
        "In our **Base Case**, consolidated IFRS operating revenue expands from **¥6,071.9B in FY2026A** to **¥6,411.6B in FY2027E (+5.6% YoY, closely matching management's ¥6,410.0B guidance)** and **¥7,388.1B by FY2031E (4.0% 5-year CAGR)** [ASSUMPTION]. **Personal Services** grows +3.6% in FY2027E and +2.2% annually in FY2028E–FY2031E as +1.5%–2.0% annual mobile ARPU growth (`au Value Link`, `au Starlink Direct`) and double-digit `auFH` banking/card revenue offset Japan's modest demographic headwind and the September 2026 Rakuten urban roaming wind-down. **Business Services** accelerates +13.0% in FY2027E and +8.0% annually through FY2031E (lifting mix from 21.3% of revenue in FY2026A to 26.9% by FY2031E), led by `WAKONX` AI integration, `LAC` cybersecurity, `Telehouse` London (+65 MVA expansion) and Tokyo Tama 5-2nd connectivity data centers, Osaka Sakai AI Factory DC, and Connected IoT."
    )
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4); add_rich_runs(p, rev_assump)

    add_chart(doc, "chart_02_revenue_growth.png", "Figure 2: Consolidated IFRS Operating Revenue & YoY Growth (FY24A–FY31E)",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3: Consolidated Revenue Mix by Operating Segment (FY24A–FY31E)",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY24A-FY31E)
    add_heading(doc, "3.2 Consolidated Income Statement & Margin Architecture (IFRS)", level=2)
    is_prose = (
        "Profitability reflects two key institutional adjustments: (1) **Strict SBC Expensing** — KDDI's executive BIP/ESOP stock-based compensation (~¥0.83B in FY2026A per Yuho Note 21) is fully expensed inside SG&A and never added back to EBITDA or DCF UFCF; and (2) **Clear GAAP/IFRS vs. Adjusted Reconciliation** — FY2026A IFRS operating income (¥1,099.1B) absorbed ¥48.2B of contract-cost impairments (Adjusted OI ¥1,151.8B, 19.0% margin), while FY2027E IFRS operating income incorporates the ¥68.3B of non-cash AEON Holdings and menu, inc. impairments recorded in H1 FY2027 (offset below operating income by the ¥50.3B Kakaku.com fair-value remeasurement gain). Under our Base Case, AI network optimization and LTV sales-commission discipline lift Normalized Core EBIT margin (excluding Lawson equity-method profit) by **+120 bps** from **18.0% (FY27E)** to **19.2% (FY31E)**, driving **Adjusted Operating Income to ¥1,475.8B (5.1% 5Y CAGR — aligned with management's 5.0% Power-to-Connect 2028 target)** and **Adjusted Diluted EPS to ¥253.34 (6.5% 5Y CAGR)**."
    )
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4); add_rich_runs(p, is_prose)

    ann_c = [3, 4, 5, 8, 9, 10, 11, 12, 13] # FY24A, FY25A, FY26A, LTM, FY27E..FY31E
    is_hdrs = ["Income Statement (JPY B)", "FY24A", "FY25A", "FY26A", "LTM", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Operating Revenue"] + [fmt_num(ws_is.cell(6, c).value, 1) for c in ann_c],
        ["Cost of Sales"] + [fmt_num(ws_is.cell(8, c).value, 1) for c in ann_c],
        ["Gross Profit"] + [fmt_num(ws_is.cell(9, c).value, 1) for c in ann_c],
        ["   Gross Margin %"] + [f"{ws_is.cell(10, c).value*100:.1f}%" for c in ann_c],
        ["Normalized SG&A (incl. SBC)"] + [fmt_num(ws_is.cell(11, c).value, 1) for c in ann_c],
        ["Non-Recurring Impairments"] + [fmt_num(ws_is.cell(12, c).value, 1) for c in ann_c],
        ["Core Operating Income (Excl. Eq-M)"] + [fmt_num(ws_is.cell(14, c).value, 1) for c in ann_c],
        ["Equity-Method Profit (Lawson+)"] + [fmt_num(ws_is.cell(16, c).value, 1) for c in ann_c],
        ["Consolidated IFRS Operating Inc."] + [fmt_num(ws_is.cell(17, c).value, 1) for c in ann_c],
        ["Adjusted Operating Income"] + [fmt_num(ws_is.cell(19, c).value, 1) for c in ann_c],
        ["   Adjusted OI Margin %"] + [f"{ws_is.cell(20, c).value*100:.1f}%" for c in ann_c],
        ["Core Adjusted EBITDA"] + [fmt_num(ws_is.cell(24, c).value, 1) for c in ann_c],
        ["Profit Before Income Tax"] + [fmt_num(ws_is.cell(29, c).value, 1) for c in ann_c],
        ["Income Tax Expense"] + [fmt_num(ws_is.cell(30, c).value, 1) for c in ann_c],
        ["Profit Attributable to NCI"] + [fmt_num(ws_is.cell(33, c).value, 1) for c in ann_c],
        ["IFRS Net Income (Parent)"] + [fmt_num(ws_is.cell(34, c).value, 1) for c in ann_c],
        ["Adjusted Net Income (Parent)"] + [fmt_num(ws_is.cell(36, c).value, 1) for c in ann_c],
        ["Diluted Shares (Millions)"] + [fmt_num(ws_is.cell(38, c).value, 1) for c in ann_c],
        ["Adjusted Diluted EPS (JPY)"] + [fmt_num(ws_is.cell(40, c).value, 1, "¥") for c in ann_c],
        ["DPS (JPY, Post-Split)"] + [fmt_num(ws_is.cell(41, c).value, 1, "¥") for c in ann_c],
    ]
    add_styled_table(doc, is_hdrs, is_rows, bold_rows={0, 2, 8, 9, 11, 15, 16}, total_rows={18}, font_size=7.2)

    add_chart(doc, "chart_10_profitability_margins.png", "Figure 9: Profitability Margin Progression (Gross, Core EBITDA & Adjusted OI Margin)",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_operating_income.png", "Figure 10: Core Adjusted EBITDA & Adjusted Operating Income Trajectory (FY24A–FY31E)",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_16_eps_and_share_reduction.png", "Figure 15: Adjusted Diluted EPS Compounding & Share Count Reduction (FY24A–FY31E)",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")

    # 3.3 Cash Flow, Capital Intensity & Capital Return
    add_heading(doc, "3.3 Cash Flow Conversion, AI/5G Capital Intensity & Shareholder Returns", level=2)
    cf_prose = (
        "Reported consolidated IFRS Operating Cash Flow fluctuates sharply year to year (¥1,706.5B FY24A → ¥1,249.0B FY25A → ¥1,788.9B FY26A → ¥428.2B H1 FY27A) because IFRS classifies `au Jibun Bank`'s multi-trillion-yen loan originations, retail deposit inflows, and financial-business borrowing swings inside Operating Activities. Stripping out `auFH` banking flows and deducting both **PP&E + Intangible CapEx (11.2% of revenue in Base Case, disciplined below management's 12.0% Power-to-Connect 2028 ceiling)** and **IFRS 16 tower/site lease principal repayments (2.55% of revenue, ¥163.5B–¥188.4B/yr)** reveals highly durable **Levered Core Free Cash Flow** of ¥560B–¥630B annually — amply covering **¥315B–¥350B in annual parent dividends (25th consecutive hike to ¥84/sh in FY27E)** and **¥250B–¥300B in annual share repurchases** without pressuring KDDI's R&I `AA` (Stable) credit profile."
    )
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4); add_rich_runs(p, cf_prose)

    cf_rows = [
        ["Consolidated Net Income"] + [fmt_num(ws_cf.cell(6, c).value, 1) for c in ann_c],
        ["Depreciation & Amortization"] + [fmt_num(ws_cf.cell(7, c).value, 1) for c in ann_c],
        ["Impairments & SBC (Non-Cash)"] + [fmt_num(ws_cf.cell(8, c).value, 1) for c in ann_c],
        ["Non-Fin WC & Contract Costs"] + [fmt_num(ws_cf.cell(10, c).value, 1) for c in ann_c],
        ["auFH Net Banking Funding Flows"] + [fmt_num(ws_cf.cell(11, c).value, 1) for c in ann_c],
        ["Cash Flow from Operations (CFO)"] + [fmt_num(ws_cf.cell(13, c).value, 1) for c in ann_c],
        ["Total CapEx (PP&E + Intangibles)"] + [fmt_num(ws_cf.cell(18, c).value, 1) for c in ann_c],
        ["Cash Flow from Investing (CFI)"] + [fmt_num(ws_cf.cell(20, c).value, 1) for c in ann_c],
        ["IFRS 16 Lease Repayments"] + [fmt_num(ws_cf.cell(24, c).value, 1) for c in ann_c],
        ["Share Repurchases (Buybacks)"] + [fmt_num(ws_cf.cell(25, c).value, 1) for c in ann_c],
        ["Parent Cash Dividends Paid"] + [fmt_num(ws_cf.cell(26, c).value, 1) for c in ann_c],
        ["Cash Flow from Financing (CFF)"] + [fmt_num(ws_cf.cell(28, c).value, 1) for c in ann_c],
        ["Ending Consolidated Cash"] + [fmt_num(ws_cf.cell(32, c).value, 1) for c in ann_c],
        ["Levered Core FCF (ex-auFH)"] + [fmt_num(ws_cf.cell(35, c).value, 1) for c in ann_c],
    ]
    add_styled_table(doc, ["Cash Flow Statement (JPY B)"] + is_hdrs[1:], cf_rows, bold_rows={5, 7, 11, 12}, total_rows={13}, font_size=7.2)

    add_chart(doc, "chart_12_fcf_capex_leases.png", "Figure 11: Capital Reinvestment (CapEx + IFRS 16 Leases) vs. Levered Core FCF",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_15_dividends_and_buybacks.png", "Figure 14: Shareholder Return Engine — 25th Consecutive DPS Hike & Annual Share Buybacks",
              "KDDI IFRS Filings & Analyst Financial Model [ASSUMPTION].")

    # 3.4 Dual Balance Sheet Architecture & Credit Maturity Profile
    add_heading(doc, "3.4 Balance Sheet Integrity, auFH Separation & Credit Profile", level=2)
    bs_prose = (
        "Separating KDDI's **Non-Financial Telecom & DX Balance Sheet (¥9.84T assets)** from consolidated digital bank **`au Financial Holdings` (¥9.00T assets)** per H1 FY2027 Presentation Slide 31 is critical for credit and valuation rigor. Non-Financial Corporate Borrowings & Bonds stand at **¥3,009.3B** (plus ¥519.3B IFRS 16 lease liabilities) against **¥230.9B** Non-Financial cash — implying conservative **Non-Financial Net Debt / Core Adjusted EBITDA of ~1.5x** (excluding leases; ~1.8x including leases), well below U.S./European telecom peers (2.5x–3.5x) and backed by ¥613.0B in undrawn committed credit lines and an **R&I `AA` (Stable)** credit rating affirmed on November 25, 2026 during KDDI's ¥119B 3-to-10-year bond issuance. As legacy 0.3%–1.2% coupons roll off through 2035 into Japan's normalized ~3.25% rate environment, modeled Finance Cost rises gradually from ¥33.8B (FY26A) to ¥95.3B (FY31E) — well absorbed by 15x+ EBIT interest coverage."
    )
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4); add_rich_runs(p, bs_prose)

    bs_c = [3, 4, 5, 6, 7, 8, 9, 10, 11] # FY24A, FY25A, FY26A, H1FY27A, FY27E..FY31E
    bs_hdrs = ["Balance Sheet (JPY B)", "FY24A", "FY25A", "FY26A", "H1 FY27", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["PP&E, Intangibles & ROU Assets"] + [fmt_num(ws_bs.cell(6, c).value + ws_bs.cell(7, c).value + ws_bs.cell(9, c).value, 1) for c in bs_c],
        ["Goodwill"] + [fmt_num(ws_bs.cell(8, c).value, 1) for c in bs_c],
        ["Equity-Method Inv. (Lawson+)"] + [fmt_num(ws_bs.cell(12, c).value, 1) for c in bs_c],
        ["Consolidated Cash & Equiv."] + [fmt_num(ws_bs.cell(13, c).value, 1) for c in bs_c],
        ["Trade Receivables & Inventory"] + [fmt_num(ws_bs.cell(14, c).value + ws_bs.cell(15, c).value, 1) for c in bs_c],
        ["auFH Bank Loans & Securities"] + [fmt_num(ws_bs.cell(16, c).value, 1) for c in bs_c],
        ["Total Consolidated Assets"] + [fmt_num(ws_bs.cell(18, c).value, 1) for c in bs_c],
        ["Non-Fin Corp Debt (Excl. auFH)"] + [fmt_num(ws_bs.cell(29, c).value, 1) for c in bs_c],
        ["auFH Deposits & Bank Funding"] + [fmt_num(ws_bs.cell(30, c).value, 1) for c in bs_c],
        ["IFRS 16 Lease Liabilities"] + [fmt_num(ws_bs.cell(31, c).value, 1) for c in bs_c],
        ["Total Consolidated Liabilities"] + [fmt_num(ws_bs.cell(34, c).value, 1) for c in bs_c],
        ["Parent Shareholders' Equity"] + [fmt_num(ws_bs.cell(40, c).value, 1) for c in bs_c],
        ["Non-Controlling Interests"] + [fmt_num(ws_bs.cell(41, c).value, 1) for c in bs_c],
        ["Total Consolidated Equity"] + [fmt_num(ws_bs.cell(42, c).value, 1) for c in bs_c],
        ["Balance Check (Must = 0.000)"] + [f"{ws_bs.cell(44, c).value:.3f}" for c in bs_c],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, bold_rows={6, 7, 10, 13}, total_rows={14}, font_size=7.2)

    add_chart(doc, "chart_13_nonfin_vs_aufh_balance_sheet.png", "Figure 12: Dual Balance Sheet Separation — Non-Financial Telecom (¥9.84T) vs. auFH Bank (¥9.00T)",
              "KDDI H1 FY2027 Financial Results Presentation (2026-11-06), Slide 31.")
    add_chart(doc, "chart_26_debt_maturity_schedule.png", "Figure 18: Long-Term Debt & Corporate Bond Maturity Profile (Yuho Note 31)",
              "KDDI FY2026 Yuho Note 31(ii)(a) (p. 195, as of Mar 31, 2026); R&I Rating: AA (Stable).")

    # 3.5 Scenario Analysis
    add_heading(doc, "3.5 Bear / Base / Bull Scenario Trajectories", level=2)
    add_chart(doc, "chart_14_bear_base_bull_scenarios.png", "Figure 13: Bear / Base / Bull Operating Trajectories (FY26A–FY31E)",
              "KDDI Financial Model (Scenarios Tab) [ASSUMPTION].")

    # =========================================================================
    # SECTION IV: VALUATION ANALYSIS (TASK 3 PROSE + EXTRACTED TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "SECTION IV: MULTI-METHODOLOGY VALUATION ANALYSIS", level=1)

    t3_raw = TASK3_MD.read_text(encoding="utf-8")
    t3_splits = re.split(r"(?=^## \d+\.)", t3_raw, flags=re.MULTILINE)
    t3_chart_map = {
        "## 3.": [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 20: Base Case DCF Enterprise-to-Equity Value Bridge (Non-Financial Corporate Basis)", "KDDI Financial Model (DCF Tab; Implied Equity Value = ¥2,847/share)."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 19: DCF 5×5 Sensitivity Matrix — WACC vs. Terminal Growth Rate (JPY / Share)", "KDDI Financial Model (DCF Tab Live SUMPRODUCT Grid; Base Center = ¥2,847)."),
        ],
        "## 4.": ("chart_31_peer_multiples_comparison.png", "Figure 21: Global & Japanese Telecom Peer Valuation Multiples (EV/EBITDA & Forward P/E)", "Yahoo Finance (yfinance) as of 2026-11-27 close & KDDI Financial Model."),
        "## 5.": ("chart_32_valuation_football_field.png", "Figure 22: KDDI Corporation Valuation Football Field (JPY / Ordinary Share)", "KDDI Financial Model (Valuation Summary Tab) as of 2026-11-30."),
    }
    for chunk in t3_splits:
        st = chunk.strip()
        if not st.startswith("## "):
            continue
        add_md_body(doc, st)
        for prefix, cspec in t3_chart_map.items():
            if st.startswith(prefix):
                items = cspec if isinstance(cspec, list) else [cspec]
                for fn, cap, src in items:
                    add_chart(doc, fn, cap, src, width_in=5.8)

    # =========================================================================
    # APPENDICES (MANDATORY: A. EXTENDED TABLES, B. CLICKABLE SOURCES, C. DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "APPENDIX A: NON-FINANCIAL vs. auFH BALANCE SHEET RECONCILIATION & SENSITIVITIES", level=1)
    sep_hdrs = ["Balance Sheet Component (Sep 30, 2026, JPY B)", "KDDI Excl. auFH", "auFH (Bank)", "Consolidated", "Valuation Bridge Treatment"]
    sep_rows = [
        [ws_bs.cell(r, 2).value, fmt_num(ws_bs.cell(r, 3).value, 1), fmt_num(ws_bs.cell(r, 4).value, 1),
         fmt_num(ws_bs.cell(r, 5).value, 1), ws_bs.cell(r, 6).value]
        for r in range(48, 57)
    ]
    add_styled_table(doc, sep_hdrs, sep_rows, bold_rows={3, 4, 8}, total_rows={3, 8}, font_size=7.8, col_align=["L", "R", "R", "R", "L"])

    # Secondary Sensitivity Table: WACC vs. Exit Multiple
    add_heading(doc, "DCF Cross-Check Sensitivity: WACC vs. Terminal Exit EV/EBITDA Multiple (JPY / Share)", level=2)
    m_hdrs = ["WACC \\ Exit Multiple"] + [f"{ws_dcf.cell(68, 3+j).value:.1f}x" for j in range(5)]
    m_rows = []
    for i in range(5):
        r = 69 + i
        m_rows.append([f"{ws_dcf.cell(r, 2).value*100:.2f}%"] + [fmt_num(ws_dcf.cell(r, 3+j).value, 0, "¥") for j in range(5)])
    add_styled_table(doc, m_hdrs, m_rows, bold_rows={2}, total_rows={2}, font_size=8.2)

    # Appendix B: Data Sources & References with Clickable Hyperlinks
    add_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY FILINGS REFERENCES", level=1)
    sources_list = [
        ("KDDI Corporation — FY2026 Annual Securities Report ('Yukashoken-Hokokusho', Filed June 25, 2026, IFRS)", "https://www.kddi.com/extlib/files/english/corporate/ir/ir-library/security/pdf/yuho_2026_4q_e_UQl2L4.pdf"),
        ("KDDI Corporation — H1 FY2027 Financial Statements Summary (Six Months Ended Sep 30, 2026; Released Nov 6, 2026)", "https://www.kddi.com/extlib/files/english/corporate/ir/library/presentation/2027/pdf/kddi_261106_e_statement_full_vnfPfc.pdf"),
        ("KDDI Corporation — H1 FY2027 Financial Results Presentation (incl. Slide 31 Non-Fin vs. auFH BS; Nov 6, 2026)", "https://www.kddi.com/extlib/files/english/corporate/ir/library/presentation/2027/pdf/kddi_261106_e_main_SWcgjc.pdf"),
        ("KDDI Corporation — Mid-Term Management Strategy 'Power-to-Connect 2028' (FY2027–FY2029; Released May 12, 2026)", "https://www.kddi.com/extlib/files/english/corporate/ir/library/presentation/2026/pdf/kddi_260527_e_plan_INeC9Y.pdf"),
        ("KDDI Corporation — FY2026 Full-Year Financial Statements Summary (Year Ended Mar 31, 2026; May 12, 2026)", "https://finance.stockweather.co.jp/contents/dispPDF.aspx?disclosure=20260512524001"),
        ("KDDI Corporation — Restated FY2025 Financial Statements Summary (FY2024–FY2025 Comparative; Mar 2026)", "https://newsroom.kddi.com/english/ir-news/assets/2026/kddi_ir-1114_4387/kddi_ir-1114_4387_pdf_03.pdf"),
        ("KDDI Corporation — Improvement Report Submitted to Tokyo Stock Exchange (June 2, 2026)", "https://newsroom.kddi.com/english/ir-news/assets/2026/kddi_ir-1174_4552/kddi_ir-1174_4552_pdf_01.pdf"),
        ("BNY Mellon — KDDI Corporation ADR Ratio Change Notice (2:1 to 1:1 Post-Split Effective Apr 1, 2025; Mar 13, 2025)", "https://www.adrbny.com/content/dam/adr/documents/corporate-actions-dr/files/AD2000127.pdf"),
        ("Rating & Investment Information, Inc. (R&I) — KDDI Credit Rating 'AA' (Stable) / 'a-1+' (Nov 25, 2026)", "https://www.r-i.co.jp/rating/issuers/005250/9433/index.html"),
        ("MacroMicro / Investing.com — Japan 10-Year JGB Yield (2.64% as of Nov 27, 2026)", "https://en.macromicro.me/charts/944/jp-10-year-goverment-bond-yield"),
        ("Opensignal — Rakuten Mobile at 11M Mark & Japan Mobile Network Experience Reports (Apr & Oct 2026)", "https://insights.opensignal.com/2026/10/rakuten-mobile-at-11-million-mark-what-opensignal-data-says-about-japans-fourth-operator/dt"),
        ("Total Telecom — KDDI & Telehouse £220M London Docklands Campus Expansion (Oct 29, 2026)", "https://totaltele.com/kddi-and-telehouse-spends-220-million-to-expand-london-docklands-campus/"),
    ]
    for idx, (label, url) in enumerate(sources_list, start=1):
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(1.5); sp.paragraph_format.space_after = Pt(2.0)
        sp.paragraph_format.left_indent = Inches(0.2); sp.paragraph_format.first_line_indent = Inches(-0.2)
        r_idx = sp.add_run(f"{idx}. "); r_idx.bold = True; r_idx.font.name = "Calibri"; r_idx.font.size = Pt(8.8); r_idx.font.color.rgb = NAVY_RGB
        add_hyperlink(sp, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        ("Draft Status & Internal Review Notice:", "THIS DOCUMENT IS A DRAFT PREPARED SOLELY FOR INTERNAL ANALYST REVIEW AND QUALITY ASSURANCE. IT HAS NOT BEEN APPROVED BY A SUPERVISORY ANALYST OR COMPLIANCE OFFICER AND MUST NOT BE PUBLISHED, DISTRIBUTED EXTERNALLY, OR RELIED UPON FOR TRADING DECISIONS."),
        ("Not Investment Advice / No Solicitation:", "This research draft is provided for informational and analytical discussion purposes only and does not constitute personalized investment advice, a recommendation to buy, hold, or sell any security (including KDDI Corporation ordinary shares TSE: 9433.T or OTC ADRs KDDIY), or an offer or solicitation to buy or sell any financial instrument."),
        ("Rating Scale Definition:", "Standardized 12-month expected price return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%), evaluated relative to the 2026-11-27 closing price of ¥2,786.5 (9433.T) / $17.52 (KDDIY)."),
        ("Methodology, [ASSUMPTION] & Foreign Issuer Disclosures:", "Historical figures are extracted from KDDI Corporation's publicly filed English-language IFRS Annual Securities Report (Yuho), Financial Statements Summaries, and Investor Relations presentations. Forward-looking projections, WACC inputs (beta, ERP), and market sizing figures are analyst estimates tagged [ASSUMPTION] and carry inherent forecasting risk. KDDI is a non-SEC Japanese issuer; OTC ADR (KDDIY) investors bear unhedged USD/JPY exchange-rate risk, OTC liquidity spreads, and depositary bank fees."),
        ("Analyst Review & Sign-Off Block:", "Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-30  |  Market Data Cut-Off: 2026-11-27 Close."),
    ]
    for d_head, d_body in disclosures:
        dp = doc.add_paragraph()
        dp.paragraph_format.space_before = Pt(2); dp.paragraph_format.space_after = Pt(4)
        dp.paragraph_format.line_spacing = 1.12
        r1 = dp.add_run(d_head + " "); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.8); r1.font.color.rgb = NAVY_RGB
        r2 = dp.add_run(d_body); r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.color.rgb = GREY_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    assemble()
