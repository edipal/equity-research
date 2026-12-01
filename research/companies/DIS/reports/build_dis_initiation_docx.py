#!/usr/bin/env python3
"""
Assemble institutional Initiating Coverage DOCX report for The Walt Disney Company (NYSE: DIS).
Output: research/companies/DIS/reports/DIS_Initiation_Report_2026-11-30.docx
Integrates:
  - Audited Excel tables (DIS_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 1 Company Research prose (DIS_Research_Document_2026-11-30.md)
  - Task 3 Valuation Analysis prose (DIS_Valuation_Analysis_2026-11-30.md)
  - All 20 300 DPI PNG charts (research/companies/DIS/reports/charts/)
  - Mandatory Appendices (Extended Schedules, Clickable Data Sources, Disclosures & Disclaimers)
"""

from __future__ import annotations

import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DIS_DIR = REPO_ROOT / "research/companies/DIS"
MODEL_PATH = DIS_DIR / "models/DIS_Financial_Model_2026-11-30.xlsx"
RES_MD = DIS_DIR / "reports/DIS_Research_Document_2026-11-30.md"
VAL_MD = DIS_DIR / "reports/DIS_Valuation_Analysis_2026-11-30.md"
THESIS_MD = DIS_DIR / "thesis.md"
CHART_DIR = DIS_DIR / "reports/charts"
OUT_DOCX = DIS_DIR / "reports/DIS_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
GOLD_RGB = RGBColor(0xC5, 0x5A, 0x11)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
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


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), "Calibri")
    rfonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.extend([rfonts, sz, color, u])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse lightweight **bold**, *italic*, and `code` tokens cleanly so ZERO raw markdown leaks into DOCX."""
    # First strip markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** segments
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold text
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(sp)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = base_color


def add_h1(doc, text: str) -> None:
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    # Bottom navy rule
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_h2(doc, text: str) -> None:
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB


def add_h3(doc, text: str) -> None:
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)


def add_body(doc, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet(doc, text: str, glyph: str = "•", space_after: float = 3.0, font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    gr = p.add_run(f"{glyph} ")
    gr.bold = True
    gr.font.name = "Calibri"
    gr.font.size = Pt(font_size)
    gr.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 6.0) -> None:
    img_path = CHART_DIR / fname
    if not img_path.exists():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    bold_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()
    bold_rows = bold_rows or set()

    # Header row (repeat across pages)
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(h))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = WHITE_RGB

    for i, row in enumerate(rows):
        trPr = tbl.rows[i + 1]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_b = is_hl or (i in bold_rows)
        bg = MBLUE_HEX if is_hl else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row):
            cell = tbl.rows[i + 1].cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("`", "")
            run = p.add_run(txt)
            run.bold = is_b
            run.font.name = "Calibri"
            run.font.size = Pt(font_size)
            run.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_RGB


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"({abs(v):,.0f})" if v < -0.5 else f"{v:,.0f}"


def fmt_eps(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v)*100:.1f}%"


def fmt_mult(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v):.1f}x"


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    sections: dict[str, list[str]] = {}
    cur = "INTRO"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str]) -> None:
    """Convert markdown lines (headings, bullets, paragraphs, tables) to native Word elements cleanly."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Skip markdown tables inside prose (we render crisp Excel-linked tables instead, unless it's a qualitative table!)
        if ln.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                hl_idx = set()
                for idx_r, rln in enumerate(tbl_lines[2:]):
                    cells = [c.strip().replace("**", "").replace("`", "") for c in rln.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(k in cells[0] for k in ("Disney", "Total", "Blended", "Probability-Weighted", "Peer Median")):
                            hl_idx.add(len(body_rows))
                        body_rows.append(cells)
                if body_rows:
                    add_styled_table(doc, hdrs, body_rows, highlight_rows=hl_idx, font_size=7.6)
            continue
        if ln.startswith("### "):
            add_h3(doc, ln[4:].strip())
        elif ln.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.2)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, ln[2:].strip(), font_size=8.8, base_color=NAVY_RGB)
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip(), glyph="•")
        elif re.match(r"^\d+\.\s+", ln):
            m = re.match(r"^(\d+\.)\s+(.*)$", ln)
            add_bullet(doc, m.group(2), glyph=m.group(1))
        else:
            add_body(doc, ln)
        i += 1


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    curr_px = float(ws_val["B7"].value)
    tgt_px = float(ws_val["B18"].value)
    tgt_raw = float(ws_val["B17"].value)
    upside = float(ws_val["B19"].value)
    rating = str(ws_val["B20"].value)
    mcap_b = float(ws_val["B11"].value) / 1000.0
    ev_b = float(ws_val["B16"].value) / 1000.0
    wacc_v = float(ws_wacc["B32"].value)
    tg_v = float(ws_dcf["B8"].value)
    dcf_perp_px = float(ws_dcf["B46"].value)
    dcf_exit_px = float(ws_dcf["C46"].value)
    comps_med_px = float(ws_cp["C51"].value)
    sotp_base_px = float(ws_val["E43"].value)

    res_secs = parse_md_sections(RES_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    doc = Document()
    # Page setup: US Letter, dense institutional margins (0.65" T/B, 0.70" L/R -> 7.1" usable width)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.left_margin = Inches(0.68)
    sec.right_margin = Inches(0.68)
    sec.different_first_page_header_footer = True

    # Normal style default
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header & Footer (Pages 2+)
    hdr_p = sec.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | The Walt Disney Company (NYSE: DIS) | Nov 30, 2026")
    hr.font.name = "Calibri"
    hr.font.size = Pt(7.5)
    hr.font.color.rgb = GREY_RGB

    ftr_p = sec.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fr1 = ftr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(7.5)
    fr1.font.color.rgb = GREY_RGB
    add_field(ftr_p.add_run(), "PAGE")
    fr2 = ftr_p.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(7.5)
    fr2.font.color.rgb = GREY_RGB
    add_field(ftr_p.add_run(), "NUMPAGES")

    # Page 1 Footer
    fp_ftr = sec.first_page_footer.paragraphs[0]
    fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ffr = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | Page 1")
    ffr.font.name = "Calibri"
    ffr.font.size = Pt(7.5)
    ffr.font.color.rgb = GREY_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft + Title Banner Table
    ban_tbl = doc.add_table(rows=2, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(ban_tbl)
    c0 = ban_tbl.rows[0].cells[0]
    shade_cell(c0, "C55A11")
    set_cell_margins(c0, top=28, bottom=28, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.font.color.rgb = WHITE_RGB

    c1 = ban_tbl.rows[1].cells[0]
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   ")
    r1a.bold = True
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(12)
    r1a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r1b = p1.add_run("The Walt Disney Company (NYSE: DIS)   |   November 30, 2026")
    r1b.bold = True
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(12)
    r1b.font.color.rgb = WHITE_RGB
    for r in ban_tbl.rows:
        r.cells[0].width = Inches(7.14)

    # Top Split Grid: Left = Rating & Snapshot Box (3.05") | Right = Figure 1 Stock Chart (4.09")
    sp_p = doc.add_paragraph()
    sp_p.paragraph_format.space_before = Pt(3)
    sp_p.paragraph_format.space_after = Pt(0)

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(3.05)
    right_c.width = Inches(4.09)
    shade_cell(left_c, LGREY_HEX)
    set_cell_margins(left_c, top=55, bottom=55, left=80, right=75)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

    kv_lines = [
        ("Rating:", f"{rating} (12M Target: ${tgt_px:.2f})", True),
        ("Price (2026-11-27):", f"${curr_px:.2f}", False),
        ("Implied Return / TSR:", f"{upside*100:+.1f}% / +6.9% (incl. 1.57% div.)", False),
        ("52-Week Range:", "$92.19 – $127.48", False),
        ("Diluted Market Cap:", f"${mcap_b:.1f}B (1,734.6M sh)", False),
        ("Enterprise Value:", f"${ev_b:.1f}B (Net Debt $37.8B)", False),
        ("Bear / Base / Bull:", "$98 (-23%) / $134 (+5%) / $168 (+32%)", False),
        ("WACC / Term g / Exit:", f"{wacc_v*100:.2f}% / {tg_v*100:.2f}% / 11.5x", False),
        ("FY26A / FY27E Adj EPS:", f"$7.02 / ${float(ws_is['G47'].value):.2f} [ASSUMPTION]", False),
        ("FY26A / FY27E EV/EBITDA:", "11.7x / 10.6x Core EBITDA", False),
        ("Prepared For Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False),
        ("Review Date / Status:", "2026-11-30 | DRAFT", False),
    ]
    for idx_kv, (k, v, is_big) in enumerate(kv_lines):
        p = left_c.paragraphs[0] if idx_kv == 0 else left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8)
        p.paragraph_format.line_spacing = 1.05
        rk = p.add_run(f"{k} ")
        rk.bold = True
        rk.font.name = "Calibri"
        rk.font.size = Pt(9.2 if is_big else 8.0)
        rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.bold = is_big
        rv.font.name = "Calibri"
        rv.font.size = Pt(9.5 if is_big else 8.0)
        rv.font.color.rgb = GOLD_RGB if is_big else DARK_RGB

    # Right panel: Figure 1 Chart
    rp0 = right_c.paragraphs[0]
    rp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp0.paragraph_format.space_after = Pt(1)
    rp0.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.98))
    rp1 = right_c.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(0)
    rpr = rp1.add_run("Figure 1: DIS 2-Year Indexed Performance vs. S&P 500 & XLC (Source: yfinance, 2026-11-27).")
    rpr.italic = True
    rpr.font.name = "Calibri"
    rpr.font.size = Pt(7.2)
    rpr.font.color.rgb = GREY_RGB

    # Section Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(hbar)
    hc = hbar.rows[0].cells[0]
    hc.width = Inches(7.14)
    shade_cell(hc, LBLUE_HEX)
    set_cell_margins(hc, top=36, bottom=36, left=80, right=80)
    hp = hc.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    hrun = hp.add_run("INITIATING COVERAGE — HOLD | TURNAROUND PROVEN & EXPERIENCES COMPOUNDING; VALUATION BALANCED NEAR 52-WEEK HIGHS")
    hrun.bold = True
    hrun.font.name = "Calibri"
    hrun.font.size = Pt(8.8)
    hrun.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiate at HOLD with $134.00 12M Price Target (+5.3% upside; +6.9% TSR incl. $2.00 FY27E dividend).** Disney crossed $102.3B in FY2026 revenue (+8.4% YoY; 53 wks) and completed its March 2026 CEO succession to Josh D'Amaro and CCO Dana Walden alongside CFO Hugh Johnston. Yet after surging +38% off its $92.19 52-week low to $127.24 (99.8% of 52W high), DIS trades at 11.7x FY26A Core EBITDA and 16.0x FY27E Adjusted EPS ($7.96 [ASSUMPTION]), largely pricing in FY2027 guidance (~8% recast SOI growth, ~$11B FCF).",
        "**Experiences ($11.2B FY26A OI, 56.7% of Total Segment OI) Anchors SOTP Downside Support ($193B EV).** Record global guests (+5% YoY), +4% per-capita guest spend, and launches of *Disney Destiny* and *Disney Adventure* drove Experiences to 28.3% margins. However, the $60B 10-year CapEx wave ($9.0B–$9.5B/yr through FY29E [ASSUMPTION]), Epic Universe Orlando competition, and persistent Shanghai/Hong Kong softness cap near-term FCF yield (5.3% FY27E).",
        "**Entertainment SVOD Margin Inflection (+$5.06B 3Y Swing) & ESPN Digital Pivot Offset Linear Decay.** Disney+ & Hulu reached an 11.5% FY26A operating margin ($2,568M OI, +97% YoY; 13.6% in Q4) ahead of December 2026 one-app unification, while ESPN closed the NFL Network acquisition (10% NFL equity stake in ESPN) and grew viewing hours +10% YoY. We model SVOD margins scaling toward 18%+ by FY31E alongside $3.0B in run-rate OpEx efficiencies [ASSUMPTION].",
        "**Valuation & Risk/Reward Skew ($98 Bear / $134 Base / $168 Bull).** At a 9.65% gross-debt WACC (4.94% 10Y UST) and 2.75% terminal growth (EOY t=5.0, SBC strictly expensed), Perpetuity DCF yields $120.51 (-5.3%) vs. Trading Comps $147.56 (+16.0%, 12.0x FY27E EBITDA) and SOTP $145.02 (+14.0%), producing our 50/50 blended $134.00 target. We look for entry points below $116.50 (>= +15% upside) or faster SVOD/China inflection.",
    ]
    for btxt in p1_bullets:
        add_bullet(doc, btxt, glyph="■", space_after=2.2, font_size=8.2)

    # Page 1 Bottom Financial Summary Table (FY24A–FY28E)
    p1_cols = [4, 5, 6, 7, 8]  # D..H = FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Key Financial & Valuation Summary ($M, ex-EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E*", "FY2028E*"]
    ev_m = float(ws_val["B16"].value)
    p1_rows = [
        ["Total Consolidated Revenues ($M)"] + [fmt_m(ws_is.cell(9, c).value) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["Total Segment Operating Income ($M)"] + [fmt_m(ws_is.cell(42, c).value) for c in p1_cols],
        ["Core EBITDA (SBC Expensed, $M)"] + [fmt_m(ws_is.cell(40, c).value) for c in p1_cols],
        ["Core EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_eps(ws_is.cell(37, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EPS ($/sh)"] + [fmt_eps(ws_is.cell(47, c).value) for c in p1_cols],
        ["GAAP Free Cash Flow (CFO - CapEx, $M)"] + [fmt_m(ws_cf.cell(31, c).value) for c in p1_cols],
        ["P/E (Current $127.24 / Adjusted EPS)"] + [fmt_mult(curr_px / float(ws_is.cell(47, c).value)) for c in p1_cols],
        ["EV / Core EBITDA (Current EV $259.3B)"] + [fmt_mult(ev_m / float(ws_is.cell(40, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.74, 0.88, 0.88, 0.88, 0.88, 0.88],
        highlight_rows={0, 3, 6, 7},
        font_size=7.6,
        source="DIS FY2026 Form 10-K (filed Nov 17, 2026); *FY2027E–FY2028E internal Base Case draft estimates [ASSUMPTION].",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_after = Pt(8)
    add_field(toc_p.add_run(), 'TOC \\o "1-3" \\h \\z \\u')

    add_body(
        doc,
        "Note: Right-click and select 'Update Field' in Microsoft Word (automatically populated on LibreOffice PDF export). "
        "All tables, charts, and valuation outputs in this initiation draft tie directly to DIS_Financial_Model_2026-11-30.xlsx (1,463 live formulas, zero formula errors, verified against live SEC EDGAR XBRL and November 27, 2026 market data).",
        font_size=8.8,
    )

    toc_roadmap = [
        ["Section", "Scope & Key Analytical Deliverables"],
        ["Page 1 — Initiating Coverage Tear Sheet", "HOLD rating, $134.00 12M Price Target (+5.3%), Figure 1 stock chart, 4 core bullets, FY24A–FY28E summary"],
        ["Section 1 — Investment Thesis & Risk Matrix", "4 thesis pillars, disconfirming evidence, thesis scorecard, 10 structured risks across 4 categories"],
        ["Section 2 — Company 101 & Competitive Landscape", "Overview, 103-year history, March 2026 CEO succession (D'Amaro/Walden/Johnston), products, TAM, 8-peer analysis"],
        ["Section 3 — Financial Analysis, Forecasts & Scenarios", "5Y historicals (FY22A–FY26A), FY27E–FY31E projection assumptions, CapEx/content bridge, Bear/Base/Bull cases"],
        ["Section 4 — Multi-Methodology Valuation Analysis", "9.65% gross-debt WACC, EOY Perpetuity & Exit DCF, 5×5 sensitivities, 8-peer Comps, SOTP cross-check, Football Field"],
        ["Appendices A, B & C", "Extended 10-year BS/CF/Segment schedules, clickable SEC EDGAR data sources, mandatory Draft Disclosures"],
    ]
    add_styled_table(doc, toc_roadmap[0], toc_roadmap[1:], col_widths=[2.5, 4.64], font_size=8.3)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Risk Assessment")
    thesis_secs = parse_md_sections(THESIS_MD.read_text(encoding="utf-8"))
    for key in [
        "2. Core Investment Thesis: Turnaround Proven, Valuation Balanced Near 52-Week Highs",
        "3. Thesis Scorecard (Initiation Baseline — November 30, 2026)",
        "4. Disconfirming Evidence & Key Watch Items (Analytical Objectivity)",
    ]:
        if key in thesis_secs:
            add_h2(doc, key.split(". ", 1)[1])
            render_md_lines(doc, thesis_secs[key])

    add_h2(doc, "Comprehensive Risk Assessment (10 Key Risks Across 4 Categories)")
    if "9. RISK ASSESSMENT" in res_secs:
        render_md_lines(doc, res_secs["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company Overview & Industry Landscape (Company 101)")

    c101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", None),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Milestones", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Franchises & Platform Portfolio", ("chart_06_svod_profitability_inflection.png", "Figure 6: Entertainment SVOD Profitability Inflection (+$5.06B 3-Year Swing)", "DIS FY2024 10-K & Q4 FY2026 Earnings Release (filed Nov 17, 2026).")),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Monetization & Go-to-Market", ("chart_07_experiences_subsegment_breakdown.png", "Figure 7: Disney Experiences Sub-Segment Performance (FY25A vs. FY26A)", "DIS FY2026 Form 10-K (MD&A Supplemental Experiences Detail).")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Secular Dynamics", None),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Economic Moat", None),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & Addressable Markets", None),
    ]
    for src_key, h2_title, chart_info in c101_map:
        if src_key in res_secs:
            add_h2(doc, h2_title)
            render_md_lines(doc, res_secs[src_key])
            if chart_info:
                add_chart(doc, chart_info[0], chart_info[1], chart_info[2], width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenarios")

    add_h2(doc, "3.1 Historical Financial Performance (FY2022A–FY2026A)")
    add_body(
        doc,
        "Over the five-year span from FY2022A through FY2026A, Disney executed a sweeping operational recovery while absorbing peak streaming investment, post-Fox amortization, and Star India restructuring. Consolidated revenue expanded from **$82,722 million** in FY2022A to **$102,344 million** in FY2026A (+5.5% 4-year CAGR; FY2026 included an estimated ~$1.63B benefit from a 53rd operating week), while Total Segment Operating Income climbed **+62.8%** from **$12,121 million** (14.7% margin) to **$19,728 million** (19.3% margin). Core pre-restructuring GAAP EBIT (`Revenues Less Total Costs & Expenses`, with Stock-Based Compensation strictly expensed) surged from **$6,770 million** (8.2% margin) in FY2022A to **$16,497 million** (16.1% margin) in FY2026A, lifting Cash Provided by Operations more than threefold from **$6,002 million** to **$19,270 million** and GAAP Free Cash Flow from **$1,059 million** to **$10,572 million** despite stepping up Experiences CapEx to **$8,698 million**.",
    )
    add_chart(doc, "chart_02_consolidated_revenue_growth.png", "Figure 2: Consolidated Revenue Trajectory & YoY Growth (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K; internal draft model (Base Case).", 5.85)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3: Gross Revenue Mix by Operating Segment (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K (Note 1); internal draft model.", 5.85)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Consolidated Revenue by Geographic Market (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K (Note 3); internal draft model.", 5.85)

    # Full 10-Year Income Statement Table (split cleanly into Historical FY22-26 & Projected FY27-31 or compact 10-col? Use crisp 8-col FY23A-FY30E + FY31E -> 9 cols fits 7.14" cleanly at 7.0pt!)
    add_h2(doc, "3.2 Consolidated Income Statement (FY2022A–FY2031E Base Case [ASSUMPTION])")
    is_cols_hist = [2, 3, 4, 5, 6]
    is_cols_proj = [7, 8, 9, 10, 11]
    is_spec = [
        (7, "Services Revenue", fmt_m),
        (8, "Products Revenue", fmt_m),
        (9, "Total Consolidated Revenues", fmt_m),
        (10, "YoY Revenue Growth (%)", fmt_pct),
        (11, "Cost of Services (excl. D&A)", fmt_m),
        (12, "Cost of Products (excl. D&A)", fmt_m),
        (16, "Selling, General, Admin. & Other", fmt_m),
        (17, "Depreciation & Amortization", fmt_m),
        (19, "Core Pre-Restructuring EBIT (GAAP)", fmt_m),
        (20, "Core EBIT Margin (%)", fmt_pct),
        (21, "Restructuring & Impairment Charges", fmt_m),
        (23, "Interest Expense, Net", fmt_m),
        (24, "Equity in Income of Investees", fmt_m),
        (25, "Income Before Income Taxes (EBT)", fmt_m),
        (26, "Income Tax Expense / (Benefit)", fmt_m),
        (30, "Consolidated Net Income", fmt_m),
        (31, "Less: Net Income Attributable to NCI", fmt_m),
        (32, "Net Income Attributable to Disney", fmt_m),
        (35, "Diluted Shares Outstanding (M)", lambda v: f"{float(v):,.1f}"),
        (37, "GAAP Diluted EPS ($/sh)", fmt_eps),
        (40, "Memo: Core EBITDA (SBC Expensed)", fmt_m),
        (41, "Memo: Core EBITDA Margin (%)", fmt_pct),
        (42, "Memo: Total Segment Operating Income", fmt_m),
        (47, "Memo: Non-GAAP Adjusted EPS ($/sh)", fmt_eps),
    ]
    is_rows_h = [[lbl] + [fn(ws_is.cell(r, c).value) for c in is_cols_hist] for r, lbl, fn in is_spec]
    is_rows_p = [[lbl] + [fn(ws_is.cell(r, c).value) for c in is_cols_proj] for r, lbl, fn in is_spec]
    add_styled_table(
        doc, ["Income Statement — Historical ($M, ex-EPS)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A"],
        is_rows_h, col_widths=[2.74, 0.88, 0.88, 0.88, 0.88, 0.88],
        highlight_rows={2, 8, 17, 19, 20, 23}, font_size=7.6,
        caption="Table 1A: Consolidated Income Statement — Historical Actuals (FY2022A–FY2026A)",
        source="DIS FY2024 & FY2026 Form 10-K (filed Nov 14, 2024 & Nov 17, 2026). Note FY25A tax benefit includes $3.3B Hulu reclassification.",
    )
    add_styled_table(
        doc, ["Income Statement — Base Projections ($M, ex-EPS)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"],
        is_rows_p, col_widths=[2.74, 0.88, 0.88, 0.88, 0.88, 0.88],
        highlight_rows={2, 8, 17, 19, 20, 23}, font_size=7.6,
        caption="Table 1B: Consolidated Income Statement — Base Case Projections (FY2027E–FY2031E) [ASSUMPTION]",
        source="Internal draft financial model (DIS_Financial_Model_2026-11-30.xlsx, Case=2 Base; SBC strictly expensed).",
    )

    add_h2(doc, "3.3 Projection Assumptions & Operating Leverage Drivers (FY2027E–FY2031E) [ASSUMPTION]")
    add_body(
        doc,
        "Our Base Case 5-year projections anchor directly to management's November 17, 2026 FY2027 guidance while normalizing for the FY2026 53rd operating week (~$1.63B revenue, ~$490M SOI, ~$0.17 Adjusted EPS) and the September 30, 2026 A+E Global Media divestiture (~$390M equity income):",
    )
    proj_bullets = [
        "**Segment Revenue Architecture (5.3% Consolidated 5Y CAGR, FY26A–FY31E):** Experiences grows +4.7% in FY27E (lapping 53rd week while scaling full-year *Disney Destiny* and *Disney Adventure* cruise sailings) and accelerates to +6.2%–7.4% in FY28E–FY31E as new cruise vessels and park lands come online (reaching $53.5B by FY31E). Entertainment compounds at +4.8% CAGR ($46.6B → $58.9B) as double-digit SVOD growth (unified Disney+/Hulu app + ad tier + international local originals) outweighs secular linear erosion. Sports grows +4.4% CAGR ($18.6B → $23.1B), lifted by Super Bowl LXI and full-year NFL Network in FY27E (+5.8%) followed by ESPN Unlimited DTC scaling.",
        "**Gross & OpEx Margin Expansion (+510 bps Core EBITDA Margin by FY31E):** Cost of Services improves from 62.3% of Services revenue in FY26A to 58.7% by FY31E as SVOD operating margins scale from 11.5% toward 18%+ and high-margin cruise capacity mixes up. Concurrently, SG&A drops from 16.4% of revenue in FY26A to 14.7% by FY31E as Disney executes its announced **$3.0 billion run-rate OpEx efficiency program** through FY2029, while Acquisition Amortization tapers from $1,284M (FY26A) to $1,200M (FY27E guide) and $680M (FY31E). Core EBITDA margin expands from 21.6% ($22.1B) in FY26A to **26.7%** ($35.5B) by FY31E.",
        "**Experiences CapEx Wave, Cash Content Spend & FCF Conversion:** Aligned to FY27E guidance (~$9B CapEx, ~$26B cash content spend, ~$11B FCF), we model CapEx at $9.0B in FY27E (8.4% of rev), peaking at $9.5B in FY29E (7.9%), then moderating to $8.8B (6.6%) by FY31E as the heaviest cruise deliveries pass. GAAP FCF rises from $10.6B (FY26A) to **$11.7B** in FY27E and **$21.6B** by FY31E (16.3% FCF margin; **$82.4B** 5-year cumulative FCF).",
        "**Capital Return & Balance Sheet Discipline:** We model **$9.0B** in FY27E share repurchases (matching guidance) scaling to $11.0B/yr by FY31E alongside the declared **$2.00/sh** FY27E dividend (+10%/yr thereafter), shrinking diluted shares from 1,759M (FY26A avg) to ~1,445M by FY31E while reducing Net Debt / Core EBITDA from **1.7x** (FY26A) to **1.1x** (FY31E).",
    ]
    for pb in proj_bullets:
        add_bullet(doc, pb)

    add_chart(doc, "chart_05_segment_operating_income_mix.png", "Figure 5: Segment Operating Income Composition (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K; internal draft model (Base Case).", 5.85)
    add_chart(doc, "chart_08_margin_expansion_pathway.png", "Figure 8: Consolidated Profitability & Margin Expansion Pathway (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K; internal draft model (Base Case).", 5.85)
    add_chart(doc, "chart_09_opex_leverage_efficiency.png", "Figure 9: Operating Expense Leverage & SG&A Efficiency (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K; internal draft model (Base Case).", 5.85)
    add_chart(doc, "chart_10_eps_gaap_vs_adjusted.png", "Figure 10: GAAP Diluted EPS vs. Non-GAAP Adjusted EPS (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K & Earnings Releases; internal draft model.", 5.85)
    add_chart(doc, "chart_11_cfo_capex_fcf.png", "Figure 11: Operating Cash Flow, Experiences CapEx Wave & GAAP FCF (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K; Q4 FY2026 Guidance; internal draft model.", 5.85)
    add_chart(doc, "chart_12_content_spend_vs_amortization.png", "Figure 12: Film, TV & Sports Content Amortization vs. Cash Spend (FY24A–FY27E)", "DIS FY2026 Form 10-K (Note 7); Q4 FY2026 Earnings Release Guidance.", 5.65)
    add_chart(doc, "chart_13_capital_return_ramp.png", "Figure 13: Shareholder Capital Return Ramp — Buybacks & Dividends (FY22A–FY31E)", "DIS FY2024 & FY2026 Form 10-K (Note 11); internal draft model.", 5.85)
    add_chart(doc, "chart_14_leverage_and_debt_maturities.png", "Figure 14: Balance Sheet Deleveraging & Long-Term Debt Maturity Ladder", "DIS FY2026 Form 10-K (Note 8 Borrowings); internal draft model.", 5.85)

    add_h2(doc, "3.4 Scenario Analysis (Bear / Base / Bull) [ASSUMPTION]")
    scen_tbl = [
        ["Metric / Driver", "Bear Case (Case=1, 25%)", "Base Case (Case=2, 50%)", "Bull Case (Case=3, 25%)"],
        ["FY26A–FY31E Revenue CAGR", "2.2% ($114.2B FY31E)", "5.3% ($132.7B FY31E)", "7.3% ($145.8B FY31E)"],
        ["FY31E Core Pre-Restructuring EBIT ($M / %)", "$20,260 (17.7%)", "$28,572 (21.5%)", "$35,841 (24.6%)"],
        ["FY31E Core EBITDA ($M / %)", "$26,315 (23.0%)", "$35,475 (26.7%)", "$43,131 (29.6%)"],
        ["FY31E Non-GAAP Adjusted EPS ($/sh)", "$9.09", "$14.36", "$19.48"],
        ["5Y Cumulative GAAP FCF (FY27E–FY31E, $M)", "$56,852", "$82,437", "$105,273"],
        ["Terminal Growth (g) / Exit EV/EBITDA", "2.00% / 9.5x", "2.75% / 11.5x", "3.25% / 13.0x"],
        ["Perpetuity DCF Implied Price ($/sh)", "$62.65", "$120.51", "$174.02"],
        ["Trading Comps Median Price ($/sh)", "$132.55", "$147.56", "$161.92"],
        ["Blended 50/50 Target Price ($/sh)", "$97.60 ($98 | -23.0%)", "$134.04 ($134 | +5.3%)", "$167.97 ($168 | +32.0%)"],
        ["Implied Rating", "SELL", "HOLD", "BUY"],
    ]
    add_styled_table(
        doc, scen_tbl[0], scen_tbl[1:], col_widths=[2.64, 1.50, 1.50, 1.50],
        highlight_rows={0, 2, 4, 8, 9}, font_size=7.9,
        caption="Table 2: Bear / Base / Bull Scenario Operating & Valuation Comparison [ASSUMPTION]",
        source="Internal draft financial model (Scenarios & Valuation Summary tabs; BS check = 0.00 across all 3 cases).",
    )
    add_chart(doc, "chart_15_scenario_comparison.png", "Figure 15: Bear / Base / Bull Financial Output Comparison [ASSUMPTION]", "Internal draft financial model (Scenarios Case 1 / 2 / 3).", 5.85)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 PROSE + EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Multi-Methodology Valuation Analysis")
    for sec_key, h2_lbl, chart_after in [
        ("1. Executive Valuation Summary & Rating", "4.1 Executive Valuation Summary & Rating", None),
        ("2. Discounted Cash Flow (DCF) Analysis", "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivities", ("chart_28_dcf_sensitivity_heatmap.png", "Figure 19: DCF Perpetuity Sensitivity Heatmap — WACC vs. Terminal Growth Rate (g)", "Internal draft financial model (DCF tab live 5×5 SUMPRODUCT table).")),
        ("3. Comparable Company Analysis", "4.3 Comparable Company Analysis (8 Active Peers)", ("chart_16_comps_ev_ebitda.png", "Figure 16: Trading Comparables — EV / LTM EBITDA Benchmarking", "Yahoo Finance (yfinance, 2026-11-27); DIS per FY2026 Form 10-K.")),
        ("4. Sum-of-the-Parts (SOTP) Valuation Cross-Check (`0%` Weight)", "4.4 Sum-of-the-Parts (SOTP) Valuation Cross-Check", ("chart_18_sotp_valuation_bridge.png", "Figure 18: Sum-of-the-Parts (SOTP) Valuation Bridge — Base Implied Value $145.02/sh", "Internal draft financial model (Valuation Summary SOTP cross-check).")),
        ("5. Valuation Reconciliation, Target Price & Scenario Analysis", "4.5 Blended Price Target Reconciliation & Football Field", ("chart_32_valuation_football_field.png", "Figure 20: Valuation Football Field Summary — Multi-Methodology Implied Share Price", "Internal draft financial model (Valuation Summary tab); Yahoo Finance.")),
        ("6. Key Catalysts & Risks to Target Price", "4.6 Key 12-Month Catalysts & Upgrade/Downgrade Triggers", None),
    ]:
        if sec_key in val_secs:
            add_h2(doc, h2_lbl)
            render_md_lines(doc, val_secs[sec_key])
            if chart_after:
                add_chart(doc, chart_after[0], chart_after[1], chart_after[2], width_in=5.85)
            if sec_key == "3. Comparable Company Analysis":
                add_chart(doc, "chart_17_comps_growth_vs_margin.png", "Figure 17: Competitive Positioning — Revenue Growth vs. EBITDA Margin", "Yahoo Finance (yfinance, 2026-11-27); DIS FY2026 Form 10-K.", 5.85)

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Model Schedules")

    # Appendix Table A1: Balance Sheet Highlights (FY22A–FY26A & FY27E–FY31E)
    bs_spec = [
        (7, "Cash and Cash Equivalents"),
        (8, "Receivables, Net"),
        (12, "Total Current Assets"),
        (13, "Produced & Licensed Content Costs"),
        (14, "Investments (Equity-Method & Other)"),
        (15, "Parks, Resorts & Other Property, Net"),
        (17, "Goodwill"),
        (19, "Total Assets"),
        (25, "Total Current Liabilities"),
        (26, "Long-Term Borrowings"),
        (30, "Total Liabilities (incl. Redeemable NCI)"),
        (37, "Total Disney Shareholders' Equity"),
        (38, "Noncontrolling Interests"),
        (39, "Total Equity"),
        (41, "Balance Sheet Check (Must = 0.00)"),
        (44, "Total Gross Debt"),
        (45, "Net Debt"),
        (46, "Net Debt / Core EBITDA (x)"),
    ]
    bs_h = [[lbl] + [fmt_mult(ws_bs.cell(r, c).value) if r == 46 else fmt_m(ws_bs.cell(r, c).value) for c in is_cols_hist] for r, lbl in bs_spec]
    bs_p = [[lbl] + [fmt_mult(ws_bs.cell(r, c).value) if r == 46 else fmt_m(ws_bs.cell(r, c).value) for c in is_cols_proj] for r, lbl in bs_spec]
    add_styled_table(
        doc, ["Consolidated Balance Sheet — Historical ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A"],
        bs_h, col_widths=[2.74, 0.88, 0.88, 0.88, 0.88, 0.88],
        highlight_rows={7, 10, 13, 14, 16}, font_size=7.5,
        caption="Table A1: Consolidated Balance Sheet — Historical Actuals (FY2022A–FY2026A)",
        source="DIS FY2024 & FY2026 Form 10-K (FY22A–FY23A Total Liabilities includes Mezzanine Redeemable NCI settled in FY24–FY25).",
    )
    add_styled_table(
        doc, ["Consolidated Balance Sheet — Base Projections ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"],
        bs_p, col_widths=[2.74, 0.88, 0.88, 0.88, 0.88, 0.88],
        highlight_rows={7, 10, 13, 14, 16}, font_size=7.5,
        caption="Table A2: Consolidated Balance Sheet — Base Projections (FY2027E–FY2031E) [ASSUMPTION]",
        source="Internal draft financial model (DIS_Financial_Model_2026-11-30.xlsx, Balance Sheet tab).",
    )

    # Appendix Table A3: Cash Flow Statement Summary (FY24A–FY31E)
    cf_cols = [4, 5, 6, 7, 8, 9, 10, 11]
    cf_spec = [
        (7, "Consolidated Net Income", fmt_m),
        (8, "Depreciation & Amortization", fmt_m),
        (14, "Equity-Based Compensation", fmt_m),
        (22, "Cash Provided by Operations (CFO)", fmt_m),
        (25, "Capital Expenditures (Parks/Cruise)", fmt_m),
        (31, "GAAP Free Cash Flow (CFO - CapEx)", fmt_m),
        (32, "FCF Margin (% of Revenue)", fmt_pct),
        (38, "Dividends Paid", fmt_m),
        (39, "Share Repurchases", fmt_m),
        (49, "Ending Unrestricted Cash", fmt_m),
        (50, "Cash Tie-Out Check (= 0.00)", fmt_m),
    ]
    cf_rows = [[lbl] + [fn(ws_cf.cell(r, c).value) for c in cf_cols] for r, lbl, fn in cf_spec]
    add_styled_table(
        doc, ["Cash Flow Summary ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
        cf_rows, col_widths=[2.10, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
        highlight_rows={3, 5, 9, 10}, font_size=7.2,
        caption="Table A3: Consolidated Cash Flow Statement Summary (FY2024A–FY2031E) [ASSUMPTION]",
        source="DIS FY2026 Form 10-K; internal draft financial model (Cash Flow Statement tab).",
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks!)
    doc.add_page_break()
    add_h1(doc, "Appendix B: Data Sources & References")
    add_body(doc, "Every historical financial figure, corporate governance disclosure, and market quote in this initiation draft is sourced from primary SEC EDGAR filings and verified market feeds as of November 27–30, 2026:")

    sources_links = [
        ("The Walt Disney Company FY2026 Form 10-K (FY Ended October 3, 2026; filed November 17, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448926000066/dis-20261003.htm"),
        ("The Walt Disney Company Q4 & Full-Year FY2026 Earnings Release (Form 8-K, Ex. 99.1; filed November 17, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448926000065/fy2026_q4xerxex991.htm"),
        ("The Walt Disney Company Form 8-K — FY2027 Segment Reporting Changes (filed November 17, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448926000067/dis-20261117.htm"),
        ("The Walt Disney Company Form 8-K — Principal Accounting Officer Transition (filed November 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448926000069/dis-20261123.htm"),
        ("The Walt Disney Company Form 8-K — CEO Succession (Josh D'Amaro & Dana Walden; filed February 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448926000022/dis-20260202.htm"),
        ("The Walt Disney Company Form 8-K — 2026 Annual Meeting Vote & Board Appointment (filed March 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000162828026020172/dis-20260318.htm"),
        ("The Walt Disney Company 2026 Definitive Proxy Statement (DEF 14A; filed January 22, 2026)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448926000013/dis-20260122.htm"),
        ("The Walt Disney Company FY2024 Form 10-K (FY2022–FY2024 Historicals; filed November 14, 2024)", "https://www.sec.gov/Archives/edgar/data/1744489/000174448924000276/dis-20240928.htm"),
        ("SEC EDGAR XBRL Company Facts & Submissions Database (CIK 0001744489, accessed November 30, 2026)", "https://www.sec.gov/edgar/browse/?CIK=0001744489"),
        ("Yahoo Finance Market, Treasury Yield (^TNX) & Peer Comparables Data (Close November 27, 2026)", "https://finance.yahoo.com/quote/DIS/"),
    ]
    for idx_s, (label, url) in enumerate(sources_links, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.22)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{idx_s}. ")
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.0)
        r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclosures = [
        ("Draft Status Notice:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions prior to full human supervisory review."),
        ("Not Investment Advice:", "This draft is provided strictly for informational and internal analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument."),
        ("Data Sources, GAAP vs. Non-GAAP & Assumption Notice:", "Historical financial figures are sourced directly from primary SEC EDGAR filings cited in Appendix B and verified deterministically against SEC XBRL ground truth. GAAP and Non-GAAP metrics (including Stock-Based Compensation treatment, Total Segment Operating Income, Adjusted EPS, and Free Cash Flow) are explicitly separated and reconciled. All forward projections, scenario parameters, WACC inputs, and valuation multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to independent verification; any unverified figures are labeled [UNSOURCED]."),
        ("Rating Scale Definition:", "Standardized 12-month expected price return thresholds: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%)."),
    ]
    for title, body in disclosures:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        rt = p.add_run(f"{title} ")
        rt.bold = True
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.0)
        rt.font.color.rgb = NAVY_RGB
        rb = p.add_run(body)
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.8)
        rb.font.color.rgb = DARK_RGB

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, (h, v) in enumerate([
        ("Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"),
        ("Draft Date & Status", "November 30, 2026 | INTERNAL DRAFT"),
    ]):
        c_h = sign_tbl.rows[0].cells[j]
        shade_cell(c_h, LBLUE_HEX)
        set_cell_margins(c_h, top=40, bottom=40, left=60, right=60)
        ph = c_h.paragraphs[0]
        rh = ph.add_run(h)
        rh.bold = True
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.5)
        rh.font.color.rgb = NAVY_RGB

        c_v = sign_tbl.rows[1].cells[j]
        set_cell_margins(c_v, top=50, bottom=50, left=60, right=60)
        pv = c_v.paragraphs[0]
        rv = pv.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.5)
        rv.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
