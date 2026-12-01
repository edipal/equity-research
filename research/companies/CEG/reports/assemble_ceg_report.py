#!/usr/bin/env python3
"""
Constellation Energy Corporation (NASDAQ: CEG) — Task 5 Institutional DOCX Report Assembler
Assembles research/companies/CEG/reports/CEG_Initiation_Report_2026-11-30.docx programmatically
from the LibreOffice-recalculated Excel model (data_only=True), Task 1 Research Document,
Task 3 Valuation Analysis, and all 21 300-DPI charts from Task 4.

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

import json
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

NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
BORDER_HEX = "CCCCCC"
RED_HEX = "9C0006"
ALERT_BG = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_RGB = RGBColor(0x1E, 0x84, 0x49)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)

BASE = Path("research/companies/CEG")
MODEL_PATH = BASE / "models/CEG_Financial_Model_2026-11-30.xlsx"
RES_MD = BASE / "reports/CEG_Research_Document_2026-11-30.md"
VAL_MD = BASE / "reports/CEG_Valuation_Analysis_2026-11-30.md"
CHART_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/CEG_Initiation_Report_2026-11-30.docx"
SNAP = json.loads((BASE / "data/model_snapshot.json").read_text())


# ---------------------------------------------------------------------------
# XML Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX):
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


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def strip_md(text: str) -> str:
    """Clean markdown tokens for plain text contexts."""
    t = text.replace("`", "")
    t = re.sub(r"\*\*(.+?)\*\*", r"\1", t)
    t = re.sub(r"\*(.+?)\*", r"\1", t)
    t = t.replace("\\$", "$").replace("\\*", "*")
    return t.strip()


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB, base_bold=False):
    """Render inline **bold**, *italic*, and `code` cleanly with zero raw markdown tokens."""
    clean = text.replace("`", "").replace("\\$", "$").replace("\\*", "*")
    # Split on **...** first
    parts = re.split(r"(\*\*[^*]+\*\*)", clean)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold chunks
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.bold = base_bold
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(sp)
                    r.bold = base_bold
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(strip_md(title))
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_sub_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(strip_md(title))
    r.font.name = "Calibri"
    r.font.size = Pt(10.8)
    r.font.bold = True
    r.font.color.rgb = STEEL_RGB
    return p


def add_body_p(doc: Document, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size, base_color=DARK_RGB)
    return p


def add_bullet_p(doc: Document, text: str, bullet_char="■ ", space_after=3.0, size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size, base_color=DARK_RGB)
    return p


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    font_size: float = 8.0,
    highlight_last: bool = False,
    highlight_rows: set[int] | None = None,
    right_align_from: int = 1,
    col_widths: list[float] | None = None,
):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(strip_md(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hi = (highlight_last and i == len(rows) - 1) or (highlight_rows is not None and i in highlight_rows)
        bg = MBLUE_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            raw_s = str(val)
            is_bold = is_hi or raw_s.strip().startswith("**")
            is_ital = raw_s.strip().startswith("*") and not raw_s.strip().startswith("**")
            r = p.add_run(strip_md(raw_s))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.italic = is_ital
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                if j < len(row.cells):
                    row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc: Document, fname: str, fig_num: int, caption: str, width_in: float = 5.95):
    path = CHART_DIR / fname
    if not path.exists():
        raise FileNotFoundError(f"Missing chart: {path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.0)
    r1.font.bold = True
    r1.font.color.rgb = NAVY_RGB
    r2 = p_cap.add_run(caption)
    r2.font.name = "Calibri"
    r2.font.size = Pt(9.0)
    r2.font.bold = True
    r2.font.color.rgb = DARK_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(str(path), width=Inches(width_in))


def render_markdown_sections(doc: Document, md_text: str, skip_headings: set[str] | None = None):
    """Parse structured markdown text (headings, bullets, blockquotes, tables, paragraphs) cleanly into DOCX with zero raw markdown tokens."""
    lines = md_text.splitlines()
    i = 0
    skipping = False
    while i < len(lines):
        ln = lines[i].rstrip()
        if ln.startswith("# "):  # top-level doc title skipped (report has own cover)
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip()
            if skip_headings and any(sh.lower() in title.lower() for sh in skip_headings):
                skipping = True
                i += 1
                continue
            skipping = False
            add_section_heading(doc, title)
            i += 1
            continue
        if skipping:
            i += 1
            continue
        if ln.startswith("### "):
            add_sub_heading(doc, ln[4:].strip())
            i += 1
            continue
        if ln.strip() == "---" or ln.strip() == "" or ln.strip().startswith("**DRAFT — FOR INTERNAL ANALYST REVIEW"):
            i += 1
            continue
        # Table block
        if ln.strip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|[\s:\-\|]+\|\s*$", lines[i + 1]):
            headers = [c.strip() for c in ln.strip().strip("|").split("|")]
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(cells) < len(headers):
                    cells.append("")
                rows.append(cells[:len(headers)])
                i += 1
            # Detect numeric alignment column
            ra = 1
            if len(headers) >= 4 and any(k in headers[1].lower() for k in ("ticker", "geographic", "basis", "detail", "key")):
                ra = 2
            if len(headers) >= 5 and "sub-sector" in headers[2].lower():
                ra = 3
            fsize = 7.2 if len(headers) >= 10 else (7.6 if len(headers) >= 8 else 8.2)
            hi_rows = {idx for idx, r in enumerate(rows) if any(k in strip_md(r[0]).lower() for k in ("total", "blended", "median", "consolidated", "implied equity", "implied share", "ceg ("))}
            add_styled_table(doc, headers, rows, font_size=fsize, highlight_rows=hi_rows, right_align_from=ra)
            continue
        # Blockquote callout
        if ln.strip().startswith("> "):
            q_lines = []
            while i < len(lines) and lines[i].strip().startswith("> "):
                q_lines.append(lines[i].strip()[2:])
                i += 1
            q_text = " ".join(q_lines)
            tbl = doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell = tbl.rows[0].cells[0]
            set_cell_shading(cell, ZEBRA_HEX)
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
            tcPr = cell._tc.get_or_add_tcPr()
            tcPr.append(parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="18" w:space="0" w:color="{NAVY_HEX}"/></w:tcBorders>'))
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_formatted_runs(p, q_text, base_size=8.8, base_color=DARK_RGB)
            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(3)
            continue
        # Bullet or numbered list item
        if re.match(r"^\s*[-*•]\s+", ln) or re.match(r"^\s*\d+\.\s+", ln):
            m_num = re.match(r"^\s*(\d+\.)\s+(.*)", ln)
            if m_num:
                add_bullet_p(doc, m_num.group(2), bullet_char=f"{m_num.group(1)} ", size=9.2)
            else:
                txt = re.sub(r"^\s*[-*•]\s+", "", ln)
                add_bullet_p(doc, txt, bullet_char="▪ ", size=9.2)
            i += 1
            continue
        # Source italic line
        if ln.strip().startswith("*Source:") or ln.strip().startswith("*("):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(strip_md(ln))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, ln)
        i += 1


# ---------------------------------------------------------------------------
# Build Full Initiation Report
# ---------------------------------------------------------------------------
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_val = wb["Valuation Summary"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]

    cur_px = float(ws_val["C6"].value)
    tgt_px = float(ws_val["C7"].value)
    tgt_raw = float(ws_val["F24"].value)
    imp_ret = float(ws_val["C8"].value)
    tot_ret = float(ws_val["G9"].value)
    rating = str(ws_val["C9"].value)
    mcap = float(ws_val["C11"].value)
    ev_rep = float(ws_val["C16"].value)
    ev_pf = float(ws_val["G15"].value)
    wacc = float(ws_val["G10"].value)
    term_g = float(ws_val["G11"].value)
    exit_m = float(ws_val["G12"].value)

    doc = Document()

    # Configure margins (0.65" left/right, 0.55" top/bottom for dense institutional layout)
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CONSTELLATION ENERGY CORPORATION (NASDAQ: CEG) — INITIATING COVERAGE | DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running footer (Pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = MUTED_RGB
        fr2 = fp.add_run()
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr2.font.color.rgb = MUTED_RGB
        add_page_number_field(fr2)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (FITS CLEANLY ON PAGE 1)
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_shading(bc, ALERT_BG)
    set_cell_margins(bc, top=32, bottom=32, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead Banner (Navy)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.rows[0].cells
    set_cell_shading(mc0, NAVY_HEX)
    set_cell_shading(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=70, bottom=70, left=100, right=60)
    set_cell_margins(mc1, top=70, bottom=70, left=60, right=100)
    mc0.width = Inches(4.8)
    mc1.width = Inches(2.4)

    p0 = mc0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(1)
    r_ic = p0.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = p0.add_run("Constellation Energy Corporation (NASDAQ: CEG)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(15.5); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB
    r_sub = p0.add_run("America's Premier Clean Baseload & AI Power Compounder — Post-Calpine De-Risked at 9.3x PF EBITDA")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.0); r_sub.font.italic = True; r_sub.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r_dt = p1.add_run("November 30, 2026\n")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(9.5); r_dt.font.bold = True; r_dt.font.color.rgb = WHITE_RGB
    r_an = p1.add_run("[ANALYST NAME — REVIEW REQUIRED]\nUtilities / Independent Power Producers\nSEC CIK: 0001868275")
    r_an.font.name = "Calibri"; r_an.font.size = Pt(7.8); r_an.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Rating & Market Snapshot Strip (Compact 2-row summary box)
    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_before = Pt(3); sp0.paragraph_format.space_after = Pt(0)
    r_tbl = doc.add_table(rows=2, cols=6)
    r_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(r_tbl, color=BORDER_HEX)
    strip_hdrs = ["RATING", "12M TARGET PRICE", "CURRENT PRICE (11/27)", "IMPLIED RETURN", "MARKET CAP / EV (REP.)", "PRO FORMA EV / RATING"]
    strip_vals = [
        f"{rating}",
        f"${tgt_px:.2f} (Raw ${tgt_raw:.2f})",
        f"${cur_px:.2f} (52W: $229–$381)",
        f"{imp_ret*100:+.1f}% ({tot_ret*100:+.1f}% Tot.)",
        f"${mcap/1000:.2f}B / ${ev_rep/1000:.2f}B",
        f"${ev_pf/1000:.2f}B | BBB+ / Baa1",
    ]
    for j in range(6):
        c_h = r_tbl.rows[0].cells[j]
        set_cell_shading(c_h, LBLUE_HEX)
        set_cell_margins(c_h, top=28, bottom=28, left=40, right=40)
        ph = c_h.paragraphs[0]; ph.alignment = WD_ALIGN_PARAGRAPH.CENTER; ph.paragraph_format.space_after = Pt(0)
        rh = ph.add_run(strip_hdrs[j])
        rh.font.name = "Calibri"; rh.font.size = Pt(7.2); rh.font.bold = True; rh.font.color.rgb = NAVY_RGB

        c_v = r_tbl.rows[1].cells[j]
        set_cell_shading(c_v, MBLUE_HEX if j in (0, 1, 3) else "FFFFFF")
        set_cell_margins(c_v, top=36, bottom=36, left=40, right=40)
        pv = c_v.paragraphs[0]; pv.alignment = WD_ALIGN_PARAGRAPH.CENTER; pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(strip_vals[j])
        rv.font.name = "Calibri"; rv.font.size = Pt(8.8 if j < 4 else 8.0); rv.font.bold = True
        rv.font.color.rgb = GREEN_RGB if j in (0, 3) else NAVY_RGB

    # 4 Quantified Executive Investment Bullets on Tear Sheet
    p_hd = doc.add_paragraph()
    p_hd.paragraph_format.space_before = Pt(5); p_hd.paragraph_format.space_after = Pt(2)
    r_hd = p_hd.add_run("INVESTMENT SUMMARY — INITIATING WITH BUY RATING & $277.00 12-MONTH PRICE TARGET")
    r_hd.font.name = "Calibri"; r_hd.font.size = Pt(9.5); r_hd.font.bold = True; r_hd.font.color.rgb = NAVY_RGB

    tear_bullets = [
        "**Attractive Post-Pullback Entry Point (-37.5% Off 52W High):** We initiate coverage on Constellation Energy (NASDAQ: CEG) with a **BUY** rating and **$277.00** 12-month target (+16.3% price upside; +17.1% total return), blending 70% DCF (WACC 8.70%, g 3.00%, Exit 12.5x; PGM $253.70 / Exit $289.29) and 30% Peer Comps (11.5x EV/FY27E Adj. EBITDA $307.42 / 19.5x FY27E Adj. P/E $271.67). At $238.10, CEG trades at just **9.3x Pro Forma EV/FY27E Adjusted EBITDA** and **17.1x FY27E Adj. EPS ($13.93)** — below both regulated nuclear utilities (18.4x P/E) and IPP EV/EBITDA peers (9.5x).",
        "**Calpine Closed & All Antitrust Divestitures Completed ($5.86B Gross Cash):** CEG closed its $21.8B equity Calpine acquisition on Jan 7, 2026 and completed all DOJ/FERC divestitures on Oct 14 ($860M Brazos Valley) and **Nov 25, 2026 ($5.0B 4.4 GW PJM gas to LS Power)** — yielding ~$5.2B estimated net after-tax proceeds to slash short-term debt, drive Net Debt/Adj. EBITDA down to **1.73x (YE26E) → 0.90x (FY30E)**, and accelerate share repurchases ($3.0B executed in 9M 2026).",
        "**>8.5 GW of Multi-Decade Hyperscaler & AI Nuclear Contracts:** CEG signed 20-year PPAs with **Microsoft** (835 MW Crane restart, accelerated to 2027, NRC FONSI Sept 2026), **Meta** (1,121 MW Clinton, Jun 2027), **Amazon** (690 MW Calvert Cliffs + 190 MW uprate, Sep 2026), **Google** (890 MW PJM uprates + 2,700 MW 15Y load-following, Oct 2026), **CyrusOne** (1,160 MW TX), **Peak+** (270 MW), and **Walmart** (176 MW), lifting contracted clean baseload output to **60 TWh (2029) and 91 TWh (~45% of nuclear fleet) by 2032** — backed by **$6.0B in UST+37.5 bps DOE loans**.",
        "**PJM Capacity Cap Scarcity + IRA Section 45U Downside Put:** Three consecutive PJM capacity auctions cleared at the FERC cap ($329.17, $333.44, $325.00/MW-day through 2028/29), while the July 2025 OBBBA preserved **Section 45U Nuclear PTCs** through 2032. Bear ($168, -29.4%) vs. Bull ($371, +55.8%) offers **1.90x risk/reward skew**.",
    ]
    for b in tear_bullets:
        add_bullet_p(doc, b, bullet_char="■ ", space_after=1.6, size=7.8)

    # Figure 1 Stock Chart (Compact height so entire Tear Sheet fits 100% cleanly on Page 1!)
    p_fig1 = doc.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(2); p_fig1.paragraph_format.space_after = Pt(0.5)
    p_fig1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.05))

    p_f1c = doc.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_after = Pt(2)
    rf1 = p_f1c.add_run("Figure 1: CEG 1-Year Share Price vs. S&P 500 & XLU (Close: Nov 27, 2026 = $238.10; 12M Target = $277.00)")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.2); rf1.font.italic = True; rf1.font.color.rgb = MUTED_RGB

    def fmt_usd0(v: float) -> str:
        return f"(${abs(v):,.0f})" if v < -0.5 else f"${v:,.0f}"

    # Compact Financial Summary Table on Page 1 (8 concise single-line rows -> fits 100% on Page 1!)
    cols_idx = [2, 3, 4, 6, 7, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E..FY30E
    fin_hdr = ["Financial Summary ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fin_rows = [
        ["Operating Revenues"] + [fmt_usd0(ws_is.cell(6, c).value) for c in cols_idx],
        ["RNF / Gross Profit"] + [fmt_usd0(ws_is.cell(9, c).value) for c in cols_idx],
        ["GAAP EBIT"] + [fmt_usd0(ws_is.cell(17, c).value) for c in cols_idx],
        ["Adjusted EBITDA"] + [fmt_usd0(ws_is.cell(37, c).value) for c in cols_idx],
        ["GAAP Diluted EPS"] + [f"${ws_is.cell(28, c).value:,.2f}" for c in cols_idx],
        ["Adjusted EPS ($/sh)"] + [f"${ws_is.cell(36, c).value:,.2f}" for c in cols_idx],
        ["GAAP FCF"] + [fmt_usd0(ws_cf.cell(32, c).value) for c in cols_idx],
        ["FCFBG (Non-GAAP)"] + [fmt_usd0(ws_cf.cell(35, c).value) for c in cols_idx],
        ["Net Debt / Adj. EBITDA"] + [f"{ws_bs.cell(44, c).value:.2f}x" for c in cols_idx],
    ]
    tbl_p1 = add_styled_table(
        doc, fin_hdr, fin_rows, font_size=7.0, highlight_rows={5, 7}, right_align_from=1,
        col_widths=[1.68, 0.69, 0.69, 0.69, 0.69, 0.69, 0.69, 0.69, 0.69]
    )
    tbl_p1._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    w_dxa = [2420] + [994] * 8
    for row in tbl_p1.rows:
        for j, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(w_dxa[j]))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)
            set_cell_margins(cell, top=16, bottom=16, left=30, right=30)

    doc.add_page_break()

    # =========================================================================
    # BODY PART I: COMPANY RESEARCH, CALPINE INTEGRATION & INDUSTRY (TASK 1 PROSE + CHARTS)
    # =========================================================================
    res_text = RES_MD.read_text()
    # Split Research Document by major `## ` sections to interleave Task 4 charts naturally!
    res_sections = re.split(r"(?=^## )", res_text, flags=re.MULTILINE)
    fig_counter = 2

    chart_map_res = {
        "1. Company Overview": [
            ("chart_09_fleet_capacity_transformation.png", "Generation Fleet Capacity Bridge: Calpine Acquisition, LS Power Divestitures & Nuclear Uprates (GW)"),
            ("chart_11_hyperscaler_ppa_pipeline.png", "Disclosed Hyperscaler & Large-Load Long-Term Agreements (>7.8 GW Announced Through Nov 2026)"),
        ],
        "3. Business Model": [
            ("chart_03_revenue_by_segment.png", "Operating Revenues by Reportable Segment (FY2023A – FY2030E, Base Case)"),
            ("chart_04_revenue_by_geography.png", "Geographic & ISO/RTO Revenue Footprint Evolution (FY2023A – FY2030E)"),
            ("chart_10_generation_mix_twh.png", "Consolidated Electric Supply Mix by Generation Source (TWh, FY2023A – FY2030E)"),
        ],
        "4. Industry Landscape": [
            ("chart_12_pjm_capacity_auction_surge.png", "PJM Base Residual Auction (BRA) Capacity Clearing Prices (2022/23 – 2028/29)"),
            ("chart_13_contracted_nuclear_ramp.png", "Long-Term Contracted Clean Baseload Nuclear Output Ramp (2025A – 2032E)"),
            ("chart_14_section_45u_payoff_profile.png", "Asymmetric Nuclear Economics: IRA Section 45U PTC Floor (Preserved by OBBBA) + Uncapped Upside"),
        ],
        "6. Financial Performance": [
            ("chart_05_rnf_and_margin_trajectory.png", "RNF (Gross Profit), GAAP EBIT & Structural Margin Expansion (FY2023A – FY2030E)"),
            ("chart_06_ebitda_gaap_vs_adjusted.png", "GAAP EBITDA vs. Adjusted EBITDA Bridge (FY2023A – FY2030E)"),
            ("chart_07_eps_gaap_vs_adjusted.png", "GAAP Diluted EPS vs. Adjusted Operating EPS Trajectory (FY2023A – FY2030E)"),
            ("chart_08_cash_flow_and_fcfbg.png", "Cash Flow Generation: CFO, CapEx, GAAP FCF & FCFBG (FY2025A – FY2030E)"),
            ("chart_15_leverage_and_deleveraging.png", "Post-Calpine De-Leveraging Trajectory via $5.86B LS Power Proceeds & Free Cash Flow"),
            ("chart_16_capital_allocation_share_count.png", "Capital Allocation: Share Repurchases, Dividends & Diluted Share Count (FY2023A – FY2030E)"),
        ],
    }

    for sec_chunk in res_sections:
        if not sec_chunk.strip().startswith("## "):
            continue
        sec_hdr = sec_chunk.splitlines()[0]
        if "Data Sources" in sec_hdr or "Executive Summary" in sec_hdr:
            continue
        render_markdown_sections(doc, sec_chunk)
        for key_prefix, ch_list in chart_map_res.items():
            if key_prefix in sec_hdr:
                for cfn, ccap in ch_list:
                    add_chart(doc, cfn, fig_counter, ccap)
                    fig_counter += 1

    # =========================================================================
    # BODY PART II: FINANCIAL MODEL PROJECTIONS, VALUATION, DCF & COMPS (TASK 3 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    val_text = VAL_MD.read_text()
    val_sections = re.split(r"(?=^## )", val_text, flags=re.MULTILINE)

    chart_map_val = {
        "1. Executive Valuation Thesis": [
            ("chart_32_valuation_football_field.png", "Constellation Energy (CEG) — Valuation Football Field Summary ($/share)"),
        ],
        "4. Discounted Cash Flow": [
            ("chart_28_dcf_sensitivity_heatmap.png", "DCF Perpetuity Growth 2-Way Sensitivity Heatmap (WACC vs. Terminal Growth g)"),
            ("chart_29_dcf_exit_mult_heatmap.png", "DCF Exit Multiple 2-Way Sensitivity Heatmap (WACC vs. Exit EV/GAAP EBITDA)"),
        ],
        "5. Comparable Company Analysis": [
            ("chart_17_peer_valuation_ev_ebitda.png", "Peer Trading Valuation: EV / EBITDA Comparison (CEG Pro Forma FY27E vs. 8 Peers)"),
            ("chart_18_peer_valuation_fwd_pe.png", "Peer Relative Valuation: Forward P/E Comparison (CEG vs. IPPs & Nuclear Utilities)"),
        ],
        "6. Bear / Base / Bull": [
            ("chart_31_scenario_bear_base_bull.png", "Scenario Valuation Analysis: Bear ($168) / Base ($277) / Bull ($371) Risk/Reward Skew"),
        ],
    }

    for sec_chunk in val_sections:
        if not sec_chunk.strip().startswith("## "):
            continue
        sec_hdr = sec_chunk.splitlines()[0]
        render_markdown_sections(doc, sec_chunk)
        for key_prefix, ch_list in chart_map_val.items():
            if key_prefix in sec_hdr:
                for cfn, ccap in ch_list:
                    add_chart(doc, cfn, fig_counter, ccap)
                    fig_counter += 1

    # =========================================================================
    # APPENDIX A: AUDITED 3-STATEMENT MODEL EXTRACTS (BALANCE SHEET & CASH FLOW)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Consolidated Balance Sheet & Cash Flow Statement Extracts (Model Output)")
    add_body_p(
        doc,
        "The summary Balance Sheet and Cash Flow tables below are extracted directly from the LibreOffice-recalculated "
        "workbook (CEG_Financial_Model_2026-11-30.xlsx, Base Case). Every projected balance sheet period balances to "
        "exact $0.00 across Bear, Base, and Bull scenarios, and Ending Unrestricted Cash ties identically to the Cash Flow Statement."
    )

    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_hdr = ["Balance Sheet ($M)"] + [str(ws_bs.cell(5, c).value) for c in bs_cols]
    bs_rows = [
        ["Unrestricted Cash & Equivalents"] + [fmt_usd0(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Restricted Cash & Equivalents"] + [fmt_usd0(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Total Current Assets"] + [fmt_usd0(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_usd0(ws_bs.cell(13, c).value) for c in bs_cols],
        ["Nuclear Decommissioning Trust (NDT)"] + [fmt_usd0(ws_bs.cell(14, c).value) for c in bs_cols],
        ["Goodwill"] + [fmt_usd0(ws_bs.cell(15, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_usd0(ws_bs.cell(17, c).value) for c in bs_cols],
        ["Total Current Liabilities"] + [fmt_usd0(ws_bs.cell(22, c).value) for c in bs_cols],
        ["Long-Term Debt (Noncurrent)"] + [fmt_usd0(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Asset Retirement Obligations (ARO)"] + [fmt_usd0(ws_bs.cell(27, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_usd0(ws_bs.cell(29, c).value) for c in bs_cols],
        ["Total Shareholders' Equity (Parent)"] + [fmt_usd0(ws_bs.cell(34, c).value) for c in bs_cols],
        ["Noncontrolling Interests (NCI)"] + [fmt_usd0(ws_bs.cell(35, c).value) for c in bs_cols],
        ["Total Liabilities & Equity"] + [fmt_usd0(ws_bs.cell(37, c).value) for c in bs_cols],
        ["Total Gross Debt (ST + Curr + LT)"] + [fmt_usd0(ws_bs.cell(41, c).value) for c in bs_cols],
        ["Net Debt (Excl. Restricted & NDT)"] + [fmt_usd0(ws_bs.cell(42, c).value) for c in bs_cols],
        ["Balance Sheet Check ($0.00)"] + [f"${ws_bs.cell(38, c).value:,.2f}" for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, font_size=7.0, highlight_rows={6, 13, 15, 16}, right_align_from=1)

    cf_hdr = ["Cash Flow Statement ($M)"] + [str(ws_cf.cell(5, c).value) for c in bs_cols]
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_usd0(ws_cf.cell(6, c).value) for c in bs_cols],
        ["Total D&A & Accretion (incl. Fuel)"] + [fmt_usd0(ws_cf.cell(7, c).value) for c in bs_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_usd0(ws_cf.cell(11, c).value) for c in bs_cols],
        ["Capital Expenditures (Total)"] + [fmt_usd0(ws_cf.cell(14, c).value) for c in bs_cols],
        ["Acquisitions & Divestitures, Net"] + [fmt_usd0(ws_cf.cell(16, c).value) for c in bs_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_usd0(ws_cf.cell(18, c).value) for c in bs_cols],
        ["Net Debt Issuances / (Repayments)"] + [fmt_usd0(ws_cf.cell(21, c).value) for c in bs_cols],
        ["Dividends Paid on Common Stock"] + [fmt_usd0(ws_cf.cell(22, c).value) for c in bs_cols],
        ["Common Stock Repurchases"] + [fmt_usd0(ws_cf.cell(23, c).value) for c in bs_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_usd0(ws_cf.cell(25, c).value) for c in bs_cols],
        ["Ending Unrestricted Cash"] + [fmt_usd0(ws_cf.cell(29, c).value) for c in bs_cols],
        ["GAAP Free Cash Flow (CFO - CapEx)"] + [fmt_usd0(ws_cf.cell(32, c).value) for c in bs_cols],
        ["FCFBG (Non-GAAP, Ex-Growth CapEx)"] + [fmt_usd0(ws_cf.cell(35, c).value) for c in bs_cols],
    ]
    add_styled_table(doc, cf_hdr, cf_rows, font_size=7.0, highlight_rows={2, 11, 12}, right_align_from=1)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES + DISCLOSURES & DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary Filings Log")
    for sec_chunk in res_sections:
        if sec_chunk.strip().startswith("## 8. Data Sources"):
            # Render bullets without duplicating heading
            body_only = "\n".join(sec_chunk.splitlines()[1:])
            render_markdown_sections(doc, body_only)

    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Research Status — Not Investment Advice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved by a supervisory analyst or compliance officer, has not been published externally, and does not constitute a personal recommendation, solicitation, or offer to buy or sell any security, including Constellation Energy Corporation (NASDAQ: CEG).",
        "**Analyst Attribution & Review Sign-Off:** Prepared for internal institutional review by `[ANALYST NAME — REVIEW REQUIRED]`. All forward-looking estimates, WACC parameters, terminal assumptions, divestiture tax estimates, and valuation weights represent explicit analytical judgments tagged `[ASSUMPTION]` in the accompanying model and require human analyst verification prior to any investment committee presentation.",
        "**Standardized Rating Scale:** Ratings follow the internal three-tier absolute return framework over a 12-month investment horizon: **BUY** (`>= +15%` implied price return), **HOLD** (`-10%` to `+15%`), and **SELL** (`<= -10%`). Constellation Energy's `$277.00` target price implies `+16.3%` price return (`+17.1%` total return) from the November 27, 2026 close of `$238.10`, mapping to **BUY**.",
        "**GAAP vs. Non-GAAP Reconciliation & Risk Disclosure:** Historical GAAP financials are extracted directly from SEC EDGAR Form 10-K and Form 10-Q filings (CIK `0001868275`) and verified programmatically against XBRL ground truth. Non-GAAP metrics (Adjusted Operating Earnings, Adjusted EBITDA, FCFBG) are presented strictly alongside and explicitly separated from GAAP measures. Past performance is not indicative of future results; equity investments in independent power producers carry material commodity, regulatory, nuclear operational, interest-rate, and capital-market risks.",
    ]
    for d in disclaimers:
        add_body_p(doc, d, space_after=4.0, size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {fig_counter - 1} embedded figures!")


if __name__ == "__main__":
    build_report()
