#!/usr/bin/env python3
"""
Task 5: Institutional Initiation Report Assembler (.docx) for Siemens Healthineers AG (SHL.DE / SMMNY)
Reads:
  - Audited/recalculated Excel model: SMMNY_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 1 Company Research Document: SMMNY_Research_Document_2026-11-30.md
  - Task 3 Valuation Analysis: SMMNY_Valuation_Analysis_2026-11-30.md
  - Living Thesis: thesis.md
  - Task 4 23 Charts (300 DPI PNGs) in reports/charts/
Writes:
  - research/companies/SMMNY/reports/SMMNY_Initiation_Report_2026-11-30.docx
Zero raw markdown tokens (#, **, `, etc.) left in rendered Word prose!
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

ROOT = Path("/home/antigravity/edipal/equity-research")
BASE = ROOT / "research/companies/SMMNY"
MODEL_PATH = BASE / "models/SMMNY_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE / "reports/SMMNY_Research_Document_2026-11-30.md"
VALUATION_MD = BASE / "reports/SMMNY_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BASE / "thesis.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/SMMNY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
GREY_TXT = RGBColor(0x59, 0x59, 0x59)
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF", outer=False) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="{"single" if outer else "none"}" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="{"single" if outer else "none"}" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_no_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True
    )
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_field(run, instr_text: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instr_text} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse markdown inline bold (**...**), italic (*...*), backticks (`...`), and links ([lbl](url)) cleanly."""
    # First replace markdown links [label](url) with plain label (full hyperlinks appear in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove inline backticks cleanly
    text = text.replace("`", "")
    # Split by **bold** tokens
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
            # Handle *italic* inside non-bold spans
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


def add_heading_1(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.color.rgb = NAVY_RGB
    p.style = doc.styles["Heading 1"]
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(13)
        run.font.color.rgb = NAVY_RGB
        run.bold = True


def add_heading_2(doc: Document, title: str) -> None:
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.color.rgb = NAVY_RGB


def add_heading_3(doc: Document, title: str) -> None:
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, symbol: str = "•", font_size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{symbol} ")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption.replace("`", ""))
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source.replace('`', '')}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_TXT


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    source_note: str | None = None,
    col_widths: list[float] | None = None,
    cell_pad: int = 42,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=max(cell_pad, 36), bottom=max(cell_pad, 36), left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source_note.replace('`', '')}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_TXT


def render_markdown_section(doc: Document, md_text: str, section_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word styles (zero raw markdown)."""
    section_charts = section_charts or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line or line.strip() == "---":
            i += 1
            continue
        # Skip markdown table
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            b_rows, hl_rows = set(), set()
            for r_idx, tl in enumerate(tbl_lines[2:]):
                cols = [c.strip() for c in tl.strip("|").split("|")]
                if len(cols) < len(hdrs):
                    cols += [""] * (len(hdrs) - len(cols))
                if any("**" in c for c in cols[:2]):
                    b_rows.add(r_idx)
                if any(k in cols[0] for k in ["Total", "Blended", "Probability-Weighted", "Median", "Siemens Healthineers", "Synergetic Core Subtotal"]):
                    hl_rows.add(r_idx)
                data_rows.append(cols[:len(hdrs)])
            add_styled_table(doc, hdrs, data_rows, bold_rows=b_rows, highlight_rows=hl_rows, font_size=8.0)
            continue

        if line.startswith("## "):
            title = line[3:].strip()
            add_heading_2(doc, title)
            if title in section_charts:
                fn, cap, src = section_charts[title]
                add_chart(doc, fn, cap, src)
        elif line.startswith("### "):
            add_heading_3(doc, line[4:].strip())
        elif line.startswith("#### "):
            add_heading_3(doc, line[5:].strip())
        elif re.match(r"^[-*•]\s+", line.strip()):
            add_bullet(doc, re.sub(r"^[-*•]\s+", "", line.strip()))
        elif re.match(r"^\d+\.\s+", line.strip()):
            add_bullet(doc, line.strip(), symbol="▪")
        else:
            # Merge consecutive prose lines
            para_lines = [line.strip()]
            while i + 1 < len(lines):
                nxt = lines[i + 1].strip()
                if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith("---") or re.match(r"^[-*•]\s+", nxt) or re.match(r"^\d+\.\s+", nxt):
                    break
                para_lines.append(nxt)
                i += 1
            text = " ".join(para_lines)
            if text.startswith("*") and text.endswith("*") and not text.startswith("**"):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(5)
                r = p.add_run(text.replace("*", "").replace("`", ""))
                r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.color.rgb = GREY_TXT
            else:
                add_body(doc, text)
        i += 1


def extract_md_sections(md_text: str, start_prefix: str, stop_prefix: str | None = None) -> str:
    idx = md_text.find(start_prefix)
    if idx == -1:
        return ""
    if stop_prefix:
        end = md_text.find(stop_prefix, idx + len(start_prefix))
        return md_text[idx:end] if end != -1 else md_text[idx:]
    return md_text[idx:]


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    # Configure margins (US Letter 8.5 x 11, 0.7" margins -> 7.1" usable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("SIEMENS HEALTHINEERS AG (XETRA: SHL.DE / OTCMKTS: SMMNY) | INITIATING COVERAGE | 2026-11-30")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = GREY_TXT

        # Running footer (Pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = GREY_TXT
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_TXT
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = GREY_TXT
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = GREY_TXT
        add_field(r_np, "NUMPAGES")

        # First-page footer
        ffp = sec.first_page_footer.paragraphs[0]
        ffp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = ffp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Page 1")
        ffr.font.name = "Calibri"; ffr.font.size = Pt(8.0); ffr.font.color.rgb = RED_RGB; ffr.bold = True

    # Default Normal style = Calibri 9.5pt
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # Pull exact headline numbers from Excel
    px_eur = float(ws_val["C6"].value)
    px_adr = float(ws_val["D6"].value)
    tgt_eur = float(ws_val["C8"].value)
    tgt_raw = float(ws_val["C7"].value)
    tgt_adr = float(ws_val["D8"].value)
    ret_pct = float(ws_val["C9"].value) * 100
    tot_ret = float(ws_val["C10"].value) * 100
    rating = str(ws_val["C11"].value)
    mcap_b = float(ws_val["G7"].value) / 1000
    ev_b = float(ws_val["G8"].value) / 1000
    fx = float(ws_dcf["G5"].value)
    wacc_pct = float(ws_wacc["C27"].value) * 100

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (INSTITUTIONAL FRONT PAGE)
    # =========================================================================
    # Prominent Draft Banner
    ban_tbl = doc.add_table(rows=2, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(ban_tbl)
    c0 = ban_tbl.rows[0].cells[0]
    set_cell_bg(c0, "C00000")
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(9.0); r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c1 = ban_tbl.rows[1].cells[0]
    set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c1, top=65, bottom=65, left=100, right=100)
    p1 = c1.paragraphs[0]; p1.paragraph_format.space_after = Pt(1)
    r1 = p1.add_run("INITIATING COVERAGE  |  Siemens Healthineers AG (XETRA: SHL.DE / OTCMKTS: SMMNY)")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(13.5); r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1b = c1.add_paragraph(); p1b.paragraph_format.space_before = Pt(0); p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Global MedTech & Diagnostic Imaging  |  Non-SEC German DAX-40 Issuer (Audited IFRS, EUR)  |  Report Date: November 30, 2026")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.8); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top 2-Column Layout: Left Rating & Analyst Box (3.2") | Right Figure 1 Chart (3.9")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_no_borders(top_tbl)
    left_c, right_c = top_tbl.rows[0].cells
    left_c.width = Inches(3.25)
    right_c.width = Inches(3.85)
    set_cell_margins(left_c, top=40, bottom=20, left=0, right=60)
    set_cell_margins(right_c, top=40, bottom=20, left=40, right=0)

    # Inner Rating Box Table inside left_c
    rbox = left_c.add_table(rows=11, cols=2)
    set_table_borders(rbox, outer=True)
    rbox_rows = [
        ("Rating (Buy >= +15%)", f"{rating.upper()}"),
        ("Price (2026-11-27, SHL.DE)", f"€{px_eur:.2f}"),
        ("ADR Price (SMMNY, 2:1 USD)", f"${px_adr:.2f}"),
        ("12M Target (SHL.DE EUR)", f"€{tgt_eur:.2f} (Raw €{tgt_raw:.2f})"),
        ("12M Target (SMMNY USD ADR)", f"${tgt_adr:.2f} (@ {fx:.4f})"),
        ("Implied 12M Return", f"+{ret_pct:.1f}% (+{tot_ret:.1f}% Tot.)"),
        ("52-Week Range (SHL / ADR)", "€32.81–€46.15 / $19.20–$27.46"),
        ("Market Cap (Diluted)", f"€{mcap_b:.1f}B (${mcap_b*fx:.1f}B)"),
        ("Enterprise Value (incl. Siem.)", f"€{ev_b:.1f}B (${ev_b*fx:.1f}B)"),
        ("Dividend Yield / WACC", f"2.3% (€1.00) / {wacc_pct:.2f}%"),
        ("Review Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx, (k, v) in enumerate(rbox_rows):
        row = rbox.rows[idx]
        bg = NAVY_HEX if idx == 0 else (TOTAL_HEX if idx in (3, 4, 5) else (ZEBRA_HEX if idx % 2 == 1 else "FFFFFF"))
        for col_i, txt in enumerate([k, v]):
            cell = row.cells[col_i]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=20, bottom=20, left=48, right=48)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if col_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(7.8 if idx < 10 else 7.1)
            r.bold = (idx in (0, 3, 4, 5) or col_i == 1)
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF) if idx == 0 else (NAVY_RGB if idx in (3, 4, 5) else DARK_RGB)

    # Right cell: Figure 1 Stock Chart
    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_before = Pt(0); rp0.paragraph_format.space_after = Pt(2)
    rr0 = rp0.add_run("Figure 1 — SHL.DE 24M Performance vs. DAX (EUR)")
    rr0.bold = True; rr0.font.name = "Calibri"; rr0.font.size = Pt(8.3); rr0.font.color.rgb = NAVY_RGB
    rp1 = right_c.add_paragraph()
    rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.52))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Source: Yahoo Finance (yfinance) closes through 2026-11-27; draft target.")
    rr2.italic = True; rr2.font.name = "Calibri"; rr2.font.size = Pt(7.0); rr2.font.color.rgb = GREY_TXT

    # Section Thesis Bar on Page 1
    bar_p = doc.add_paragraph()
    bar_p.paragraph_format.space_before = Pt(3); bar_p.paragraph_format.space_after = Pt(3)
    pPr = bar_p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUBHDR_HEX}"/>'))
    br = bar_p.add_run("  INITIATING COVERAGE — BUY (€51.50 / $28.30 ADR) | SYNERGETIC CORE MOAT MEETS 2027–2028 DE-CONGLOMERATION CATALYSTS")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(8.9); br.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating at Buy with €51.50 SHL.DE / $28.30 SMMNY (2:1 ADR) 12M Target (+18.3% Price Upside; +20.6% Total Return).** At €43.53 (13.9x LTM IFRS EBITDA, €61.1B EV), Siemens Healthineers trades at a 20.3% discount to our 10-peer Global MedTech & Diagnostics median (17.5x) despite global #1 franchises in Imaging (38% share, 23.1% Adj. EBIT margin) and Varian Radiation Oncology (>60% share, 16.9% margin). We model 5.9% FY26–31E revenue CAGR and +350 bps IFRS EBIT margin expansion to 17.0% (18.2% Adj. EBIT) as transient FY27 separation charges roll off [ASSUMPTION].",
        "**Twin Structural Catalysts Unlocking Free Float & Pure-Play Re-Rating (Feb 2027 – Mid-CY2028).** Parent Siemens AG finalized terms on Nov 12, 2026 to distribute 34.1% of Healthineers (~385M shares; 1 SHL share per 2 Siemens shares) via direct spin-off pending Feb 2027 AGM votes, doubling free float from ~33% to ~67%, rebranding the company to 'Healthineers', and upgrading Supervisory Board independence. Concurrently, management formally initiated the carve-out of 'Olyrian Diagnostics' (Nov 5, 2026; standalone by mid-CY2028) under CFO Jochen Schmitz, isolating the high-margin Synergetic Core (83% of sales, targeting 6%–9% annual growth).",
        "**Widening Technology Moat Across Photon-Counting CT, DryCool MRI, Varian Accela & Value Partnerships.** Backed by ~€2.0B annual R&D (8.3% of sales), Healthineers expanded its clinical photon-counting CT monopoly with the RSNA 2026 premiere of NAEOTOM Alpha.Pure (Nov 30, 2026), reached ~50% DryCool helium-free MRI penetration, unveiled Varian's NeoArc-powered Accela radiation platform, and scaled to 222 multi-year Value Partnerships (>€6B backlog; 1.14x FY26 equipment book-to-bill; ~58% consolidated recurring revenue).",
        "**Conservative Balance-Sheet & Refinancing Rigor with 2.6:1 Bull/Bear Valuation Skew.** Our EUR Gross-Cap WACC (7.30%) and EV bridge strictly capture all €14,738M of gross financial debt (incl. €13.8B Siemens Group intercompany loans), embed standalone Moody's A3 bond refinancing spreads (4.20% Kd vs. 2.2% legacy Siemens loans), expense Share-Based Compensation (€134M–€160M/yr) in UFCF, and deduct leased-equipment CapEx (€251M–€314M/yr). Our blended target (50% DCF Perp €51.74 / 25% DCF Exit €54.63 / 25% Comps €48.70) aligns closely with our probability-weighted expected value (€51.90; Bear €32.50 vs. Bull €72.50).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", font_size=7.9, space_after=1.8)

    # Bottom Page 1 Summary Financial Table (FY24A-FY28E, Columns C..G in IS = cols 3..7)
    p1_hdr = ["Financial & Valuation Summary (€M, IFRS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    cols_p1 = [3, 4, 5, 6, 7]
    def gval(ws, r, c): return float(ws.cell(r, c).value)
    p1_rows = [
        ["Revenue (€M)"] + [f"{gval(ws_is, 4, c):,.0f}" for c in cols_p1],
        ["Revenue Growth (YoY %)"] + [f"{gval(ws_is, 5, c)*100:.1f}%" for c in cols_p1],
        ["IFRS Gross Margin (%)"] + [f"{gval(ws_is, 8, c)*100:.1f}%" for c in cols_p1],
        ["IFRS EBITDA (€M, SBC Expensed)"] + [f"{gval(ws_is, 33, c):,.0f}" for c in cols_p1],
        ["IFRS EBITDA Margin (%)"] + [f"{gval(ws_is, 34, c)*100:.1f}%" for c in cols_p1],
        ["IFRS / Adj. EBIT Margin (%)"] + [f"{gval(ws_is, 15, c)*100:.1f}% / {gval(ws_is, 39, c)*100:.1f}%" for c in cols_p1],
        ["IFRS Diluted / Adj. EPS (€)"] + [f"€{gval(ws_is, 29, c):.2f} / €{gval(ws_is, 40, c):.2f}" for c in cols_p1],
        ["Management FCF (€M)"] + [f"{gval(ws_cf, 20, c):,.0f}" for c in cols_p1],
        ["EV / Revenue (x) @ €43.53"] + [f"{(ev_b*1000)/gval(ws_is, 4, c):.2f}x" for c in cols_p1],
        ["EV / IFRS EBITDA (x) @ €43.53"] + [f"{(ev_b*1000)/gval(ws_is, 33, c):.1f}x" for c in cols_p1],
        ["P / E (IFRS / Adj. Basic)"] + [f"{px_eur/gval(ws_is, 29, c):.1f}x / {px_eur/gval(ws_is, 40, c):.1f}x" for c in cols_p1],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        bold_rows={0, 3, 6, 9}, highlight_rows={0, 9}, font_size=7.4, cell_pad=22,
        col_widths=[2.25, 0.97, 0.97, 0.97, 0.97, 0.97],
        source_note="Audited AR 2024 & AR 2026 (A = Actual); FY27E–FY28E Base Case draft estimates [ASSUMPTION] from SMMNY_Financial_Model_2026-11-30.xlsx. FY27E IFRS EBIT includes ~€600M one-time deconsolidation/carve-out costs."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_after = Pt(2)
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"; toc_run.font.size = Pt(9.0)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    toc_rows = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating, Dual-Listing Targets (SHL.DE / SMMNY) & Summary Financials", "Page 1"],
        ["Section 1", "Investment Thesis, Catalysts & Key Risks (4 Pillars, Siemens AG Spin-Off, Olyrian Carve-Out & 12-Risk Register)", "Page 3"],
        ["Section 2", "Company Overview & Industry Landscape (Company 101: History, Governance, Products, GTM, Competition & TAM)", "Page 7"],
        ["Section 3", "Financial Analysis & 5-Year Model Projections (Revenue Bridge, Margins, Cash Flow, Intercompany Debt & Refinancing)", "Page 19"],
        ["Section 4", "Scenario Analysis — Bear / Base / Bull Financial & Valuation Cases (20% / 60% / 20% Probability Weighting)", "Page 24"],
        ["Section 5", "Multi-Methodology Valuation Analysis (Gross-Cap EUR WACC, DCF Perp/Exit, 5x5 Sensitivities & Global Comps)", "Page 25"],
        ["Appendix A", "Extended Financial Statements & Model Schedules (FY2023A–FY2031E IS, CF, BS & Key Ratios)", "Page 33"],
        ["Appendix B", "Primary Data Sources, Filings & Market Feed Log (Audited IFRS Annual Reports, Q4 FY26 & Siemens AG Releases)", "Page 36"],
        ["Appendix C", "Mandatory Disclosures, Draft Review Status & Non-SEC German DAX-40 / 2:1 ADR Notes", "Page 36"],
    ]
    add_styled_table(
        doc,
        ["Section", "Report Contents", "Page"],
        toc_rows,
        bold_rows={0, 1, 4, 5},
        highlight_rows={5},
        font_size=8.6,
        col_widths=[1.10, 5.15, 0.85],
        cell_pad=48,
        source_note="Page references correspond to the 36-page PDF export; Word TOC field above auto-updates in Microsoft Word (F9)."
    )
    add_body(doc, "List of Embedded Exhibits (23 Figures @ 300 DPI): Figure 1 (SHL.DE 24M vs. DAX) · Figure 2 (Revenue & YoY Growth) · Figure 3 (Segment Revenue Mix) · Figure 4 (Geographic Revenue Mix incl. China) · Figure 5 (Segment Adjusted EBIT Margins) · Figure 6 (Strategic Timeline 2018–2028) · Figure 7 (Recurring Revenue & Book-to-Bill) · Figure 8 (Market Share Leadership) · Figure 9 (TAM & Growth Matrix) · Figure 10 (Profitability Margin Trajectory) · Figure 11 (IFRS vs. Adjusted EBIT Bridge) · Figure 12 (IFRS vs. Adjusted EPS Trajectory) · Figure 13 (Operating Cash Flow, CapEx & FCF) · Figure 14 (Working Capital Days) · Figure 15 (Gross Debt, Cash & Net Leverage) · Figure 16 (Debt Maturity & Refinancing Profile) · Figure 17 (R&D Intensity & Innovation Moat) · Figure 18 (Ownership & Free-Float Transformation) · Figure 19 (Scenario Revenue & EBITDA Paths) · Figure 20 (Valuation Football Field) · Figure 21 (5x5 DCF Sensitivity Heatmap) · Figure 22 (Global MedTech Peer Comps Scatter) · Figure 23 (Bear / Base / Bull Price Targets).", font_size=8.6, space_after=4.0)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "1. INVESTMENT THESIS, CATALYSTS & KEY RISKS")
    thesis_txt = THESIS_MD.read_text(encoding="utf-8")
    thesis_body = extract_md_sections(thesis_txt, "## 1. CORE INVESTMENT THESIS")
    render_markdown_section(doc, thesis_body)
    add_chart(doc, "chart_27_ownership_free_float_transformation.png",
              "Figure 18 — Ownership & Free-Float Transformation via Siemens AG 34.1% Direct Spin-Off",
              "Siemens AG Q4 FY2026 Release (Nov 12, 2026: 1 SHL share per 2 Siemens shares); Healthineers filings.")

    # Pull Risk Assessment from Task 1 directly into Section 1 as well? Or keep Section 1 concise & put full 12-risk register right here!
    research_txt = RESEARCH_MD.read_text(encoding="utf-8")
    risks_sec = extract_md_sections(research_txt, "## 9. RISK ASSESSMENT", "## 10. DATA SOURCES")
    render_markdown_section(doc, risks_sec)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "2. COMPANY OVERVIEW & INDUSTRY LANDSCAPE (COMPANY 101)")
    comp101_txt = extract_md_sections(research_txt, "## 1. COMPANY OVERVIEW", "## 9. RISK ASSESSMENT")
    comp101_charts = {
        "1. COMPANY OVERVIEW": ("chart_05_segment_ebit_margin_comparison.png",
                                "Figure 5 — Segment Adjusted EBIT Margin Divergence (FY2025A vs. FY2026A)",
                                "Q4 FY2026 Earnings Release (p. 6) & Annual Report 2026 Note 29."),
        "2. COMPANY HISTORY & STRATEGIC TRANSFORMATION": ("chart_06_milestones_timeline.png",
                                                          "Figure 6 — Strategic Evolution & 2026–2028 Catalysts Timeline",
                                                          "Siemens Healthineers Annual Reports 2018–2026; Q4 FY2026 Release; Siemens AG Nov 12, 2026 Release."),
        "5. CUSTOMERS, RECURRING REVENUE & GO-TO-MARKET": ("chart_08_recurring_revenue_value_partnerships.png",
                                                           "Figure 7 — Recurring Revenue Quality & Sustained >1.1x Book-to-Bill",
                                                           "CMD 2025 Presentation (Slide 44), AR 2024 p. 15, Q4 FY2026 Release (p. 6)."),
        "7. COMPETITIVE LANDSCAPE": ("chart_16_competitive_positioning_matrix.png",
                                     "Figure 14 — Portfolio Positioning Matrix: Market Share vs. FY2026 Adj. EBIT Margin",
                                     "CMD 2025 Slide 6 & Q4 FY2026 Earnings Release p. 6."),
        "8. MARKET OPPORTUNITY (TAM)": ("chart_15_tam_evolution.png",
                                        "Figure 13 — ~€83B Global MedTech & IVD TAM & Healthineers Market Capture",
                                        "Triangulated from CMD 2025 disclosed market shares (Slide 6) & AR 2026 segment revenues [ASSUMPTION]."),
    }
    render_markdown_section(doc, comp101_txt, section_charts=comp101_charts)
    add_chart(doc, "chart_17_market_share_gains.png",
              "Figure 15 — Sustained Global Market Share Gains Since 2018 IPO & 2021 Varian Closing",
              "Siemens Healthineers Capital Markets Day 2025 Presentation (Slides 6–7).")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & DEBT REFINANCING
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & BALANCE SHEET")

    add_heading_2(doc, "3.1 Historical & Projected Revenue Build (Segment & Geography)")
    add_body(doc, "Audited FY2026 IFRS revenue reached €23,630 million (+1.1% nominal, +4.0% comparable vs. FY2025 €23,375 million), anchored by +6.1% comparable growth across the Synergetic Core (Imaging €12,506M +6.1% comp.; Precision Therapy €7,023M +6.1% comp., including Varian €4,263M +8.3% comp.) offsetting Diagnostics' -4.8% China VBP contraction (€4,029M). For FY2027E, our Base Case models +4.6% consolidated growth to €24,707 million — squarely inside management's 4.0%–5.0% guidance (absorbing ~70 bps dilution from discontinuing General Imaging Ultrasound) — before accelerating to 6.0%–6.5% annually across FY2028E–FY2030E (5.9% FY26–31E CAGR, aligned with CMD 2025's 5%–7% group target) [ASSUMPTION].")

    yrs_all = [ws_is.cell(3, c).value.replace("FY20", "FY") for c in range(2, 11)]
    seg_tbl_rows = [
        ["Imaging (ex-Ultrasound)"] + [f"{gval(ws_rev, 5, c):,.0f}" for c in range(2, 11)],
        ["Varian (Precision Therapy)"] + [f"{gval(ws_rev, 7, c):,.0f}" for c in range(2, 11)],
        ["Adv. Therapies & Ultrasound (PT)"] + [f"{gval(ws_rev, 9, c):,.0f}" for c in range(2, 11)],
        ["Subtotal: Synergetic Core"] + [f"{gval(ws_rev, 13, c):,.0f}" for c in range(2, 11)],
        ["Diagnostics (Olyrian)"] + [f"{gval(ws_rev, 15, c):,.0f}" for c in range(2, 11)],
        ["Eliminations / Reconciliation"] + [f"{gval(ws_rev, 17, c):,.0f}" for c in range(2, 11)],
        ["Total Consolidated Revenue (€M)"] + [f"{gval(ws_rev, 18, c):,.0f}" for c in range(2, 11)],
        ["YoY Consolidated Growth (%)"] + ["—"] + [f"{gval(ws_rev, 19, c)*100:.1f}%" for c in range(3, 11)],
    ]
    add_styled_table(doc, ["Segment (€M)"] + yrs_all, seg_tbl_rows, bold_rows={3, 6, 7}, highlight_rows={3, 6}, font_size=7.6,
                     source_note="Audited AR 2024 & AR 2026 Note 29 (FY26 3-segment structure); FY27E–FY31E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_02_revenue_growth.png", "Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY2023A–FY2031E)",
              "AR 2024/2026 & SMMNY_Financial_Model_2026-11-30.xlsx (`Income Statement` tab).")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue Mix by Operating Segment (FY2023A–FY2031E)",
              "AR 2024/2026 & SMMNY_Financial_Model_2026-11-30.xlsx (`Revenue Model` tab).")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue Mix by Geography (FY2023A–FY2031E)",
              "AR 2024 p. 15, AR 2026 Note 28 & SMMNY_Financial_Model_2026-11-30.xlsx (`Revenue Model` tab).")

    add_heading_2(doc, "3.2 Margin Bridge, GAAP vs. Non-GAAP Reconciliation & Operating Leverage")
    add_body(doc, "Explicitly separating audited IFRS earnings from Management Adjusted (Non-GAAP) figures is critical to analyzing Siemens Healthineers across its 2027 transition year. In FY2026A, IFRS EBIT of €3,196 million (13.5% margin) trailed Management Adjusted EBIT of €3,823 million (16.2% margin) by €627 million — comprising €342 million of non-cash IFRS 3 PPA intangible amortization (primarily Varian), €122 million of severance, €198 million of restructuring/carve-out preparation, and -€35 million net other items. In FY2027E, management guided ~€1,100 million in total adjustment items (~€600 million one-time Siemens AG deconsolidation, rebranding, Diagnostics carve-out, and Ultrasound exit costs plus ~€500 million ongoing PPA/Diagnostics/severance; Q4 Presentation Slide 28). Consequently, our Base Case models a temporary dip in IFRS EBIT margin to 11.5% (€2,841M) in FY2027E while Management Adjusted Basic EPS lands at €2.30 (exact midpoint of €2.20–€2.40 FY2027 guidance), followed by +550 bps of IFRS EBIT margin expansion to 17.0% (€5,345M) by FY2031E as separation costs vanish, high-margin Imaging/Varian mix rises, and Transform4Future executes [ASSUMPTION]. Share-Based Compensation (€134M in FY2026A growing to €160M by FY2031E) remains strictly expensed in IFRS EBIT, EBITDA, and DCF UFCF.")

    add_chart(doc, "chart_10_gross_margin_trajectory.png", "Figure 8 — IFRS Gross Profit & Gross Margin Expansion (FY2023A–FY2031E)",
              "AR 2024/2026 & SMMNY_Financial_Model_2026-11-30.xlsx (`Income Statement` tab).")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png", "Figure 9 — IFRS EBIT vs. Management Adjusted EBIT & EBITDA Margin Bridge",
              "AR 2024/2026, Q4 FY2026 Slide 28 & SMMNY_Financial_Model_2026-11-30.xlsx.")

    add_heading_2(doc, "3.3 Cash Flow Generation, Leased Equipment CapEx & Working Capital")
    add_body(doc, "Siemens Healthineers is a highly dependable cash compounder, converting 0.87x–0.90x of pre-tax earnings into cash across FY2024–FY2026 and generating €2,446 million of management Free Cash Flow in FY2026 (€3,287M CFO less €842M CapEx; FY2025: €2,714M). Importantly, our institutional cash-flow analysis explicitly tracks €251 million of recurring FY2026 additions to equipment leased to others in operating leases (primarily Atellica reagent-rental analyzers placed inside CFO; FY2025: €313M), deducting both standard CapEx (3.4%–3.6% of sales) and leased-equipment additions (1.0%–1.1% of sales) from DCF Unlevered Free Cash Flow. Modest working capital efficiency gains (DSO 76.8d → 71.5d; DIO 113.7d → 105.0d; DPO 64.3d → 67.0d) support Management FCF expanding from €1,921M in the FY2027E separation trough to €3,738M (11.9% FCF margin) by FY2031E [ASSUMPTION].")

    add_chart(doc, "chart_12_free_cash_flow_conversion.png", "Figure 10 — Operating Cash Flow & Management Free Cash Flow (FY2023A–FY2031E)",
              "AR 2024/2026 & SMMNY_Financial_Model_2026-11-30.xlsx (`Cash Flow Statement` tab).")
    add_chart(doc, "chart_13_operating_metrics_dashboard.png", "Figure 11 — Operating Efficiency, Earnings & Deleveraging Dashboard",
              "AR 2024/2026 & SMMNY_Financial_Model_2026-11-30.xlsx (`Income Statement` & `Balance Sheet` tabs).")
    add_chart(doc, "chart_25_working_capital_cycle.png", "Figure 16 — Working Capital Days Trajectory (DSO / DIO / DPO, FY2023A–FY2031E)",
              "AR 2024/2026 & SMMNY_Financial_Model_2026-11-30.xlsx (`Balance Sheet` tab).")

    add_heading_2(doc, "3.4 Balance Sheet, Siemens Intercompany Debt & Standalone A3 Refinancing")
    add_body(doc, "As of September 30, 2026, audited Total Financial Debt stood at €14,738 million (Annual Report 2026, Note 14, p. 161), consisting of €208 million bank loans, €707 million IFRS 16 lease liabilities, and €13,823 million in intercompany financing liabilities to the Siemens Group (carrying a blended ~2.2% interest rate, ~€12.5B spot loan principal / €11.4B repayment after €682M in FX hedging forward assets). Against €2,542 million of cash, net debt (excl. pensions and FX hedges) stood at €12.2 billion (2.78x IFRS EBITDA; management net debt incl. €333M pensions and netting €682M FX hedges was €11.8B or 2.7x EBITDA, down sharply from 4.2x post-Varian closing). Following the Spring 2027 Siemens AG spin-off, Siemens holds early termination rights requiring Healthineers to refinance its intercompany book in public debt markets. Backed by its standalone Moody's A3 rating, our model explicitly simulates full €13.88B Siemens Group loan settlement in FY2027E replaced by €13.0B in standalone EUR senior bonds (net €875M deleveraging), stepping net financial income to -€420M (matching CFO guidance of -€400M to -€440M) before organic FCF drives Net Debt/EBITDA down to 2.1x in FY2028E (unlocking strategic share buybacks below management's 2.5x threshold) and 0.8x by FY2031E [ASSUMPTION].")

    add_chart(doc, "chart_26_debt_maturity_profile.png", "Figure 17 — Siemens Group Intercompany Loan Maturity Profile (€12.5B Spot / €11.4B Hedged)",
              "Annual Report 2026 Note 14 (p. 160) & Q4 FY2026 Analyst Presentation (Slide 36).")

    # =========================================================================
    # SECTION 4: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "4. SCENARIO ANALYSIS (BEAR / BASE / BULL)")
    add_body(doc, "Our financial model incorporates a single workbook-wide scenario control (`Scenarios!Case` = 1 Bear, 2 Base, 3 Bull) driving all segment revenue, gross margin, R&D, SG&A, CapEx, tax, and terminal valuation assumptions simultaneously, with Balance Sheet Check = 0.00 verified across every year in all three scenarios:")
    scen_audit = json.loads((BASE / "data/scenario_audit_summary.json").read_text())
    sc_rows = [
        ["Bear Case (Case = 1 | 20% Prob.)", f"{scen_audit['Bear']['rev_cagr_5y']*100:.1f}%", f"€{scen_audit['Bear']['fy31_rev']:,.0f}", f"{scen_audit['Bear']['fy31_ebit_m']*100:.1f}%", "2.00% / 11.0x", f"€{scen_audit['Bear']['blended_rounded_eur']:.2f}", f"${scen_audit['Bear']['blended_adr_usd']:.2f}", f"{scen_audit['Bear']['implied_ret']*100:+.1f}%"],
        ["Base Case (Case = 2 | 60% Prob.)", f"{scen_audit['Base']['rev_cagr_5y']*100:.1f}%", f"€{scen_audit['Base']['fy31_rev']:,.0f}", f"{scen_audit['Base']['fy31_ebit_m']*100:.1f}%", "2.50% / 13.0x", f"€{scen_audit['Base']['blended_rounded_eur']:.2f}", f"${scen_audit['Base']['blended_adr_usd']:.2f}", f"{scen_audit['Base']['implied_ret']*100:+.1f}%"],
        ["Bull Case (Case = 3 | 20% Prob.)", f"{scen_audit['Bull']['rev_cagr_5y']*100:.1f}%", f"€{scen_audit['Bull']['fy31_rev']:,.0f}", f"{scen_audit['Bull']['fy31_ebit_m']*100:.1f}%", "3.00% / 15.0x", f"€{scen_audit['Bull']['blended_rounded_eur']:.2f}", f"${scen_audit['Bull']['blended_adr_usd']:.2f}", f"{scen_audit['Bull']['implied_ret']*100:+.1f}%"],
        ["Probability-Weighted Expected Value", "5.7%", "€31,146", "16.9%", "—", f"€{float(ws_val['E28'].value):.2f}", f"${float(ws_val['F28'].value):.2f}", f"{float(ws_val['G28'].value)*100:+.1f}%"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "5Y CAGR", "FY31E Rev", "FY31 EBIT%", "g / Exit", "Target (€)", "Target ($ ADR)", "Return"],
        sc_rows, bold_rows={1, 3}, highlight_rows={1, 3}, font_size=8.0,
        source_note="Audited LibreOffice recalculation across Case 1/2/3 (`SMMNY_Financial_Model_2026-11-30.xlsx`, `Scenarios` & `Valuation Summary` tabs) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_revenue_ebit.png", "Figure 12 — Bear / Base / Bull FY2031E Revenue, EBIT Margin & Target Price Skew",
              "SMMNY_Financial_Model_2026-11-30.xlsx (`Scenarios` & `Valuation Summary` tabs [ASSUMPTION]).")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (TASK 3 + ALL VALUATION CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    val_txt = VALUATION_MD.read_text(encoding="utf-8")
    val_body = extract_md_sections(val_txt, "## 1. EXECUTIVE VALUATION SUMMARY")
    val_charts = {
        "4. DISCOUNTED CASH FLOW (DCF) VALUATION (EOY DISCOUNTING)": (
            "chart_29_dcf_value_bridge_waterfall.png",
            "Figure 20 — DCF Enterprise-to-Equity Valuation Bridge Waterfall (Base Case Perpetuity)",
            "SMMNY_Financial_Model_2026-11-30.xlsx (`DCF` tab; AR 2026 Note 14 Gross Debt €14.7B)."
        ),
        "5. COMPARABLE COMPANY ANALYSIS (10 GLOBAL MEDTECH & DIAGNOSTICS PEERS)": (
            "chart_31_peer_multiples_comparison.png",
            "Figure 22 — Global MedTech & Diagnostics Trading Multiples (LTM EV/EBITDA)",
            "SMMNY_Financial_Model_2026-11-30.xlsx (`Comparable Companies` tab; 2026-11-27 close)."
        ),
        "6. BEAR / BASE / BULL SCENARIO ANALYSIS & PROBABILITY-WEIGHTED VALUE": (
            "chart_32_valuation_football_field.png",
            "Figure 23 — Valuation Football Field (Primary SHL.DE EUR & 2:1 SMMNY USD ADR)",
            "SMMNY_Financial_Model_2026-11-30.xlsx (`Valuation Summary` tab; 2026-11-27 close)."
        ),
    }
    render_markdown_section(doc, val_body, section_charts=val_charts)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 — 5×5 Live DCF Sensitivity Heatmap: EUR WACC × Terminal Growth (SHL.DE €/sh)",
              "SMMNY_Financial_Model_2026-11-30.xlsx (`DCF` tab live SUMPRODUCT matrix; Center = €51.74).")
    add_chart(doc, "chart_30_comps_margin_vs_multiple_scatter.png",
              "Figure 21 — Global MedTech Peers: LTM EBITDA Margin vs. LTM EV/EBITDA Scatter",
              "SMMNY_Financial_Model_2026-11-30.xlsx (`Comparable Companies` tab; 2026-11-27 close).")

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (FY2023A–FY2031E FROM EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "APPENDIX A: EXTENDED AUDITED & PROJECTED FINANCIAL STATEMENTS (IFRS, €M)")

    add_heading_2(doc, "A.1 Consolidated Income Statement (FY2023A–FY2031E, EUR Millions)")
    is_extract = [
        ("Revenue", 4, False, True),
        ("Cost of Sales", 6, False, False),
        ("Gross Profit", 7, True, False),
        ("  Gross Margin (%)", 8, False, False),
        ("Research & Development", 9, False, False),
        ("SG&A (incl. Sep./Carve-Out)", 11, False, False),
        ("Operating Income / IFRS EBIT", 14, True, True),
        ("  IFRS EBIT Margin (%)", 15, False, False),
        ("Net Financial Income/(Exp.)", None, False, False),
        ("Pre-Tax Income (EBT)", 19, True, False),
        ("Income Tax Expense", 20, False, False),
        ("Consolidated Net Income", 22, True, False),
        ("Net Income Attr. Shareholders", 24, True, True),
        ("IFRS Diluted EPS (€)", 29, True, False),
        ("IFRS EBITDA (SBC Expensed)", 33, True, False),
        ("Management Adjusted EBIT", 38, True, False),
        ("Management Adj. Basic EPS (€)", 40, True, False),
    ]
    is_rows_out, is_b, is_hl = [], set(), set()
    for idx, (lbl, r_num, is_bold, is_h) in enumerate(is_extract):
        if is_bold: is_b.add(idx)
        if is_h: is_hl.add(idx)
        row_v = [lbl]
        for c in range(2, 11):
            if r_num is None:
                v = gval(ws_is, 16, c) - gval(ws_is, 17, c) + gval(ws_is, 18, c)
                row_v.append(f"{v:,.0f}")
            elif r_num in (8, 15):
                row_v.append(f"{gval(ws_is, r_num, c)*100:.1f}%")
            elif r_num in (29, 40):
                row_v.append(f"€{gval(ws_is, r_num, c):.2f}")
            else:
                row_v.append(f"{gval(ws_is, r_num, c):,.0f}")
        is_rows_out.append(row_v)
    add_styled_table(doc, ["Income Statement (€M)"] + yrs_all, is_rows_out, bold_rows=is_b, highlight_rows=is_hl, font_size=7.4,
                     source_note="Audited AR 2024 & AR 2026 (FY23A–FY26A); Base Case draft model (FY27E–FY31E [ASSUMPTION]).")

    add_heading_2(doc, "A.2 Consolidated Balance Sheet Highlights (FY2023A–FY2031E, EUR Millions)")
    bs_extract = [
        ("Cash & Cash Equivalents", 5, True, False),
        ("Trade Receivables & Contract Assets", None, False, False),
        ("Inventories", 8, False, False),
        ("Total Current Assets", 10, True, False),
        ("Goodwill & Other Intangibles", None, False, False),
        ("Property, Plant & Equipment (Net)", 13, False, False),
        ("Total Assets", 17, True, True),
        ("Third-Party Debt (ST + LT)", None, False, False),
        ("Liabilities to Siemens Group (ST+LT)", None, False, False),
        ("Total Gross Financial Debt", 41, True, False),
        ("Total Liabilities", 31, True, False),
        ("Total Equity (incl. NCI)", 39, True, True),
        ("Net Financial Debt (Gross - Cash)", 42, True, False),
        ("Net Debt / IFRS EBITDA (x)", 43, False, False),
        ("Balance Sheet Check (A - L - E)", 44, True, False),
    ]
    bs_rows_out, bs_b, bs_hl = [], set(), set()
    for idx, (lbl, r_num, is_bold, is_h) in enumerate(bs_extract):
        if is_bold: bs_b.add(idx)
        if is_h: bs_hl.add(idx)
        row_v = [lbl]
        for c in range(2, 11):
            if lbl.startswith("Trade Receivables"):
                row_v.append(f"{gval(ws_bs, 6, c) + gval(ws_bs, 7, c):,.0f}")
            elif lbl.startswith("Goodwill"):
                row_v.append(f"{gval(ws_bs, 11, c) + gval(ws_bs, 12, c):,.0f}")
            elif lbl.startswith("Third-Party"):
                row_v.append(f"{gval(ws_bs, 20, c) + gval(ws_bs, 26, c):,.0f}")
            elif lbl.startswith("Liabilities to Siemens"):
                row_v.append(f"{gval(ws_bs, 21, c) + gval(ws_bs, 27, c):,.0f}")
            elif r_num == 43:
                row_v.append(f"{gval(ws_bs, 43, c):.2f}x")
            elif r_num == 44:
                row_v.append(f"{gval(ws_bs, 44, c):.2f}")
            else:
                row_v.append(f"{gval(ws_bs, r_num, c):,.0f}")
        bs_rows_out.append(row_v)
    add_styled_table(doc, ["Balance Sheet (€M)"] + yrs_all, bs_rows_out, bold_rows=bs_b, highlight_rows=bs_hl, font_size=7.4,
                     source_note="Audited AR 2024 & AR 2026; FY27E reflects full Siemens Group intercompany loan refinancing into third-party A3 bonds [ASSUMPTION].")

    add_heading_2(doc, "A.3 Consolidated Cash Flow Summary (FY2023A–FY2031E, EUR Millions)")
    cf_extract = [
        ("Consolidated Net Income", 5, False, False),
        ("D&A & Impairments", 6, False, False),
        ("Share-Based Compensation", 7, False, False),
        ("Additions to Leased Equipment", 13, False, False),
        ("Cash Flows from Operations (CFO)", 15, True, True),
        ("Capital Expenditures (PP&E/Intang.)", 17, False, False),
        ("Cash Flows from Investing (CFI)", 19, True, False),
        ("Management Free Cash Flow (CFO+CapEx)", 20, True, True),
        ("Dividends Paid (Shareholders)", 26, False, False),
        ("Cash Flows from Financing (CFF)", 30, True, False),
        ("Ending Cash & Equivalents", 32, True, False),
    ]
    cf_rows_out, cf_b, cf_hl = [], set(), set()
    for idx, (lbl, r_num, is_bold, is_h) in enumerate(cf_extract):
        if is_bold: cf_b.add(idx)
        if is_h: cf_hl.add(idx)
        cf_rows_out.append([lbl] + [f"{gval(ws_cf, r_num, c):,.0f}" for c in range(2, 11)])
    add_styled_table(doc, ["Cash Flow Statement (€M)"] + yrs_all, cf_rows_out, bold_rows=cf_b, highlight_rows=cf_hl, font_size=7.4,
                     source_note="Audited AR 2024 & AR 2026; Base Case draft model (FY27E–FY31E [ASSUMPTION]). Cash Tie-Out Check = 0.00 all periods.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES")
    sources_list = [
        ("Primary Filings & Annual Reports", [
            ("Siemens Healthineers AG — Annual Report 2026 (Audited IFRS, FY2026 ended Sept 30, 2026)", "https://corporate.webassets.siemens-healthineers.com/46899c46084d8c34/cf94b21f16af/siemens-healthineers-ir-annual-report-2026.pdf"),
            ("Siemens Healthineers AG — Annual Report 2025 (Audited IFRS, FY2025)", "https://corporate.webassets.siemens-healthineers.com/a364b935102e7df5/d7fdacda458e/siemens-healthineers-ir-annual-report-2025.pdf"),
            ("Siemens Healthineers AG — Annual Report 2024 (Audited IFRS, FY2023–FY2024)", "https://corporate.webassets.siemens-healthineers.com/427714ab59c7e09a/34f542dcc913/siemens-healthineers-ir-annual-report-2024.pdf"),
            ("Siemens Healthineers AG — Compensation Report 2026", "https://corporate.webassets.siemens-healthineers.com/b21160bd8f5edd6c/240da3b3204e/siemens-healthineers-ir-compensation-report-2026.pdf"),
        ]),
        ("Earnings Releases, Transcripts & Capital Markets Day", [
            ("Siemens Healthineers Q4 & Full-Year FY2026 Earnings Release (November 5, 2026)", "https://corporate.webassets.siemens-healthineers.com/8410b8eff08f9fd0/df64669e4035/siemens-healthineers-Q4_FY2026_Earnings-Release-and-Financial-Results.pdf"),
            ("Siemens Healthineers Q4 FY2026 Analyst Presentation (November 5, 2026)", "https://corporate.webassets.siemens-healthineers.com/0b9db94f066fee4c/053f6e0442ee/siemens-healthineers-Q4_FY2026_Analyst-presentation.pdf"),
            ("Siemens Healthineers Q4 FY2026 Analyst Call Transcript (November 5, 2026)", "https://corporate.webassets.siemens-healthineers.com/6589980a6e8aa39d/920869795c77/siemens-healthineers-Q4_FY2026_Analyst-call-transcript.pdf"),
            ("Siemens Healthineers Capital Markets Day 2025 Presentation — 'Elevating Health Globally' (Nov 17, 2025)", "https://corporate.webassets.siemens-healthineers.com/42706931f1167631/cfaf08e839a6/siemens-healthineers-ir-cmd-2025.pdf"),
            ("Siemens AG Q4 FY2026 Earnings Release — 34.1% Direct Spin-Off Terms (November 12, 2026)", "https://assets.new.siemens.com/siemens/assets/api/uuid:16651110-e5c9-4b73-91bd-e6fa7217c75f/2026-q4-earnings-release-en.pdf"),
            ("Siemens AG Deconsolidation Press Releases (Nov 12, 2025 & Apr 17, 2026)", "https://press.siemens.com/global/en/pressrelease/siemens-plans-deconsolidate-siemens-healthineers"),
        ]),
        ("Management, Product Launches & Market Benchmarks", [
            ("Siemens Healthineers Managing Board Biographies", "https://www.siemens-healthineers.com/company/management"),
            ("RSNA 2026 — NAEOTOM Alpha.Pure Photon-Counting CT Premiere (November 30, 2026)", "https://www.mpo-mag.com/breaking-news/rsna-2026-siemens-healthineers-expands-patient-access-to-photon-counting-ct/"),
            ("German 10-Year Bund Sovereign Yield Benchmark (TradingEconomics / Deutsche Bundesbank, Nov 27–30, 2026)", "https://tradingeconomics.com/germany/government-bond-yield"),
            ("Market Pricing, FX & Peer Financials (Yahoo Finance / yfinance as of 2026-11-27 close)", "https://finance.yahoo.com/quote/SHL.DE"),
        ]),
    ]
    for cat, items in sources_list:
        add_heading_3(doc, cat)
        for label, url in items:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.18)
            p.paragraph_format.space_after = Pt(2.5)
            r = p.add_run("• ")
            r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.color.rgb = NAVY_RGB
            add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        ("Draft Status Notice: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be published, emailed, distributed externally, or relied upon for trading decisions without human institutional sign-off."),
        ("Not Investment Advice: ", "This draft does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security (including ordinary shares of Siemens Healthineers AG listed on XETRA under SHL.DE or Level I American Depositary Receipts traded OTC under SMMNY). Investors should consult qualified independent financial and tax advisors."),
        ("Data Sources, GAAP/IFRS Separation & Assumption Notice: ", "Historical financial figures are sourced from audited IFRS Annual Reports (FY2024–FY2026) and official company releases cited herein. Non-GAAP / Management Adjusted figures (Adjusted EBIT, Adjusted Basic EPS) are explicitly separated from audited IFRS GAAP metrics throughout. Forward projections, WACC parameters, and peer multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human verification. Any metric not directly verified from primary filings is marked [UNSOURCED]."),
        ("Valuation Methodology & Rating Scale: ", "Ratings follow a standardized 12-month expected price-return scale: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%). Primary valuation is modeled natively in EUR (matching audited IFRS reporting) and converted to 2:1 USD ADRs at the November 27, 2026 EUR/USD spot rate (1.0972)."),
    ]
    for lead, body in disclaimers:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        r1 = p.add_run(lead); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.8); r1.font.color.rgb = NAVY_RGB
        r2 = p.add_run(body); r2.font.name = "Calibri"; r2.font.size = Pt(8.8); r2.font.color.rgb = DARK_RGB

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl, outer=True)
    for j, h in enumerate(["Lead Analyst Review", "Supervisory Approval", "Draft Date"]):
        c = sign_tbl.rows[0].cells[j]
        set_cell_bg(c, SUBHDR_HEX); set_cell_margins(c, top=40, bottom=40, left=60, right=60)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]):
        c = sign_tbl.rows[1].cells[j]
        set_cell_margins(c, top=45, bottom=45, left=60, right=60)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = RED_RGB if j < 2 else DARK_RGB; r.bold = True

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
