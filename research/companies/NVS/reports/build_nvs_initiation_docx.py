#!/usr/bin/env python3
"""
Programmatically assemble the institutional Novartis AG (NYSE: NVS / SIX: NOVN.SW)
Initiating Coverage Draft Report (.docx) from verified Task 1-4 deliverables.

Output: research/companies/NVS/reports/NVS_Initiation_Report_2026-11-30.docx
Font: Calibri | Draft Banner & Footer | Clickable Hyperlinks | 20 Embedded 300 DPI Charts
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
NVS_DIR = REPO_ROOT / "research/companies/NVS"
DATA_DIR = NVS_DIR / "data"
CHART_DIR = NVS_DIR / "reports/charts"
XLSX_PATH = NVS_DIR / "models/NVS_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = NVS_DIR / "reports/NVS_Research_Document_2026-11-30.md"
VALUATION_MD = NVS_DIR / "reports/NVS_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = NVS_DIR / "reports/NVS_Initiation_Report_2026-11-30.docx"

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
LGRAY_HEX = "F2F2F2"
RED_HEX = "A61C00"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xA6, 0x1C, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

FIG_COUNTER = 0


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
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
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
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


def strip_md_inline(text: str) -> str:
    """Clean markdown backticks and bold/italic markers when needed."""
    text = text.replace("`", "")
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"\*(.+?)\*", r"\1", text)
    return text.strip()


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB) -> None:
    """Render inline **bold** and *italic* cleanly without leaving raw markdown tokens."""
    clean = text.replace("`", "")
    # Split on **bold** first
    parts = re.split(r"(\*\*.*?\*\*)", clean)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2].replace("*", ""))
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold spans
            subparts = re.split(r"(\*[^*]+?\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(sp.replace("*", ""))
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color


def add_section_h1(doc: Document, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 1"]
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    # Bottom navy border under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)


def add_section_h2(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 2"]
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_section_h3(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.style = doc.styles["Heading 3"]
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)


def add_body(doc: Document, text: str, space_after=4.5, size=9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, symbol: str = "•", size=9.3, space_after=3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(f"{symbol} ")
    rs.bold = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_chart(doc: Document, fname: str, title: str, source: str, width_in: float = 5.95) -> None:
    global FIG_COUNTER
    FIG_COUNTER += 1
    img_path = CHART_DIR / fname
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(f"Figure {FIG_COUNTER} — {title}")
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GRAY_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str = "",
    source: str = "",
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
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
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_inline(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB
        if col_widths:
            cell.width = Inches(col_widths[j])

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_b = i in bold_rows or is_hi
        bg = TOTAL_HEX if is_hi else (LGRAY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(strip_md_inline(str(val)))
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GRAY_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Parse markdown ## headings into clean sections for verbatim Task 1 reuse."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    secs: dict[str, list[str]] = {}
    cur = None
    for ln in lines:
        if ln.startswith("## "):
            cur = ln[3:].strip()
            secs[cur] = []
        elif cur is not None:
            secs[cur].append(ln)
    return secs


def render_md_lines(doc: Document, lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert markdown paragraphs, subheadings, bullets, and tables into native Word styles."""
    inline_charts = inline_charts or {}
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            hdr = ln[4:].strip()
            add_section_h2(doc, hdr)
            i += 1
            continue
        if ln.startswith("#### "):
            hdr = ln[5:].strip()
            add_section_h3(doc, hdr)
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            bold_r = set()
            hi_r = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_row = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(raw_row) < len(hdrs):
                    raw_row.append("")
                raw_row = raw_row[:len(hdrs)]
                if any("**Total" in c or "**Novartis" in c or "**Peer Median" in c for c in raw_row):
                    hi_r.add(len(t_rows))
                elif raw_row[0].startswith("**"):
                    bold_r.add(len(t_rows))
                t_rows.append(raw_row)
                i += 1
            # Check source line right below table
            src = ""
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            fs = 7.4 if len(hdrs) >= 8 else 8.0
            add_styled_table(doc, hdrs, t_rows, right_align_from=2 if len(hdrs) >= 7 and "Indication" in hdrs[1] else 1,
                             bold_rows=bold_r, highlight_rows=hi_r, font_size=fs, source=src)
            continue
        # Bullet or numbered item
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(?:-\s+|\d+\.\s+)", "", ln)
            add_bullet(doc, txt)
            i += 1
            continue
        # Regular paragraph
        if ln.startswith("> "):
            ln = ln[2:].strip()
        add_body(doc, ln)
        # Check if an inline chart triggers after a matching phrase
        for key_phrase, (cfn, ctitle, csrc) in list(inline_charts.items()):
            if key_phrase.lower() in ln.lower():
                add_chart(doc, cfn, ctitle, csrc)
                del inline_charts[key_phrase]
        i += 1


def build_report() -> None:
    doc = Document()

    # Page setup: US Letter with 0.65" left/right and 0.60" top/bottom margins (dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.different_first_page_header_footer = False

        # Header & Footer
        hdr_p = sec.header.paragraphs[0]
        hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Novartis AG (NYSE: NVS / SIX: NOVN.SW)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GRAY_RGB

        ftr_p = sec.footer.paragraphs[0]
        ftr_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 30, 2026   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = GRAY_RGB
        r_pg = ftr_p.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr_p.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = GRAY_RGB
        r_np = ftr_p.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = GRAY_RGB
        add_field(r_np, "NUMPAGES")

    # Normal style defaults
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    hl = SNAP["headline"]
    is_d = SNAP["is"]
    cf_d = SNAP["cf"]
    bs_d = SNAP["bs"]

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET (DENSE 1-PAGE LAYOUT)
    # ==========================================================================
    # Draft Alert Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    bc.width = Inches(7.2)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = WHITE_RGB

    # Main Navy Masthead Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    mc0.width, mc1.width = Inches(4.8), Inches(2.4)
    for c in (mc0, mc1):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=55, bottom=55, left=90, right=90)
    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_before = Pt(0)
    mp0.paragraph_format.space_after = Pt(0)
    r_ic = mp0.add_run("INITIATING COVERAGE\n")
    r_ic.bold = True
    r_ic.font.name = "Calibri"
    r_ic.font.size = Pt(10)
    r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = mp0.add_run("NOVARTIS AG (NYSE: NVS | SIX: NOVN.SW)")
    r_co.bold = True
    r_co.font.name = "Calibri"
    r_co.font.size = Pt(14.5)
    r_co.font.color.rgb = WHITE_RGB

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_before = Pt(0)
    mp1.paragraph_format.space_after = Pt(0)
    r_dt = mp1.add_run("Global Biopharmaceuticals\nNovember 30, 2026\nMarket Close: 2026-11-27")
    r_dt.font.name = "Calibri"
    r_dt.font.size = Pt(8.8)
    r_dt.font.color.rgb = WHITE_RGB

    # Two-Column Top Block: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    lc, rc = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    lc.width, rc.width = Inches(2.75), Inches(4.45)
    set_cell_margins(lc, top=40, bottom=20, left=20, right=60)
    set_cell_margins(rc, top=40, bottom=20, left=40, right=10)

    # Rating sub-table inside Left cell
    rt = lc.add_table(rows=11, cols=2)
    rt.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_borders(rt, color="D9D9D9", sz="4")
    rating_rows = [
        ("Rating", "HOLD"),
        ("Current Price (2026-11-27)", "$154.08"),
        ("12M Price Target", "$164.00 (+6.4%)"),
        ("SIX Listing (NOVN.SW)", "CHF 128.50 → CHF 136.86"),
        ("52-Week Range (NVS)", "$128.91 – $170.46"),
        ("Market Cap (Diluted)", "$292.4B"),
        ("Enterprise Value (EV)", "$330.0B"),
        ("Net Debt (Sep 30, 2026)", "$37.4B (1.62x Core EBITDA)"),
        ("Dividend Yield (FY26E)", "3.0% (CHF 3.85 / $4.61)"),
        ("Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status / Date", "DRAFT | 2026-11-30"),
    ]
    for idx, (k, v) in enumerate(rating_rows):
        c0, c1 = rt.rows[idx].cells[0], rt.rows[idx].cells[1]
        c0.width, c1.width = Inches(1.25), Inches(1.40)
        set_cell_margins(c0, top=22, bottom=22, left=40, right=30)
        set_cell_margins(c1, top=22, bottom=22, left=30, right=40)
        if idx in (0, 2):
            set_cell_shading(c0, TOTAL_HEX)
            set_cell_shading(c1, TOTAL_HEX)
        elif idx >= 9:
            set_cell_shading(c0, LGRAY_HEX)
            set_cell_shading(c1, LGRAY_HEX)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        r0.bold = idx in (0, 2, 9)
        r0.font.name = "Calibri"
        r0.font.size = Pt(7.6)
        r0.font.color.rgb = NAVY_RGB if idx in (0, 2) else DARK_RGB
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v)
        r1.bold = idx in (0, 1, 2)
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.6)
        r1.font.color.rgb = NAVY_RGB if idx in (0, 2) else DARK_RGB

    # Right cell: Figure 1 Stock Chart
    global FIG_COUNTER
    FIG_COUNTER += 1
    fp = rc.paragraphs[0]
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(1)
    fr = fp.add_run(f"Figure {FIG_COUNTER} — Novartis AG (NVS) 24M Price vs. S&P 500 & XLV")
    fr.bold = True
    fr.font.name = "Calibri"
    fr.font.size = Pt(8.2)
    fr.font.color.rgb = NAVY_RGB
    ip1 = rc.add_paragraph()
    ip1.paragraph_format.space_before = Pt(0)
    ip1.paragraph_format.space_after = Pt(1)
    ip1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    sp1 = rc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(0)
    sp1.paragraph_format.space_after = Pt(0)
    sr1 = sp1.add_run("Source: Yahoo Finance (2026-11-27 close), internal draft model.")
    sr1.italic = True
    sr1.font.name = "Calibri"
    sr1.font.size = Pt(7.0)
    sr1.font.color.rgb = GRAY_RGB

    # Thesis Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hbar.rows[0].cells[0]
    hc.width = Inches(7.2)
    set_cell_shading(hc, SUBHDR_HEX)
    set_cell_margins(hc, top=22, bottom=22, left=70, right=70)
    hp = hc.paragraphs[0]
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(0)
    hrun = hp.add_run("INITIATING COVERAGE — HOLD  |  PURE-PLAY EXECUTION & 40% CORE MARGINS BALANCED BY POST-AVIDITY LEVERAGE & 2026 CLINICAL SETBACKS")
    hrun.bold = True
    hrun.font.name = "Calibri"
    hrun.font.size = Pt(8.3)
    hrun.font.color.rgb = NAVY_RGB

    # 4 Concise Quantified Tear-Sheet Bullets (sized to keep full Tear Sheet + 11-row table cleanly on Page 1!)
    p1_bullets = [
        "**Initiate at HOLD ($164.00 12M PT; +6.4% capital upside, ~9.5% total return incl. ~3.0% dividend yield).** Novartis has executed a premier pure-play transformation into innovative medicines ($54.5B FY25A sales, +8.4% YoY; 40.1% Core Margin). At $154.08 (14.95x consensus NTM P/E; 14.3x LTM Core EV/EBITDA vs. 10-peer median 14.0x), the market prices in organic replacement power while post-Avidity leverage and three 2026 clinical misses cap near-term multiple expansion.",
        "**Nine $3B–$10B priority brands absorb the largest patent cliff in Novartis history.** Despite Entresto (-44% USD in 9M 2026), Promacta (-64%), and Tasigna (-53%) creating a -12pp generic drag in 9M 2026, Q3 sales re-accelerated to +4% cc on Kisqali (+37% cc; ~20% NATALEE OS benefit), Kesimpta (+22% cc; $8B peak), Scemblix (+67% cc; $5B peak), Leqvio (+63% cc; $5B peak), and Pluvicto (+20% cc; approved across all PSMA+ mPC stages). Base Case models +2.1% FY26E sales ($55.7B) and +5.0% FY26E–30E CAGR ($67.7B) [ASSUMPTION].",
        "**Core margin returns above 40% by FY29E, while 2026 M&A lifts Net Debt to $37.4B.** Core Operating Margin dips modestly to 39.0% (FY26E) and 38.4% (FY27E) during Entresto LOE and Avidity R&D absorption before expanding to 40.3% (FY29E) and 41.2% (FY30E) [ASSUMPTION]. Meanwhile, $16.7B of 9M 2026 M&A/intangibles (led by $12.0B Avidity) lifted Net Debt +$15.4B to $37.4B (1.62x Core EBITDA).",
        "**Three 2026 clinical setbacks temper upside; wait for ~$142 entry or H1 2027 FDA catalysts.** Pelacarsen failed Phase III Lp(a)HORIZON (Sep 4), del-desiran missed HARBOR in DM1 (Sep 8; $1.94B Q3 impairment), and Rhapsido posted split Nov 30 HS results (RECHARGE-2 met; RECHARGE-1 missed). Our $164.00 PT blends 50% EOY Perpetuity DCF ($173.23; WACC 7.61%, g 2.50%), 25% Exit DCF ($160.63; 13.5x), and 25% Comps ($150.41); Bear $121.44 / Bull $221.93."
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=7.5, space_after=1.4)

    # Bottom Page 1 Summary Financial Table (FY23A–FY28E — compact padding so all 10 rows stay on Page 1!)
    p1_idx = [0, 1, 2, 4, 5, 6]
    p1_hdrs = ["Financial Summary (USD M, except per share)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    ev_c = hl["current_ev"]
    px_c = hl["price"]
    p1_rows = [
        ["Net Sales ($M)"] + [f"${is_d['net_sales'][i]:,.0f}" for i in p1_idx],
        ["Net Sales YoY Growth (%)"] + ["—" if i == 0 else f"{is_d['rev_growth'][i]*100:+.1f}%" for i in p1_idx],
        ["IFRS Gross Margin (% of Net Sales)"] + [f"{is_d['gross_margin'][i]*100:.1f}%" for i in p1_idx],
        ["Statutory IFRS Operating Income / EBIT ($M)"] + [f"${is_d['ebit'][i]:,.0f}" for i in p1_idx],
        ["Non-IFRS Core Operating Income ($M)"] + [f"${is_d['core_ebit'][i]:,.0f}" for i in p1_idx],
        ["Non-IFRS Core Operating Margin (%)"] + [f"{is_d['core_ebit_margin'][i]*100:.1f}%" for i in p1_idx],
        ["Statutory IFRS Diluted EPS ($)"] + [f"${is_d['eps_dil'][i]:.2f}" for i in p1_idx],
        ["Non-IFRS Core Diluted EPS ($)"] + [f"${is_d['core_eps'][i]:.2f}" for i in p1_idx],
        ["Novartis Free Cash Flow ($M)"] + [f"${cf_d['fcf'][i]:,.0f}" for i in p1_idx],
        ["EV / Core EBITDA (x) | P / Core EPS (x) @ $154.08"] + [f"{ev_c / is_d['core_ebitda'][i]:.1f}x | {px_c / is_d['core_eps'][i]:.1f}x" for i in p1_idx],
    ]
    tbl_p1 = doc.add_table(rows=1 + len(p1_rows), cols=len(p1_hdrs))
    tbl_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_p1.autofit = False
    set_table_borders(tbl_p1)
    p1_w = [2.64, 0.76, 0.76, 0.76, 0.76, 0.76, 0.76]
    for j, h in enumerate(p1_hdrs):
        cell = tbl_p1.rows[0].cells[j]
        cell.width = Inches(p1_w[j])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=18, bottom=18, left=40, right=40)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(7.1)
        r.font.color.rgb = WHITE_RGB
    for i, rdata in enumerate(p1_rows):
        is_hi = i in (5, 9)
        is_b = i in (0, 4, 5, 7, 8, 9)
        bg = TOTAL_HEX if is_hi else (LGRAY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = tbl_p1.rows[i + 1].cells[j]
            cell.width = Inches(p1_w[j])
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=14, bottom=14, left=40, right=40)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(7.0)
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB
    sp_p1 = doc.add_paragraph()
    sp_p1.paragraph_format.space_before = Pt(1)
    sp_p1.paragraph_format.space_after = Pt(0)
    sr_p1 = sp_p1.add_run("Source: Novartis FY2025 Form 20-F (2026-02-04), Q3 2026 Form 6-K (2026-10-27), draft model [ASSUMPTION]. Statutory IFRS & Non-IFRS Core separated.")
    sr_p1.italic = True
    sr_p1.font.name = "Calibri"
    sr_p1.font.size = Pt(6.8)
    sr_p1.font.color.rgb = GRAY_RGB

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    add_section_h1(doc, "Table of Contents", page_break=True)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    toc_guide = [
        ("Page 1", "Initiating Coverage Tear Sheet & Headline Valuation Summary"),
        ("Section 1", "Investment Thesis & Key Risks (5 Quantified Pillars & 12 Risks)"),
        ("Section 2", "Company Overview (Company 101: Business, History, Management, Products, GTM)"),
        ("Section 3", "Industry Overview, Competitive Landscape & Market Opportunity (TAM)"),
        ("Section 4", "Financial Analysis, Projection Assumptions & Scenario Analysis (Bear / Base / Bull)"),
        ("Section 5", "Valuation Analysis (WACC, EOY DCF, 5×5 Sensitivities, 10-Peer Comps, Football Field)"),
        ("Appendix A", "Extended Financial Model Tables (Disaggregated Brands, Full BS/CF & Credit Ratios)"),
        ("Appendix B", "Data Sources & Primary Regulatory References (Clickable Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Draft Review & Sign-Off)"),
    ]
    add_styled_table(
        doc, ["Section", "Report Contents & Analytical Scope"], toc_guide,
        col_widths=[1.4, 5.8], right_align_from=2, bold_rows={0}, font_size=8.8,
        caption="Report Navigation Overview (Automatic Word TOC Updates Upon Field Refresh)"
    )

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # ==========================================================================
    add_section_h1(doc, "1. Investment Thesis & Key Risks", page_break=True)
    add_body(
        doc,
        "We initiate coverage of **Novartis AG (NYSE: NVS / SIX: NOVN.SW)** with a **HOLD** rating and a **12-month Price Target of $164.00** "
        "(SIX Swiss Exchange equivalent **CHF 136.86** at spot 0.8345 CHF/USD), representing **+6.4% capital upside** from the November 27, 2026 "
        "closing price of **$154.08** (plus an attractive ~3.0%–3.1% progressive CHF dividend yield for ~9.5% total 12-month return). Following the "
        "October 2023 Sandoz spin-off, Novartis has proven itself among the highest-quality pure-play biopharmaceutical operators globally — delivering "
        "a **40.1% Non-IFRS Core Operating Margin** in FY2025 and 9M 2026 while absorbing the steepest patent expiry in its history. Yet at $154.08 "
        "(14.3x LTM Core EV/EBITDA and 14.95x consensus NTM P/E), our intrinsic DCF ($173.23 perpetuity / $160.63 exit multiple) and 10-peer trading "
        "comps ($150.41 median) indicate balanced risk/reward following $16.7B in 9M 2026 M&A outlays, a +$15.4B jump in Net Debt ($37.4B), and three "
        "late-2026 Phase III clinical disappointments."
    )

    add_section_h2(doc, "1.1 Five Core Investment Thesis Pillars")
    pillars = [
        "**Pillar 1 — Nine $3B–$10B Priority Brands Overcome the Entresto / Promacta / Tasigna LOE Cliff:** In 9M 2026, U.S. generic entries on Entresto (-44% USD to $3.65B), Promacta (-64% to $0.51B), and Tasigna (-53% to $0.44B) created a -12 percentage point revenue drag. Yet Q3 2026 net sales re-accelerated to +4% cc ($14.52B) as volume expanded +14pp across Kisqali (+37% cc), Kesimpta (+22% cc), Scemblix (+67% cc), Leqvio (+63% cc), Pluvicto (+20% cc), Fabhalta (+60% cc), and Zolgensma/Itvisma (+35% cc). Our disaggregated brand model projects Net Sales compounding at **+5.0% CAGR from FY2026E ($55.69B) to FY2030E ($67.69B)** [ASSUMPTION] — directly validating management's November 19, 2026 rolled-forward 2026–2031 +5% cc CAGR target.",
        "**Pillar 2 — Structural 40%+ Core Operating Margin Durability:** Pure-play focus and operational streamlining expanded Core Operating Margin by +410 bps from 36.0% (FY23A) to 40.1% (FY25A). While full-year Entresto LOE and Avidity Biosciences R&D absorption temper Core Margin modestly to 39.0% (FY26E) and 38.4% (FY27E), high-margin mix shifts toward Kisqali, Kesimpta, Pluvicto, and Rhapsido restore Core Operating Margin to **40.3% by FY2029E and 41.2% by FY2030E** [ASSUMPTION], aligned with management's 2029 40%+ target.",
        "**Pillar 3 — Next-Wave Launches (Rhapsido, Pluvicto mHSPC, Itvisma, Fabhalta, ianalumab) Anchor Post-2028 Durability:** Q3–Q4 2026 unlocked major label expansions: Pluvicto received FDA and China NMPA approvals across all stages of PSMA+ metastatic prostate cancer; Fabhalta earned traditional FDA and Japan IgAN approvals; Rhapsido secured October 2026 CIndU FDA approval and positive Phase III REMODEL-1/-2 RMS data (upgraded to $8B peak guidance); and ianalumab delivered the first-ever positive global Phase III trials in Sjögren's disease.",
        "**Pillar 4 — Post-Avidity Capital Allocation & Clinical Setbacks Warrant Valuation Discipline:** Novartis deployed $16.7B in 9M 2026 on M&A and intangibles (anchored by $12.0B cash for Avidity Biosciences), lifting Net Debt to $37.4B (1.62x LTM Core EBITDA). Three 2026 clinical setbacks — pelacarsen's Phase III Lp(a)HORIZON failure (Sep 4), del-desiran's Phase III HARBOR miss in DM1 (Sep 8, triggering a $1.94B Q3 impairment), and split Nov 30 RECHARGE-1/-2 HS results for Rhapsido — underscore why investors should demand a margin of safety before paying >16x earnings.",
        "**Pillar 5 — Asymmetric Upgrade / Downgrade Framework:** With organic Free Cash Flow of $15.8B–$24.1B/yr (FY26E–FY30E) funding rapid deleveraging (Net Debt/Core EBITDA falling from 1.62x to 0.44x by FY30E) alongside ~4.5% annual CHF dividend growth and $4.5B–$6.0B/yr buybacks, Novartis offers strong downside support (~$121 Bear). We would become constructive (**BUY**) on pullbacks below ~$142 (>= +15% upside) or positive H1 2027 FDA de-risking on del-zota (DMD44), Rhapsido RMS, and ianalumab."
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, symbol="■")

    add_chart(
        doc, "chart_06_loe_cliff_replacement_bridge.png",
        "Patent Cliff Erosion vs. Priority Brand Replacement Bridge (FY2025A–FY2030E Base Case)",
        "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, internal draft model [ASSUMPTION]."
    )

    # Parse Task 1 Research Document sections cleanly for Company 101 & Risks reuse
    md_secs = parse_md_sections(RESEARCH_MD)

    add_section_h2(doc, "1.2 Summary of Key Investment Risks (12 Risks Across Four Categories)")
    if "9. Risk Assessment" in md_secs:
        render_md_lines(doc, md_secs["9. Risk Assessment"])

    # ==========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM FROM TASK 1 + CHARTS)
    # ==========================================================================
    add_section_h1(doc, "2. Company Overview (Company 101)", page_break=True)

    add_section_h2(doc, "2.1 Business Description & Scale")
    if "1. Company Overview" in md_secs:
        render_md_lines(doc, md_secs["1. Company Overview"])

    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Net Sales by Core Therapeutic Area & Established Brands (2026 Reclassified Basis, FY23A–FY30E)",
        "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Net Sales by Geographic Region (Stacked Bar, FY23A–FY30E)",
        "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "2.2 Company History & Strategic Transformation")
    if "2. Company History & Strategic Transformation" in md_secs:
        render_md_lines(doc, md_secs["2. Company History & Strategic Transformation"])

    add_section_h2(doc, "2.3 Management Team & Corporate Governance")
    if "3. Management Team & Corporate Governance" in md_secs:
        render_md_lines(doc, md_secs["3. Management Team & Corporate Governance"])

    add_section_h2(doc, "2.4 Products, Pipeline & Differentiated Technology Platforms")
    if "4. Products, Pipeline & Technology Platforms" in md_secs:
        render_md_lines(doc, md_secs["4. Products, Pipeline & Technology Platforms"])

    add_chart(
        doc, "chart_05_priority_brands_vs_peak_guidance.png",
        "Nine $3B–$10B Priority Franchises: LTM Q3 26A vs. FY30E Model vs. Upgraded Nov 2026 Peak Guidance",
        "Novartis Form 6-K (2026-11-19 Meet Novartis Management), Q3 2026 Form 6-K, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_07_top_growth_brands_trajectory.png",
        "Top Six In-Market Growth Franchises — Multi-Year Revenue Scaling Trajectory (FY23A–FY30E)",
        "Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "2.5 Customers & Go-to-Market Strategy")
    if "5. Customers & Go-to-Market Strategy" in md_secs:
        render_md_lines(doc, md_secs["5. Customers & Go-to-Market Strategy"])

    # ==========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # ==========================================================================
    add_section_h1(doc, "3. Industry Overview, Competitive Landscape & TAM", page_break=True)

    add_section_h2(doc, "3.1 Global Biopharmaceutical Industry Dynamics")
    if "6. Industry Overview" in md_secs:
        render_md_lines(doc, md_secs["6. Industry Overview"])

    add_section_h2(doc, "3.2 Competitive Landscape & Relative Moat Assessment")
    if "7. Competitive Landscape" in md_secs:
        render_md_lines(doc, md_secs["7. Competitive Landscape"])

    add_chart(
        doc, "chart_15_peer_margin_vs_growth_scatter.png",
        "Global Large-Cap Biopharma Competitive Map — EBITDA Margin vs. Revenue Growth",
        "Yahoo Finance (2026-11-27 close), Novartis Q3 2026 Form 6-K, internal draft model."
    )

    add_section_h2(doc, "3.3 Total Addressable Market (TAM / SAM / SOM)")
    if "8. Market Opportunity (TAM / SAM / SOM)" in md_secs:
        render_md_lines(doc, md_secs["8. Market Opportunity (TAM / SAM / SOM)"])

    # ==========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # ==========================================================================
    add_section_h1(doc, "4. Financial Analysis, Projections & Scenarios", page_break=True)

    add_section_h2(doc, "4.1 Historical & Projected Income Statement (IFRS Primary & Non-IFRS Core Memo)")
    add_body(
        doc,
        "Novartis reports statutory financial results under **IFRS Accounting Standards directly in USD**. Across FY2023A–FY2025A, audited continuing-operations "
        "net sales expanded at a **+9.5% CAGR** ($45,440M → $54,532M), while statutory IFRS Operating Income surged +80.6% ($9,769M → $17,644M; 32.4% margin) "
        "and Non-IFRS Core Operating Income grew +33.7% ($16,372M → $21,889M; 40.1% margin). For FY2026E, we project Net Sales of **$55,687M (+2.1% YoY)** — "
        "aligned with Q3 2026 low-single-digit guidance — and statutory IFRS Operating Income of **$14,406M** (depressed by the $1,940M Q3 2026 del-desiran "
        "impairment and Avidity integration costs), while Core Operating Income holds steady at **$21,726M** (39.0% margin). From FY2026E to FY2030E, our Base "
        "Case models a **+5.0% net sales CAGR** ($67,693M in FY30E), statutory IFRS EBIT recovering to **$23,415M (34.6% margin)**, and Core Operating Margin "
        "expanding to **40.3% in FY29E and 41.2% in FY30E** ($27,888M Core EBIT; **$12.15 Core Diluted EPS**) [ASSUMPTION]."
    )

    # Full 9-column IS table directly from snapshot (FY23A..FY30E incl LTM)
    p_cols = ["Line Item (USD M, except per share)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    full_is_rows = [
        ["Net sales"] + [f"${v:,.0f}" for v in is_d["net_sales"]],
        ["  YoY Growth (%)"] + ["—" if i == 0 else f"{v*100:+.1f}%" for i, v in enumerate(is_d["rev_growth"])],
        ["Other revenues"] + [f"${v:,.0f}" for v in is_d["other_rev"]],
        ["Cost of goods sold"] + [f"(${v:,.0f})" for v in is_d["cogs"]],
        ["Gross profit"] + [f"${v:,.0f}" for v in is_d["gross_profit"]],
        ["  Gross Margin (% Net Sales)"] + [f"{v*100:.1f}%" for v in is_d["gross_margin"]],
        ["SG&A expenses"] + [f"(${v:,.0f})" for v in is_d["sga"]],
        ["R&D expenses"] + [f"(${v:,.0f})" for v in is_d["rd"]],
        ["Statutory IFRS Operating Income (EBIT)"] + [f"${v:,.0f}" for v in is_d["ebit"]],
        ["  IFRS Operating Margin (%)"] + [f"{v*100:.1f}%" for v in is_d["ebit_margin"]],
        ["Income before taxes (EBT)"] + [f"${v:,.0f}" for v in is_d["ebt"]],
        ["Income taxes"] + [f"(${v:,.0f})" for v in is_d["tax"]],
        ["Net income — Continuing Ops."] + [f"${v:,.0f}" for v in is_d["ni_cont"]],
        ["Net income — Attributable to Parent"] + [f"${v:,.0f}" for v in is_d["ni_parent"]],
        ["Diluted Shares (M)"] + [f"{v:,.1f}" for v in is_d["sh_dil"]],
        ["Statutory IFRS Diluted EPS ($)"] + [f"${v:.2f}" for v in is_d["eps_dil"]],
        ["IFRS EBITDA (EBIT + Pure D&A)"] + [f"${v:,.0f}" for v in is_d["ebitda"]],
        ["Share-Based Compensation (Expensed)"] + [f"${v:,.0f}" for v in is_d["sbc"]],
        ["Non-IFRS Core Operating Income"] + [f"${v:,.0f}" for v in is_d["core_ebit"]],
        ["  Non-IFRS Core Operating Margin (%)"] + [f"{v*100:.1f}%" for v in is_d["core_ebit_margin"]],
        ["Non-IFRS Core Diluted EPS ($)"] + [f"${v:.2f}" for v in is_d["core_eps"]],
    ]
    add_styled_table(
        doc, p_cols, full_is_rows,
        col_widths=[1.80] + [0.60] * 9,
        bold_rows={0, 4, 8, 13, 15, 16, 18, 20}, highlight_rows={8, 18, 19}, font_size=6.8,
        caption="Table 1 — Consolidated Income Statement (Statutory IFRS Primary & Non-IFRS Core Memo, FY23A–FY30E)",
        source="Novartis FY2025 Form 20-F (p. F-1), Q3 2026 Form 6-K (p. 18), NVS_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_02_revenue_trajectory_growth.png",
              "Consolidated Net Sales Trajectory ($B) & YoY Growth Rate (FY23A–FY30E)",
              "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_08_gross_and_operating_margins.png",
              "Gross, IFRS EBITDA, Non-IFRS Core Operating & Statutory IFRS Operating Margins (FY23A–FY30E)",
              "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_09_opex_intensity_leverage.png",
              "Operating Expense Intensity: SG&A, IFRS R&D & Embedded SBC (% of Net Sales, FY23A–FY30E)",
              "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_10_ifrs_vs_core_eps_trajectory.png",
              "Statutory IFRS Diluted EPS vs. Non-IFRS Core Diluted EPS & USD Dividend per Share (FY23A–FY30E)",
              "Novartis FY2025 Form 20-F Note 7, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")

    add_section_h2(doc, "4.2 Key Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]")
    assump_bullets = [
        "**Revenue Build & LOE Haircuts:** Priority growth franchises (`Kisqali` → $9.1B, `Kesimpta` → $7.4B, `Pluvicto` → $4.8B, `Leqvio` → $4.2B, `Scemblix` → $4.1B, `Rhapsido` + Imm. pipeline → $4.15B, `Fabhalta` → $2.4B) are modeled conservatively at ~60%–85% of management's upgraded peak targets by FY30E to reflect competitive entrants and late-decade IRA pricing. Zero revenue is assigned to `pelacarsen` or `del-desiran`. `Entresto` falls -43.5% in FY26E and -42.0% in FY27E before stabilizing around a ~$1.2B international tail; `Promacta` (-63% FY26E) and `Tasigna` (-53% FY26E) decay rapidly.",
        "**Margin & OpEx Structure:** Core COGS ex-intangibles amortization ticks up to 21.4% in FY27E (Entresto mix + RLT isotope plant ramp) before declining to 20.5% by FY30E. SG&A scales from 24.3% (FY25A) to 22.2% (FY30E). IFRS R&D normalizes from 24.6% in FY26E (impacted by the $1.94B del-desiran write-down) to 20.8% (FY27E, absorbing Avidity/Myricx) and 19.8% (FY30E). Share-based compensation (~2.2%–2.4% of sales) remains strictly expensed inside COGS/OpEx.",
        "**Taxes, Working Capital & Reinvestment:** Effective tax rate transitions from 18.5% (FY26E) to 16.5% (FY27E–FY30E) under Swiss OECD Pillar Two (15% floor) plus global jurisdictional mix. Working capital tracks stable institutional turnover (DSO 60 days, DIO 162 days, DPO 115 days). PP&E CapEx is modeled at 2.8% of net sales ($1.56B–$1.90B/yr) alongside recurring in-licensing / intangible replenishment of 2.8%–3.0% of net sales ($1.63B–$1.90B/yr).",
        "**Capital Allocation & Deleveraging:** Annual CHF dividend increases ~4.3%/yr (CHF 3.70 FY25 → CHF 4.56 FY30E; $9.07B paid in FY26E). Post-Avidity share repurchases moderate to $4.5B–$6.0B/yr ($5.8B FY26E) while Novartis retires ~$2.0B–$2.5B/yr of net financial debt across FY27E–FY30E, driving Net Debt/Core EBITDA down from 1.62x (Q3 2026A) to 0.44x by FY30E."
    ]
    for ab in assump_bullets:
        add_bullet(doc, ab)

    add_section_h2(doc, "4.3 Cash Flow Generation, Capital Allocation & Balance Sheet Deleveraging")
    cf_tbl_rows = [
        ["IFRS Operating Cash Flow (CFO)"] + [f"${v:,.0f}" for v in cf_d["cfo"]],
        ["PP&E Capital Expenditures"] + [f"(${abs(v):,.0f})" for v in cf_d["capex"]],
        ["Novartis Free Cash Flow (CFO − CapEx)"] + [f"${v:,.0f}" for v in cf_d["fcf"]],
        ["  FCF Margin (% of Net Sales)"] + [f"{v*100:.1f}%" for v in cf_d["fcf_margin"]],
        ["Recurring Intangible Asset Additions"] + [f"(${abs(v):,.0f})" for v in cf_d["intang"]],
        ["Adjusted FCF (after Recurring Intangibles)"] + [f"${v:,.0f}" for v in cf_d["adj_fcf"]],
        ["M&A Acquisitions (Avidity/Myricx in FY26E)"] + [f"(${abs(v):,.0f})" if v < 0 else "$0" for v in cf_d["acq"]],
        ["Dividends Paid to Shareholders"] + [f"(${abs(v):,.0f})" for v in cf_d["dividends"]],
        ["Share Repurchases (Treasury Shares)"] + [f"(${abs(v):,.0f})" for v in cf_d["buybacks"]],
        ["Ending Cash & Cash Equivalents"] + [f"${v:,.0f}" for v in cf_d["end_cash"]],
    ]
    add_styled_table(
        doc, p_cols, cf_tbl_rows,
        col_widths=[1.80] + [0.60] * 9,
        bold_rows={0, 2, 5, 9}, highlight_rows={2, 3}, font_size=6.8,
        caption="Table 2 — Cash Flow & Free Cash Flow Summary (USD Millions, FY23A–FY30E)",
        source="Novartis FY2025 Form 20-F (p. F-5), Q3 2026 Form 6-K (p. 24), NVS_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_11_fcf_and_conversion_profile.png",
              "Cash Flow Powerhouse: CFO, Novartis FCF & Adjusted FCF Trajectory (FY23A–FY30E)",
              "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_allocation_2023_2026.png",
              "Capital Allocation Mix — Dividends, Buybacks, Organic Reinvestment & M&A (FY23A–FY30E)",
              "Novartis FY2025 Form 20-F, Q3 2026 Form 6-K Note 3, internal draft model [ASSUMPTION].")

    bs_cols = ["Balance Sheet & Credit (USD M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_tbl_rows = [
        ["Cash & Marketable Securities (Liquidity)"] + [f"${v:,.0f}" for v in bs_d["liquidity"]],
        ["Total Assets"] + [f"${v:,.0f}" for v in bs_d["total_assets"]],
        ["Total Gross Financial Debt (excl. Leases)"] + [f"${v:,.0f}" for v in bs_d["gross_debt"]],
        ["Total Liabilities"] + [f"${v:,.0f}" for v in bs_d["total_liab"]],
        ["Equity Attributable to Novartis Shareholders"] + [f"${v:,.0f}" for v in bs_d["eq_parent"]],
        ["Total Equity (incl. NCI)"] + [f"${v:,.0f}" for v in bs_d["total_eq"]],
        ["Net Debt (Gross Debt − Liquidity)"] + [f"${v:,.0f}" for v in bs_d["net_debt"]],
        ["Net Debt / Core EBITDA (x)"] + [f"{v:.2f}x" for v in bs_d["nd_core_ebitda"]],
        ["IFRS EBITDA / Interest Expense (x)"] + [f"{v:.1f}x" for v in bs_d["int_cov"]],
        ["Balance Sheet Check (Assets − L&E = 0)"] + [f"${v:,.2f}" for v in bs_d["bs_check"]],
    ]
    add_styled_table(
        doc, bs_cols, bs_tbl_rows,
        col_widths=[1.80] + [0.60] * 9,
        bold_rows={1, 2, 5, 6, 9}, highlight_rows={6, 7}, font_size=6.8,
        caption="Table 3 — Consolidated Balance Sheet & Credit Profile (IFRS, USD Millions, FY23A–FY30E)",
        source="Novartis FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K (pp. 20, 51), NVS_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."
    )
    add_chart(doc, "chart_13_balance_sheet_deleveraging.png",
              "Balance Sheet Leverage & Post-Avidity Deleveraging Trajectory (FY23A–FY30E)",
              "Novartis FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")

    add_section_h2(doc, "4.4 Scenario Analysis (Bear / Base / Bull — Audited 3-Case Live Model)")
    sc_rows = [
        ["Bear Case (Case = 1)", "25%", "+2.5%", "$61,007", "38.7%", "$9.94", "8.11% / 2.00% / 12.0x", "$116.98", "$121.44", "-21.2% (SELL)"],
        ["Base Case (Case = 2)", "50%", "+5.0%", "$67,693", "41.2%", "$12.15", "7.61% / 2.50% / 13.5x", "$173.23", "$164.38", "+6.7% (HOLD)"],
        ["Bull Case (Case = 3)", "25%", "+7.4%", "$74,433", "43.2%", "$14.40", "7.11% / 3.00% / 15.0x", "$256.28", "$221.93", "+44.0% (BUY)"],
        ["Probability-Weighted EV", "100%", "+5.0%", "—", "41.1%", "—", "25% / 50% / 25% Weights", "—", "$168.03", "+9.1% (HOLD)"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "FY26–30 CAGR", "FY30E Sales", "FY30E Core %", "FY30E Core EPS", "WACC / g / Exit", "DCF Perp.", "Blended PT", "vs. $154.08"],
        sc_rows, col_widths=[1.15, 0.42, 0.58, 0.68, 0.58, 0.62, 1.05, 0.68, 0.68, 0.76],
        bold_rows={1, 3}, highlight_rows={1, 3}, font_size=6.8,
        caption="Table 4 — Bear / Base / Bull Audited 3-Case Scenario Summary (BS Check = $0.00 All Cases)",
        source="NVS_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; Case=1/2/3 audited) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_revenue_and_core_ebit.png",
              "Bear / Base / Bull Scenario Revenue Trajectory & Implied Share Price Distribution",
              "Audited 3-case Excel recalculations (Scenarios!Case = 1/2/3), internal draft model [ASSUMPTION].")

    # ==========================================================================
    # SECTION 5: VALUATION ANALYSIS (FULL TASK 3 INTEGRATION + PRIORITY CHARTS)
    # ==========================================================================
    add_section_h1(doc, "5. Valuation Analysis", page_break=True)

    val_secs = parse_md_sections(VALUATION_MD)
    add_section_h2(doc, "5.1 Multi-Methodology Valuation Summary & Price Target Derivation")
    if "2. Multi-Methodology Valuation Reconciliation" in val_secs:
        render_md_lines(doc, val_secs["2. Multi-Methodology Valuation Reconciliation"])

    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Novartis AG Valuation Football Field — DCF, Trading Comps, Scenario & 52-Week Trading Ranges",
        "NVS_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), Yahoo Finance (2026-11-27) [ASSUMPTION]."
    )

    add_section_h2(doc, "5.2 Gross-Capitalization USD WACC Build")
    if "3. Weighted Average Cost of Capital (WACC) Build — USD Gross-Cap Basis" in val_secs:
        render_md_lines(doc, val_secs["3. Weighted Average Cost of Capital (WACC) Build — USD Gross-Cap Basis"])

    add_section_h2(doc, "5.3 Discounted Cash Flow (DCF) Model, Equity Bridge & 5×5 Sensitivities")
    if "4. Discounted Cash Flow (DCF) Analysis (`FY2026E–FY2030E`, EOY Discounting)" in val_secs:
        render_md_lines(doc, val_secs["4. Discounted Cash Flow (DCF) Analysis (`FY2026E–FY2030E`, EOY Discounting)"])

    add_chart(
        doc, "chart_18_dcf_ufcf_and_ev_bridge.png",
        "DCF Valuation Build: 5-Year Explicit UFCF Discounting & Enterprise-to-Equity Value Bridge",
        "NVS_Financial_Model_2026-11-30.xlsx (DCF tab; EOY discounting t = 1.0..5.0; SBC expensed) [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "DCF 2-Way Sensitivity Heatmap — Implied Share Price Across WACC (6.61%–8.61%) & Terminal Growth g (1.50%–3.50%)",
        "Live-formula 5×5 sensitivity grid (NVS_Financial_Model_2026-11-30.xlsx, DCF!C50:G54) [ASSUMPTION]."
    )

    add_section_h2(doc, "5.4 Comparable Company Analysis (10 Global Large-Cap Biopharma Peers)")
    if "5. Comparable Company Analysis (10 Large-Cap Global Biopharma Peers)" in val_secs:
        render_md_lines(doc, val_secs["5. Comparable Company Analysis (10 Large-Cap Global Biopharma Peers)"])

    add_chart(
        doc, "chart_16_peer_ev_ebitda_comparison.png",
        "Trading Comparables: LTM EV / EBITDA Multiples Across 10 Global Biopharma Peers vs. NVS",
        "Yahoo Finance (2026-11-27 close), Novartis Q3 2026 Form 6-K, internal draft model."
    )
    add_chart(
        doc, "chart_17_peer_forward_pe_and_yield.png",
        "Trading Comparables: Forward P/E (NTM) and Dividend Yield Across Global Biopharma Peers",
        "Yahoo Finance (2026-11-27 close), Novartis FY2025/FY2026E dividend policy, internal draft model."
    )

    add_section_h2(doc, "5.5 Catalysts & Key Valuation Risks")
    if "7. Key Catalysts & Risks to 12-Month Price Target" in val_secs:
        render_md_lines(doc, val_secs["7. Key Catalysts & Risks to 12-Month Price Target"])

    # ==========================================================================
    # APPENDIX A: EXTENDED BRAND-LEVEL REVENUE DISAGGREGATION
    # ==========================================================================
    add_section_h1(doc, "Appendix A: Disaggregated Brand-Level Revenue Schedule (FY23A–FY30E)", page_break=True)
    brand_rows_tbl = []
    for bname, vals in SNAP["brand_sales"].items():
        short_b = bname if len(bname) <= 34 else bname[:32] + ".."
        brand_rows_tbl.append([short_b] + [f"${v:,.0f}" for v in vals])
    brand_rows_tbl.append(["Total Net Sales to Third Parties"] + [f"${v:,.0f}" for v in is_d["net_sales"]])
    add_styled_table(
        doc, p_cols, brand_rows_tbl,
        col_widths=[1.80] + [0.60] * 9,
        highlight_rows={len(brand_rows_tbl) - 1}, font_size=6.5,
        caption="Table A1 — Complete Disaggregated Brand & Pipeline Revenue Model (USD Millions, 2026 Reclassified Basis)",
        source="Novartis FY2025 Form 20-F Note 4, Q3 2026 Form 6-K Note 9, NVS_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION]."
    )

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # ==========================================================================
    add_section_h1(doc, "Appendix B: Data Sources & Primary Regulatory References", page_break=True)
    add_body(doc, "All historical financial statements, product revenues, balance-sheet items, and clinical disclosures are verified directly against primary SEC EDGAR filings (CIK 0001114448) and Yahoo Finance market feeds as of November 27, 2026:")

    sources = [
        ("Novartis AG FY2025 Form 20-F (filed 2026-02-04)", "https://www.sec.gov/Archives/edgar/data/1114448/000111444826000004/nvs-20251231.htm"),
        ("Novartis AG FY2024 Form 20-F (filed 2025-01-31)", "https://www.sec.gov/Archives/edgar/data/1114448/000137036825000004/nvs-20241231.htm"),
        ("Novartis AG Q3 & 9M 2026 Form 6-K Interim Financial Report (filed 2026-10-27)", "https://www.sec.gov/Archives/edgar/data/1114448/000111444826000014/a261027-6k.htm"),
        ("Novartis AG H1/Q2 2026 Form 6-K Interim Financial Report (filed 2026-07-21)", "https://www.sec.gov/Archives/edgar/data/1114448/000111444826000012/nvs-20260630.htm"),
        ("Novartis AG Q1 2026 Form 6-K Financial Report (filed 2026-04-28)", "https://www.sec.gov/Archives/edgar/data/1114448/000111444826000010/a260428-6k.htm"),
        ("Novartis AG Meet Novartis Management 2026 Form 6-K (+5% cc 2026–2031 CAGR, filed 2026-11-19)", "https://www.sec.gov/Archives/edgar/data/1114448/000117184326007584/f6k_111926.htm"),
        ("Novartis AG Rhapsido Phase III RECHARGE-1/-2 HS Topline Form 6-K (filed 2026-11-30)", "https://www.sec.gov/Archives/edgar/data/1114448/000117184326007768/f6k_113026.htm"),
        ("Novartis Capital Corp $5.5B USD Senior Notes Form 6-K (filed 2026-11-12)", "https://www.sec.gov/Archives/edgar/data/1114448/000110465926126289/tm2629242d6_6k.htm"),
        ("Novartis Capital Corp $11.0B USD Senior Notes Form 6-K (filed 2026-03-18)", "https://www.sec.gov/Archives/edgar/data/1114448/000110465926031037/tm268725d5_6k.htm"),
        ("Novartis AG del-desiran Phase III HARBOR Update Form 6-K (filed 2026-09-08)", "https://www.sec.gov/Archives/edgar/data/1114448/000117184326005908/f6k_090826.htm"),
        ("Novartis AG pelacarsen Phase III Lp(a)HORIZON Update Form 6-K (filed 2026-09-04)", "https://www.sec.gov/Archives/edgar/data/1114448/000117184326005896/f6k_090426.htm"),
        ("Novartis AG remibrutinib Phase III REMODEL-1/-2 RMS Form 6-K (filed 2026-09-01)", "https://www.sec.gov/Archives/edgar/data/1114448/000117184326005824/f6k_090126.htm"),
        ("Novartis AG CFO Appointment (Mukul Mehta) Form 6-K (filed 2025-07-17)", "https://www.sec.gov/Archives/edgar/data/1114448/000117184325004531/f6k_071725.htm"),
        ("SEC EDGAR XBRL Companyfacts API (CIK 0001114448, verified live 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001114448.json"),
        ("Yahoo Finance Market, FX & 10-Peer Valuation Feeds (NVS, NOVN.SW, CHF=X, ^TNX, close 2026-11-27)", "https://finance.yahoo.com/quote/NVS"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        rb = p.add_run("• ")
        rb.bold = True
        rb.font.name = "Calibri"
        rb.font.size = Pt(9.0)
        rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # ==========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # ==========================================================================
    add_section_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for investment decisions without independent human verification.",
        "**Not Investment Advice / No Solicitation:** This draft is provided strictly for internal informational and analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, ADR, or financial instrument of Novartis AG or any comparable company.",
        "**Accounting Basis, Data & Assumption Notice:** All historical financial figures are sourced directly from Novartis AG's primary SEC Form 20-F and Form 6-K filings (prepared under IFRS Accounting Standards in USD) and verified live against SEC EDGAR XBRL data. Non-IFRS Core Operating Income, Core EPS, and Free Cash Flow are presented strictly as reconciled supplemental metrics alongside statutory IFRS figures, and Share-Based Compensation is strictly expensed in IFRS EBIT and DCF UFCF. Forward financial projections, peak-sales estimates, WACC parameters, and target multiples represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human analyst verification. Any unverified figure is explicitly labeled [UNSOURCED].",
        "**Rating System Definitions:** Standardized 12-month expected capital-return rating thresholds: **BUY** (>= +15.0% expected upside), **HOLD** (-10.0% to +15.0% expected return), and **SELL** (<= -10.0% expected downside). Past performance and clinical trial outcomes are not indicative of future results."
    ]
    for dtxt in disclaimers:
        add_body(doc, dtxt, space_after=4.5, size=8.6)

    sign_rows = [
        ["Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date / Market Close As-Of", "2026-11-30 / 2026-11-27 Close ($154.08 NYSE: NVS)"],
        ["Automated Verification Status", "recalc_xlsx: PASS (0 errors) | validate_dcf: PASS | verify_coverage: 0 FAILs"],
    ]
    add_styled_table(
        doc, ["Review Governance Field", "Status / Attribution"], sign_rows,
        col_widths=[2.4, 4.8], right_align_from=2, bold_rows={0, 1}, font_size=8.4,
        caption="Internal Review & Sign-Off Block"
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved initiation report DOCX to {OUT_DOCX} (Figures embedded: {FIG_COUNTER})")


if __name__ == "__main__":
    build_report()
