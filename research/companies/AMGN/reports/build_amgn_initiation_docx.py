#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage Report Draft (.docx)
for Amgen Inc. (NASDAQ: AMGN).
Report Date: 2026-11-30 | Market Close: 2026-11-27 | SEC CIK: 0000318154.

Reads live cached values directly from the LibreOffice-recalculated AMGN_Financial_Model_2026-11-30.xlsx,
converts Task 1 & Task 3 markdown cleanly to native Word styles (zero raw markdown tokens),
embeds all 21 300-DPI charts at <= 5.95" width, and includes clickable SEC hyperlinks and
mandatory Disclosures & Important Disclaimers.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
AMGN_DIR = REPO_ROOT / "research" / "companies" / "AMGN"
MODEL_PATH = AMGN_DIR / "models" / "AMGN_Financial_Model_2026-11-30.xlsx"
RES_MD = AMGN_DIR / "reports" / "AMGN_Research_Document_2026-11-30.md"
VAL_MD = AMGN_DIR / "reports" / "AMGN_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = AMGN_DIR / "reports" / "charts"
SNAP_PATH = AMGN_DIR / "data" / "model_snapshot.json"
DOCX_OUT = AMGN_DIR / "reports" / "AMGN_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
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
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into native Word runs."""
    # First replace markdown links [label](url) with plain label (full URLs live in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1", text)
    # Remove inline backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** and *italic*
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = token_re.split(text)
    for part in parts:
        if not part:
            continue
        bold = False
        italic = False
        clean = part
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            bold = True
            clean = part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            italic = True
            clean = part[1:-1]
        r = p.add_run(clean)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = bold
        r.italic = italic


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
        # Add bottom border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, bullet: str = "• ", size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    p_src = doc.add_paragraph()
    p_src.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = MUTED_RGB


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
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.bold = True
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths:
            cell.width = Inches(col_widths[j])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths:
                cell.width = Inches(col_widths[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (j == 0 and "**" in str(val))
            r.font.color.rgb = DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown file into top-level ## sections cleanly."""
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for line in md_path.read_text(encoding="utf-8").splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly with zero raw tokens."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading(doc, ln[4:].strip(), level=3)
            i += 1
            continue
        if ln.startswith("|"):
            # Collect full markdown table
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = set()
                hl_rows = set()
                for r_raw in tbl_lines[2:]:
                    cells = [c.strip() for c in r_raw.strip("|").split("|")]
                    if len(cells) < len(headers):
                        cells += [""] * (len(headers) - len(cells))
                    idx = len(body)
                    if any(k in cells[0].lower() for k in ("total", "blended", "median", "probability-weighted", "amgen inc.")):
                        b_rows.add(idx)
                        if any(k in cells[0].lower() for k in ("total revenues", "blended", "amgen inc.", "probability-weighted")):
                            hl_rows.add(idx)
                    body.append(cells[: len(headers)])
                f_sz = 7.4 if len(headers) >= 9 else (7.9 if len(headers) >= 7 else 8.3)
                add_styled_table(doc, headers, body, right_align_from=1, bold_rows=b_rows, highlight_rows=hl_rows, font_size=f_sz)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip())
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", ln)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), bullet=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Italics source footnote
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*"))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        add_body_p(doc, ln)
        i += 1


def fmt_m(val: Any) -> str:
    if val is None:
        return "-"
    v = float(val)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(val: Any, dec: int = 1) -> str:
    if val is None:
        return "-"
    return f"{float(val)*100:.{dec}f}%"


def fmt_eps(val: Any) -> str:
    if val is None:
        return "-"
    return f"${float(val):.2f}"


def build_docx() -> None:
    snap = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
    hl = snap["headline"]
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_rev = wb["Revenue Model"]

    res_secs = parse_md_sections(RES_MD)
    val_secs = parse_md_sections(VAL_MD)

    doc = Document()

    # Page Setup: US Letter, 0.70" margins (gives 7.1" usable width -> 6.0" charts sit with crisp margins!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("AMGEN INC. (NASDAQ: AMGN) — INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.0)
        rh.font.color.rgb = MUTED_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(8.0); rf1.font.color.rgb = MUTED_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(8.0); rf2.font.color.rgb = MUTED_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

        # First Page Footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rfp = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
        rfp.font.name = "Calibri"; rfp.font.size = Pt(7.8); rfp.font.color.rgb = MUTED_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(4)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.font.bold = True; rd.font.color.rgb = RED_RGB

    # Masthead Table (Navy banner + Rating Callout)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mast.autofit = False
    c_left, c_right = mast.rows[0].cells
    c_left.width = Inches(4.8)
    c_right.width = Inches(2.3)
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, SUBHDR_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=110, right=90)
    set_cell_margins(c_right, top=70, bottom=70, left=90, right=90)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  BIOTECHNOLOGY & BIOPHARMA\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Amgen Inc. (NASDAQ: AMGN)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(17); r2.font.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = pl.add_run("Elite Multi-Pillar LOE Transition & MariTide Optionality Largely Priced In Ahead of Binary IRS Tax Court & Phase 3 Readouts")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.2); r3.font.italic = True; r3.font.color.rgb = WHITE_RGB

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: HOLD\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.bold = True; rr1.font.color.rgb = NAVY_RGB
    rr2 = pr.add_run(f"12M Target Price: ${hl['target_rounded']:.2f}\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11); rr2.font.bold = True; rr2.font.color.rgb = DARK_RGB
    rr3 = pr.add_run(f"Price (2026-11-27): ${hl['current_price']:.2f}\n")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(9.2); rr3.font.color.rgb = DARK_RGB
    rr4 = pr.add_run(f"Implied Return: {hl['implied_return']*100:+.1f}% (+{hl['implied_total_return']*100:.1f}% Tot.)")
    rr4.font.name = "Calibri"; rr4.font.size = Pt(9.0); rr4.font.bold = True; rr4.font.color.rgb = NAVY_RGB

    # Key Snapshot Bar (4 rows x 4 columns = 8 key metrics!)
    snap_tbl = doc.add_table(rows=4, cols=4)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    snap_tbl.autofit = False
    set_table_borders(snap_tbl)
    meta_rows = [
        ("Report / Close Date", "2026-11-30 / 2026-11-27", "Market Cap / EV", f"${hl['market_cap']/1000:.1f}B / ${hl['current_ev']/1000:.1f}B"),
        ("52-Week Trading Range", "$312.39 – $483.99", "Bear / Base / Bull", "$389 / $533 / $691"),
        ("Net Debt / BeOne Stake", "$40.8B / $6.9B (~17%)", "WACC / Term. g / Exit", "7.65% / 2.50% / 15.5x"),
        ("Indicated Div. / Yield", "$10.08 / 2.1%", "Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx_r, (l1, v1, l2, v2) in enumerate(meta_rows):
        vals_row = [l1, v1, l2, v2]
        for idx_c, txt in enumerate(vals_row):
            cell = snap_tbl.rows[idx_r].cells[idx_c]
            cell.width = Inches(1.50 if idx_c % 2 == 0 else 2.05)
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)
            if idx_c % 2 == 0:
                shade_cell(cell, GREY_HEX)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.bold = (idx_c % 2 == 0); r.font.color.rgb = DARK_RGB

    # Compact Figure 1 Stock Chart on Page 1 (sized to fit Page 1 cleanly with zero table spillover)
    add_chart(
        doc, "chart_01_stock_price_1y.png",
        "Figure 1 — Amgen Inc. (NASDAQ: AMGN) 12-Month Stock Performance vs. 12M Target ($533.00)",
        "Yahoo Finance daily closes through 2026-11-27 & AMGN Financial Model [ASSUMPTION].",
        width_in=3.85,
    )

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating at HOLD with $533.00 12M Target (+12.4% Price Return / +14.6% Total Return):** Blending 65% intrinsic DCF ($561.99 Perpetuity at 7.65% WACC / 2.50% g; $577.32 Exit Multiple at 15.5x FY30E EBITDA, EOY t=5.0) with 35% trading comps ($484.76 EV/FY27E EBITDA; $447.31 FY27E Non-GAAP P/E) yields $533.18 raw ($533.00 rounded), closely aligned with our 25/50/25 probability-weighted value ($536.50).",
        "**Multi-Pillar Growth Overcoming the Denosumab LOE Cliff:** Despite Prolia (-45% YoY) and XGEVA (-47%) biosimilar erosion, Q3 2026 revenue grew +8.5% to $10,365M across 17 double-digit growers—led by Repatha (+37% to $1,085M; VESALIUS-CV 20% mortality reduction), EVENITY (+39% to $751M), UPLIZNA (+191% to $451M), IMDELLTRA (+128% to $406M; DeLLphi-305 58% OS risk reduction), TEZSPIRE (+43%), and PAVBLU (+41%).",
        "**Structural GAAP Margin Inflection & Rapid Post-Horizon Deleveraging:** As Horizon acquired intangible amortization declines per Q3 2026 10-Q Note 8 from $4.3B (FY25A) to $2.1B (FY30E), GAAP EBIT margin expands from 24.7% to 43.6% and Levered FCF scales from $8.1B to $19.5B, slashing Net Debt/EBITDA from 3.2x (FY25A) to 0.6x (FY30E) while funding $10.08+/sh dividends and buyback resumption.",
        "**Binary Catalysts & Premium Multiple Warrant Patience at $474.08:** Following a +51.8% rally off 52W lows ($312.39), AMGN trades at 17.2x LTM EV/EBITDA (ex-$7.3B BeOne/public equities) and 19.6x FY27E Non-GAAP EPS ($24.18) vs. 16.2x / 16.1x peer medians—leaving balanced risk/reward ahead of the imminent late-2026/early-2027 U.S. Tax Court IRS ruling ($10.7B+ asserted) and 2027 Phase 3 MARITIME MariTide readouts.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet="■ ", size=7.9, space_after=1.5)

    # Page 1 Financial Summary Table (FY2024A–FY2030E directly from Excel — compact single-line labels!)
    p1_cols = [6, 7, 9, 10, 11, 12, 13]  # FY24A, FY25A, FY26E, FY27E, FY28E, FY29E, FY30E
    p1_hdrs = ["Summary Financials ($M, exc. EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    p1_rows = [
        ["Total Revenues", *[fmt_m(ws_is.cell(8, c).value) for c in p1_cols]],
        ["YoY Revenue Growth (%)", *[fmt_pct(ws_is.cell(9, c).value) for c in p1_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is.cell(17, c).value) for c in p1_cols]],
        ["GAAP Operating Margin (%)", *[fmt_pct(ws_is.cell(18, c).value) for c in p1_cols]],
        ["GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(35, c).value) for c in p1_cols]],
        ["GAAP Net Income", *[fmt_m(ws_is.cell(24, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_eps(ws_is.cell(29, c).value) for c in p1_cols]],
        ["Non-GAAP Diluted EPS ($)", *[fmt_eps(ws_is.cell(43, c).value) for c in p1_cols]],
        ["Levered Free Cash Flow (FCF)", *[fmt_m(ws_cf.cell(32, c).value) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.55, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
        right_align_from=1, bold_rows={0, 2, 4, 6, 7, 8}, highlight_rows={0, 7, 8},
        font_size=7.2,
        source="Amgen Inc. FY2025 Form 10-K, Q3 2026 Form 10-Q & AMGN Financial Model (Base Case = 2) [ASSUMPTION].",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE INVESTMENT SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Update fields in Microsoft Word or LibreOffice to refresh page numbers. All financial statements, tables, and charts in this draft are programmatically synchronized to AMGN_Financial_Model_2026-11-30.xlsx.", size=8.3)

    add_heading(doc, "Executive Investment Thesis & Key Debates", level=1)
    render_md_lines(doc, res_secs.get("Executive Summary & Headline Takeaways", []))
    add_chart(
        doc, "chart_02_relative_performance_1y.png",
        "Figure 2 — 12-Month Relative Performance: AMGN (+51.8% Off 52W Lows) vs. S&P 500, IBB & XLV",
        "Yahoo Finance daily closes through 2026-11-27.",
    )

    # =========================================================================
    # SECTION 1–9: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Company 101: Business Model, History, Leadership & Competitive Position", level=1)

    company_sections = [
        ("1. Company Overview", None),
        ("2. Company History", None),
        ("3. Management Team & Corporate Governance", None),
        ("4. Products, Services & Late-Stage Pipeline", [
            ("chart_05_growth_engines_vs_loe_bridge.png",
             "Figure 5 — Portfolio Transformation: Growth Engines & Pipeline Overpowering LOE/IRA Cliff (FY25A–FY30E)",
             "FY2025 10-K Note 3 & AMGN Financial Model (Base Case) [ASSUMPTION]."),
            ("chart_06_q3_2026_product_growth_bars.png",
             "Figure 6 — Q3 2026 YoY Product Sales Growth Across 16 Principal & Emerging Franchises",
             "Amgen Inc. Q3 2026 Earnings Release (2026-11-03) & Q3 2026 Form 10-Q Note 3."),
        ]),
        ("5. Customers, Reimbursement & Go-to-Market", None),
        ("6. Industry Overview", None),
        ("7. Competitive Landscape", None),
        ("8. Market Opportunity (TAM)", None),
        ("9. Risk Assessment", None),
    ]
    for sec_title, charts_list in company_sections:
        add_heading(doc, sec_title, level=2)
        render_md_lines(doc, res_secs.get(sec_title, []))
        if charts_list:
            for fn, cap, src in charts_list:
                add_chart(doc, fn, cap, src)

    # =========================================================================
    # FINANCIAL ANALYSIS, PROJECTIONS, CASH FLOW & DELEVERAGING
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Financial Analysis, Projection Assumptions & Capital Allocation", level=1)

    add_heading(doc, "1. Historical Trajectory & Quarterly Operational Inflection", level=2)
    add_body_p(
        doc,
        "Between FY2021A and FY2025A, Amgen expanded consolidated revenues from $25,979M to $36,751M (+9.1% 4-year CAGR), driven by the October 2023 Horizon Therapeutics acquisition ($27.8B) and rapid organic volume expansion across Repatha, EVENITY, TEZSPIRE, BLINCYTO, UPLIZNA, IMDELLTRA, and biosimilars. Crucially, Q1–Q3 2026 results validate a decisive profitability inflection: quarterly revenue climbed from $8,618M in Q1 2026 to $10,365M in Q3 2026 (+8.5% YoY), while GAAP operating margins expanded sharply from 24.7% in FY2025A to 35.8% in Q3 2026 (37.5% of product sales) as Horizon acquisition inventory step-up and intangible amortization rolled down and operating leverage accelerated (Q3 2026 Form 10-Q; Q3 2026 Earnings Release).",
    )
    add_chart(
        doc, "chart_07_quarterly_inflection_2025_2026.png",
        "Figure 7 — Quarterly Revenue Scale & GAAP Operating Margin Inflection (Q1 2025 – Q3 2026)",
        "Amgen Inc. FY2025 Form 10-K & Q1–Q3 2026 Form 10-Q SEC filings.",
    )

    add_heading(doc, "2. Revenue Model: Commercial Pillars, Geography & MariTide Ramp [ASSUMPTION]", level=2)
    add_body_p(
        doc,
        "Our 5-year Base Case projects total revenues rising from $36,751M (FY2025A) to $39,450M in FY2026E (+7.3% YoY, squarely inside management's $38.9B–$39.7B guidance), moderating through the FY2027E LOE/IRA trough to $41,120M (+4.2% YoY as Prolia/XGEVA biosimilars and Otezla's January 2027 Medicare Part D MFP cut absorb peak impact), before re-accelerating to $44,720M (FY2028E, +8.8%), $48,990M (FY2029E, +9.5%), and $53,410M (FY2030E, +9.0% — a 7.8% 5-year CAGR). Geographic mix remains anchored ~71.5%–73.0% in the United States ($26,419M FY2025A → $38,989M FY2030E) with ROW expanding from $10,332M to $14,421M as international launches of EVENITY, TEPEZZA (Japan Chronic-J), UPLIZNA, and IMDELLTRA mature.",
    )
    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 — Revenue by Commercial Pillar & Late-Stage Pipeline (FY2023A–FY2030E)",
        "FY2025 10-K Note 3, Q3 2026 10-Q Note 3 & AMGN Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 — Revenue by Geography: U.S. vs. Rest of World (FY2023A–FY2030E)",
        "FY2025 10-K Note 3, Q3 2026 10-Q Note 3 & AMGN Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_08_revenue_and_growth_trajectory.png",
        "Figure 8 — Consolidated Total Revenue ($B) & YoY Growth Trajectory (FY2021A–FY2030E)",
        "SEC XBRL FY2021–FY2025 10-Ks & AMGN Financial Model (Base Case) [ASSUMPTION].",
    )

    # Full Consolidated Income Statement Table (FY23A..FY30E)
    is_cols = [5, 6, 7, 8, 9, 10, 11, 12, 13]
    is_hdrs = ["Income Statement ($M, exc. EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_specs = [
        ("Total Revenues", 8, fmt_m),
        ("YoY Growth (%)", 9, fmt_pct),
        ("Cost of Sales (incl. Intang. Amort.)", 10, fmt_m),
        ("Gross Profit (GAAP)", 11, fmt_m),
        ("Gross Margin (%)", 12, fmt_pct),
        ("Research & Development (R&D)", 13, fmt_m),
        ("Selling, General & Admin (SG&A)", 14, fmt_m),
        ("Other Operating Expenses", 15, fmt_m),
        ("Operating Income (GAAP EBIT)", 17, fmt_m),
        ("GAAP Operating Margin (%)", 18, fmt_pct),
        ("Interest Expense, net", 19, fmt_m),
        ("Other Income / (Expense), net", 20, fmt_m),
        ("Pre-Tax Income (EBT)", 21, fmt_m),
        ("Provision for Income Taxes", 22, fmt_m),
        ("Effective Tax Rate (%)", 23, fmt_pct),
        ("Net Income (GAAP)", 24, fmt_m),
        ("Diluted Shares (M)", 27, lambda v: f"{float(v):.1f}"),
        ("GAAP Diluted EPS ($)", 29, fmt_eps),
        ("Total D&A (Depr. + Intang. Amort.)", 34, fmt_m),
        ("GAAP EBITDA (SBC Expensed)", 35, fmt_m),
        ("Stock-Based Comp. (Memo, Expensed)", 37, fmt_m),
        ("Non-GAAP Diluted EPS (Memo, $)", 43, fmt_eps),
    ]
    is_rows = [[lbl, *[fn(ws_is.cell(r, c).value) for c in is_cols]] for lbl, r, fn in is_specs]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.88, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58],
        right_align_from=1, bold_rows={0, 3, 8, 12, 15, 17, 19, 21}, highlight_rows={0, 8, 15, 17, 21},
        font_size=7.3,
        caption="Table 1 — Consolidated Statements of Income & Non-GAAP EPS Reconciliation (FY2023A–FY2030E)",
        source="FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model (Income Statement Tab; SBC Strictly Expensed) [ASSUMPTION].",
    )

    add_heading(doc, "3. GAAP Margin Expansion, Intangible Roll-Off & R&D Discipline", level=2)
    add_body_p(
        doc,
        "A core pillar of Amgen's multi-year earnings power is mechanical GAAP operating margin convergence. Per Q3 2026 Form 10-Q Note 8, scheduled amortization of finite-lived acquired intangible assets declines from $4,787M in FY2024A and $4,280M in FY2025A to $3,575M in FY2026E, $3,500M in FY2027E, $2,800M in FY2028E, $2,200M in FY2029E, and $2,100M in FY2030E—creating a 770 bps structural GAAP gross margin tailwind over five years. Simultaneously, R&D peaks at ~20.0% of revenue in FY2026E–FY2027E ($7.9B–$8.2B) to execute the 10-trial Phase 3 MARITIME obesity/cardiometabolic program before moderating toward 18.2% by FY2030E, while SG&A leverages from 19.2% (FY2025A) to 16.1%. Crucially, we keep Stock-Based Compensation (~1.35% of revenue; $494M FY2025A → $721M FY2030E) strictly expensed inside GAAP EBIT and DCF UFCF—never adding it back.",
    )
    add_chart(
        doc, "chart_09_margin_expansion_convergence.png",
        "Figure 9 — Structural Margin Expansion & GAAP-to-Non-GAAP Operating Margin Convergence (FY21A–FY30E)",
        "FY2025 10-K, Q3 2026 10-Q Note 8 & AMGN Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_10_intangible_amort_stepdown.png",
        "Figure 10 — Acquired Intangible Amortization Roll-Off (Note 8) & GAAP vs. Non-GAAP EPS Convergence",
        "Q3 2026 Form 10-Q Note 8 Schedule & AMGN Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_11_rd_and_sbc_intensity.png",
        "Figure 11 — R&D Investment Intensity (MARITIME Phase 3 Peak) & Disciplined SBC Profile",
        "FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model [ASSUMPTION].",
    )

    add_heading(doc, "4. Cash Flow Generation, Post-Horizon Deleveraging & Capital Allocation", level=2)
    add_body_p(
        doc,
        "Amgen's cash conversion remains elite even through peak manufacturing CapEx ($2.6B in FY2026E for North Carolina and Ohio biologics plants, moderating toward ~4.8% of revenue by FY2030E). Levered Free Cash Flow expands from $8,100M in FY2025A (which absorbed the final $1.8B TCJA repatriation tax payment) and $9,581M LTM Q3 2026 to $11,094M in FY2026E, $12,771M in FY2027E, and $19,514M by FY2030E (36.5% FCF margin; $75.4B cumulative 5-year FCF). Following $10.6B of gross debt reduction from FY2023 peak ($64.6B → $54.0B at Q3 2026), our Base Case models $12.6B in additional net debt paydown through FY2030E—lowering Net Debt / GAAP EBITDA from 3.2x (FY2025A) and 2.4x (Q3 2026) to 0.6x by FY2030E—while funding 5% annual dividend growth ($10.08/sh FY2026E → $12.25/sh FY2030E) and resuming $2.0B–$4.5B/year in share repurchases starting FY2027E under the $6.8B remaining authorization.",
    )
    cf_specs = [
        ("Operating Cash Flow (CFO)", 16, fmt_m),
        ("Capital Expenditures (PP&E)", 18, fmt_m),
        ("Levered Free Cash Flow (FCF)", 32, fmt_m),
        ("FCF Margin (% of Revenue)", 33, fmt_pct),
        ("Net Debt Issuance / (Repayment)", 21, fmt_m),
        ("Share Repurchases", 22, fmt_m),
        ("Dividends Paid", 23, fmt_m),
        ("Ending Cash & Equivalents", 28, fmt_m),
    ]
    cf_rows = [[lbl, *[fn(ws_cf.cell(r, c).value) for c in is_cols]] for lbl, r, fn in cf_specs]
    add_styled_table(
        doc, ["Cash Flow & Capital Allocation ($M)"] + is_hdrs[1:], cf_rows,
        col_widths=[1.88, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58],
        right_align_from=1, bold_rows={0, 2, 7}, highlight_rows={2, 7},
        font_size=7.4,
        caption="Table 2 — Cash Flow Statement & Capital Allocation Summary (FY2023A–FY2030E)",
        source="FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model (Cash Flow Statement Tab) [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_12_fcf_and_conversion.png",
        "Figure 12 — Cash Flow Engine: CFO, CapEx & Levered Free Cash Flow Trajectory (FY21A–FY30E)",
        "FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_13_deleveraging_and_debt_profile.png",
        "Figure 13 — Post-Horizon Balance Sheet Repair: Gross Debt, Cash & Net Leverage (FY21A–FY30E)",
        "FY2025 10-K, Q3 2026 10-Q Note 9 & AMGN Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_14_debt_maturity_wall.png",
        "Figure 14 — Long-Dated Senior Note Maturity Schedule ($55.8B Principal as of Sept 30, 2026)",
        "Amgen Inc. Q3 2026 Form 10-Q, Note 9 (Financing Arrangements).",
    )
    add_chart(
        doc, "chart_15_capital_allocation_waterfall.png",
        "Figure 15 — Capital Allocation Evolution: Dividends, Deleveraging & Buyback Resumption (FY21A–FY30E)",
        "FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model (Base Case) [ASSUMPTION].",
    )

    # =========================================================================
    # VALUATION ANALYSIS SECTION (FROM TASK 3 + EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Valuation Analysis, Peer Benchmarking & Scenario Framing", level=1)

    val_section_order = [
        ("1. Executive Valuation Conclusion", None),
        ("3. WACC Build (Gross-Capitalization Weights `E + D + P`)", None),
        ("4. Discounted Cash Flow (DCF) Analysis (EOY Discounting, `t = 5.0` TV)", [
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 28 — DCF Perpetuity 5x5 Sensitivity Heatmap: WACC vs. Terminal Growth Rate (g)",
             "AMGN Financial Model (DCF Tab, Live SUMPRODUCT Grid; EOY t=5.0) [ASSUMPTION]."),
            ("chart_29_dcf_exit_mult_heatmap.png",
             "Figure 29 — DCF Exit Multiple 5x5 Sensitivity Heatmap: WACC vs. Exit EV/EBITDA Multiple",
             "AMGN Financial Model (DCF Tab, Live SUMPRODUCT Grid; EOY t=5.0) [ASSUMPTION]."),
        ]),
        ("5. Comparable Company Analysis (9 Large-Cap Biotech & Biopharma Peers)", [
            ("chart_16_comps_growth_vs_multiple.png",
             "Figure 16 — Large-Cap Biopharma Comps: EBITDA Margin vs. EV/LTM EBITDA (9 Peers + AMGN)",
             "Yahoo Finance (2026-11-27/30) & AMGN Financial Model (Comparable Companies Tab)."),
            ("chart_17_peer_forward_pe_and_ev_ebitda.png",
             "Figure 17 — Relative Valuation Benchmarking: Forward P/E & EV/LTM EBITDA vs. Peer Medians",
             "Yahoo Finance (2026-11-27/30) & AMGN Financial Model (Comparable Companies Tab)."),
        ]),
        ("6. Blended 12-Month Target Price, Scenarios & IRS Litigation Sensitivity", [
            ("chart_32_valuation_football_field.png",
             "Figure 32 — Amgen Inc. (NASDAQ: AMGN) Valuation Football Field ($474.08 Current vs. $533.00 Target)",
             "AMGN Financial Model (Valuation Summary Tab) & Yahoo Finance (2026-11-27) [ASSUMPTION]."),
            ("chart_30_scenario_and_irs_payoff.png",
             "Figure 30 — Bear / Base / Bull Scenario Payoff ($389 / $533 / $691) & IRS Tax Court Cash Sensitivity",
             "AMGN Financial Model (Scenarios & Valuation Summary Tabs) & Q3 2026 10-Q Note 4 [ASSUMPTION]."),
        ]),
        ("7. Key Upcoming Catalysts & Investment Risks", None),
    ]
    for sec_title, charts_list in val_section_order:
        clean_title = sec_title.replace("`", "")
        add_heading(doc, clean_title, level=2)
        render_md_lines(doc, val_secs.get(sec_title, []))
        if charts_list:
            for fn, cap, src in charts_list:
                add_chart(doc, fn, cap, src)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BALANCE SHEET & REVENUE MODEL)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix A: Extended Financial Model Schedules", level=1)

    bs_cols = [5, 6, 7, 8, 9, 10, 11, 12, 13]
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 '26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_specs = [
        ("Cash & Cash Equivalents", 6, fmt_m),
        ("Trade Receivables, net", 8, fmt_m),
        ("Inventories", 9, fmt_m),
        ("Total Current Assets", 11, fmt_m),
        ("PP&E, net", 12, fmt_m),
        ("Intangible Assets, net", 13, fmt_m),
        ("Goodwill", 14, fmt_m),
        ("Other Noncurrent Assets (incl. BeOne)", 15, fmt_m),
        ("Total Assets", 16, fmt_m),
        ("Total Current Liabilities", 21, fmt_m),
        ("Long-Term Debt", 22, fmt_m),
        ("Long-Term Tax Liabilities (UTBs)", 24, fmt_m),
        ("Total Liabilities", 26, fmt_m),
        ("Total Stockholders' Equity", 30, fmt_m),
        ("Total Liabilities & Equity", 31, fmt_m),
        ("Balance Check (Assets - L&E)", 32, lambda v: f"{float(v):.2f}"),
        ("Total Gross Debt", 33, fmt_m),
        ("Net Debt", 34, fmt_m),
        ("Net Debt / GAAP EBITDA (x)", 36, lambda v: f"{float(v):.2f}x"),
    ]
    bs_rows = [[lbl, *[fn(ws_bs.cell(r, c).value) for c in bs_cols]] for lbl, r, fn in bs_specs]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[1.88, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58],
        right_align_from=1, bold_rows={3, 8, 12, 13, 14, 15, 16, 17}, highlight_rows={8, 14, 15, 17},
        font_size=7.3,
        caption="Table A-1 — Consolidated Balance Sheets & Leverage Metrics (FY2023A–FY2030E; Balance Check = 0.00)",
        source="FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model (Balance Sheet Tab) [ASSUMPTION].",
    )

    rev_hdrs = ["Product Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = []
    for r in list(range(6, 26)):
        lbl = str(ws_rev.cell(r, 1).value).replace(" [ASSUMPTION]", "")
        if len(lbl) > 34:
            lbl = lbl[:32] + ".."
        rev_rows.append([lbl, *[fmt_m(ws_rev.cell(r, c).value) for c in is_cols]])
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[1.88, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58, 0.58],
        right_align_from=1, bold_rows={17, 19}, highlight_rows={19},
        font_size=7.1,
        caption="Table A-2 — Detailed Product & Late-Stage Pipeline Revenue Projections (FY2023A–FY2030E Base Case)",
        source="FY2025 10-K Note 3, Q3 2026 10-Q Note 3 & AMGN Financial Model (Revenue Model Tab) [ASSUMPTION].",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE SEC HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    add_body_p(doc, "All historical financial statements, product sales disaggregations, balance-sheet debt schedules, equity investment carrying values, stock-based award counts, and litigation disclosures in this report are sourced directly from Amgen Inc.'s primary SEC EDGAR filings (CIK 0000318154) and verified market data feeds:")

    sources = [
        ("Amgen Inc. FY2025 Form 10-K (filed 2026-02-13) — Consolidated Financial Statements, Note 3 Revenues, Note 5 SBC, Note 12 PP&E, Note 15 Financing",
         "https://www.sec.gov/Archives/edgar/data/318154/000031815426000010/amgn-20251231.htm"),
        ("Amgen Inc. Q3 2026 Form 10-Q (period ended 2026-09-30, filed 2026-11-04) — Condensed Statements, Note 3 Revenues, Note 4 Income Taxes / IRS Tax Court, Note 6 BeOne Equity Investments, Note 8 Intangibles / TAVNEOS, Note 9 Debt",
         "https://www.sec.gov/Archives/edgar/data/318154/000031815426000155/amgn-20260930.htm"),
        ("Amgen Inc. Q3 2026 Earnings Release (Form 8-K Exhibit 99.1, furnished 2026-11-03) — FY2026 Guidance, Non-GAAP Reconciliations & Clinical Pipeline Updates",
         "https://www.sec.gov/Archives/edgar/data/318154/000031815426000153/amgn-20260930earningsrelea.htm"),
        ("Amgen Inc. 2026 Definitive Proxy Statement (DEF 14A, filed 2026-04-07) — Executive Bios, Summary Compensation Table, Board Governance & Beneficial Ownership",
         "https://www.sec.gov/Archives/edgar/data/318154/000119312526145588/d13946ddef14a.htm"),
        ("Amgen Inc. SEC EDGAR Company Filings & XBRL CompanyFacts API (CIK 0000318154, retrieved 2026-11-30)",
         "https://www.sec.gov/edgar/browse/?CIK=0000318154"),
        ("Yahoo Finance Market Data (AMGN, ^TNX, ^GSPC, IBB, XLV, and 9 Large-Cap Biopharma Peers — market close 2026-11-27; retrieved 2026-11-30)",
         "https://finance.yahoo.com/quote/AMGN"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(3.5)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**Draft Status — Internal Review Only:** This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has not been approved for external client distribution, publication, or solicitation and requires formal review and sign-off by a supervising equity research analyst prior to any external use.",
        "**No Investment Advice or Offer:** Nothing contained herein constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to purchase or sell any financial instrument. Investors should conduct independent due diligence and consult licensed financial, legal, and tax advisors before making investment decisions.",
        "**Forward-Looking Estimates & Methodology Disclosure:** All financial projections (FY2026E–FY2030E), pipeline risk-adjusted revenue ramps (including MariTide, olpasiran, dazodalibep, xaluritamig, and oncology biosimilars), WACC parameters, terminal growth assumptions, scenario probability weights, and comparable multiples are forward-looking analyst estimates tagged [ASSUMPTION]. Actual financial results, clinical trial readouts, FDA regulatory decisions (including TAVNEOS), IRA/MFN pricing actions, and judicial outcomes (including U.S. Tax Court IRS transfer-pricing litigation) may differ materially.",
        "**GAAP vs. Non-GAAP & Stock-Based Compensation Policy:** GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout this report and accompanying Excel model. Stock-Based Compensation is treated strictly as a real economic operating expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-month expected price return thresholds: BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%. Based on an implied 12-month price return of +12.4% ($533.00 target vs. $474.08 close on 2026-11-27), Amgen Inc. (NASDAQ: AMGN) is assigned a rating of HOLD.",
    ]
    for d_txt in disclaimers:
        add_bullet_p(doc, d_txt, bullet="▪ ", size=8.6, space_after=3.5)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    sign_tbl.autofit = False
    set_table_borders(sign_tbl)
    sign_hdrs = ["Lead Research Analyst", "Supervisory Analyst Review", "Draft Staging Date"]
    sign_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]
    for j in range(3):
        c0 = sign_tbl.rows[0].cells[j]
        c1 = sign_tbl.rows[1].cells[j]
        c0.width = c1.width = Inches(2.36)
        shade_cell(c0, SUBHDR_HEX)
        set_cell_margins(c0, top=40, bottom=40, left=60, right=60)
        set_cell_margins(c1, top=45, bottom=45, left=60, right=60)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(sign_hdrs[j]); r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p1.add_run(sign_vals[j]); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = DARK_RGB

    DOCX_OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(DOCX_OUT)
    print(f"Saved institutional initiation report DOCX: {DOCX_OUT} ({DOCX_OUT.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()
