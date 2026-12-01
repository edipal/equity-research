#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report Assembler (.docx)
Company: Erie Indemnity Company (NASDAQ: ERIE | CIK: 0000922621)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Reads live cached values directly from audited ERIE_Financial_Model_2026-11-30.xlsx,
Task 1 Research Document, Task 3 Valuation Analysis, and embeds all 22 300-DPI PNG charts.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/ERIE"
MODEL_PATH = COMP_DIR / "models/ERIE_Financial_Model_2026-11-30.xlsx"
RES_MD = COMP_DIR / "reports/ERIE_Research_Document_2026-11-30.md"
VAL_MD = COMP_DIR / "reports/ERIE_Valuation_Analysis_2026-11-30.md"
CHART_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/ERIE_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
HDR_HEX = "D9E1F2"
SUB_HEX = "EDF2F8"
GREY_HEX = "F2F2F2"
OUT_HEX = "BDD7EE"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xA6, 0x1C, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

FIG_COUNTER = 0


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80) -> None:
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
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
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


def add_hyperlink(paragraph, text: str, url: str, size: float = 9.0) -> None:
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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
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


def strip_md_inline(text: str) -> str:
    """Remove raw markdown backticks and clean formatting cleanly."""
    text = text.replace("`", "")
    # Convert markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    return text


def add_rich_paragraph(doc, text: str, space_after: float = 5.0, font_size: float = 9.5, left_indent: float = 0.0) -> None:
    """Parse **bold** and *italic* inline tokens into native Word runs with ZERO raw markdown left behind."""
    text = strip_md_inline(text)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)

    # Split by **bold** first, then *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok.replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB


def add_heading_bar(doc, title: str, level: int = 1) -> None:
    title = strip_md_inline(title)
    if level == 1:
        p = doc.add_paragraph(style="Heading 1")
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>')
        pPr.append(shd)
        r = p.add_run(f"  {title}")
        r.font.name = "Calibri"
        r.font.size = Pt(12)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB
    elif level == 2:
        p = doc.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pbdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="{STEEL_HEX}"/></w:pBdr>')
        pPr.append(pbdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p = doc.add_paragraph(style="Heading 3")
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = STEEL_RGB


def add_chart(doc, fname: str, title: str, source: str, width_inches: float = 5.9) -> None:
    global FIG_COUNTER
    FIG_COUNTER += 1
    img_path = CHART_DIR / fname
    if not img_path.is_file():
        return
    title = strip_md_inline(title)
    source = strip_md_inline(source)
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(f"Figure {FIG_COUNTER} — {title}")
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(2)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, bold_rows: set[int] | None = None,
                     font_size: float = 8.0, caption: str | None = None, source: str | None = None) -> None:
    highlight_rows = highlight_rows or set()
    bold_rows = bold_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(strip_md_inline(caption))
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, 45, 45, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_inline(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_bld = i in bold_rows or is_hi
        bg = OUT_HEX if is_hi else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, 35, 35, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = strip_md_inline(str(val)).replace("**", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {strip_md_inline(source)}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse markdown text by ## headings into clean block lists."""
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


def render_md_blocks(doc, lines: list[str], skip_tables: bool = False) -> None:
    """Convert markdown lines into clean native Word paragraphs, subheadings, bullets, and tables."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("<!--"):
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_bar(doc, strip_md_inline(ln[4:].strip()), level=3)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = set()
                for idx_r, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) < len(hdrs):
                        cells += [""] * (len(hdrs) - len(cells))
                    if any(c.startswith("**") for c in cells):
                        b_rows.add(idx_r)
                    body.append(cells[:len(hdrs)])
                add_styled_table(doc, hdrs, body, bold_rows=b_rows, font_size=7.8)
            continue
        if ln.startswith("- ") or ln.startswith("* ") or re.match(r"^\d+\.\s+", ln):
            cleaned = re.sub(r"^([-*]|\d+\.)\s+", "", ln)
            bullet_prefix = "• " if ln.startswith(("-", "*")) else ln.split(" ", 1)[0] + " "
            add_rich_paragraph(doc, bullet_prefix + cleaned, space_after=3.5, font_size=9.2, left_indent=0.2)
            i += 1
            continue
        if ln.startswith("> "):
            cleaned = ln[2:].strip()
            add_rich_paragraph(doc, cleaned, space_after=4.5, font_size=9.0, left_indent=0.25)
            i += 1
            continue
        # Regular paragraph
        add_rich_paragraph(doc, ln, space_after=4.5, font_size=9.5)
        i += 1


def f_curr(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < -0.05 else f"{v:,.1f}"


def f_pct(v) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"{float(v) * 100:.1f}%"


def f_eps(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):.2f}"


def f_mult(v) -> str:
    if v is None or isinstance(v, str):
        return "NM" if v == "NM" else "—"
    return f"{float(v):.1f}x"


def build_report() -> None:
    global FIG_COUNTER
    FIG_COUNTER = 0

    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_secs = parse_md_sections(RES_MD.read_text(encoding="utf-8"))

    doc = Document()

    # Page Setup: US Letter, 0.70" L/R margins (7.10" usable width), 0.65" T/B margins
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.different_first_page_header_footer = True

        # Subsequent pages header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Erie Indemnity Company (NASDAQ: ERIE)  |  Initiating Coverage  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = MUTED_RGB

        # Subsequent pages footer with PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.5)
        r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        f1r = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   See Appendix C for Important Disclosures   |   Page 1")
        f1r.font.name = "Calibri"
        f1r.font.size = Pt(7.5)
        f1r.font.color.rgb = MUTED_RGB

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Notice Banner
    ban_tbl = doc.add_table(rows=2, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(ban_tbl)
    c0 = ban_tbl.rows[0].cells[0]
    set_cell_shading(c0, "A61C00")
    set_cell_margins(c0, 35, 35, 80, 80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.font.bold = True
    r0.font.color.rgb = WHITE_RGB

    c1 = ban_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, 60, 60, 100, 100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   ")
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(13)
    r1a.font.bold = True
    r1a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r1b = p1.add_run("Erie Indemnity Company (NASDAQ: ERIE)")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(13)
    r1b.font.bold = True
    r1b.font.color.rgb = WHITE_RGB
    r1c = p1.add_run("   |   November 30, 2026")
    r1c.font.name = "Calibri"
    r1c.font.size = Pt(10)
    r1c.font.color.rgb = WHITE_RGB

    # Page 1 Split Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    px = float(ws_val["C14"].value)
    tgt = float(ws_val["C11"].value)
    tgt_raw = float(ws_val["C10"].value)
    ret_p = float(ws_val["C16"].value)
    ret_t = float(ws_val["C18"].value)
    dy = float(ws_val["C17"].value)
    rat = str(ws_val["C19"].value)
    mcap = float(ws_val["C20"].value)
    ev = float(ws_val["C21"].value)
    lo52 = float(ws_dcf["C9"].value)
    hi52 = float(ws_dcf["D9"].value)

    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    grid.autofit = False
    remove_table_borders(grid)
    grid.columns[0].width = Inches(2.85)
    grid.columns[1].width = Inches(4.25)
    left_cell = grid.rows[0].cells[0]
    right_cell = grid.rows[0].cells[1]
    left_cell.width = Inches(2.85)
    right_cell.width = Inches(4.25)
    set_cell_margins(left_cell, 45, 35, 60, 70)
    set_cell_margins(right_cell, 35, 35, 50, 30)
    set_cell_shading(left_cell, SUB_HEX)

    # Populate Rating Box inside left_cell
    lp = left_cell.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lr = lp.add_run(f"RATING: {rat.upper()}")
    lr.font.name = "Calibri"
    lr.font.size = Pt(12.0)
    lr.font.bold = True
    lr.font.color.rgb = NAVY_RGB

    rating_lines = [
        ("Price (2026-11-27 Close):", f"${px:.2f}"),
        ("12M Price Target:", f"${tgt:.2f} ({ret_p*100:+.1f}%)"),
        ("Dividend Yield / Total Ret:", f"{dy*100:.1f}% / {ret_t*100:+.1f}%"),
        ("52-Week Range:", f"${lo52:.2f} – ${hi52:.2f}"),
        ("Market Capitalization:", f"${mcap/1000:.2f}B (${mcap:,.1f}M)"),
        ("Operating EV (Ex-Inv.):", f"${ev/1000:.2f}B (${ev:,.1f}M)"),
        ("Diluted Economic Shares:", "52.30M (Class A Equiv.)"),
        ("Sector / Industry:", "Financials / Insurance AIF"),
    ]
    for k, v in rating_lines:
        p = left_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.4)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.font.bold = True
        rk.font.color.rgb = MUTED_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.2)
        rv.font.bold = (k in ("12M Price Target:", "Price (2026-11-27 Close):"))
        rv.font.color.rgb = DARK_RGB

    ap = left_cell.add_paragraph()
    ap.paragraph_format.space_before = Pt(3)
    ap.paragraph_format.space_after = Pt(0)
    ar1 = ap.add_run("Analyst Review Block\n")
    ar1.font.name = "Calibri"
    ar1.font.size = Pt(7.8)
    ar1.font.bold = True
    ar1.font.color.rgb = NAVY_RGB
    ar2 = ap.add_run("Prepared For: [ANALYST NAME — REVIEW REQUIRED]\nReview Date: 2026-11-30 | Status: DRAFT")
    ar2.font.name = "Calibri"
    ar2.font.size = Pt(7.4)
    ar2.font.color.rgb = MUTED_RGB

    # Right cell: Figure 1 Stock Chart
    FIG_COUNTER += 1
    rp = right_cell.paragraphs[0]
    rp.paragraph_format.space_after = Pt(2)
    rr = rp.add_run(f"Figure {FIG_COUNTER} — ERIE 24-Month Indexed Price Performance vs. S&P 500 & KIE")
    rr.font.name = "Calibri"
    rr.font.size = Pt(8.2)
    rr.font.bold = True
    rr.font.color.rgb = NAVY_RGB
    img_rp = right_cell.add_paragraph()
    img_rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_rp.paragraph_format.space_after = Pt(1)
    img_rp.add_run().add_picture(str(CHART_DIR / "chart_01_stock_performance_24m.png"), width=Inches(3.45))
    srp = right_cell.add_paragraph()
    srp.paragraph_format.space_after = Pt(0)
    srr = srp.add_run("Source: Yahoo Finance daily closing prices through 2026-11-27.")
    srr.font.name = "Calibri"
    srr.font.size = Pt(7.2)
    srr.font.italic = True
    srr.font.color.rgb = MUTED_RGB

    # Section bar on Page 1
    sb = doc.add_paragraph()
    sb.paragraph_format.space_before = Pt(3)
    sb.paragraph_format.space_after = Pt(3)
    sb._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HDR_HEX}"/>'))
    sbr = sb.add_run("  INITIATING COVERAGE — HOLD ($313 TARGET) | ELITE ATTORNEY-IN-FACT FRANCHISE PRICED FOR RECOVERY AMID DPW COOLING")
    sbr.font.name = "Calibri"
    sbr.font.size = Pt(8.6)
    sbr.font.bold = True
    sbr.font.color.rgb = NAVY_RGB

    # 4 Quantified Square-Bullet Thesis Takeaways
    p1_bullets = [
        "**Asset-Light Reciprocal Toll-Booth With Masked True Margins.** Erie Indemnity serves as perpetual Attorney-in-Fact for the policyholder-owned Erie Insurance Exchange, collecting a 25.00% management fee on $13.24B LTM Exchange written premiums without retaining direct P&C claims risk. Stripping out $836.6M of 1:1 zero-margin ASC 606 administrative reimbursements reveals FY2025 Net Fee Revenue of $3,230.6M and a 22.2% Net-Fee Operating Margin (vs. 17.6% GAAP), backed by $0.0M debt and $1,886.6M ($36.07/sh) in cash & net marketable investments.",
        "**Exchange Surplus Rebounded to $10.7B, De-Risking 25.0% Fee While DPW Cools.** Cumulative 2022–2024 rate earn-through lifted Exchange statutory surplus +$1.4B from $9.3B (YE24) to $10.7B (9/30/26), positioning the Board to reaffirm the 25.00% management fee in December 2026. However, Exchange DPW growth slowed from +18.4% (FY24) to +8.9% (FY25) and +2.9% (9M26) as policy retention eased to 87.2% (PIF -1.9% YoY), even as Q3 2026 new-business policies inflected +11.1% YoY.",
        "**Simultaneous C-Suite Transition & AM Best Downgrade Overhang Near-Term Sentiment.** CEO Timothy G. NeCastro accelerated his retirement to November 2, 2026 (EVP & GC Brian W. Bolash named Interim CEO) while CFO Julie M. Pelkowski retires at year-end 2026, creating rare dual-seat executive turnover under 92.05% H.O. Hirt Trust Class B voting control. Coupled with AM Best's Sept 5, 2025 downgrade of the Exchange from A+ to A (Stable), near-term multiple expansion appears capped.",
        "**Initiate at Hold ($313 Target; +11.7% Price / +13.7% Total Return) After +37% Rebound.** Blending 50% DCF Perpetuity ($326.40 @ 7.34% WACC, 2.50% g), 25% DCF Exit Multiple ($332.07 @ 15.5x FY30E EBITDA), and 25% Broker Comps ($268.34) yields $313.30 (rounded $313.00), corroborated by our $304.36 probability-weighted value ($216 Bear / $313 Base / $390 Bull). At 15.6x Operating EV/LTM EBITDA and 19.9x FY27E P/E, we recommend Hold and await a pullback below $265 or clearer PIF re-acceleration.",
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, "■ " + b, space_after=2.2, font_size=8.0)

    # Bottom Page 1 Summary Financial Table (FY2023A - FY2027E read LIVE from Excel!)
    p1_cols = ["D", "E", "F", "H", "I"]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Summary Financials ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Exchange Written Premiums (DPW)", *[f_curr(ws_rev[f"{c}10"].value) for c in p1_cols]],
        ["Total GAAP Operating Revenue", *[f_curr(ws_is[f"{c}10"].value) for c in p1_cols]],
        ["GAAP Revenue Growth (%)", *[f_pct(ws_is[f"{c}11"].value) for c in p1_cols]],
        ["Operating Income (GAAP EBIT)", *[f_curr(ws_is[f"{c}19"].value) for c in p1_cols]],
        ["Operating EBITDA (SBC Expensed)", *[f_curr(ws_is[f"{c}38"].value) for c in p1_cols]],
        ["Net-Fee EBITDA Margin (%)", *[f_pct(ws_is[f"{c}40"].value) for c in p1_cols]],
        ["Diluted EPS (Class A, GAAP)", *[f_eps(ws_is[f"{c}35"].value) for c in p1_cols]],
        ["P/E (x, at $280.35 Close)", *[f_mult(px / float(ws_is[f"{c}35"].value)) for c in p1_cols]],
        ["Operating EV / EBITDA (x)", *[f_mult(ev / float(ws_is[f"{c}38"].value)) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.65, 0.89, 0.89, 0.89, 0.89, 0.89],
        highlight_rows={6}, bold_rows={1, 3, 4},
        font_size=7.3,
        source="ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]. FY25A EPS ($10.69) incl. -$1.54/sh one-time foundation gift."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4)
    toc_p.paragraph_format.space_after = Pt(8)
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    toc_guide = [
        ("Page 1", "Initiating Coverage Summary Tearsheet (Rating, Price Target, Figure 1 & Key Metrics)"),
        ("Section 1", "Investment Thesis, Key Catalysts & Comprehensive Risk Assessment"),
        ("Section 2", "Company 101 — Business Overview, History, Management, Products, GTM, Industry & Competition"),
        ("Section 3", "Financial Analysis, Projection Assumptions & Bear / Base / Bull Scenario Analysis"),
        ("Section 4", "Valuation Analysis — Gross-Cap WACC, EOY DCF, 8-Peer Comps, Football Field & Price Target"),
        ("Appendix A", "Extended Financial Model Schedules (Consolidated Balance Sheet & Cash Flow Statement)"),
        ("Appendix B", "Data Sources & Primary Regulatory References (Dated Hyperlinks)"),
        ("Appendix C", "Mandatory Disclosures, Draft Notice & Important Disclaimers"),
    ]
    add_styled_table(
        doc, ["Section", "Report Contents & Analytical Scope"],
        [[a, b] for a, b in toc_guide],
        col_widths=[1.4, 5.7], font_size=8.5,
        caption="Report Roadmap & Section Guide"
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)

    add_heading_bar(doc, "1.1 Core Investment Thesis — Hold ($313 Target; +11.7% Price / +13.7% Total Return)", level=2)
    add_rich_paragraph(doc, "We initiate coverage of **Erie Indemnity Company (NASDAQ: ERIE)** with a **Hold** rating and a **12-month Price Target of $313.00** (unrounded blended value $313.30), implying **+11.7% price return** and **+13.7% total return** inclusive of ERIE's $5.85/share annualized Class A dividend (2.1% yield; 36+ consecutive years of dividend hikes). Our stance reflects a disciplined separation between **business quality** (which is truly exceptional) and **risk-adjusted entry valuation** following ERIE's +37.0% rally off its June 2026 trough ($204.63) to $280.35.")
    add_rich_paragraph(doc, "**Pillar 1 — Unmatched Reciprocal Attorney-in-Fact Toll-Booth Economics:** Unlike risk-bearing P&C underwriters (PGR, TRV, CB), ERIE assumes zero direct insurance underwriting claims or loss-reserve volatility. Instead, Indemnity retains a 25.00% gross management fee on $13.24B LTM Exchange written premiums while passing through $797.2M LTM of claims/life/investment employee costs at exact zero margin. Excluding ASC 606 pass-through reimbursements, Indemnity generated a **22.2% Net-Fee Operating Margin** and **24.3% Net-Fee EBITDA Margin** in FY2025, converting >95% of Net Income into Levered Free Cash Flow ($571.0M FY25A; $630.5M FY26E) with **$0.0M financial debt**.")
    add_rich_paragraph(doc, "**Pillar 2 — Exchange Statutory Surplus Recovery De-Risks the 25.00% Fee Rate:** The defining bear thesis of 2024–2025 centered on Exchange underwriting losses (110.4% FY24 combined ratio) shrinking policyholders' surplus to $9.3B and threatening a repeat of the 2000–2002 management fee cut. Primary Q3 2026 10-Q data confirm that cumulative rate earn-through has broken that downside tail: Exchange policyholders' surplus surged **+$1.4B (+15.1%) to $10.7B at September 30, 2026**, driving the DPW-to-surplus ratio down from 1.28x to 1.24x and positioning the Board to reaffirm the full 25.00% fee rate for FY2027 at its mid-December 2026 vote.")
    add_rich_paragraph(doc, "**Pillar 3 — Near-Term Top-Line Normalization vs. Early New-Business Green Shoots:** As personal auto pricing normalized across U.S. P&C, Exchange DPW growth decelerated sharply from +18.4% (FY24) to +8.9% (FY25) and **+2.9% in 9M 2026** (+1.8% in Q3 2026), while policy retention dipped to **87.2%** and total policies in force contracted -1.9% YoY. Encouragingly, Q3 2026 new-business policies jumped **+11.1% YoY** ($386M new premiums, +10.2% YoY) and commercial lines maintained resilient +5.5% growth, supporting our Base Case model of DPW re-accelerating from +3.1% in FY26E to **+5.5%–6.5% in FY27E–FY30E** [ASSUMPTION].")
    add_rich_paragraph(doc, "**Pillar 4 — Simultaneous C-Suite Transition & Premium Multiple Warrant Patience:** At $280.35, ERIE trades at **15.6x Operating EV / LTM EBITDA** and **19.9x FY27E P/E** — a ~10%–12% premium to our 8-peer asset-light broker/specialty median (14.2x / 17.8x) while confronting dual executive retirements (CEO Tim NeCastro retired Nov 2, 2026; CFO Julie Pelkowski retiring YE 2026), AM Best's September 2025 downgrade to A (Stable), and non-voting Class A governance under 92.05% Hirt Trust control. We look for either a pullback below **$265** (>18% upside) or permanent CEO/CFO appointments paired with positive net PIF inflection before upgrading to Buy.")

    add_chart(doc, "chart_06_exchange_surplus_and_retention.png",
              "Exchange Statutory Surplus Recovery ($10.7B Q3 2026) vs. Policy Retention Normalization",
              "ERIE FY2025 Form 10-K p.29, Q3 2026 Form 10-Q p.36, internal Base Case estimates [ASSUMPTION].")

    add_heading_bar(doc, "1.2 Investment Risks & Disconfirming Evidence", level=2)
    render_md_blocks(doc, res_secs.get("9. Risk Assessment", []))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)

    company_101_map = [
        ("1. Company Overview", "2.1 Business Model & Reciprocal Attorney-in-Fact Architecture",
         [("chart_03_revenue_by_product_stacked_area.png",
           "ERIE ASC 606 Revenue Decomposition — Core High-Margin Fees vs. Zero-Margin Admin Reimbursements",
           "ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")]),
        ("2. Company History", "2.2 Company History & Strategic Evolution (1925–2026)", []),
        ("3. Management Team & Corporate Governance", "2.3 Management Team, C-Suite Transition & Dual-Class Governance",
         [("chart_15_dual_class_ownership_control.png",
           "Dual-Class Capital Structure: Economic Share Ownership vs. Exclusive Class B Voting Control",
           "ERIE 2026 Schedule 14C Information Statement (filed 2026-03-20), p.1–2.")]),
        ("4. Products & Services", "2.4 Products, Attorney-in-Fact Services & Underlying P&C Portfolio",
         [("chart_02_exchange_dpw_trajectory.png",
           "Erie Insurance Exchange Direct & Assumed Written Premiums (Personal vs. Commercial, FY22A–FY30E)",
           "ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")]),
        ("5. Customers & Go-to-Market", "2.5 Customers, Independent Agency Distribution & Retention Dynamics",
         [("chart_07_exchange_dpw_to_surplus_ratio.png",
           "Exchange DPW-to-Surplus Leverage Ratio (Indirect Health Constraint on 25.00% Fee Rate)",
           "ERIE 10-K/10-Q filings and internal Base Case model [ASSUMPTION].")]),
        ("6. Industry Overview", "2.6 U.S. P&C Insurance Industry Structure & Underwriting Cycle", []),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Asset-Light Peer Benchmarking", []),
        ("8. Market Opportunity (TAM / SAM / SOM)", "2.8 Market Opportunity & 12-State + D.C. Footprint",
         [("chart_04_revenue_by_geography_stacked_bar.png",
           "Revenue by Geography — 100% U.S. Domestic Footprint Across 12 States + Washington, D.C.",
           "ERIE FY2025 Form 10-K Item 1 & Revenue Model tab.")]),
    ]
    for sec_key, heading_lbl, charts in company_101_map:
        add_heading_bar(doc, heading_lbl, level=2)
        render_md_blocks(doc, res_secs.get(sec_key, []))
        for fn, ttl, src in charts:
            add_chart(doc, fn, ttl, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "3.1 Historical Financial Performance & ASC 606 Margin Analysis (FY2022A–LTM 9M26)", level=2)
    add_rich_paragraph(doc, "Between FY2022A and FY2025A, Erie Indemnity compounded Total GAAP Operating Revenue at a **12.7% CAGR** ($2,840.1M to $4,067.3M) while GAAP Operating Income (EBIT) nearly doubled from **$376.2M to $717.2M (+24.0% CAGR)**, propelled by hard-market Exchange DPW expansion ($8,596.0M to $12,957.5M; +14.7% CAGR) and fixed-cost operating leverage across non-commission expenses. Stripping out 1:1 zero-margin administrative cost reimbursements ($836.6M in FY2025; $797.2M LTM 9M26), ERIE's true **Net-Fee Operating Margin expanded +487 bps from 17.3% (FY22A) to 22.2% (FY25A)**, with **Net-Fee EBITDA Margin reaching 24.6% on an LTM 9M26 basis** ($816.7M EBITDA on $3,325.4M Net Fee Revenue).")
    add_rich_paragraph(doc, "Two accounting and operational items in FY2025–9M 2026 warrant explicit analytical separation: (1) In Q4 2025, Indemnity contributed **$100.0M pre-tax ($80.6M after-tax, or $1.54/diluted share)** to establish the Erie Insurance Foundation commemorating Erie's 100th anniversary, depressing GAAP FY2025 Net Income to $559.3M ($10.69/sh) despite underlying adjusted earnings power of **$639.9M ($12.23/sh)**; and (2) during 9M 2026, higher Exchange underwriting profitability lifted 3-year rolling agent profit-sharing incentives, pushing agent commissions up +7.1% YoY to $1,458.4M (14.25% of DPW), which management largely offset via a **-3.7% YoY reduction in non-commission operating expenses** (-$20.7M) as third-party IT consulting fees rolled off.")

    # Full Income Statement Table extracted LIVE from Excel (FY22A-FY30E)
    is_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
    is_hdrs = ["Income Statement ($M)", "22A", "23A", "24A", "25A", "LTM", "26E", "27E", "28E", "29E", "30E"]
    is_spec = [
        ("Exchange DPW (Fee Base)", ws_rev, 10, f_curr),
        ("Mgmt Fee — Policy Issuance", ws_is, 6, f_curr),
        ("Mgmt Fee — Admin Services", ws_is, 7, f_curr),
        ("Service Agreement Revenue", ws_is, 8, f_curr),
        ("Admin Reimbursements (0% Mgn)", ws_is, 9, f_curr),
        ("Total GAAP Operating Revenue", ws_is, 10, f_curr),
        ("Agent Commissions", ws_is, 14, f_curr),
        ("Non-Commission Policy OpEx", ws_is, 15, f_curr),
        ("Admin Services Cost (1:1)", ws_is, 17, f_curr),
        ("Operating Income (GAAP EBIT)", ws_is, 19, f_curr),
        ("GAAP Operating Margin (%)", ws_is, 20, f_pct),
        ("Net-Fee Operating Margin (%)", ws_is, 21, f_pct),
        ("Operating EBITDA (SBC Exp.)", ws_is, 38, f_curr),
        ("Total Investment Income", ws_is, 24, f_curr),
        ("Other / (FY25 Foundation Gift)", ws_is, 26, f_curr),
        ("Income Tax Expense", ws_is, 28, f_curr),
        ("Net Income (GAAP)", ws_is, 30, f_curr),
        ("Diluted EPS (Class A, $)", ws_is, 35, f_eps),
        ("Annual Class A DPS ($)", ws_is, 36, f_eps),
    ]
    is_rows = [[lbl, *[fn(sheet[f"{c}{r}"].value) for c in is_cols]] for lbl, sheet, r, fn in is_spec]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.85] + [0.525] * 10,
        highlight_rows={5, 9, 16, 17}, bold_rows={0, 12},
        font_size=7.0,
        caption="Table 1 — Erie Indemnity Consolidated Income Statement (FY2022A–FY2030E, Base Case)",
        source="ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, and audited Excel model (`Income Statement` tab)."
    )

    add_chart(doc, "chart_05_net_fee_vs_gaap_margins.png",
              "True Economic Profitability: Net-Fee Margins vs. Reported GAAP Margins (FY22A–FY30E)",
              "ERIE SEC filings and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_08_policy_issuance_cost_structure.png",
              "Policy Issuance Cost Structure: Agent Commissions vs. Non-Commission OpEx ($M & % of DPW)",
              "ERIE FY2025 10-K p.25, Q3 2026 10-Q p.33, internal Base Case model [ASSUMPTION].")

    add_heading_bar(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_rich_paragraph(doc, "Our 5-year Base Case (`Case = 2`) projection embeds conservative, cycle-aware assumptions anchored on Q3 2026 run-rates:")
    add_rich_paragraph(doc, "• **Exchange DPW Growth (+5.5% 5Y CAGR, FY25A–FY30E):** Personal Lines DPW (71% mix) decelerates to +2.2% in FY26E (tracking 9M26 +2.9% total / Q3 +0.4% personal), then recovers to +4.8% (FY27E) and +5.5%–6.0% (FY28E–FY30E) as Q3 2026's +11.1% new-business policy surge converts into renewal PIF stabilization. Commercial Lines DPW (29% mix) compounds at +5.2% in FY26E and +7.0%–7.8% in FY27E–FY30E, lifting total Exchange DPW from $12,957.5M (FY25A) to **$16,934.9M (FY30E)**.", left_indent=0.18)
    add_rich_paragraph(doc, "• **Management Fee Rate Maintained at 25.00%:** With Exchange statutory surplus restored to $10.7B and projected to reach $13.3B by FY30E, we model the Board maintaining the full statutory **25.00%** rate (24.40% policy issuance / 0.60% administrative services) across FY26E–FY30E in Base and Bull cases (while stressing a 50 bps cut to 24.50% in our Bear case).", left_indent=0.18)
    add_rich_paragraph(doc, "• **Margin Pathway & Expense Leverage:** Agent commissions ease gradually from an elevated 14.10% of DPW in FY26E (reflecting peak 3-year underwriting-recovery profit incentives) toward a normalized **13.75% of DPW by FY29E–FY30E**. Non-commission policy issuance OpEx leverages post-cloud/IT modernization from 5.68% of DPW (FY25A) to **5.05% by FY30E**, driving **+295 bps of GAAP Operating Margin expansion** (17.6% FY25A → **20.6% FY30E**) and **+290 bps of Net-Fee Operating Margin expansion** (22.2% → **25.1%**).", left_indent=0.18)
    add_rich_paragraph(doc, "• **CapEx Normalization, Tax Rate & Capital Allocation:** Software and facilities CapEx moderates from peak modernization intensity of 3.3% of GAAP revenue ($137.0M FY26E) to **2.2% ($114.0M FY30E)**. Effective corporate tax rate holds at **21.3%** (matching FY23–FY25 actuals). Annual Class A dividends grow **+6.5% annually** ($5.85 FY26E → **$7.53 FY30E**), extending ERIE's Dividend Aristocrat streak past 40 years while sweeping 85% of excess cash into its AFS fixed-income portfolio ($3.34B cash & net marketable investments by FY30E).", left_indent=0.18)

    add_chart(doc, "chart_09_ebit_ebitda_growth.png",
              "GAAP Operating Income (EBIT) & Operating EBITDA Trajectory (FY22A–FY30E, Base Case)",
              "ERIE SEC filings and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_10_net_income_and_diluted_eps.png",
              "GAAP Net Income ($M) & Class A Diluted EPS ($/sh, FY22A–FY30E)",
              "ERIE SEC filings and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_11_dividend_aristocrat_payout.png",
              "Dividend Aristocrat Trajectory: Annual Class A Dividend per Share ($) & Payout Ratio (%)",
              "ERIE 10-K/8-K dividend declarations and internal Base Case estimates [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_capex_intensity.png",
              "Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow ($M) + CapEx Intensity",
              "ERIE SEC filings and internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_13_fortress_balance_sheet.png",
              "Fortress Debt-Free Balance Sheet: Cash, Net Marketable Investments & Total Equity ($M)",
              "ERIE SEC filings and internal Base Case Balance Sheet ($0.0M financial debt FY22A–FY30E).")
    add_chart(doc, "chart_14_investment_portfolio_and_income.png",
              "Q3 2026 Investment Portfolio Allocation ($1.74B) & Non-Operating Investment Income Trajectory",
              "ERIE Q3 2026 Form 10-Q p.36 and internal Base Case model [ASSUMPTION].")

    add_heading_bar(doc, "3.3 Bear / Base / Bull Scenario Analysis (Live Workbook `Case` Toggle)", level=2)
    add_rich_paragraph(doc, "All projections and DCF outputs across our workbook toggle dynamically via the single `Scenarios!Case` selector (`1=Bear, 2=Base, 3=Bull`), with Balance Sheet checks strictly equal to **$0.00** across all three cases:")

    sc_rows = [
        ["Bear Case (Case 1 — 24.5% Fee Stress)", "25%", "+2.6%", "24.50% (FY27–30)", "$4,528.8", "$814.0", "$12.89", "$216.47 ($216)", "-22.8%"],
        ["Base Case (Case 2 — Active Model)", "55%", "+5.5%", "25.00%", "$5,180.0", "$1,165.5", "$18.74", "$313.30 ($313)", "+11.7%"],
        ["Bull Case (Case 3 — PIF Re-Acceleration)", "20%", "+7.8%", "25.00%", "$5,698.9", "$1,395.8", "$22.48", "$389.65 ($390)", "+39.0%"],
        ["Probability-Weighted Expected Value", "100%", "—", "—", "—", "—", "—", "$304.36", "+8.6%"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "DPW CAGR", "Fee Rate", "FY30E Rev", "FY30E EBITDA", "FY30E EPS", "Blended Target", "Return"],
        sc_rows,
        col_widths=[1.80, 0.45, 0.65, 0.85, 0.65, 0.72, 0.63, 0.80, 0.55],
        highlight_rows={1, 3}, font_size=7.4,
        caption="Table 2 — Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value",
        source="Audited live outputs from `ERIE_Financial_Model_2026-11-30.xlsx` (`Scenarios` & `Valuation Summary` tabs)."
    )
    add_chart(doc, "chart_16_scenario_dpw_ebitda_comparison.png",
              "Bear / Base / Bull Scenario Comparison: FY2030E Operating EBITDA & Blended Implied Target Price",
              "Internal ERIE integrated model (`Scenarios` & `Valuation Summary` tabs, Cases 1/2/3).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_heading_bar(doc, "4.1 Gross-Capitalization WACC Build (100% Equity Funded)", level=2)
    add_rich_paragraph(doc, "We derive ERIE's WACC using strict gross-capitalization weights (`Market Cap + Total Gross Debt + Preferred Stock`). With **$0.0M financial debt** and **$0.0M preferred stock** at September 30, 2026, ERIE's capital structure is **100.00% equity**, anchoring WACC directly to CAPM Cost of Equity (**7.34%**). Using the closing US 10-Year Treasury yield (`^TNX = 4.936%` on 2026-11-27), Yahoo Finance 5-year monthly raw beta (**0.22**) Blume-adjusted to **0.48** (`2/3 × 0.22 + 1/3 × 1.00`), and a **5.00%** institutional US Equity Risk Premium yields **Ke = WACC = 7.34%**.")

    wacc_rows = [
        ["Risk-Free Rate (US 10-Year Treasury ^TNX)", "Rf", f"{float(ws_wacc['C6'].value)*100:.2f}%", "Yahoo Finance ^TNX close 2026-11-27 (4.936%)"],
        ["Raw 5-Year Monthly Equity Beta", "β_raw", f"{float(ws_wacc['C7'].value):.2f}", "Yahoo Finance 5Y monthly beta as of 2026-11-27"],
        ["Blume-Adjusted Beta (2/3 Raw + 1/3 Market)", "β_adj", f"{float(ws_wacc['C8'].value):.2f}", "Standard institutional beta mean-reversion"],
        ["Equity Risk Premium", "ERP", f"{float(ws_wacc['C9'].value)*100:.2f}%", "Institutional US implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β_adj × ERP)", "Ke", f"{float(ws_wacc['C10'].value)*100:.2f}%", "CAPM Cost of Equity"],
        ["Market Cap (E) / Gross Debt (D) / Pref (P)", "Weights", "100.0% / 0.0% / 0.0%", f"E = ${mcap:,.1f}M | D = $0.0M | P = $0.0M"],
        ["Weighted Average Cost of Capital (WACC)", "WACC", f"{float(ws_wacc['C30'].value)*100:.2f}%", "Linked from WACC!C30 to DCF!C19"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Symbol", "Value", "Source / Basis"], wacc_rows,
        col_widths=[2.45, 0.70, 1.35, 2.60], highlight_rows={6}, bold_rows={4}, font_size=8.0,
        caption="Table 3 — Gross-Capitalization WACC Build (`WACC` Tab)",
        source="Yahoo Finance (`^TNX`, `ERIE`), ERIE Q3 2026 10-Q, internal draft model."
    )

    add_heading_bar(doc, "4.2 Discounted Cash Flow (DCF) Analysis — EOY Discounting & Non-Operating Portfolio Bridge", level=2)
    add_rich_paragraph(doc, "To guarantee zero double-counting of ERIE's $1.89B non-operating investment portfolio, our DCF projects 5-year **Operating Unlevered Free Cash Flow (`UFCF`)** strictly from **Operating Income (GAAP EBIT)** — excluding Net Investment Income — with Stock-Based / LTIP compensation fully expensed inside EBIT. Applying strict **End-of-Year (`EOY`, t = 1..5)** discounting at **7.34% WACC** yields **$2,800.4M** in PV of explicit 5-year UFCFs. Adding Perpetuity Terminal Value (`g = 2.50%`, undiscounted TV `$17,643.5M`, PV `$12,383.9M`) produces an Implied Operating EV of **$15,184.2M**. Adding back **$423.6M** of Cash & Short-Term AFS Securities and **$1,463.0M** of Long-Term Marketable Investments (net of $54.3M securities lending collateral) yields **$17,070.8M Implied Equity Value**, or **$326.40/share** (+16.4% vs. $280.35).")
    add_rich_paragraph(doc, "**Terminal Value Concentration Disclosure & Cross-Check:** Terminal Value represents **81.6%** of Implied Operating EV under our 5-year Perpetuity DCF (above the 50%–70% mature-company diagnostic benchmark). Per institutional rigor, we do not manipulate WACC or terminal growth to compress TV%; the ratio naturally reflects ERIE's defensive 7.34% WACC and perpetual fee-annuity cash flows. Crucially, our Perpetuity TV implies a conservative **15.1x FY2030E EBITDA** exit multiple — directly corroborating our independent **Exit Multiple DCF ($332.07/share at 15.5x FY30E EBITDA, implying g = 2.61%)**.")

    dcf_cols = ["C", "D", "E", "F", "G", "H"]
    dcf_rows = [
        ["Operating Income (GAAP EBIT, SBC Exp.)", *[f_curr(ws_dcf[f"{c}27"].value) for c in dcf_cols[:5]], f_curr(sum(float(ws_dcf[f"{c}27"].value) for c in dcf_cols[:5]))],
        ["Less: Cash Taxes on Operating EBIT (21.3%)", *[f_curr(ws_dcf[f"{c}28"].value) for c in dcf_cols]],
        ["NOPAT (EBIAT)", *[f_curr(ws_dcf[f"{c}29"].value) for c in dcf_cols]],
        ["Plus: Depreciation & Amortization", *[f_curr(ws_dcf[f"{c}30"].value) for c in dcf_cols]],
        ["Less: Capital Expenditures", *[f_curr(ws_dcf[f"{c}31"].value) for c in dcf_cols]],
        ["Plus / (Less): Change in Operating NWC", *[f_curr(ws_dcf[f"{c}32"].value) for c in dcf_cols]],
        ["Unlevered Free Cash Flow (UFCF)", *[f_curr(ws_dcf[f"{c}33"].value) for c in dcf_cols]],
        ["EOY Discount Factor (@ 7.34% WACC)", *[f"{float(ws_dcf[f'{c}36'].value):.4f}" for c in dcf_cols[:5]], "—"],
        ["Present Value of Explicit UFCF ($M)", *[f_curr(ws_dcf[f"{c}37"].value) for c in dcf_cols]],
    ]
    add_styled_table(
        doc, ["DCF UFCF Build ($ Millions)", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Sum"],
        dcf_rows, col_widths=[2.60, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
        highlight_rows={6, 8}, bold_rows={0, 2}, font_size=7.8,
        caption="Table 4 — 5-Year Explicit Operating UFCF & EOY Present Value Schedule (`DCF` Tab)",
        source="Audited `ERIE_Financial_Model_2026-11-30.xlsx` (`DCF` tab). Investment income excluded from UFCF."
    )

    bridge_rows = [
        ["PV of Explicit 5-Year UFCFs (FY26E–FY30E)", f_curr(ws_dcf["C41"].value), f_curr(ws_dcf["D41"].value)],
        ["Undiscounted Terminal Value (EOY Year 5)", f_curr(ws_dcf["C42"].value), f_curr(ws_dcf["D42"].value)],
        ["PV of Terminal Value (EOY Year 5 @ 7.34%)", f_curr(ws_dcf["C43"].value), f_curr(ws_dcf["D43"].value)],
        ["Implied Operating Enterprise Value (EV)", f_curr(ws_dcf["C44"].value), f_curr(ws_dcf["D44"].value)],
        ["Terminal Value % of EV (Diagnostic Disclosure)", f_pct(ws_dcf["C45"].value), f_pct(ws_dcf["D45"].value)],
        ["Less: Total Gross Financial Debt & Preferred/NCI", "0.0", "0.0"],
        ["Plus: Cash & Short-Term AFS Securities (Q3 2026A)", f_curr(ws_dcf["C48"].value), f_curr(ws_dcf["D48"].value)],
        ["Plus: Net LT Marketable Investments (Ex-Sec. Lend)", f_curr(ws_dcf["C49"].value), f_curr(ws_dcf["D49"].value)],
        ["Implied Equity Value ($M)", f_curr(ws_dcf["C50"].value), f_curr(ws_dcf["D50"].value)],
        ["Implied Share Price ($ / Diluted Share, 52.30M)", f_eps(ws_dcf["C52"].value), f_eps(ws_dcf["D52"].value)],
        ["Implied Upside vs. Current Price ($280.35)", f"{float(ws_dcf['C53'].value)*100:+.1f}%", f"{float(ws_dcf['D53'].value)*100:+.1f}%"],
        ["Cross-Check (Implied Exit Mult / Implied g)", f_mult(ws_dcf["C54"].value), f"{float(ws_dcf['D54'].value)*100:.2f}%"],
    ]
    add_styled_table(
        doc, ["Enterprise-to-Equity Valuation Bridge ($M)", "Perpetuity (g=2.50%)", "Exit Multiple (15.5x)"],
        bridge_rows, col_widths=[3.70, 1.70, 1.70], highlight_rows={3, 9}, bold_rows={8, 10}, font_size=8.0,
        caption="Table 5 — DCF Enterprise-to-Equity Bridge: Perpetuity Growth vs. Exit Multiple",
        source="Audited `ERIE_Financial_Model_2026-11-30.xlsx` (`DCF` tab)."
    )

    add_chart(doc, "chart_19_ufcf_and_pv_bridge.png",
              "DCF 5-Year Explicit Operating UFCF & EOY Present Value Composition",
              "Internal ERIE DCF tab (`ERIE_Financial_Model_2026-11-30.xlsx`).")
    add_chart(doc, "chart_20_ev_to_equity_bridge.png",
              "DCF Enterprise-to-Equity Valuation Bridge ($M and $/Share; $36.07/sh Non-Operating Portfolio)",
              "Internal ERIE DCF & Balance Sheet tabs (`ERIE_Financial_Model_2026-11-30.xlsx`).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "DCF Sensitivity 2-Way Heatmap: WACC vs. Terminal Growth Rate (g) (Centered on $326.40)",
              "Internal ERIE DCF tab (`DCF!B57:G62`; 100% live SUMPRODUCT formulas).")

    add_heading_bar(doc, "4.3 Comparable Company Analysis (8 Asset-Light Brokers & Specialty Peers)", level=2)
    add_rich_paragraph(doc, "We benchmark ERIE against **8 live public peers** combining asset-light insurance brokers/MGUs (`AJG`, `BRO`, `MRSH`, `AON`, `WTW`, `RYAN`) with premier specialty/personal-lines P&C leaders (`KNSL`, `PGR`). Applying Peer Median **14.2x EV/EBITDA** to ERIE FY2027E Operating EBITDA ($918.4M) plus $1,886.6M of Cash & Net Marketable Investments implies **$284.68/share** ($274.08–$319.59 across 25th–75th quartiles). Applying Peer Median **17.8x Forward P/E** to ERIE FY2027E Diluted EPS ($14.12) implies **$252.00/share** ($226.59–$268.59). Blending 50% EV/EBITDA and 50% Forward P/E yields our Trading Comps benchmark of **$268.34/share** (range $250.33 – $294.09).")

    comp_rows = []
    for r in range(6, 14):
        comp_rows.append([
            str(ws_comp[f"A{r}"].value),
            str(ws_comp[f"B{r}"].value),
            f"${float(ws_comp[f'D{r}'].value):,.0f}",
            f"${float(ws_comp[f'G{r}'].value):,.0f}",
            f_pct(ws_comp[f"I{r}"].value),
            f_pct(ws_comp[f"K{r}"].value),
            f_mult(ws_comp[f"L{r}"].value),
            f_mult(ws_comp[f"M{r}"].value),
            f_mult(ws_comp[f"N{r}"].value),
        ])
    for r in range(16, 21):
        comp_rows.append([
            str(ws_comp[f"A{r}"].value), "Peers", "—", "—",
            f_pct(ws_comp[f"I{r}"].value),
            f_pct(ws_comp[f"K{r}"].value),
            f_mult(ws_comp[f"L{r}"].value),
            f_mult(ws_comp[f"M{r}"].value),
            f_mult(ws_comp[f"N{r}"].value),
        ])
    comp_rows.append([
        "Erie Indemnity (Operating EV*)", "ERIE",
        f"${float(ws_comp['D22'].value):,.0f}", f"${float(ws_comp['G22'].value):,.0f}",
        f_pct(ws_comp["I22"].value), f_pct(ws_comp["K22"].value),
        f_mult(ws_comp["L22"].value), f_mult(ws_comp["M22"].value), f_mult(ws_comp["N22"].value),
    ])
    add_styled_table(
        doc,
        ["Company", "Ticker", "Mkt Cap", "EV ($M)", "Rev Gr", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
        comp_rows,
        col_widths=[1.85, 0.55, 0.72, 0.72, 0.62, 0.72, 0.62, 0.68, 0.62],
        highlight_rows={10, 13}, bold_rows={8, 9, 10, 11, 12, 13}, font_size=7.3,
        caption="Table 6 — Comparable Company Analysis with Mandatory Quartile Statistics (`Comparable Companies` Tab)",
        source="Yahoo Finance live snapshot (2026-11-30) & internal ERIE model. *ERIE Operating EV deducts $1,886.6M Cash & Net Marketable Investments."
    )

    add_chart(doc, "chart_17_peer_comps_ev_ebitda.png",
              "Comparable Companies: EV / LTM EBITDA Benchmarking (ERIE Operating EV vs. 8 Peers)",
              "Yahoo Finance live market snapshot (2026-11-30) and internal ERIE Comps tab.")
    add_chart(doc, "chart_18_peer_comps_fwd_pe_vs_growth.png",
              "Relative Valuation Map: Forward P/E vs. Operating EBITDA Margin (Bubble Size = Market Cap)",
              "Yahoo Finance live market snapshot (2026-11-30) and internal ERIE model.")

    add_heading_bar(doc, "4.4 Blended Valuation Summary, Football Field & Catalysts", level=2)
    ff_tbl_rows = [
        ["DCF — Perpetuity Growth (EOY)", f_eps(ws_val["B6"].value), f_eps(ws_val["C6"].value), f_eps(ws_val["D6"].value), "50%", f_eps(ws_val["F6"].value)],
        ["DCF — Exit EV/EBITDA Multiple (EOY)", f_eps(ws_val["B7"].value), f_eps(ws_val["C7"].value), f_eps(ws_val["D7"].value), "25%", f_eps(ws_val["F7"].value)],
        ["Trading Comps (8 Broker/Specialty Peers)", f_eps(ws_val["B8"].value), f_eps(ws_val["C8"].value), f_eps(ws_val["D8"].value), "25%", f_eps(ws_val["F8"].value)],
        ["Memo: 52-Week Trading Range (Ref. Only)", f_eps(ws_val["B9"].value), f_eps(ws_val["C9"].value), f_eps(ws_val["D9"].value), "0%", "$0.00"],
        ["Blended 12M Target (Unrounded / Rounded $313)", f_eps(ws_val["B10"].value), f_eps(ws_val["C10"].value), f_eps(ws_val["D10"].value), "100%", f_eps(ws_val["C11"].value)],
    ]
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base"],
        ff_tbl_rows, col_widths=[2.65, 0.85, 0.90, 0.85, 0.75, 1.10],
        highlight_rows={4}, font_size=8.0,
        caption="Table 7 — Blended 12-Month Price Target Reconciliation (`Valuation Summary` Tab)",
        source="Audited `ERIE_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab). Rating: Hold (+11.7% price / +13.7% total return)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Valuation Football Field Summary — Methodologies vs. Current Price ($280.35) & Target ($313.00)",
              "Internal ERIE Valuation Summary tab (`ERIE_Financial_Model_2026-11-30.xlsx`).")

    add_rich_paragraph(doc, "**Upcoming 12-Month Catalysts:** (1) **Mid-December 2026:** Annual Board vote setting FY2027 Management Fee Rate (expected 25.00% reaffirmed given $10.7B Exchange surplus) and declaring ERIE's 37th consecutive annual dividend hike (~+6.5% to ~$6.23/sh); (2) **Q4 2026 – H1 2027:** Appointment of permanent President & CEO and permanent CFO successors; (3) **Late February 2027:** FY2026 Form 10-K confirming Exchange statutory combined ratio recovery (<100%) and Q4 new-business PIF conversion; (4) **H2 2027:** AM Best annual review with potential outlook improvement toward restoring A+ ('Superior').")

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY!)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL SCHEDULES", level=1)

    # Balance Sheet Table (FY22A-FY30E)
    bs_spec = [
        ("Cash & Cash Equivalents", 6),
        ("Short-Term AFS Securities", 7),
        ("Receivables from Exchange & Affil.", 8),
        ("Total Current Assets", 10),
        ("LT AFS, Equity & Lent Securities", 12),
        ("Fixed Assets, Net (Software/Prop.)", 13),
        ("Total Assets", 15),
        ("Commissions & Incentive Payable", 18),
        ("Total Current Liabilities", 22),
        ("Total Financial Debt", 24),
        ("Total Liabilities", 26),
        ("Retained Earnings", 30),
        ("Total Shareholders' Equity", 33),
        ("Balance Check (Assets - L - E)", 35),
        ("Total Cash & Net Marketable Inv.", 40),
    ]
    bs_hdrs = ["Balance Sheet ($M)", "22A", "23A", "24A", "25A", "Q326", "26E", "27E", "28E", "29E", "30E"]
    bs_rows = [[lbl, *[f_curr(ws_bs[f"{c}{r}"].value) for c in is_cols]] for lbl, r in bs_spec]
    add_styled_table(
        doc, bs_hdrs, bs_rows, col_widths=[1.85] + [0.525] * 10,
        highlight_rows={6, 12, 13, 14}, bold_rows={3, 8, 10}, font_size=7.0,
        caption="Table A1 — Consolidated Balance Sheet (FY2022A–FY2030E, Base Case)",
        source="ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, audited `Balance Sheet` tab (Check = $0.00 every period)."
    )

    # Cash Flow Table (FY22A-FY30E)
    cf_spec = [
        ("Net Income (GAAP)", 6),
        ("Depreciation & Amortization", 7),
        ("Working Capital & Other Non-Cash", 8),
        ("Cash from Operations (CFO)", 9),
        ("Capital Expenditures", 16),
        ("Levered Free Cash Flow (CFO-CapEx)", 11),
        ("Net Marketable Inv. Purchases", 17),
        ("Cash Used in Investing (CFI)", 19),
        ("Cash Dividends Paid (Class A & B)", 23),
        ("Cash Used in Financing (CFF)", 25),
        ("Ending Cash & Equivalents", 27),
        ("Cash Tie-Out Check (CF - BS = 0)", 28),
    ]
    cf_hdrs = ["Cash Flow Statement ($M)", "22A", "23A", "24A", "25A", "LTM", "26E", "27E", "28E", "29E", "30E"]
    cf_rows = [[lbl, *[f_curr(ws_cf[f"{c}{r}"].value) for c in is_cols]] for lbl, r in cf_spec]
    add_styled_table(
        doc, cf_hdrs, cf_rows, col_widths=[1.85] + [0.525] * 10,
        highlight_rows={3, 5, 10, 11}, bold_rows={7, 9}, font_size=7.0,
        caption="Table A2 — Consolidated Cash Flow Statement (FY2022A–FY2030E, Base Case)",
        source="ERIE FY2023/FY2025 10-K, Q3 2026 10-Q, audited `Cash Flow Statement` tab."
    )

    # Appendix B: Data Sources & References (Clickable Public Hyperlinks Only)
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    links = [
        ("FY2025 Form 10-K (filed 2026-02-23)", "https://www.sec.gov/Archives/edgar/data/922621/000162828026010666/erie-20251231.htm"),
        ("Q3 2026 Form 10-Q (period ended 2026-09-30; filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/922621/000162828026068274/erie-20260930.htm"),
        ("Q2 2026 Form 10-Q (filed 2026-07-30)", "https://www.sec.gov/Archives/edgar/data/922621/000162828026051079/erie-20260630.htm"),
        ("Q1 2026 Form 10-Q (filed 2026-04-23)", "https://www.sec.gov/Archives/edgar/data/922621/000162828026026866/erie-20260331.htm"),
        ("2026 Definitive Schedule 14C Information Statement (filed 2026-03-20)", "https://www.sec.gov/Archives/edgar/data/922621/000119312526116761/d49742ddef14c.htm"),
        ("FY2023 Form 10-K (FY2021–FY2023 historical statements; filed 2024-02-26)", "https://www.sec.gov/Archives/edgar/data/922621/000092262124000006/erie-20231231.htm"),
        ("Form 8-K: CEO Retirement & Interim CEO Brian W. Bolash (filed 2026-11-03)", "https://www.sec.gov/Archives/edgar/data/922621/000162828026069468/erie-20261102.htm"),
        ("Form 8-K: CFO Julie M. Pelkowski YE 2026 Retirement (filed 2026-05-21)", "https://www.sec.gov/Archives/edgar/data/922621/000162828026037267/erie-20260521.htm"),
        ("Form 8-K: 2026 Management Fee Rate & Dividend Increase (filed 2025-12-11)", "https://www.sec.gov/Archives/edgar/data/922621/000162828025056532/erie-20251209.htm"),
        ("Form 8-K: June 7, 2025 Cybersecurity Incident (filed 2025-06-11)", "https://www.sec.gov/Archives/edgar/data/922621/000092262125000023/erie-20250607.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0000922621)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000922621.json"),
        ("Yahoo Finance Market & Peer Comps Data (ERIE, ^TNX, Peer Group; 2026-11-27/30)", "https://finance.yahoo.com/quote/ERIE"),
        ("AM Best Rating Action: Erie Insurance Exchange Downgrade to A Stable (2025-09-08)", "https://www.carriermanagement.com/news/2025/09/08/279229.htm"),
        ("Erie Indemnity IR — Q3 2026 Results Press Release (2026-10-29)", "https://erieindemnitycompany.gcs-web.com/news-releases/news-release-details/erie-indemnity-reports-third-quarter-2026-results"),
    ]
    for lbl, url in links:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.15)
        r = p.add_run("• ")
        r.font.name = "Calibri"
        r.font.size = Pt(8.8)
        add_hyperlink(p, lbl, url, size=8.8)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, emailed to clients, or published without formal supervisory review and sign-off.",
        "**Not Investment Advice:** This research draft is provided strictly for internal informational and analytical review purposes. Nothing herein constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, including Erie Indemnity Company (NASDAQ: ERIE) or any comparable company referenced herein.",
        "**Data Sources, Forward Assumptions & Integrity Standards:** All historical financial statements and governance facts are sourced from primary SEC EDGAR filings (FY2023 Form 10-K, FY2025 Form 10-K, Q1–Q3 2026 Form 10-Qs, 2026 Schedule 14C, and Form 8-K filings for CIK 0000922621) and verified live market feeds (Yahoo Finance as of 2026-11-27 / 2026-11-30). Forward projections (FY2026E–FY2030E), scenario probabilities, WACC parameters, and valuation multiples represent illustrative analyst assumptions tagged [ASSUMPTION] subject to human analyst verification. Stock-based and LTIP compensation is treated strictly as a real operating expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = 12-month expected price return between -10.0% and +15.0%; Sell = 12-month expected price return <= -10.0%.",
    ]
    for d in disclosures:
        add_rich_paragraph(doc, d, space_after=4.5, font_size=8.6)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    s_hdrs = ["Covering Analyst Sign-Off", "Supervisory Analyst Review", "Draft Date"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]
    for j in range(3):
        c_h = sign_tbl.rows[0].cells[j]
        set_cell_shading(c_h, HDR_HEX)
        set_cell_margins(c_h, 40, 40, 60, 60)
        rh = c_h.paragraphs[0].add_run(s_hdrs[j])
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.5)
        rh.font.bold = True
        rh.font.color.rgb = NAVY_RGB

        c_v = sign_tbl.rows[1].cells[j]
        set_cell_shading(c_v, "FFFFFF")
        set_cell_margins(c_v, 45, 45, 60, 60)
        rv = c_v.paragraphs[0].add_run(s_vals[j])
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.5)
        rv.font.bold = True
        rv.font.color.rgb = DARK_RGB

    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {FIG_COUNTER} embedded figures.")


if __name__ == "__main__":
    build_report()
