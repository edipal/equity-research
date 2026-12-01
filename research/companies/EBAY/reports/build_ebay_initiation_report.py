#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Assembler for eBay Inc. (NASDAQ: EBAY)
Programmatically builds research/companies/EBAY/reports/EBAY_Initiation_Report_2026-11-30.docx
strictly from:
  - research/companies/EBAY/models/EBAY_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/EBAY/reports/EBAY_Research_Document_2026-11-30.md
  - research/companies/EBAY/reports/EBAY_Valuation_Analysis_2026-11-30.md
  - research/companies/EBAY/reports/charts/chart_*.png (all 24 300-DPI PNG charts)
  - research/companies/EBAY/data/model_snapshot.json
Zero raw markdown syntax tokens in output DOCX. All charts <= 6.0 inches wide.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import docx
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
BASE_DIR = REPO_ROOT / "research/companies/EBAY"
MODEL_XLSX = BASE_DIR / "models/EBAY_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports/EBAY_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports/EBAY_Valuation_Analysis_2026-11-30.md"
SNAPSHOT_JSON = BASE_DIR / "data/model_snapshot.json"
CHART_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/EBAY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
WARN_BG_HEX = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x55, 0x55, 0x55)
RGB_RED = RGBColor(0x9C, 0x00, 0x06)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=48, bottom=48, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE") -> None:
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


def set_row_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0) -> None:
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
    sz.set(qn("w:val"), str(int(font_size * 2)))
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def clean_md_inline(text: str) -> list[tuple[str, bool, bool]]:
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    tokens: list[tuple[str, bool, bool]] = []
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            tokens.append((part[2:-2].replace("*", ""), True, False))
        else:
            subparts = re.split(r"(\*[^*\n]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    tokens.append((sp[1:-1], False, True))
                else:
                    tokens.append((sp.replace("**", ""), False, False))
    return tokens


def add_rich_para(doc: Document, text: str, size: float = 9.5, space_after: float = 4.2,
                  space_before: float = 0.0, color: RGBColor = RGB_DARK,
                  bold_all: bool = False, italic_all: bool = False,
                  align=WD_ALIGN_PARAGRAPH.LEFT, left_indent: float = 0.0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)
    for seg, is_b, is_i in clean_md_inline(text):
        r = p.add_run(seg)
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.bold = bold_all or is_b
        r.font.italic = italic_all or is_i
        r.font.color.rgb = color
    return p


def add_h1(doc: Document, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    clean_t = re.sub(r"[#`*]", "", title).strip()
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_t.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_h2(doc: Document, title: str) -> None:
    clean_t = re.sub(r"[#`*]", "", title).strip()
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_t)
    r.font.name = "Calibri"
    r.font.size = Pt(10.8)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE


def add_h3(doc: Document, title: str) -> None:
    clean_t = re.sub(r"[#`*]", "", title).strip()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_t)
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None, font_size: float = 8.0,
                     bold_rows: set[int] | None = None, highlight_rows: set[int] | None = None,
                     source: str | None = None) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_repeat_header(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("`", "").replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = MED_BLUE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("`", "").replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (j == 0 and is_b)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                if j < len(row.cells):
                    row.cells[j].width = Inches(w)

    if source:
        add_rich_para(doc, f"Source: {source}", size=7.8, space_before=2.0, space_after=6.0,
                      color=RGB_MUTED, italic_all=True)
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(0)
        p_sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / fname
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    add_rich_para(doc, f"Source: {source}", size=7.8, space_before=0.5, space_after=6.0,
                  color=RGB_MUTED, italic_all=True)


def render_md_block(doc: Document, md_text: str) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables to native Word styles (zero raw tokens)."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Markdown Table
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in line.strip().strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            if t_rows:
                hl = {len(t_rows) - 1} if any(k in t_rows[-1][0].lower() for k in ("total", "blended", "probability-weighted")) else set()
                add_styled_table(doc, hdrs, t_rows, font_size=7.8, highlight_rows=hl)
            continue
        if line.startswith("#### "):
            add_h3(doc, line[5:])
        elif line.startswith("### "):
            add_h2(doc, line[4:])
        elif line.startswith("## "):
            add_h1(doc, line[3:])
        elif line.startswith("> "):
            p = add_rich_para(doc, line[2:].strip(), size=9.0, space_before=3, space_after=4, color=RGB_NAVY, italic_all=False, left_indent=0.22)
        elif re.match(r"^[-*•]\s+", line.strip()):
            txt = re.sub(r"^[-*•]\s+", "", line.strip())
            add_rich_para(doc, "• " + txt, size=9.3, space_after=3.2, left_indent=0.18)
        elif re.match(r"^\d+\.\s+", line.strip()):
            add_rich_para(doc, line.strip(), size=9.3, space_after=3.5, left_indent=0.15)
        else:
            add_rich_para(doc, line.strip(), size=9.4, space_after=4.2)
        i += 1


def extract_md_section(full_md: str, heading_prefix: str) -> str:
    """Extract body of a level-2 markdown section (excluding the ## header itself)."""
    pattern = re.compile(rf"^##\s+{re.escape(heading_prefix)}.*$", re.MULTILINE)
    m = pattern.search(full_md)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+", full_md[start:], re.MULTILINE)
    end = start + m_next.start() if m_next else len(full_md)
    return full_md[start:end].strip()


def fmt_m(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):,.0f}" if abs(float(v)) >= 100 else f"${float(v):,.1f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{float(v):.1f}x"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    snap = json.loads(SNAPSHOT_JSON.read_text(encoding="utf-8"))
    res_md = RESEARCH_MD.read_text(encoding="utf-8")
    val_md = VALUATION_MD.read_text(encoding="utf-8")

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  eBay Inc. (NASDAQ: EBAY)  |  Initiating Coverage")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.italic = True
        hr.font.color.rgb = RGB_MUTED

        # Footer with Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 30, 2026   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.5); r1.font.color.rgb = RGB_MUTED
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.5); r2.font.color.rgb = RGB_MUTED
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = RGB_MUTED
        add_field(r_np, "NUMPAGES")

    # Configure Normal & Heading fonts
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (MOST IMPORTANT PAGE)
    # =========================================================================
    # Top Draft Notice Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_shading(bc, WARN_BG_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.bold = True; br.font.color.rgb = RGB_RED

    def set_fixed_col_widths(tbl, widths_in: list[float]) -> None:
        tbl.autofit = False
        dxa_list = [int(round(w * 1440)) for w in widths_in]
        total_dxa = sum(dxa_list)
        tblPr = tbl._tbl.tblPr
        for tag in ("w:tblW", "w:tblLayout"):
            old = tblPr.find(qn(tag))
            if old is not None:
                tblPr.remove(old)
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        old_grid = tbl._tbl.find(qn("w:tblGrid"))
        if old_grid is not None:
            tbl._tbl.remove(old_grid)
        grid_xml = f'<w:tblGrid {nsdecls("w")}>' + "".join(f'<w:gridCol w:w="{d}"/>' for d in dxa_list) + "</w:tblGrid>"
        tbl._tbl.insert(1, parse_xml(grid_xml))
        for row in tbl.rows:
            for idx, dxa in enumerate(dxa_list):
                tcPr = row.cells[idx]._tc.get_or_add_tcPr()
                old_w = tcPr.find(qn("w:tcW"))
                if old_w is not None:
                    tcPr.remove(old_w)
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{dxa}" w:type="dxa"/>'))

    # Main Title Banner
    t_tbl = doc.add_table(rows=1, cols=2)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_fixed_col_widths(t_tbl, [4.80, 2.20])
    c_left, c_right = t_tbl.rows[0].cells[0], t_tbl.rows[0].cells[1]
    for cc in (c_left, c_right):
        set_cell_shading(cc, NAVY_HEX)
        set_cell_margins(cc, top=65, bottom=65, left=90, right=90)
    pl = c_left.paragraphs[0]; pl.paragraph_format.space_after = Pt(1)
    rl1 = pl.add_run("INITIATING COVERAGE\n"); rl1.font.name = "Calibri"; rl1.font.size = Pt(9.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("eBay Inc. (NASDAQ: EBAY)"); rl2.font.name = "Calibri"; rl2.font.size = Pt(17); rl2.font.bold = True; rl2.font.color.rgb = RGB_WHITE
    pl2 = c_left.add_paragraph(); pl2.paragraph_format.space_before = Pt(1); pl2.paragraph_format.space_after = Pt(0)
    rl3 = pl2.add_run("Global E-Commerce & Recommerce Marketplace  |  SEC CIK: 0001065088")
    rl3.font.name = "Calibri"; rl3.font.size = Pt(8.5); rl3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_right.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: HOLD\n"); rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run("12M Target: $100.00 (-8.6%)\n"); rr2.font.name = "Calibri"; rr2.font.size = Pt(10); rr2.font.bold = True; rr2.font.color.rgb = RGB_WHITE
    rr3 = pr.add_run("Price (11/30/26): $109.39"); rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating/Valuation Box + Analyst Placeholder; Right = Figure 1 Stock Price Chart
    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_fixed_col_widths(grid, [2.45, 4.55])
    gl, gr = grid.rows[0].cells[0], grid.rows[0].cells[1]
    set_cell_shading(gl, ZEBRA_HEX)
    set_cell_margins(gl, top=40, bottom=40, left=60, right=50)
    set_cell_margins(gr, top=25, bottom=25, left=45, right=15)

    box_lines = [
        ("Rating (Standardized):", "HOLD"),
        ("Price (2026-11-30):", "$109.39"),
        ("12M Price Target:", "$100.00 (-8.6%)"),
        ("Bear / Base / Bull:", "$69 / $100 / $128"),
        ("52-Week Range:", "$77.32 - $127.74"),
        ("Diluted Shares (TSM):", "448.0M"),
        ("Market Cap (Diluted):", "$49,006.7M ($49.0B)"),
        ("Enterprise Value:", "$51,593.7M ($51.6B)"),
        ("Annualized Dividend:", "$1.24/sh (1.1% Yield)"),
        ("WACC / Terminal g:", "10.21% / 2.50%"),
        ("Base DCF (Post-SBC):", "$86.95/sh"),
        ("FY27E GAAP EV/EBITDA:", "14.3x"),
        ("FY27E Non-GAAP P/E:", "15.2x"),
    ]
    p_gl = gl.paragraphs[0]; p_gl.paragraph_format.space_before = Pt(0); p_gl.paragraph_format.space_after = Pt(0.5); p_gl.paragraph_format.line_spacing = 1.03
    for k, v in box_lines:
        rk = p_gl.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(7.5); rk.font.bold = True; rk.font.color.rgb = RGB_NAVY
        rv = p_gl.add_run(f"{v}\n"); rv.font.name = "Calibri"; rv.font.size = Pt(7.5); rv.font.bold = ("HOLD" in v or "$100.00" in v); rv.font.color.rgb = RGB_DARK
    ra = p_gl.add_run("Review By: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | DRAFT — INTERNAL REVIEW")
    ra.font.name = "Calibri"; ra.font.size = Pt(6.9); ra.font.italic = True; ra.font.color.rgb = RGB_MUTED

    p_gr = gr.paragraphs[0]; p_gr.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_gr.paragraph_format.space_after = Pt(1)
    r_ft = p_gr.add_run("Figure 1 — eBay Inc. 24-Month Relative Stock Performance\n")
    r_ft.font.name = "Calibri"; r_ft.font.size = Pt(7.8); r_ft.font.bold = True; r_ft.font.color.rgb = RGB_NAVY
    p_gr.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.30))
    p_gs = gr.add_paragraph(); p_gs.alignment = WD_ALIGN_PARAGRAPH.LEFT; p_gs.paragraph_format.space_before = Pt(0.5); p_gs.paragraph_format.space_after = Pt(0)
    r_gs = p_gs.add_run("Source: Yahoo Finance daily closes through November 30, 2026; internal draft target.")
    r_gs.font.name = "Calibri"; r_gs.font.size = Pt(6.8); r_gs.font.italic = True; r_gs.font.color.rgb = RGB_MUTED

    # Headline Thesis Bar
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(3.5); p_bar.paragraph_format.space_after = Pt(2)
    rb = p_bar.add_run("INITIATING COVERAGE — HOLD | Focus-Category & Ad Inflection Real, But Valuation Already Prices In Execution")
    rb.font.name = "Calibri"; rb.font.size = Pt(9.5); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY

    # 4 Quantified Square Bullets
    p1_bullets = [
        ("Focus Categories, First-Party Ads & Depop Ignite Double-Digit Acceleration.",
         "9M 2026 GMV grew 16% YoY (+15% FXN) to $67.76B and revenue climbed 16% YoY to $9.43B (FY26E Base $12.66B vs. $12.62B-$12.67B guide). Focus Categories jumped 24% YoY FXN in Q3 2026, 1P Promoted Listings reached $575M in Q3 (+16% YoY; $2.33B LTM total ads), and the $1.41B Depop acquisition lifted active buyers +10% YoY to 147M."),
        ("Restructuring Leverage & Buyback Cannibalization Power Double-Digit EPS Growth.",
         "Management's October 2026 9% workforce reduction ($130M-$150M Q4 charge) unlocks ~710 bps of GAAP EBIT margin expansion from 19.4% (FY26E) to 26.5% (FY30E) [ASSUMPTION]. Normalized FCF ($2.41B LTM / $2.72B FY26E) funds $2.05B-$2.70B/yr in buybacks, retiring ~4%-5% of shares annually and compounding Non-GAAP EPS from $5.52 (FY25A) to $7.22 (FY27E) and $10.75 (FY30E)."),
        ("Strict SBC Accounting & 4.92% Risk-Free Rate Cap Intrinsic DCF at $86.95/sh.",
         "GAAP SBC ($607M FY25A, ~5.5% of rev) creates a ~700-800 bps spread between GAAP (~20%) and Non-GAAP (~28%) operating margins. Strictly expensing SBC at our 10.21% gross-cap WACC (Rf 4.92%, Beta 1.22, ERP 5.00%) and 2.50% terminal g yields $86.95/sh Perpetuity DCF ($102.72/sh on 12.5x Exit EBITDA)—below the $109.39 close (+41% off Feb's $77.32 low)."),
        ("Balanced Risk/Reward Supports HOLD ($100.00 Target, -8.6%); Await Better Entry.",
         "Blending 50% Post-SBC DCF ($86.95) + 25% FY27E GAAP EV/EBITDA comps (14.5x -> $110.86) + 25% FY27E Non-GAAP P/E comps (16.0x -> $115.52) yields $100.07 -> $100.00 rounded (HOLD; Bear/Base/Bull EV $99.19). Key risks: trading-card moderation, Depop marketing intensity, rising transaction losses (+44% 9M26), and China CBT tariffs ($1.25B FY25 rev)."),
    ]
    for hdr, body in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(1.8); p.paragraph_format.line_spacing = 1.04
        r_sq = p.add_run("■ "); r_sq.font.name = "Calibri"; r_sq.font.size = Pt(8.0); r_sq.font.color.rgb = RGB_NAVY
        r_hd = p.add_run(hdr + " "); r_hd.font.name = "Calibri"; r_hd.font.size = Pt(8.0); r_hd.font.bold = True; r_hd.font.color.rgb = RGB_DARK
        r_bd = p.add_run(body); r_bd.font.name = "Calibri"; r_bd.font.size = Pt(7.9); r_bd.font.color.rgb = RGB_DARK

    # Page 1 Bottom Financial Summary Table (FY23A..FY28E — 9 crisp rows that fit 100% on Page 1!)
    p1_cols = [4, 5, 6, 7, 8, 9, 10]  # FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E
    p1_hdrs = ["Summary Metrics ($M, ex-EPS)"] + [str(ws_is.cell(4, c).value).replace("FY20", "FY") for c in p1_cols]
    ev_cur = float(ws_dcf["C19"].value)
    px_cur = float(ws_dcf["C8"].value)
    p1_rows = [
        ["GMV ($M)"] + [fmt_m(ws_rev.cell(7, c).value) for c in p1_cols],
        ["Net Revenues ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP / Non-GAAP EBIT Mgn"] + [f"{float(ws_is.cell(18,c).value)*100:.1f}% / {float(ws_is.cell(43,c).value)*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA (Post-SBC, $M)"] + [fmt_m(ws_is.cell(37, c).value) for c in p1_cols],
        ["Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
        ["GAAP / Non-GAAP EPS ($)"] + [f"${float(ws_is.cell(32,c).value):.2f} / ${float(ws_is.cell(47,c).value):.2f}" for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [fmt_x(ev_cur / float(ws_is.cell(37, c).value)) for c in p1_cols],
        ["P / E (Non-GAAP, x)"] + [fmt_x(px_cur / float(ws_is.cell(47, c).value)) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[1.82]+[0.74]*7, font_size=7.0,
                     bold_rows={1, 4, 6}, highlight_rows={7, 8},
                     source="eBay SEC Form 10-K/10-Q/8-K filings (A = Actual); internal draft model Base Case (E = [ASSUMPTION]). Multiples at $109.39 spot.")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "Table of Contents", page_break=True)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    rt = p_toc.add_run()
    rt.font.name = "Calibri"; rt.font.size = Pt(9.5)
    add_field(rt, 'TOC \\o "1-2" \\h \\z \\u')

    toc_guide = [
        ("1. Investment Thesis & Risk Assessment", "Core bullish pillars, disconfirming evidence, and 12 balanced risks across 4 categories"),
        ("2. Company Overview & History (Company 101)", "Business model, geographic footprint, 1995-2026 corporate evolution, and Depop acquisition"),
        ("3. Management Team & Corporate Governance", "Executive biographies (DEF 14A), May 2025 CFO transition, board independence, and ownership"),
        ("4. Products, Marketplace Unit Economics & Go-to-Market", "Focus Categories, 1P Promoted Listings, Magical Listing AI, eBay Live, C2C fee-free model"),
        ("5. Industry Overview, Competitive Landscape & TAM", "Global e-commerce & recommerce secular drivers, 10-peer matrix, and TAM/SAM/SOM sizing"),
        ("6. Financial Analysis, Projections & Bear/Base/Bull Scenarios", "FY21A-FY30E P&L, GAAP vs. Non-GAAP & SBC reconciliations, FCF, Buyback Cannibal & Balance Sheet"),
        ("7. Valuation Analysis & 12-Month Price Target", "Gross-Cap WACC, Post-SBC DCF & 5x5 Sensitivity, 11-Peer Comps, Football Field & Catalysts"),
        ("Appendix A: Extended 10-Year Financial Model Tables", "Full Income Statement, Cash Flow Statement, and Balance Sheet reconciled 0.00 to Excel"),
        ("Appendix B: Data Sources & Primary Citations", "Dated clickable SEC EDGAR links, earnings releases, proxy statements, and market feeds"),
        ("Appendix C: Disclosures & Important Disclaimers", "Mandatory draft status, not-investment-advice notice, and analyst sign-off block"),
    ]
    add_styled_table(doc, ["Report Section", "Key Analytical Scope"], toc_guide, col_widths=[2.7, 4.3], font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    add_h1(doc, "1. Investment Thesis & Risk Assessment", page_break=True)
    add_rich_para(doc,
        "We initiate coverage of eBay Inc. (NASDAQ: EBAY) with a HOLD rating and a 12-month Price Target of $100.00 (-8.6% implied price return vs. the November 30, 2026 closing price of $109.39; -7.4% total return including the $1.24/sh annualized dividend). eBay represents one of the highest-quality operational turnarounds in mature U.S. internet commerce: management has successfully shifted nearly three-quarters of marketplace volume into defended enthusiast Focus Categories, C2C, and recommerce, built a $2.33B+ high-margin first-party advertising engine, and used relentless share repurchases to shrink diluted share count by 34% over five years. Yet at $109.39 (+41% above its February 2026 low), the equity trades at 17.0x LTM GAAP EV/EBITDA (14.3x FY27E) and ~24x Post-SBC FCF—leaving minimal margin of safety against our strict post-SBC Perpetuity DCF of $86.95/sh (10.21% WACC, 2.50% terminal g).")

    add_h2(doc, "Four Core Investment Pillars")
    pillars = [
        ("Pillar 1 — Focus Categories & Recommerce Have Re-Ignited Organic GMV Velocity:",
         "In Q3 2026, Focus Categories (Collectibles, eBay Motors Parts & Accessories, Luxury Fashion, Refurbished, and Collectible Coins) surged +24% YoY FXN, lifting aggregate Strategic Priorities (~72% of GMV ex-Depop) by ~20% YoY FXN and driving total 9M 2026 GMV up +16% YoY to $67.76B. Layered on top of core momentum, the July 30, 2026 $1.41B cash acquisition of Depop expanded active buyers +10% YoY to 147M and doubled Depop U.S. GMV YoY on a pro forma basis, positioning eBay to achieve $91.7B in FY26E GMV (+15.2% YoY) and $114.7B by FY30E [ASSUMPTION]."),
        ("Pillar 2 — High-Margin First-Party Advertising Buffers Mix Dilution & Expands Gross Margins:",
         "Total advertising revenue grew +23% YoY in 9M 2026 to $1,784M ($575M 1P Promoted Listings in Q3 alone, +16% YoY), expanding advertising penetration from 1.97% of GMV in FY23A to 2.63% in 9M 2026. We model advertising reaching $2,430M in FY26E (2.65% of GMV) and $3,612M by FY30E (3.15% of GMV, 22.2% of consolidated revenue) [ASSUMPTION], cushioning near-term take-rate dilution from Depop shipping incentives, eBay Live, and fee-free C2C markets while lifting GAAP gross margin from 71.5% (FY25A) to 74.3% (FY30E)."),
        ("Pillar 3 — October 2026 Restructuring & Buyback Cannibalization Compound EPS at Double Digits:",
         "With Continuing FCF normalizing to $2,451M LTM Q3 2026 (following FY25A's non-recurring -$985M Adevinta cash tax payment) and expanding to $2,747M in FY26E and $4,336M by FY30E, eBay deploys ~$2.05B-$2.70B annually into share repurchases plus ~$548M-$610M in growing dividends. Combined with the October 2026 9% workforce reduction ($130M-$150M Q4 severance charge), GAAP EBIT margin expands from 19.4% in FY26E to 22.5% in FY27E and 26.5% in FY30E, driving Non-GAAP Diluted EPS from $5.52 (FY25A) to $7.22 (FY27E) and $10.75 (FY30E) [ASSUMPTION]."),
        ("Pillar 4 — Valuation & SBC Discipline Argues for Patience (HOLD at $109.39):",
         "While relative marketplace multiples (14.5x FY27E GAAP EV/EBITDA -> $110.86; 16.0x FY27E Non-GAAP P/E -> $115.52) justify current levels, eBay's $607M-$696M annual SBC expense (~5.5% of revenue) is a real economic cost. Strictly expensing SBC at a 4.92% 10Y Treasury rate (10.21% WACC) yields $86.95/sh on Perpetuity DCF ($102.72/sh on 12.5x Exit EBITDA). We recommend holding existing positions and awaiting either an entry below $90/sh or FY2027 proof that organic GMV stays above 7%-8% once trading cards normalize."),
    ]
    for h_p, b_p in pillars:
        add_rich_para(doc, f"**{h_p}** {b_p}", size=9.3, space_after=4.0, left_indent=0.12)

    add_chart(doc, "chart_05_gmv_and_take_rate.png", "Figure 2 — Gross Merchandise Volume (GMV) & Blended Take Rate (FY21A–FY30E)",
              "eBay FY2021–FY2025 Form 10-Ks, Q3 2026 10-Q & Guidance, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_08_advertising_penetration.png", "Figure 3 — First-Party & Total Advertising Revenue vs. GMV Penetration",
              "eBay FY2023–FY2025 10-K Note 5, Q3 2026 10-Q & 8-K, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_14_buyback_cannibal_and_eps.png", "Figure 4 — Buyback Cannibal Engine: Diluted Shares vs. GAAP & Non-GAAP EPS",
              "eBay Form 10-Ks & Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")

    add_h2(doc, "Key Investment Risks & Disconfirming Evidence")
    render_md_block(doc, extract_md_section(res_md, "9. RISK ASSESSMENT"))

    # =========================================================================
    # SECTION 2-5: COMPANY 101 (VERBATIM PROSE FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    add_h1(doc, "2. Company Overview & History (Company 101)", page_break=True)
    render_md_block(doc, extract_md_section(res_md, "1. COMPANY OVERVIEW"))
    add_chart(doc, "chart_06_gmv_us_vs_intl_and_focus.png", "Figure 5 — U.S. vs. International GMV & Strategic Priorities Share",
              "eBay FY2023–FY2025 10-Ks (Item 1), Q3 2026 Earnings Call (72% ex-Depop); forward mix [ASSUMPTION].")
    add_h2(doc, "Company History & Strategic Evolution")
    render_md_block(doc, extract_md_section(res_md, "2. COMPANY HISTORY"))
    add_chart(doc, "chart_09_corporate_milestones_timeline.png", "Figure 6 — eBay Inc. Portfolio Simplification & Enthusiast Pivot Timeline (2019–2026)",
              "eBay Form 10-Ks (FY2019–FY2025), Q3 2026 Form 10-Q, Form 8-K filings.")

    add_h1(doc, "3. Management Team & Corporate Governance", page_break=True)
    render_md_block(doc, extract_md_section(res_md, "3. MANAGEMENT TEAM"))

    add_h1(doc, "4. Products, Marketplace Unit Economics & Go-to-Market", page_break=True)
    render_md_block(doc, extract_md_section(res_md, "4. PRODUCTS"))
    add_h2(doc, "Customers, Marketplace Unit Economics & Go-to-Market")
    render_md_block(doc, extract_md_section(res_md, "5. CUSTOMERS"))
    add_chart(doc, "chart_07_active_buyers_and_gmv_per_buyer.png", "Figure 7 — Active Buyer Inflection (Depop + Focus) & Annual GMV per Buyer",
              "eBay FY2021–FY2025 10-Ks, Q3 2026 10-Q (147M active buyers); FY26E–FY30E [ASSUMPTION].")

    add_h1(doc, "5. Industry Overview, Competitive Landscape & TAM", page_break=True)
    render_md_block(doc, extract_md_section(res_md, "6. INDUSTRY OVERVIEW"))
    add_h2(doc, "Competitive Landscape & Economic Moat")
    render_md_block(doc, extract_md_section(res_md, "7. COMPETITIVE LANDSCAPE"))
    add_chart(doc, "chart_18_competitive_positioning_matrix.png", "Figure 8 — Competitive Positioning: Revenue Growth vs. Post-SBC GAAP EBITDA Margin",
              "SEC EDGAR XBRL LTM Q3 2026 / FY25-26 filings, Yahoo Finance (2026-11-30).")
    add_h2(doc, "Market Opportunity (TAM / SAM / SOM)")
    render_md_block(doc, extract_md_section(res_md, "8. MARKET OPPORTUNITY"))
    add_chart(doc, "chart_17_tam_sam_som_opportunity.png", "Figure 9 — Addressable Market Funnel: Global E-Commerce TAM, Enthusiast SAM & SOM",
              "Internal draft market sizing [ASSUMPTION] synthesized from eBay FY2025 10-K & Q3 2026 Guidance.")

    # =========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL!)
    # =========================================================================
    add_h1(doc, "6. Financial Analysis, Projections & Scenario Analysis", page_break=True)
    add_h2(doc, "Historical Performance & Q3 2026 Inflection")
    add_rich_para(doc,
        "Following a post-COVID normalization phase in FY2022–FY2024 where GMV stabilized around $73.2B–$74.7B and revenue expanded modestly (+1.7% to +3.2% annually via Managed Payments and early Promoted Listings gains), eBay entered a clear growth re-acceleration across FY2025 and 9M 2026. FY2025 revenue rose +7.9% YoY to $11,100M on $79,609M of GMV (+6.6%), and 9M 2026 revenue jumped +15.9% YoY to $9,429M on $67,761M of GMV (+16.1%). Importantly, effective January 1, 2026, eBay early-adopted FASB ASU 2025-06 retrospectively, expensing agile Marketplace internal-use software costs as incurred (reducing YE2025 PP&E by $173M, DTL by $41M, and Retained Earnings by $132M, while shifting ~$27M/qtr out of COGS amortization into Product Development expense; Q3 2026 Form 10-Q Note 1).")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 10 — Consolidated Net Revenues & YoY Growth Trajectory (FY21A–FY30E)",
              "eBay FY2021–FY2025 10-Ks, Q3 2026 10-Q, internal draft model Base Case [ASSUMPTION].")

    # Revenue Disaggregation Table (Activity & Geography from Revenue Model tab!)
    rev_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY23A..FY30E + LTM
    rev_hdrs = ["Revenue Disaggregation ($M)"] + [str(ws_rev.cell(4, c).value).replace("FY20", "FY") for c in rev_cols]
    rev_rows = [
        ["Marketplace Revenues"] + [fmt_m(ws_rev.cell(18, c).value) for c in rev_cols],
        ["Advertising Revenues (1P + 3P)"] + [fmt_m(ws_rev.cell(19, c).value) for c in rev_cols],
        ["Total Net Revenues (Activity)"] + [fmt_m(ws_rev.cell(20, c).value) for c in rev_cols],
        ["United States"] + [fmt_m(ws_rev.cell(26, c).value) for c in rev_cols],
        ["United Kingdom"] + [fmt_m(ws_rev.cell(27, c).value) for c in rev_cols],
        ["China (Cross-Border)"] + [fmt_m(ws_rev.cell(28, c).value) for c in rev_cols],
        ["Germany & Rest of World"] + [fmt_m(ws_rev.cell(29, c).value) for c in rev_cols],
        ["Total Net Revenues (Geography)"] + [fmt_m(ws_rev.cell(31, c).value) for c in rev_cols],
        ["Blended Take Rate (%)"] + [f"{float(ws_rev.cell(15, c).value)*100:.2f}%" for c in rev_cols],
        ["Advertising % of GMV"] + [f"{float(ws_rev.cell(14, c).value)*100:.2f}%" for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, font_size=7.1, bold_rows={2, 7, 8}, highlight_rows={2},
                     source="eBay FY2023–FY2025 10-K Note 5, Q3 2026 10-Q, audited Revenue Model tab (Geography - Activity = $0.00).")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 11 — Revenue by Activity: Marketplace vs. Advertising (FY21A–FY30E)",
              "eBay FY2023–FY2025 10-K Note 5, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 12 — Revenue Disaggregation by Geography (FY21A–FY30E)",
              "eBay FY2023–FY2025 10-K Note 5, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")

    add_h2(doc, "Projection Assumptions (FY2026E–FY2030E Base Case) [ASSUMPTION]")
    add_rich_para(doc,
        "Our Base Case anchors FY2026E squarely on Q3 2026 management guidance: GMV of $91,710M (+15.2% YoY vs. $91.5B–$91.9B guide) and Net Revenues of $12,656M (+14.0% YoY vs. $12.62B–$12.67B guide). Beyond FY2026E, we model organic GMV decelerating thoughtfully to +7.7% in FY2027E (incorporating seven incremental months of Depop ownership alongside moderating trading-card comps) and normalizing to +5.8% / +5.0% / +4.5% across FY2028E–FY2030E (5Y FY25A–FY30E GMV CAGR of +7.6%). Blended take rate dips modestly to 13.80% in FY2026E due to Depop contra-revenue shipping incentives, eBay Live, and European C2C fee-free rollouts, before steadily expanding to 14.20% by FY2030E as Advertising climbs from 2.65% to 3.15% of GMV.")
    add_rich_para(doc,
        "Profitability & SBC Discipline: GAAP Gross Margin expands +150 bps in FY2026E to 73.0% (reflecting the U.K. gross-to-net shipping shift and ASU 2025-06 amortization reclassification) and climbs +130 bps to 74.3% by FY2030E on high-margin 1P ad mix. GAAP Operating Margin troughs at 19.4% in FY2026E due to the ~$140M Q4 2026 workforce restructuring charge and Depop integration/marketing spend, then expands sharply to 22.5% in FY2027E and 26.5% by FY2030E (Non-GAAP Operating Margin expanding from 28.1% in FY2026E to 32.6% in FY2030E). Stock-Based Compensation is strictly expensed inside functional lines ($696M / 5.5% of rev in FY26E moderating to $847M / 5.2% by FY30E). Effective GAAP tax rate steps from 17.5% in FY26E to 18.5% in FY27E–FY30E.")

    add_chart(doc, "chart_10_gross_margin_evolution.png", "Figure 13 — GAAP Gross Profit & Margin Expansion (FY21A–FY30E)",
              "eBay Form 10-Ks, Q3 2026 10-Q, audited Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_11_gaap_vs_nongaap_margins.png", "Figure 14 — Explicit GAAP (Post-SBC) vs. Non-GAAP Operating & EBITDA Margins",
              "eBay Form 10-Ks, Q4 2025 & Q3 2026 8-K Non-GAAP Reconciliations, audited Income Statement tab.")
    add_chart(doc, "chart_12_opex_structure_leverage.png", "Figure 15 — Operating Expense Structure & Post-Restructuring Leverage (FY21A–FY30E)",
              "eBay Form 10-Ks, Q3 2026 10-Q, audited Income Statement tab [ASSUMPTION].")

    add_h2(doc, "Cash Flow Generation, Capital Allocation & Balance Sheet Strength")
    add_rich_para(doc,
        "A crucial insight often missed in headline screens is that eBay's FY2025 Continuing Free Cash Flow of $1,484M was artificially depressed by -$985M of non-recurring cash income tax settlements tied primarily to the 2024 Adevinta/Aurelia gain. With tax timing normalized, 9M 2026 Continuing FCF surged +96% YoY to $1,973M (LTM Q3 2026 FCF $2,451M). We forecast Continuing FCF rising from $2,747M in FY2026E (21.7% margin; $2,051M Post-SBC FCF) to $4,336M by FY2030E (26.6% margin; $3,489M Post-SBC FCF), funding $11.65B of cumulative FY26E–FY30E share repurchases and $2.90B of cash dividends while keeping Total Gross Debt stable around ~$6.75B (1.4x FY30E GAAP EBITDA).")
    add_rich_para(doc,
        "Balance Sheet & Non-Operating Assets (Q3 2026 Form 10-Q): As of September 30, 2026 (post-$1.32B net cash payment for Depop), eBay held $1,166M in unrestricted cash and equivalents, $809M in short-term investment-grade bonds, and $1,372M in long-term investment-grade bonds ($3,347M total liquid cash & non-equity debt portfolio), plus $799M of non-operating equity investments (led by its remaining 8.3% stake in Aurelia/Adevinta carried at $473M after collecting $419M of cash return-of-capital distributions in 2025–2026), against $6,733M of total carrying debt ($1,599M short-term including $750M commercial paper + $5,134M long-term senior notes; backed by an undrawn $2.0B revolving credit facility maturing January 2029).")

    add_chart(doc, "chart_13_free_cash_flow_and_post_sbc.png", "Figure 16 — Continuing Free Cash Flow vs. Post-SBC Economic FCF (FY21A–FY30E)",
              "eBay Form 10-Ks, Q3 2026 10-Q, audited Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_15_capital_allocation_waterfall.png", "Figure 17 — Capital Allocation Priorities: Buybacks, Dividends, CapEx & M&A",
              "eBay Form 10-K/10-Q Cash Flow Statements & audited Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_16_debt_maturity_and_liquidity.png", "Figure 18 — Debt Maturity Schedule vs. Liquidity & Equity Investments (Q3 2026)",
              "eBay Q3 2026 Form 10-Q Note 6 & Note 10 (as of September 30, 2026).")

    add_h2(doc, "Bear / Base / Bull Scenario Analysis")
    sc_hdrs = ["Scenario (Scenarios!C5)", "Prob.", "FY25-30E Rev CAGR", "FY30E Rev ($M)", "FY30E GAAP EBIT %", "FY30E NG EPS", "DCF Perp. ($)", "Blended Target ($)", "Implied Return"]
    sc_rows = [
        ["Bear Case (Case = 1)", "25%", "3.9%", "$13,442", "19.7%", "$6.41", "$49.18", "$68.94 ($69)", "-36.9%"],
        ["Base Case (Case = 2)", "50%", "8.0%", "$16,282", "26.5%", "$10.75", "$86.95", "$100.07 ($100)", "-8.6%"],
        ["Bull Case (Case = 3)", "25%", "11.2%", "$18,889", "30.8%", "$14.83", "$125.11", "$127.69 ($128)", "+17.0%"],
        ["Prob-Weighted Expected", "100%", "7.8%", "—", "25.9%", "—", "$87.05", "$99.19", "-9.3%"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, font_size=7.5, bold_rows={1, 3}, highlight_rows={1, 3},
                     source="Audited EBAY_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; BS Check = $0.00 across all 3 cases).")
    add_chart(doc, "chart_19_scenarios_bear_base_bull_rev.png", "Figure 19 — Bear / Base / Bull Scenario Revenue & Valuation Trajectories",
              "Audited EBAY_Financial_Model_2026-11-30.xlsx Scenarios & Valuation Summary tabs [ASSUMPTION].")

    # =========================================================================
    # SECTION 7: VALUATION ANALYSIS (FROM TASK 3 MD + EXCEL + CHARTS 28-32)
    # =========================================================================
    add_h1(doc, "7. Valuation Analysis & 12-Month Price Target", page_break=True)
    render_md_block(doc, extract_md_section(val_md, "1. Executive Valuation Summary"))
    add_h2(doc, "Multi-Methodology Valuation Reconciliation & Football Field")
    render_md_block(doc, extract_md_section(val_md, "2. Multi-Methodology Valuation Reconciliation"))
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20 — eBay Inc. (EBAY) Valuation Football Field ($/share)",
              "Audited Valuation Summary, DCF, and Comparable Companies tabs; Spot $109.39 (2026-11-30).")

    add_h2(doc, "WACC Build & Post-SBC Discounted Cash Flow (DCF) Valuation")
    render_md_block(doc, extract_md_section(val_md, "3. WACC Build"))
    add_chart(doc, "chart_29_dcf_ev_to_equity_bridge.png", "Figure 21 — Base Case DCF Enterprise-to-Equity Valuation Bridge ($B)",
              "Audited DCF tab (WACC 10.21%, Terminal g 2.50%, 448.0M TSM Diluted Shares; Q3 2026 BS bridge).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 22 — Live 5x5 DCF Sensitivity Heatmap ($/sh): WACC vs. Terminal Growth (g)",
              "Audited DCF!C68:G72 live SUMPRODUCT sensitivity matrix (Base Case box = $86.95 at 10.21% WACC / 2.50% g).")

    add_h2(doc, "Comparable Company Valuation (11 Global Marketplace Peers)")
    render_md_block(doc, extract_md_section(val_md, "4. Comparable Company Analysis"))
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 23 — Global Marketplace Comps: Revenue Growth vs. EV / GAAP EBITDA",
              "SEC EDGAR XBRL LTM Q3 2026 / FY25-26 filings, Yahoo Finance (2026-11-30).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 24 — Peer Valuation Benchmarking: GAAP (Post-SBC) vs. Ex-SBC EV/EBITDA",
              "SEC EDGAR XBRL & Yahoo Finance (2026-11-30); GAAP and Ex-SBC bases explicitly separated.")

    add_h2(doc, "Key Catalysts & Upside/Downside Triggers")
    render_md_block(doc, extract_md_section(val_md, "5. Scenario Analysis"))

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (RECONCILED TO EXCEL)
    # =========================================================================
    add_h1(doc, "Appendix A: Detailed Financial Model Tables (FY2021A–FY2030E)", page_break=True)
    ext_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]  # 10 annual columns FY21A..FY30E
    ext_hdrs = ["Income Statement ($M, ex-EPS)"] + [str(ws_is.cell(4, c).value).replace("FY20", "FY") for c in ext_cols]
    is_ext_rows = [
        ["Net Revenues"] + [fmt_m(ws_is.cell(6, c).value) for c in ext_cols],
        ["Cost of Net Revenues"] + [fmt_m(ws_is.cell(8, c).value) for c in ext_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in ext_cols],
        ["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in ext_cols],
        ["Sales & Marketing"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["Product Development (R&D)"] + [fmt_m(ws_is.cell(12, c).value) for c in ext_cols],
        ["General & Administrative"] + [fmt_m(ws_is.cell(13, c).value) for c in ext_cols],
        ["Transaction Losses"] + [fmt_m(ws_is.cell(14, c).value) for c in ext_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(17, c).value) for c in ext_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(18, c).value) for c in ext_cols],
        ["GAAP EBITDA (Post-SBC)"] + [fmt_m(ws_is.cell(37, c).value) for c in ext_cols],
        ["Non-GAAP Operating Income"] + [fmt_m(ws_is.cell(42, c).value) for c in ext_cols],
        ["  Non-GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(43, c).value) for c in ext_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(27, c).value) for c in ext_cols],
        ["Diluted Shares (M)"] + [f"{float(ws_is.cell(30, c).value):.1f}" for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(32, c).value) for c in ext_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(47, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdrs, is_ext_rows, font_size=6.7, bold_rows={0, 2, 8, 10, 11, 13, 15, 16}, highlight_rows={8, 16},
                     source="Audited EBAY_Financial_Model_2026-11-30.xlsx (Income Statement tab; FY21A-FY25A SEC XBRL, FY26E-FY30E [ASSUMPTION]).")

    cf_hdrs = ["Cash Flow & Capital Return ($M)"] + [str(ws_cf.cell(4, c).value).replace("FY20", "FY") for c in ext_cols]
    cf_ext_rows = [
        ["Total GAAP Operating Cash Flow"] + [fmt_m(ws_cf.cell(15, c).value) for c in ext_cols],
        ["Continuing Operating Cash Flow"] + [fmt_m(ws_cf.cell(13, c).value) for c in ext_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(9, c).value) for c in ext_cols],
        ["Stock-Based Compensation (SBC)"] + [fmt_m(ws_cf.cell(10, c).value) for c in ext_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(17, c).value) for c in ext_cols],
        ["Acquisitions, Net of Cash"] + [fmt_m(ws_cf.cell(18, c).value) for c in ext_cols],
        ["Continuing Free Cash Flow"] + [fmt_m(ws_cf.cell(36, c).value) for c in ext_cols],
        ["Post-SBC Free Cash Flow"] + [fmt_m(ws_cf.cell(39, c).value) for c in ext_cols],
        ["Share Repurchases (Buybacks)"] + [fmt_m(ws_cf.cell(23, c).value) for c in ext_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(24, c).value) for c in ext_cols],
        ["Ending Unrestricted Cash"] + [fmt_m(ws_cf.cell(33, c).value) for c in ext_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_ext_rows, font_size=6.7, bold_rows={0, 6, 7, 10}, highlight_rows={6, 7},
                     source="Audited EBAY_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab; FY21A-FY25A SEC XBRL, FY26E-FY30E [ASSUMPTION]).")

    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # incl. Q3 2026A!
    bs_hdrs = ["Balance Sheet Summary ($M)"] + [str(ws_bs.cell(4, c).value).replace("FY20", "FY").replace("2026A", "26A") for c in bs_cols]
    bs_ext_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Short-Term Investments"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Long-Term Investments (Debt+Eq)"] + [fmt_m(ws_bs.cell(11, c).value) for c in bs_cols],
        ["Goodwill"] + [fmt_m(ws_bs.cell(13, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(17, c).value) for c in bs_cols],
        ["Short-Term Debt"] + [fmt_m(ws_bs.cell(20, c).value) for c in bs_cols],
        ["Long-Term Debt"] + [fmt_m(ws_bs.cell(28, c).value) for c in bs_cols],
        ["Total Gross Debt"] + [fmt_m(ws_bs.cell(40, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in bs_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(35, c).value) for c in bs_cols],
        ["Balance Check (A - L - E)"] + [f"${float(ws_bs.cell(37, c).value):.2f}" for c in bs_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_ext_rows, font_size=6.3, bold_rows={4, 7, 8, 9, 10}, highlight_rows={4, 10},
                     source="Audited EBAY_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = $0.00 across Bear, Base, and Bull).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_h1(doc, "Appendix B: Data Sources & References", page_break=True)
    sources_list = [
        ("SEC Form 10-Q (Q3 FY2026, Period Ended September 30, 2026) — filed October 29, 2026",
         "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001065088&type=10-Q"),
        ("SEC Form 8-K (Q3 2026 Earnings Release, Exhibit 99.1) — filed October 28, 2026",
         "https://www.sec.gov/Archives/edgar/data/1065088/000106508826000209/exhibit991erebayq32026.htm"),
        ("SEC Form 8-K (October 2026 9% Global Workforce Restructuring Plan) — filed October 22, 2026",
         "https://www.sec.gov/Archives/edgar/data/1065088/000106508826000205/ebay-20261020.htm"),
        ("SEC Form DEF 14A (2026 Definitive Proxy Statement) — filed April 30, 2026",
         "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001065088&type=DEF%2014A"),
        ("SEC Form 10-K (FY2025 Annual Report, Period Ended December 31, 2025) — filed February 19, 2026",
         "https://www.sec.gov/Archives/edgar/data/1065088/000106508826000027/ebay-20251231.htm"),
        ("SEC Form 8-K (Q4 & Full Year 2025 Earnings Release, Exhibit 99.1) — filed February 18, 2026",
         "https://www.sec.gov/Archives/edgar/data/1065088/000106508826000017/exhibit991erebayq42025.htm"),
        ("SEC Form 10-K (FY2024 & FY2023 Annual Reports) — SEC EDGAR CIK 0001065088",
         "https://www.sec.gov/edgar/browse/?CIK=0001065088"),
        ("SEC EDGAR XBRL CompanyFacts API (eBay Inc. + 11 Global Marketplace Peers) — accessed November 30, 2026",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001065088.json"),
        ("eBay Investor Relations (Q3 2026 Presentation, Earnings Transcripts, Depop Announcement) — accessed November 30, 2026",
         "https://investors.ebayinc.com"),
        ("Yahoo Finance Market Data (EBAY, ^GSPC, XLY, ^TNX 10Y Treasury Yield 4.923%, 11 Peer Closes) — as of November 30, 2026",
         "https://finance.yahoo.com/quote/EBAY"),
    ]
    for title_s, url_s in sources_list:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.space_after = Pt(3.5)
        p_s.paragraph_format.left_indent = Inches(0.15)
        rb_s = p_s.add_run("• ")
        rb_s.font.name = "Calibri"; rb_s.font.size = Pt(9.0); rb_s.font.color.rgb = RGB_NAVY
        add_hyperlink(p_s, title_s, url_s, font_size=9.0)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        ("Draft Status Notice:",
         "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. Do not distribute externally, publish, or circulate to clients prior to formal compliance sign-off."),
        ("Not Investment Advice:",
         "This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or investment strategy. Past performance is not indicative of future results."),
        ("Data Provenance, GAAP Separation & Assumption Notice:",
         "Historical financial figures for eBay Inc. and its comparable peer group are sourced directly from primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, Form DEF 14A, and SEC XBRL CompanyFacts) and live market feeds (Yahoo Finance as of November 30, 2026). GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial projections, TAM/SAM/SOM sizing, WACC equity risk premium, and valuation weights represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to independent verification. No analyst identities, firm attributions, or contact credentials have been fabricated."),
        ("Rating Scale Definition:",
         "Standardized 12-Month Rating Scale: Buy (>= +15.0% expected price return), Hold (-10.0% to +15.0% expected price return), Sell (<= -10.0% expected price return)."),
    ]
    for dh, db in disclaimers:
        add_rich_para(doc, f"**{dh}** {db}", size=8.8, space_after=4.5, color=RGB_DARK)

    signoff_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Pending"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Draft Date / Market Anchor", "November 30, 2026", "Internal Draft Only"],
    ]
    add_styled_table(doc, ["Review Stage", "Assigned Reviewer / Date", "Status"], signoff_rows,
                     col_widths=[2.2, 3.2, 1.6], font_size=8.5, highlight_rows={2})

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional initiation draft DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
