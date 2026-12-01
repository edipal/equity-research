#!/usr/bin/env python3
"""
Task 5: Programmatically Assemble Institutional Initiating Coverage Draft Report (.docx)
for Grab Holdings Limited (NASDAQ: GRAB).

Inputs (all verified on disk):
  - Task 1: research/companies/GRAB/reports/GRAB_Research_Document_2026-11-30.md
  - Task 2 & 3: research/companies/GRAB/models/GRAB_Financial_Model_2026-11-30.xlsx (recalculated)
  - Task 3: research/companies/GRAB/reports/GRAB_Valuation_Analysis_2026-11-30.md & thesis.md
  - Task 4: research/companies/GRAB/reports/charts/*.png (25 verified 300-DPI PNGs)

Output:
  - research/companies/GRAB/reports/GRAB_Initiation_Report_2026-11-30.docx

All outputs are DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/GRAB"
MODEL_PATH = COMP_DIR / "models/GRAB_Financial_Model_2026-11-30.xlsx"
TASK1_MD = COMP_DIR / "reports/GRAB_Research_Document_2026-11-30.md"
TASK3_MD = COMP_DIR / "reports/GRAB_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/GRAB_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)


def set_cell_shading(cell, hex_color: str) -> None:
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


def set_table_borders(table, border_color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_field(run, instr: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText"); instr_el.set(qn("xml:space"), "preserve"); instr_el.text = f" {instr} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr_el, fld_sep, fld_end])


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, force_bold: bool = False) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`) into native Word runs with ZERO raw tokens left!"""
    # Strip backticks cleanly
    clean = text.replace("`", "")
    # Parse **bold** and *italic* segments safely
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(clean):
        if m.start() > pos:
            r = p.add_run(clean[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
            if force_bold:
                r.bold = True
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
            if force_bold:
                r.bold = True
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(clean):
        r = p.add_run(clean[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        if force_bold:
            r.bold = True


def add_section_h1(doc, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    # Navy bottom rule on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(14); r.bold = True; r.font.color.rgb = NAVY_RGB


def add_section_h2(doc, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", "").replace("**", ""))
    r.font.name = "Calibri"; r.font.size = Pt(11.5); r.bold = True; r.font.color.rgb = NAVY_RGB


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet_p(doc, text: str, glyph: str = "• ", space_after: float = 3.5, size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r0 = p.add_run(glyph)
    r0.font.name = "Calibri"; r0.font.size = Pt(size); r0.bold = True; r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing required chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    bold_row_indices: set[int] | None = None,
    highlight_row_indices: set[int] | None = None,
    caption: str | None = None,
    source: str | None = None,
    font_size: float = 8.2,
    cell_pad_v: int = 40,
) -> None:
    bold_row_indices = bold_row_indices or set()
    highlight_row_indices = highlight_row_indices or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        rc = cp.add_run(caption)
        rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Repeat header row on page breaks
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for c_idx, h_txt in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=max(30, cell_pad_v), bottom=max(30, cell_pad_v), left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        clean_h = str(h_txt).replace("`", "").replace("**", "").replace("*", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths and c_idx < len(col_widths):
            cell.width = Inches(col_widths[c_idx])

    for r_idx, row_vals in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        is_hl = r_idx in highlight_row_indices
        is_b = r_idx in bold_row_indices or is_hl
        bg = TOTAL_HEX if is_hl else (SUBHDR_HEX if is_b else (ZEBRA_HEX if r_idx % 2 == 1 else "FFFFFF"))
        for c_idx, val in enumerate(row_vals):
            cell = row_obj.cells[c_idx]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("`", "").replace("**", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB
            if col_widths and c_idx < len(col_widths):
                cell.width = Inches(col_widths[c_idx])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = GREY_RGB


def parse_task1_sections(md_text: str) -> dict[str, list[str]]:
    """Parse Task 1 markdown into numbered sections 1..9 cleanly."""
    sections: dict[str, list[str]] = {}
    cur = None
    for line in md_text.splitlines():
        m = re.match(r"^##\s+(\d+\.\s+.+)$", line.strip())
        if m:
            cur = m.group(1).strip()
            sections[cur] = []
            continue
        if cur is not None:
            sections[cur].append(line)
    return sections


def render_md_lines(doc, lines: list[str]) -> None:
    """Render clean markdown lines (subheadings, bullets, markdown tables, body paragraphs) into Word."""
    i = 0
    while i < len(lines):
        raw = lines[i].strip()
        if not raw or raw == "---":
            i += 1
            continue
        if raw.startswith("### "):
            add_section_h2(doc, raw[4:].strip())
            i += 1
            continue
        # Markdown table
        if raw.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in raw.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            add_styled_table(doc, hdrs, t_rows, font_size=7.8)
            continue
        # Bullets
        if raw.startswith("- ") or re.match(r"^\d+\.\s+", raw):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", raw)
            add_bullet_p(doc, txt, glyph="• ")
            i += 1
            continue
        # Normal paragraph
        add_body_p(doc, raw)
        i += 1


def f_usd(v, dec=0) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    if dec == 0:
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    return f"({abs(v):,.{dec}f})" if v < 0 else f"{v:,.{dec}f}"


def f_pct(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"{v * 100:.{dec}f}%"


def f_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def f_mult(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{v:.1f}x"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = docx.Document()

    # Set margins: 0.65" left/right (gives 7.2" usable width -> 6.0" charts sit with generous breathing room!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)
        section.different_first_page_header_footer = False

        # Running Header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE | Grab Holdings Limited (NASDAQ: GRAB) | DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.italic = True; hr.font.color.rgb = GREY_RGB

        # Running Footer with Draft Disclaimer + Page X of Y
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE INSTITUTIONAL TEARSHEET
    # =========================================================================
    # Top Draft Compliance Banner
    ban_tbl = doc.add_table(rows=2, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_draft = ban_tbl.rows[0].cells[0]
    set_cell_shading(c_draft, RED_HEX)
    set_cell_margins(c_draft, top=28, bottom=28, left=90, right=90)
    p_d = c_draft.paragraphs[0]; p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0); p_d.paragraph_format.space_after = Pt(0)
    rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.2); rd.bold = True; rd.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c_hdr = ban_tbl.rows[1].cells[0]
    set_cell_shading(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=55, bottom=55, left=100, right=100)
    p_h = c_hdr.paragraphs[0]
    p_h.paragraph_format.space_before = Pt(0); p_h.paragraph_format.space_after = Pt(0)
    rh1 = p_h.add_run("INITIATING COVERAGE   |   Grab Holdings Limited (NASDAQ: GRAB)\n")
    rh1.font.name = "Calibri"; rh1.font.size = Pt(14.0); rh1.bold = True; rh1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rh2 = p_h.add_run("Southeast Asia Internet & Digital Financial Services   |   November 30, 2026   |   Market Anchor: November 27, 2026 ($2.87/sh)")
    rh2.font.name = "Calibri"; rh2.font.size = Pt(8.8); rh2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # 2-Column Tearsheet Hero: Left = Rating/Metrics + Analyst Box; Right = Figure 1 Stock Chart (explicit non-clipping layout!)
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(2); p_sp.paragraph_format.space_after = Pt(1)
    hero = doc.add_table(rows=1, cols=2)
    hero.alignment = WD_TABLE_ALIGNMENT.CENTER
    hero.autofit = False
    tblPr_h = hero._tbl.tblPr
    tblPr_h.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10368" w:type="dxa"/>'))
    tblPr_h.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    grid_h = hero._tbl.tblGrid
    if grid_h is not None:
        cols_g = grid_h.findall(qn("w:gridCol"))
        if len(cols_g) == 2:
            cols_g[0].set(qn("w:w"), "3744")
            cols_g[1].set(qn("w:w"), "6624")
    c_left, c_right = hero.rows[0].cells[0], hero.rows[0].cells[1]
    c_left.width = Inches(2.60); c_right.width = Inches(4.60)
    c_left._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="3744" w:type="dxa"/>'))
    c_right._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="6624" w:type="dxa"/>'))
    set_cell_shading(c_left, ZEBRA_HEX)
    set_cell_margins(c_left, top=40, bottom=40, left=65, right=60)
    set_cell_margins(c_right, top=15, bottom=15, left=45, right=15)

    p_l = c_left.paragraphs[0]
    p_l.paragraph_format.space_before = Pt(0); p_l.paragraph_format.space_after = Pt(1)
    p_l.paragraph_format.line_spacing = 1.10
    metrics_box = [
        ("Rating: ", "BUY (>= +15.0% Hurdle)", GREEN_RGB, True),
        ("Price (Nov 27, 2026): ", "$2.87", DARK_RGB, True),
        ("12M Target Price: ", "$3.50 (+22.0%)", GREEN_RGB, True),
        ("Bear / Base / Bull: ", "$2.00 / $3.50 / $5.00", NAVY_RGB, True),
        ("52-Week Range: ", "$2.67 – $5.50", DARK_RGB, False),
        ("Diluted Market Cap: ", "$11.63B (4,052.4M sh)", DARK_RGB, False),
        ("Corporate EV (ex-Dep.): ", "$9.40B", DARK_RGB, True),
        ("Net Corp Cash (ex-Dep.): ", "+$2.33B", DARK_RGB, False),
        ("Bank Deposits Excluded: ", "$2.70B (Ring-Fenced)", RED_RGB, False),
        ("WACC / Term. g / Exit: ", "10.84% / 3.00% / 11.5x", DARK_RGB, False),
        ("Dividend Yield: ", "0.0% ($500M Buyback)", DARK_RGB, False),
    ]
    for k, v, col_rgb, is_b in metrics_box:
        rk = p_l.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = p_l.add_run(v + "\n"); rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.bold = is_b; rv.font.color.rgb = col_rgb

    r_div = p_l.add_run("──────────────────────────\n")
    r_div.font.name = "Calibri"; r_div.font.size = Pt(7.0); r_div.font.color.rgb = GREY_RGB
    for k, v in [("Prepared for Review By: ", "[ANALYST NAME — REVIEW REQUIRED]"), ("Review Date: ", "[DATE]"), ("Status: ", "DRAFT — INTERNAL REVIEW ONLY")]:
        rk = p_l.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.5); rk.bold = True; rk.font.color.rgb = GREY_RGB
        rv = p_l.add_run(v + "\n"); rv.font.name = "Calibri"; rv.font.size = Pt(7.5); rv.font.color.rgb = DARK_RGB

    p_r = c_right.paragraphs[0]; p_r.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r.paragraph_format.space_before = Pt(0); p_r.paragraph_format.space_after = Pt(1)
    p_r.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.05))
    p_rc = c_right.add_paragraph(); p_rc.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_rc.paragraph_format.space_before = Pt(0); p_rc.paragraph_format.space_after = Pt(0)
    rrc = p_rc.add_run("Figure 1: GRAB 24M Price Performance vs. S&P 500 (Yahoo Finance, Nov 27, 2026).")
    rrc.font.name = "Calibri"; rrc.font.size = Pt(7.4); rrc.italic = True; rrc.font.color.rgb = GREY_RGB

    # Page 1 Section Bar & 4 Quantified Bullets
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(4); p_bar.paragraph_format.space_after = Pt(2)
    pPr_b = p_bar._p.get_or_add_pPr()
    pPr_b.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUBHDR_HEX}"/>'))
    r_bar = p_bar.add_run("  INITIATING COVERAGE — BUY ($3.50 TARGET, +22.0%) | ASEAN SUPERAPP INFLECTION PRICED FOR CAPITAL FEAR")
    r_bar.font.name = "Calibri"; r_bar.font.size = Pt(9.2); r_bar.bold = True; r_bar.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating BUY with a $3.50 12M Target (+22.0% upside) after strict SBC & bank-deposit conservatism.** Shares have fallen ~48% from their 52-week high ($5.50) to $2.87 on fears over 2026 M&A (Atome $1.49B, Stash $425M EV) and SoftBank Malaysian AI data centers ($750M seed). Even after strictly expensing 100% of SBC ($247M–$294M/yr), ring-fencing 100% of $2,703M regulated bank customer deposits out of corporate cash, applying a 10.84% ASEAN EM WACC, and excluding pending Atome, our blended valuation (70% DCF / 30% Comps) supports $3.50/sh.",
        "**Operational momentum is accelerating across all three segments.** Q3 2026 revenue surged 27% YoY (30% CC) to $1,112M ($3,970M LTM), Group MTUs hit a record 57.2M (+20% YoY), IFRS operating profit jumped 297% YoY to $108M, and Financial Services achieved its first-ever positive Segment Adjusted EBITDA (+$12M) as gross loans tripled to $2,711M (2.6% 90-day NPLs; 2.4x ECL coverage). Raised FY2026 guidance ($4.15B–$4.20B rev; $790M–$800M Adj. EBITDA) aligns squarely with our $4,187M / $796M Base forecast [ASSUMPTION].",
        "**Ring-fenced corporate liquidity (+$2.33B net cash) still supports accretive buybacks.** Separating $2,703M of GXS/GXBank/Superbank depositor liabilities from $7,100M headline gross liquidity leaves $4,397M in unrestricted corporate cash ($2,327M net of $2,070M gross debt). Grab repurchased $400M of shares in Sept–Oct 2026 and committed to deploy the remaining $500M within 12 months, cushioning downside at 12.2x FY2027E EV/IFRS EBITDA (SBC expensed).",
        "**Key risks centered on capital allocation, 90:1 governance, and credit cycles.** CEO Anthony Tan's 90:1 Class B voting control (~74.9% post-March 2026 EGM) insulates management from minority pushback over non-core outlays ahead of the June 2028 $1.50B convertible par put ($6.55 strike). Credit quality deterioration (NPLs >4.5%) or competitive disruption (Sea/Monee, Xanh SM, potential Meituan Keeta entry) underpin our $2.00 Bear Case (-30.3%).",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, glyph="■ ", space_after=1.8, size=8.1)

    # Page 1 Bottom Financial & Valuation Summary Table (FY2023A–FY2028E — compact so all 10 rows fit cleanly on Page 1!)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial & Valuation Summary ($M)"] + [str(ws_is.cell(5, c).value) for c in p1_cols]
    ev_cur = float(ws_dcf["C20"].value)
    p1_rows = [
        ["Revenue ($M)"] + [f_usd(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [f_pct(ws_rev.cell(11, c).value) for c in p1_cols],
        ["Gross Margin (IFRS %)"] + [f_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["IFRS EBIT — SBC Expensed ($M)"] + [f_usd(ws_is.cell(17, c).value) for c in p1_cols],
        ["IFRS EBITDA — SBC Expensed ($M)"] + [f_usd(ws_is.cell(37, c).value) for c in p1_cols],
        ["Non-IFRS Adjusted EBITDA ($M)"] + [f_usd(ws_is.cell(41, c).value) for c in p1_cols],
        ["Diluted EPS — IFRS ($/sh)"] + [f_px(ws_is.cell(33, c).value) for c in p1_cols],
        ["Corporate EV / Revenue (x)"] + [f_mult(ev_cur / ws_is.cell(6, c).value) for c in p1_cols],
        ["Corporate EV / IFRS EBITDA (x)"] + [f_mult(ev_cur / ws_is.cell(37, c).value) if ws_is.cell(37, c).value > 0 else "NM" for c in p1_cols],
        ["Corporate EV / Adj. EBITDA (x)"] + [f_mult(ev_cur / ws_is.cell(41, c).value) if ws_is.cell(41, c).value > 0 else "NM" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.25, 0.82, 0.82, 0.82, 0.83, 0.83, 0.83],
        bold_row_indices={0, 4, 5}, highlight_row_indices={8},
        source="Grab FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]. Corporate EV ($9,398M) excludes $2,703M bank deposits.",
        font_size=7.4,
        cell_pad_v=18,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_h1(doc, "TABLE OF CONTENTS", page_break=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    toc_guide = [
        ["Section", "Core Analytical Scope & Primary Data Anchors"],
        ["Page 1 — Initiating Coverage Tearsheet", "BUY rating, $3.50 Target (+22.0%), Figure 1 stock chart, 4 quantified thesis bullets, FY23A–FY28E summary"],
        ["Section 1 — Investment Thesis & Risk Assessment", "4 falsifiable thesis pillars, Thesis Scorecard, 12 balanced risks across 4 categories, capital allocation & governance audit"],
        ["Section 2 — Company 101 & Industry Landscape", "Business overview, 14-year history, DEF/20-F executive bios, 3 operating segments, GTM, ASEAN-6 TAM & 8-competitor matrix"],
        ["Section 3 — Financial Analysis & Scenarios", "FY22A–FY30E IFRS 3-statement model (SBC expensed), segment/geo drivers, Digibank deposit ring-fencing, Bear/Base/Bull"],
        ["Section 4 — Valuation Analysis", "Corporate EV bridge, 10.84% ASEAN EM WACC, 5Y SBC-expensed DCF, 5x5 sensitivity, 7-peer comps, Football Field & catalysts"],
        ["Appendices A–C — Tables, Sources & Disclosures", "Extended IFRS/Non-IFRS reconciliation, clickable SEC EDGAR references, mandatory Draft & Analyst Review Disclaimers"],
    ]
    add_styled_table(doc, toc_guide[0], toc_guide[1:], col_widths=[2.6, 4.5], caption="Report Structure & Navigation Guide", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    add_section_h1(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", page_break=True)
    add_body_p(doc, "We initiate coverage of **Grab Holdings Limited (NASDAQ: GRAB)** with a **BUY** rating and a **12-month Target Price of $3.50**, representing **+22.0% upside** from the November 27, 2026 closing price of **$2.87** (52-week range: $2.67 – $5.50). Our thesis is anchored in a sharp disconnect between Grab's accelerating fundamental execution — 27% YoY Q3 2026 revenue growth, 57.2M record MTUs, inaugural Financial Services Segment Adjusted EBITDA profitability (+$12M), and $533M LTM Adjusted FCF — and a compressed equity valuation driven by investor concern over 2026 M&A outlays and 90:1 dual-class governance.")

    add_section_h2(doc, "Four Falsifiable Investment Thesis Pillars")
    thesis_pillars = [
        "**1. Multi-Vertical Superapp Flywheel & High-Margin Advertising Monetization:** Grab holds the #1 regional category share across both Southeast Asian ride-hailing (~55%–65% regional GMV share [ASSUMPTION]) and online food delivery (~50%–55% [ASSUMPTION]). Shared driver-partner fleets across Mobility and Deliveries compress unit fulfillment cost, while GrabAds (+39% YoY active self-serve advertisers in Q3 2026) and Jaya Grocer/Everrise grocery density lift consolidated IFRS gross margin from 43.2% (FY2025A) to 49.0% by FY2030E [ASSUMPTION].",
        "**2. Financial Services Inflection from Structural Loss Center to Compounding Profit Engine:** Following the May 2026 consolidation of Indonesia's IDX-listed Superbank and the July 2026 closing of U.S. digital investing app Stash Financial, Financial Services revenue jumped +124% YoY to $201M in Q3 2026 and achieved positive Segment Adjusted EBITDA (+$12M vs. -$28M in Q3 2025). With a $2,711M gross loan portfolio (+200% YoY) funded by $2,703M in low-cost regulated bank deposits at 2.6% 90-day NPLs (2.4x ECL coverage), lending provides Grab's highest-TAM multi-year growth runway — even excluding the pending $1.49B Atome Financial acquisition.",
        "**3. Genuine Post-SBC IFRS Operating Leverage:** Unlike 2021–2023 subsidy-driven growth, Grab has crossed sustained IFRS profitability (+$65M FY2025A EBIT, +$201M LTM Q3 2026 EBIT). We strictly expense 100% of Stock-Based Compensation ($247M–$294M/yr) in both IFRS EBIT and DCF UFCF. Even on this rigorous post-SBC basis, we model IFRS EBIT expanding from $227M in FY2026E (5.4% margin after the -$60M foodpanda Taiwan break fee) to $519M in FY2027E (10.5%) and $1,333M by FY2030E (19.0% [ASSUMPTION]), driving IFRS EBITDA from $242M (FY25A) to $1,627M (FY30E).",
        "**4. Ring-Fenced Corporate Liquidity Supports Accretive Share Repurchases:** Stripping out 100% of $2,703M regulated digital bank customer deposits leaves $4,397M in unrestricted corporate liquidity (+$2,327M net corporate cash after $2,070M gross debt). Grab deployed $400M into share buybacks during September–October 2026 and committed to complete the remaining $500M within 12 months, retiring >10% of cumulative shares since 2024 at depressed 12.2x FY2027E EV/IFRS EBITDA.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, glyph="■ ")

    add_styled_table(
        doc,
        ["Thesis Pillar", "Initiation Benchmark", "Q3 2026 Actual Status", "Assessment"],
        [
            ["On-Demand Scale & Core Growth", "15%–20% FY26–27E core growth; MTUs >55M", "Q3'26 Rev +27% YoY (+30% CC) to $1,112M; MTUs 57.2M (+20%)", "Exceeding"],
            ["Financial Services Inflection & NPLs", "Positive Seg. Adj. EBITDA; 90-day NPLs <3.5%", "First positive Seg. Adj. EBITDA (+$12M); NPLs 2.6% (2.4x ECL)", "On Track"],
            ["Post-SBC IFRS Operating Leverage", "FY26E EBIT $227M (ex-break-fee $287M); SBC <6%", "9M'26 IFRS EBIT $149M (Q3 $108M, +297% YoY); SBC 6.2%", "Improving"],
            ["Capital Allocation & Buyback Discipline", "Execute $500M buyback; gate AI DC & Atome cash", "$400M bought back Sept–Oct; $750M AI JDA & $1.49B Atome overhang", "Watch (Key Risk)"],
            ["Corporate Liquidity (Ex-Deposits)", "Maintain >$1.5B Net Corp Cash ahead of Jun'28 put", "$2,327M Net Corporate Cash at Q3'26 (ex-$2,703M deposits)", "Healthy / Watch"],
        ],
        col_widths=[1.85, 1.95, 2.30, 1.00],
        caption="Table 1 - Living Investment Thesis Scorecard (Initiation Baseline, November 2026)",
        source="Grab Q3 2026 Form 6-K (filed Nov 3, 2026); internal draft thesis tracker.",
    )

    add_chart(doc, "chart_18_capital_allocation_stress_test.png", "Figure 18 - Capital Allocation Stress Test: Unrestricted Liquidity vs. Committed & Pending Outlays",
              "Grab 2025–2026 Form 6-Ks (Convertible Notes, Stash, Atome, SoftBank AI JDA, Buybacks, Q3 2026 Form 6-K).")

    # Embed Risk Assessment from Task 1 verbatim!
    t1_text = TASK1_MD.read_text(encoding="utf-8")
    t1_secs = parse_task1_sections(t1_text)
    if "9. RISK ASSESSMENT" in t1_secs:
        add_section_h2(doc, "Balanced Risk Assessment (12 Risks Across Four Categories)")
        render_md_lines(doc, t1_secs["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    add_section_h1(doc, "2. COMPANY 101: BUSINESS OVERVIEW, HISTORY, PRODUCTS & INDUSTRY", page_break=True)

    sec_map_charts = [
        ("1. COMPANY OVERVIEW", [("chart_05_quarterly_momentum.png", "Figure 5 - Quarterly Momentum: Revenue, Adjusted EBITDA & IFRS EBIT (Q1'25–Q3'26)", "Grab Q1 2025 – Q3 2026 Form 6-K releases.")]),
        ("2. COMPANY HISTORY", []),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", [("chart_19_governance_voting_control.png", "Figure 19 - Corporate Governance Overhang: Economic Ownership vs. Post-EGM 90x Voting Control", "Grab FY2025 Form 20-F Item 7A & March 24, 2026 EGM Form 6-K.")]),
        ("4. PRODUCTS & SERVICES", [
            ("chart_07_segment_ebitda_bridge.png", "Figure 7 - Segment Adjusted EBITDA Inflection & Regional Corporate Cost Leverage", "Grab FY2025 Form 20-F Note 26, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]."),
            ("chart_08_digibank_loans_vs_deposits.png", "Figure 8 - Digibank Balance Sheet Growth: Net Loan Book vs. Regulated Customer Deposits", "Grab FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]."),
        ]),
        ("5. CUSTOMERS & GO-TO-MARKET", [("chart_06_ecosystem_gmv_mtus.png", "Figure 6 - Ecosystem Scale: On-Demand GMV & Group Monthly Transacting Users", "Grab FY2025 Form 20-F Tables 27–28, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")]),
        ("6. INDUSTRY OVERVIEW", []),
        ("7. COMPETITIVE LANDSCAPE", [
            ("chart_16_competitive_positioning.png", "Figure 16 - Competitive Positioning Map: Regional Breadth vs. Superapp Depth", "Company filings (GRAB, SE, GOTO, DHER) and internal competitive assessment [ASSUMPTION]."),
            ("chart_17_relative_stock_performance.png", "Figure 17 - 12-Month Relative Share Price Performance: GRAB vs. Global & ASEAN Peers", "Yahoo Finance daily closing prices (Nov 27, 2025 – Nov 27, 2026)."),
        ]),
        ("8. MARKET OPPORTUNITY (TAM)", [("chart_15_tam_penetration.png", "Figure 15 - Southeast Asia Total Addressable Market (TAM) & Penetration Runway", "Grab Q3 2026 Form 6-K; ASEAN-6 TAM estimates [ASSUMPTION].")]),
    ]
    for sec_key, charts_after in sec_map_charts:
        if sec_key in t1_secs:
            add_section_h2(doc, sec_key.title())
            render_md_lines(doc, t1_secs[sec_key])
            for c_fn, c_cap, c_src in charts_after:
                add_chart(doc, c_fn, c_cap, c_src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    add_section_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", page_break=True)

    add_section_h2(doc, "3.1 Historical Financial Inflection & Revenue Architecture (FY2022A–LTM Q3'26A)")
    add_body_p(doc, "Grab has executed one of the sharpest post-SPAC financial turnarounds in global consumer internet. Between FY2022 and FY2025, consolidated IFRS revenue more than doubled from **$1,433M to $3,370M** (33.0% 3-year CAGR) while IFRS gross margin expanded nearly 3,800 bps from 5.4% to 43.2% as Grab rationalized partner and consumer incentives under IFRS 15 net revenue presentation (*FY2024 & FY2025 Form 20-F*). Crucially, Grab achieved its first full year of IFRS operating profitability (**+$65M**) and net profitability (**+$200M** consolidated; **+$268M** attributable to owners) in FY2025. Momentum accelerated in 9M 2026, lifting LTM Q3 2026 revenue to **$3,970M** (+27% YoY in Q3 alone), LTM IFRS operating profit to **$201M** (5.1% margin, SBC strictly expensed), LTM IFRS EBITDA to **$426M** (10.7%), and LTM Non-IFRS Adjusted EBITDA to **$709M** (17.9%).")

    add_chart(doc, "chart_02_revenue_growth.png", "Figure 2 - Consolidated IFRS Revenue & YoY Growth (FY2022A–FY2030E)", "Grab FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")

    # Segment Revenue Table (FY23A–FY30E)
    m_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    m_hdrs = ["Segment Revenue ($M)"] + [str(ws_rev.cell(5, c).value) for c in m_cols]
    seg_rows = [
        ["Deliveries"] + [f_usd(ws_rev.cell(6, c).value) for c in m_cols],
        ["Mobility"] + [f_usd(ws_rev.cell(7, c).value) for c in m_cols],
        ["Financial Services"] + [f_usd(ws_rev.cell(8, c).value) for c in m_cols],
        ["Others"] + [f_usd(ws_rev.cell(9, c).value) for c in m_cols],
        ["Total Consolidated Revenue"] + [f_usd(ws_rev.cell(10, c).value) for c in m_cols],
        ["Total YoY Growth (%)"] + [f_pct(ws_rev.cell(11, c).value) for c in m_cols],
        ["Deliveries Mix (%)"] + [f_pct(ws_rev.cell(18, c).value) for c in m_cols],
        ["Mobility Mix (%)"] + [f_pct(ws_rev.cell(19, c).value) for c in m_cols],
        ["Financial Services Mix (%)"] + [f_pct(ws_rev.cell(20, c).value) for c in m_cols],
    ]
    add_styled_table(doc, m_hdrs, seg_rows, bold_row_indices={5}, highlight_row_indices={4},
                     caption="Table 2 - Revenue by Reportable Segment (FY2023A–FY2030E, Base Case) [ASSUMPTION]",
                     source="Grab FY2024/FY2025 Form 20-F Note 26, Q4'25–Q3'26 Form 6-Ks, internal draft model.", font_size=7.4)

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Reportable Segment (FY2022A–FY2030E)", "Grab FY2024/FY2025 Form 20-F Note 26, internal draft model [ASSUMPTION].")

    # Geographic Revenue Table
    geo_hdrs = ["Geographic Revenue ($M)"] + [str(ws_rev.cell(5, c).value) for c in m_cols]
    geo_rows = [[str(ws_rev.cell(r, 1).value)] + [f_usd(ws_rev.cell(r, c).value) for c in m_cols] for r in range(25, 33)]
    add_styled_table(doc, geo_hdrs, geo_rows, highlight_row_indices={7},
                     caption="Table 3 - Revenue by Geography: ASEAN-6 + Rest of SEA / Stash U.S. (FY2023A–FY2030E) [ASSUMPTION]",
                     source="Grab FY2024/FY2025 Form 20-F Note 19, H1 2026 Form 6-K Note 8, internal draft model (reconciles 0.00 to segments).", font_size=7.4)

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography: ASEAN-6 + Rest of SEA / Stash U.S. (FY2022A–FY2030E)", "Grab FY2024/FY2025 Form 20-F Note 19, H1 2026 Form 6-K Note 8, internal draft model [ASSUMPTION].")

    add_section_h2(doc, "3.2 Base Case Projection Assumptions & Post-SBC Margin Bridge (FY2026E–FY2030E)")
    add_body_p(doc, "Our Base Case 5-year forecast (`Scenarios` Case = 2) intentionally **excludes** the pending $1.49B Atome Financial acquisition pending regulatory closing across five ASEAN jurisdictions, anchoring instead on organic growth across Deliveries, Mobility, GrabFin, GXS/GXBank, consolidated Superbank (from June 2026), and Stash Financial (from July 2026) [ASSUMPTION]:")
    proj_assump = [
        "**Deliveries (14.3% FY25–30E CAGR, $1,800M → $3,514M [ASSUMPTION]):** Decelerates smoothly from +21.5% in FY2026E (9M'26 +21.3%) to +9.5% by FY2030E as Saver tiers broaden MTU adoption and high-margin GrabAds advertising lifts net take rates.",
        "**Mobility (10.1% FY25–30E CAGR, $1,219M → $1,971M [ASSUMPTION]):** Grows +14.5% in FY2026E moderating to +7.0% by FY2030E, balancing strong volume growth (+21% transactions in Q3'26) and airport/tourism recovery against low-commission competition (`inDrive`, `Xanh SM`).",
        "**Financial Services (34.2% FY25–30E CAGR, $347M → $1,515M [ASSUMPTION]):** Surges +73.0% in FY2026E on Superbank and Stash consolidation plus triple-digit lending volume, moderating to +38%/+28%/+22%/+17% in FY27–30E as the net loan book scales from $2.65B (FY26E) to $5.50B (FY30E) funded by $5.90B in regulated bank customer deposits.",
        "**Gross Margin & Post-SBC OpEx Discipline [ASSUMPTION]:** Consolidated IFRS gross margin expands +580 bps from 43.2% (FY25A) to 49.0% (FY30E) on GrabAds and lending NII mix. Crucially, all functional OpEx lines (S&M 9.8% → 8.3%, G&A 12.2% → 8.8%, R&D 10.0% → 7.8%) remain **fully loaded with Stock-Based Compensation** (which moderates from 7.2% of revenue in FY25A to 4.2% by FY30E, $241M → $294M). Credit loss provisions remain prudently elevated at 5.8%–5.1% of revenue ($243M → $357M) to absorb rapid unsecured lending scale. FY2026E IFRS EBIT ($227M, 5.4%) explicitly absorbs the **-$60M Q4 2026 foodpanda Taiwan break fee**.",
        "**CapEx, Core NWC & Taxes [ASSUMPTION]:** Capital expenditures (PP&E + capitalized software) moderate from 4.8% of revenue in FY26E to 3.8% by FY30E; non-bank core operating NWC absorbs 1.0% of incremental revenue; normalized cash taxes are modeled at a 20.0% blended ASEAN statutory rate (after FY26E's H1 $88M DTA recognition benefit).",
    ]
    for pa in proj_assump:
        add_bullet_p(doc, pa, glyph="• ")

    # Full Consolidated Income Statement Table
    is_rows = [
        ["Revenue"] + [f_usd(ws_is.cell(6, c).value) for c in m_cols],
        ["Cost of Revenue"] + [f_usd(ws_is.cell(7, c).value) for c in m_cols],
        ["Gross Profit"] + [f_usd(ws_is.cell(8, c).value) for c in m_cols],
        ["  Gross Margin (%)"] + [f_pct(ws_is.cell(9, c).value) for c in m_cols],
        ["Sales & Marketing (incl. SBC)"] + [f_usd(ws_is.cell(11, c).value) for c in m_cols],
        ["General & Administrative (incl. SBC)"] + [f_usd(ws_is.cell(12, c).value) for c in m_cols],
        ["Research & Development (incl. SBC)"] + [f_usd(ws_is.cell(13, c).value) for c in m_cols],
        ["Net Credit Impairments"] + [f_usd(ws_is.cell(14, c).value) for c in m_cols],
        ["Other Inc/(Exp) & Restructuring"] + [f_usd((ws_is.cell(10, c).value or 0) + (ws_is.cell(15, c).value or 0) + (ws_is.cell(16, c).value or 0)) for c in m_cols],
        ["IFRS Operating Profit (EBIT — SBC Exp.)"] + [f_usd(ws_is.cell(17, c).value) for c in m_cols],
        ["  IFRS EBIT Margin (%)"] + [f_pct(ws_is.cell(18, c).value) for c in m_cols],
        ["Net Finance, FV & Associates"] + [f_usd(sum((ws_is.cell(r, c).value or 0) for r in (19, 20, 21, 22))) for c in m_cols],
        ["Income Tax (Expense) / Credit"] + [f_usd(ws_is.cell(24, c).value) for c in m_cols],
        ["Profit / (Loss) for the Year (Consolidated)"] + [f_usd(ws_is.cell(26, c).value) for c in m_cols],
        ["Net Income Attributable to Grab Owners"] + [f_usd(ws_is.cell(29, c).value) for c in m_cols],
        ["Diluted EPS ($/share)"] + [f_px(ws_is.cell(33, c).value) for c in m_cols],
        ["Memo: D&A (Embedded Above)"] + [f_usd(ws_is.cell(36, c).value) for c in m_cols],
        ["Memo: IFRS EBITDA (SBC Expensed)"] + [f_usd(ws_is.cell(37, c).value) for c in m_cols],
        ["Memo: Stock-Based Comp. (Expensed)"] + [f_usd(ws_is.cell(39, c).value) for c in m_cols],
        ["Memo: Non-IFRS Adjusted EBITDA"] + [f_usd(ws_is.cell(41, c).value) for c in m_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Income Statement ($M)"] + [str(ws_is.cell(5, c).value) for c in m_cols], is_rows,
        bold_row_indices={2, 13, 14, 19}, highlight_row_indices={9, 17},
        caption="Table 4 - Consolidated IFRS Income Statement & EBITDA Reconciliation (FY2023A–FY2030E) [ASSUMPTION]",
        source="Grab FY2024/FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model (SBC strictly expensed in EBIT & IFRS EBITDA).", font_size=7.2,
    )

    add_chart(doc, "chart_10_gross_and_ebit_margins.png", "Figure 10 - Gross Margin & Post-SBC IFRS Operating Margin Inflection (FY2022A–FY2030E)", "Grab FY2024/FY2025 Form 20-F, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_ifrs_vs_adj_ebitda_sbc.png", "Figure 11 - GAAP/IFRS Discipline: IFRS EBITDA (SBC Expensed) vs. Adjusted EBITDA", "Grab FY2024/FY2025 Form 20-F, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_opex_leverage.png", "Figure 13 - Operating Expense & Stock-Based Compensation Leverage (% of Revenue)", "Grab FY2024/FY2025 Form 20-F, internal draft model [ASSUMPTION].")

    add_section_h2(doc, "3.3 Cash Flow Generation, Balance Sheet & Regulated Bank Liquidity Ring-Fencing")
    add_body_p(doc, "A crucial institutional nuance in analyzing Grab is separating **operating marketplace cash flow** from **digital banking balance-sheet working capital**. Under IFRS, disbursing customer loans inside GXS Bank, GXBank, and Superbank creates a large Operating Cash Flow outflow (-$691M in FY2025; -$814M in 9M 2026), while gathering customer deposits creates a large Operating Cash Flow inflow (+$308M in FY2025; +$209M in 9M 2026). Excluding banking loan/deposit working capital, Grab generated **$339M** of Adjusted FCF in FY2025 (per our standardized cash-CapEx basis; $290M per management lease-adjusted basis) and **$670M** LTM Q3 2026 ($533M management basis). In our Base Case, Adjusted FCF expands from **$531M in FY2026E to $1,517M by FY2030E**, while SBC-expensed DCF UFCF compounds from **$203M to $1,088M** [ASSUMPTION].")

    add_chart(doc, "chart_12_free_cash_flow.png", "Figure 12 - Free Cash Flow Compounding: Adjusted FCF & SBC-Expensed DCF UFCF", "Grab FY2024/FY2025 Form 20-F, internal draft model [ASSUMPTION].")

    # Balance Sheet & Corporate Liquidity Ring-Fencing Table
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_hdrs = ["Balance Sheet & Liquidity ($M)"] + [str(ws_bs.cell(5, c).value) for c in bs_cols]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [f_usd(ws_bs.cell(15, c).value) for c in bs_cols],
        ["Other Investments (Current + Non-Current)"] + [f_usd(ws_bs.cell(14, c).value + ws_bs.cell(10, c).value) for c in bs_cols],
        ["Financial Services Loan Receivables (Net)"] + [f_usd(ws_bs.cell(11, c).value + ws_bs.cell(16, c).value) for c in bs_cols],
        ["PP&E, Goodwill, Intangibles & Other Assets"] + [f_usd(ws_bs.cell(21, c).value - ws_bs.cell(15, c).value - ws_bs.cell(14, c).value - ws_bs.cell(10, c).value - ws_bs.cell(11, c).value - ws_bs.cell(16, c).value) for c in bs_cols],
        ["TOTAL ASSETS"] + [f_usd(ws_bs.cell(21, c).value) for c in bs_cols],
        ["Deposits from Bank Customers (Ring-Fenced)"] + [f_usd(ws_bs.cell(24, c).value) for c in bs_cols],
        ["Total Gross Debt (Conv. + Bank + Leases)"] + [f_usd(ws_bs.cell(28, c).value + ws_bs.cell(33, c).value) for c in bs_cols],
        ["Other Current & Non-Current Liabilities"] + [f_usd(ws_bs.cell(35, c).value - ws_bs.cell(24, c).value - ws_bs.cell(28, c).value - ws_bs.cell(33, c).value) for c in bs_cols],
        ["TOTAL LIABILITIES"] + [f_usd(ws_bs.cell(35, c).value) for c in bs_cols],
        ["Equity Attributable to Grab Owners"] + [f_usd(ws_bs.cell(40, c).value) for c in bs_cols],
        ["Non-Controlling Interests (NCI)"] + [f_usd(ws_bs.cell(41, c).value) for c in bs_cols],
        ["TOTAL EQUITY"] + [f_usd(ws_bs.cell(42, c).value) for c in bs_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(44, c).value:.2f}" for c in bs_cols],
        ["Gross Cash Liquidity (Mgmt Definition)"] + [f_usd(ws_bs.cell(50, c).value) for c in bs_cols],
        ["Less: Ring-Fenced Bank Deposits"] + [f_usd(ws_bs.cell(51, c).value) for c in bs_cols],
        ["Unrestricted Corporate Cash & Mkt. Sec."] + [f_usd(ws_bs.cell(52, c).value) for c in bs_cols],
        ["Net Corporate Cash Liquidity (Ex-Deposits)"] + [f_usd(ws_bs.cell(54, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        bold_row_indices={4, 8, 11, 12, 13}, highlight_row_indices={15, 16},
        caption="Table 5 - Consolidated IFRS Balance Sheet & Corporate Liquidity Ring-Fencing Schedule (FY2023A–FY2030E)",
        source="Grab FY2024/FY2025 Form 20-F (F-5), Q3 2026 Form 6-K, internal draft model (BS Check = 0.00 across Bear/Base/Bull).", font_size=7.2,
    )

    add_chart(doc, "chart_09_corporate_liquidity_ringfencing.png", "Figure 9 - Corporate Liquidity Ring-Fencing: Separating Bank Customer Deposits (Q3 2026)", "Grab Q3 2026 Form 6-K Balance Sheet (Sept 30, 2026); internal EV bridge ring-fencing.")

    add_section_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (Single Workbook Case Selector)")
    add_body_p(doc, "We model three fully integrated operating and valuation scenarios controlled by a single workbook selector (`Scenarios!B4`, with `BS Check = 0.00` verified in every scenario): **Bear Case ($2.00, -30.3%, 25% weight)** reflects an ASEAN macro downturn with rising unsecured loan losses (6.8% of revenue) and renewed competitive pressure; **Base Case ($3.50, +22.0%, 50% weight)** reflects disciplined core monetization and Digibank/GrabAds operating leverage excluding pending Atome; and **Bull Case ($5.00, +74.2%, 25% weight)** captures faster GrabAds and profitable credit compounding with benign credit costs. Probability-weighted expected value (`SUMPRODUCT`) equals **$3.50/sh**, matching our Base 12M Target Price exactly with a **2.1x Bull/Bear upside-to-downside skew** from $2.87.")

    add_chart(doc, "chart_14_scenario_revenue_fan.png", "Figure 14 - Scenario Analysis: Bear / Base / Bull Consolidated Revenue Trajectory", "Grab FY2025 Form 20-F; internal Bear/Base/Bull draft scenarios [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (EMBED TASK 3 TABLES & CHARTS)
    # =========================================================================
    add_section_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", page_break=True)

    # Render Task 3 prose & structured tables cleanly
    t3_text = TASK3_MD.read_text(encoding="utf-8")
    t3_secs = parse_task1_sections(t3_text)

    val_sec_order = [
        ("1. EXECUTIVE VALUATION SUMMARY", []),
        ("2. CORPORATE LIQUIDITY & ENTERPRISE VALUE BRIDGE (Q3 2026 ANCHOR)", []),
        ("3. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", []),
        ("4. DISCOUNTED CASH FLOW (DCF) ANALYSIS (SBC STRICTLY EXPENSED)", [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 20 - DCF Sensitivity Analysis ($/share): WACC vs. Terminal Growth Rate", "Internal draft DCF model (SBC strictly expensed; centered on 10.84% WACC & 3.00% g) [ASSUMPTION]."),
            ("chart_29_dcf_value_bridge.png", "Figure 21 - Base Case DCF Value Bridge: Enterprise Value to Equity Value ($3.35/sh)", "Internal draft DCF model (Q3'26 Corporate EV bridge ex-$2,703M bank deposits) [ASSUMPTION]."),
        ]),
        ("5. COMPARABLE COMPANY ANALYSIS (AS OF NOV 27, 2026)", [
            ("chart_30_comps_growth_vs_multiple.png", "Figure 22 - Trading Comps Valuation Map: LTM Revenue Growth vs. EV / LTM Revenue", "SEC filings & Yahoo Finance prices as of Nov 27, 2026; GRAB Corporate EV ex-bank deposits."),
            ("chart_31_peer_ev_ebitda_bar.png", "Figure 23 - Peer EV / EBITDA Benchmarking (GRAB Re-Rates to 12.2x FY27E IFRS EBITDA)", "SEC filings & Nov 27, 2026 prices; GRAB Corporate EV ex-bank deposits & SBC-expensed IFRS EBITDA."),
        ]),
        ("6. BEAR / BASE / BULL SCENARIO ANALYSIS (EXACT `SUMPRODUCT`)", [
            ("chart_32_valuation_football_field.png", "Figure 24 - Valuation Football Field: Multi-Methodology Reconciliation ($/share)", "Internal draft valuation model (70% DCF / 30% Trading Comps; SBC expensed; bank deposits ring-fenced) [ASSUMPTION]."),
            ("chart_33_scenario_target_prices.png", "Figure 25 - Risk / Reward Skew: Bear, Base, Bull & Probability-Weighted Target Prices", "Internal draft scenario model (Bear $2.00 / Base $3.50 / Bull $5.00; 25/50/25 weights) [ASSUMPTION]."),
        ]),
        ("7. KEY CATALYSTS & RISKS TO PRICE TARGET", []),
    ]
    for sec_key, charts_after in val_sec_order:
        if sec_key in t3_secs:
            clean_title = sec_key.replace("`", "").title()
            add_section_h2(doc, f"4.{clean_title}")
            render_md_lines(doc, t3_secs[sec_key])
            for c_fn, c_cap, c_src in charts_after:
                add_chart(doc, c_fn, c_cap, c_src)

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY DISCLOSURES & CLICKABLE REFERENCES)
    # =========================================================================
    add_section_h1(doc, "APPENDIX A: CONSOLIDATED CASH FLOW SUMMARY (FY2023A–FY2030E)", page_break=True)
    cf_rows = [
        ["Consolidated Net Income (IFRS)"] + [f_usd(ws_cf.cell(6, c).value) for c in m_cols],
        ["Depreciation & Amortization"] + [f_usd(ws_cf.cell(7, c).value) for c in m_cols],
        ["Share-Based Compensation (SBC)"] + [f_usd(ws_cf.cell(8, c).value) for c in m_cols],
        ["Other Non-Cash & Core Operating WC"] + [f_usd(ws_cf.cell(9, c).value + ws_cf.cell(10, c).value) for c in m_cols],
        ["Change in FinServ Loan Receivables"] + [f_usd(ws_cf.cell(11, c).value) for c in m_cols],
        ["Change in Bank Customer Deposits"] + [f_usd(ws_cf.cell(12, c).value) for c in m_cols],
        ["Operating Cash Flow (IFRS CFO)"] + [f_usd(ws_cf.cell(13, c).value) for c in m_cols],
        ["Capital Expenditures (PP&E + Intang.)"] + [f_usd(ws_cf.cell(14, c).value) for c in m_cols],
        ["Acquisitions, Other Inv. & Investing"] + [f_usd(ws_cf.cell(18, c).value - ws_cf.cell(14, c).value) for c in m_cols],
        ["Cash from Investing (CFI)"] + [f_usd(ws_cf.cell(18, c).value) for c in m_cols],
        ["Share Repurchases (Buybacks)"] + [f_usd(ws_cf.cell(20, c).value) for c in m_cols],
        ["Net Debt, Leases, SBC Ex. & NCI"] + [f_usd(ws_cf.cell(23, c).value - ws_cf.cell(20, c).value) for c in m_cols],
        ["Cash from Financing (CFF)"] + [f_usd(ws_cf.cell(23, c).value) for c in m_cols],
        ["Ending Cash & Cash Equivalents"] + [f_usd(ws_cf.cell(27, c).value) for c in m_cols],
        ["Cash Tie-Out Check (CF - BS = 0.00)"] + [f"{ws_cf.cell(28, c).value:.2f}" for c in m_cols],
        ["Adjusted FCF (Ex-Bank Loan/Deposit WC)"] + [f_usd(ws_cf.cell(33, c).value) for c in m_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + [str(ws_cf.cell(5, c).value) for c in m_cols], cf_rows,
        bold_row_indices={6, 9, 12, 13, 14}, highlight_row_indices={15},
        caption="Table A1 - Consolidated IFRS Cash Flow Statement & Adjusted FCF Bridge (FY2023A–FY2030E)",
        source="Grab FY2024/FY2025 Form 20-F (F-10/F-11), Q3 2026 Form 6-K, internal draft model (Cash Tie-Out = 0.00 every period).", font_size=7.2,
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks — ZERO drive.google.com URLs!)
    add_section_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    refs = [
        ("Grab Holdings Limited FY2025 Annual Report on Form 20-F (filed March 6, 2026, CIK 0001855612)",
         "https://www.sec.gov/Archives/edgar/data/1855612/000185561226000020/ck0001855612-20251231.htm"),
        ("Grab Holdings Limited FY2024 Annual Report on Form 20-F (filed March 14, 2025)",
         "https://www.sec.gov/Archives/edgar/data/1855612/000185561225000013/ck0001855612-20241231.htm"),
        ("Grab Holdings Limited Q3 2026 Unaudited Financial Results — Form 6-K (filed November 3, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1855612/000185561226000148/a2026q3-earningspressrelea.htm"),
        ("Grab Holdings Limited H1 2026 Interim Financial Statements — Form 6-K (filed August 13, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1855612/000185561226000131/ck0001855612-20260630_d2.htm"),
        ("Grab Holdings Limited SEC EDGAR Filing Index — 2025–2026 Form 6-Ks (Convertible Notes, Vay, Stash, foodpanda Taiwan, 90x Class B EGM, Superbank, Atome $1.49B, SoftBank/PETROS AI JDA)",
         "https://www.sec.gov/edgar/browse/?CIK=0001855612"),
        ("SEC EDGAR XBRL CompanyFacts API (GRAB CIK 0001855612 & Peer Filings: UBER, DASH, LYFT, SE, MELI, CPNG, KSPI)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001855612.json"),
        ("Yahoo Finance Market Data (Daily closing prices through November 27, 2026: GRAB $2.87, ^GSPC 7,297.49, ^TNX 4.936%)",
         "https://finance.yahoo.com/quote/GRAB"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, emailed to clients, or relied upon for trading decisions prior to human analyst verification and approval.",
        "**Not Investment Advice:** This internal draft is prepared solely for analytical review and discussion. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or derivative. Past performance is not indicative of future results.",
        "**Data Sources, Assumptions & Non-IFRS Disclosures:** Historical financial statements are sourced from Grab Holdings Limited's primary SEC Form 20-F and Form 6-K filings (IFRS Accounting Standards, USD reporting) and peer SEC filings as cited in Appendix B. Forward projections, valuation multiples, WACC inputs, and scenario targets represent illustrative draft estimates tagged [ASSUMPTION] subject to analyst review. GAAP/IFRS metrics (strictly expensing Stock-Based Compensation) are explicitly separated and reconciled from management Non-IFRS Adjusted EBITDA and Adjusted Free Cash Flow. Regulated digital bank customer deposits ($2,703M across GXS Bank, GXBank, and Superbank as of September 30, 2026) are ring-fenced out of corporate cash in our Enterprise Value bridge.",
        "**Rating Methodology:** Standardized 12-month total return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%). Valuation date anchored to November 27, 2026 market close ($2.87/sh).",
    ]
    for d in disclaimers:
        add_body_p(doc, d, space_after=4.0, size=8.8)

    add_styled_table(
        doc,
        ["Review Sign-Off Field", "Status / Required Action"],
        [
            ["Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
            ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
            ["Review / Sign-Off Date", "[DATE]"],
            ["Document Classification", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
        ],
        col_widths=[2.5, 4.6],
        highlight_row_indices={3},
        caption="Internal Analyst Review & Compliance Sign-Off Block",
        font_size=8.5,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional initiation report DOCX to {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
