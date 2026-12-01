#!/usr/bin/env python3
"""
Task 5 Programmatic Report Assembly for Royal Caribbean Cruises Ltd. (NYSE: RCL)
Generates research/companies/RCL/reports/RCL_Initiation_Report_2026-11-30.docx
from Task 1 prose, Task 2/3 LibreOffice-recalculated Excel workbook, and Task 4 300 DPI PNGs.
Zero raw markdown tokens left in rendered text; all charts <= 6.0" width.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
RCL_DIR = REPO_ROOT / "research/companies/RCL"
MODEL_PATH = RCL_DIR / "models/RCL_Financial_Model_2026-11-30.xlsx"
TASK1_MD = RCL_DIR / "reports/RCL_Research_Document_2026-11-30.md"
TASK3_MD = RCL_DIR / "reports/RCL_Valuation_Analysis_2026-11-30.md"
THESIS_MD = RCL_DIR / "thesis.md"
CHARTS_DIR = RCL_DIR / "reports/charts"
OUT_DOCX = RCL_DIR / "reports/RCL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ACCENT_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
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


def add_rich_text(paragraph, text: str, base_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, `code`, and [text](url) cleanly leaving ZERO raw markdown tokens."""
    # First replace markdown links [label](url) cleanly into plain clickable hyperlinks or styled text
    clean = text.replace("`", "")
    # Split on markdown links first
    link_re = re.compile(r"\[([^\]]+)\]\((https?://[^)]+)\)")
    pos = 0
    for m in link_re.finditer(clean):
        if m.start() > pos:
            _emit_styled_runs(paragraph, clean[pos:m.start()], base_size, base_color)
        add_hyperlink(paragraph, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(clean):
        _emit_styled_runs(paragraph, clean[pos:], base_size, base_color)


def _emit_styled_runs(paragraph, seg: str, base_size: float, base_color) -> None:
    # Handle **bold** and *italic* cleanly without leaking any * characters
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_re.finditer(seg):
        if m.start() > pos:
            txt = seg[pos:m.start()].replace("**", "").replace("*", "")
            r = paragraph.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
        else:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(seg):
        rem = seg[pos:].replace("**", "").replace("*", "")
        if rem:
            r = paragraph.add_run(rem)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color


def strip_md(s: str) -> str:
    return s.replace("`", "").replace("**", "").replace("__", "").strip()


def add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading(level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(strip_md(text))
    r.font.name = "Calibri"
    r.font.bold = True
    if level == 1:
        r.font.size = Pt(13.5)
        r.font.color.rgb = NAVY_RGB
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.0)
        r.font.color.rgb = DARK_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_text(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "•", size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.08
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_text(p, text, base_size=size)


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.95, compact: bool = False) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(3 if compact else 7)
    cap_p.paragraph_format.space_after = Pt(1.5 if compact else 2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(strip_md(caption))
    cr.font.name = "Calibri"
    cr.font.bold = True
    cr.font.size = Pt(8.8 if compact else 9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5 if compact else 2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(3 if compact else 7)
    sr = src_p.add_run(f"Source: {strip_md(source)}")
    sr.font.name = "Calibri"
    sr.font.italic = True
    sr.font.size = Pt(7.6 if compact else 8.0)
    sr.font.color.rgb = GRAY_RGB


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], col_aligns: list[str] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2, title: str | None = None,
                     source: str | None = None, compact: bool = False) -> None:
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(4 if compact else 7)
        tp.paragraph_format.space_after = Pt(2.0 if compact else 2.5)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(strip_md(title))
        tr.font.name = "Calibri"
        tr.font.bold = True
        tr.font.size = Pt(9.0 if compact else 9.5)
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    pad_tb_h = 32 if compact else 55
    pad_tb_r = 24 if compact else 42
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_tb_h, bottom=pad_tb_h, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        if col_aligns and j < len(col_aligns):
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if col_aligns[j] == "L" else (WD_ALIGN_PARAGRAPH.CENTER if col_aligns[j] == "C" else WD_ALIGN_PARAGRAPH.RIGHT)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md(str(h)))
        r.font.name = "Calibri"
        r.font.bold = True
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[1 + i]
        is_hl = bool(highlight_rows and i in highlight_rows)
        bg = ACCENT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_tb_r, bottom=pad_tb_r, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            if col_aligns and j < len(col_aligns):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if col_aligns[j] == "L" else (WD_ALIGN_PARAGRAPH.CENTER if col_aligns[j] == "C" else WD_ALIGN_PARAGRAPH.RIGHT)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = strip_md(str(val)).replace("*", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and txt.startswith(("Total", "Operating", "Standalone", "Net Income", "Blended", "Weighted", "Median", "Royal Caribbean", "Implied", "Unlevered", "GAAP Diluted")))
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(1.5)
        sp.paragraph_format.space_after = Pt(3 if compact else 6)
        sr = sp.add_run(f"Source: {strip_md(source)}")
        sr.font.name = "Calibri"
        sr.font.italic = True
        sr.font.size = Pt(7.4 if compact else 7.8)
        sr.font.color.rgb = GRAY_RGB


def render_markdown_section(doc: Document, md_text: str, heading_offset: int = 1, inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, headings, bullets, and pipe tables into native Word elements with ZERO raw markdown tokens."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].rstrip()
        stripped = ln.strip()
        if not stripped or stripped == "---" or stripped.startswith("==="):
            i += 1
            continue
        # Pipe table block
        if stripped.startswith("|") and stripped.endswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [strip_md(c).replace("*", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        body.append(cells)
                if body:
                    add_styled_table(doc, hdrs, body, font_size=8.0)
            continue
        # Headings
        if stripped.startswith("### "):
            htxt = stripped[4:].strip()
            add_heading_styled(doc, htxt, level=min(3, heading_offset + 1))
            i += 1
            continue
        if stripped.startswith("## "):
            htxt = stripped[3:].strip()
            add_heading_styled(doc, htxt, level=heading_offset)
            i += 1
            continue
        if stripped.startswith("# "):
            i += 1
            continue
        # Bullet list
        if stripped.startswith("* ") or stripped.startswith("- "):
            add_bullet_p(doc, stripped[2:].strip())
            i += 1
            continue
        # Numbered list
        m_num = re.match(r"^(\d+)\.\s+(.*)$", stripped)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), bullet_char=f"{m_num.group(1)}.")
            i += 1
            continue
        # Normal paragraph (coalesce consecutive plain lines)
        para_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "*", "-", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            para_lines.append(nxt)
            i += 1
        full_p = " ".join(para_lines)
        if full_p.startswith("*") and full_p.endswith("*") and len(full_p) < 260 and not full_p.startswith("**"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(5)
            sr = sp.add_run(strip_md(full_p.strip("*")))
            sr.font.name = "Calibri"
            sr.font.italic = True
            sr.font.size = Pt(8.2)
            sr.font.color.rgb = GRAY_RGB
        else:
            add_body_p(doc, full_p)
            if inline_charts:
                for key_phrase, (cfname, ccap, csrc) in list(inline_charts.items()):
                    if key_phrase.lower() in full_p.lower():
                        add_chart(doc, cfname, ccap, csrc)
                        del inline_charts[key_phrase]


def fmt_num(v, kind="usd") -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    if kind == "usd":
        return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"
    if kind == "usd_plain":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "usd2":
        return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct2":
        return f"{v*100:.2f}%"
    if kind == "mult":
        return f"{v:.1f}x"
    if kind == "dec1":
        return f"{v:,.1f}"
    if kind == "dec2":
        return f"{v:,.2f}"
    return str(v)


def extract_section(md_text: str, start_hdr: str, end_hdr: str | None = None) -> str:
    s_idx = md_text.find(start_hdr)
    if s_idx == -1:
        return ""
    if end_hdr:
        e_idx = md_text.find(end_hdr, s_idx + len(start_hdr))
        return md_text[s_idx:e_idx].strip() if e_idx != -1 else md_text[s_idx:].strip()
    return md_text[s_idx:].strip()


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rev_ws = wb["Revenue Model"]
    is_ws = wb["Income Statement"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    wacc_ws = wb["WACC"]
    dcf_ws = wb["DCF"]
    comps_ws = wb["Comparable Companies"]
    val_ws = wb["Valuation Summary"]

    task1_text = TASK1_MD.read_text(encoding="utf-8")
    task3_text = TASK3_MD.read_text(encoding="utf-8")

    doc = Document()

    # Configure Margins (0.70" L/R -> 7.1" usable width; 0.65" T/B for institutional density)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.top_margin = Inches(0.62)
        sec.bottom_margin = Inches(0.62)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("ROYAL CARIBBEAN CRUISES LTD. (NYSE: RCL)  |  INITIATING COVERAGE  |  NOVEMBER 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = GRAY_RGB

        # Running Footer (Mandatory Draft Disclaimer + Page X of Y)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)    |    Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.bold = True
        fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = GRAY_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = GRAY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Mandatory Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.bold = True; br.font.size = Pt(8.5); br.font.color.rgb = WHITE_RGB

    # Masthead Header Box
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    c_left.width = Inches(4.7); c_right.width = Inches(2.4)
    set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=80, right=100)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r_ic = pl.add_run("INITIATING COVERAGE\n")
    r_ic.font.name = "Calibri"; r_ic.font.bold = True; r_ic.font.size = Pt(9.5); r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = pl.add_run("Royal Caribbean Cruises Ltd. (NYSE: RCL)\n")
    r_co.font.name = "Calibri"; r_co.font.bold = True; r_co.font.size = Pt(16.0); r_co.font.color.rgb = WHITE_RGB
    r_tl = pl.add_run("Best-in-Class Cruise Leader Already Priced for Perfecta; Initiate at HOLD ($343 Target)")
    r_tl.font.name = "Calibri"; r_tl.font.italic = True; r_tl.font.size = Pt(9.5); r_tl.font.color.rgb = WHITE_RGB

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(1)
    r_rt = pr.add_run("RATING: HOLD\n")
    r_rt.font.name = "Calibri"; r_rt.font.bold = True; r_rt.font.size = Pt(13.0); r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_pt = pr.add_run("12M Target Price: $343.00\n")
    r_pt.font.name = "Calibri"; r_pt.font.bold = True; r_pt.font.size = Pt(11.0); r_pt.font.color.rgb = WHITE_RGB
    r_px = pr.add_run("Current Price: $315.35 (+8.8%)\n")
    r_px.font.name = "Calibri"; r_px.font.size = Pt(9.2); r_px.font.color.rgb = WHITE_RGB
    r_dt = pr.add_run("Report: 2026-11-30 | Close: 2026-11-27\n[ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(7.8); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Key Market & Credit Snapshot Bar
    snap_headers = ["Market Cap", "Standalone EV*", "Diluted Shares", "52-Week Range", "Credit Rating", "Div. Yield", "WACC / g", "FY27E P/E"]
    snap_vals = [["$84.73B", "$102.14B", "268.67M", "$222.22 – $356.39", "BBB / Baa2 (IG)", "1.9% ($6.00)", "9.75% / 3.00%", "14.9x"]]
    add_styled_table(doc, snap_headers, snap_vals, col_aligns=["C"]*8, font_size=7.6, compact=True)

    # Page 1 Headline Bullets (4 Quantified ■ Bullets)
    p1_bullets = [
        "**Initiate at HOLD — $343.00 12M Target (+8.8% Upside; +10.7% Total Return):** Blended 50% Perpetuity DCF ($325.58 at 9.75% WACC / 3.00% g, EOY), 25% Exit Multiple DCF ($371.42 at 12.5x FY31E Standalone EBITDA), and 25% Comps ($350.13 at 13.5x FY27E EBITDA); 50% TUI Cruises JV valued separately at $4,290M (10.0x LTM Equity Income) in bridge to avoid double-counting.",
        "**Best-in-Class Economics & Perfecta Path:** 37.3% LTM Standalone EBITDA margin (39.5% Mgmt Adjusted) beats Carnival (26.4%) and Norwegian (24.7%) by >1,100 bps. Anchored to Q3 2026 guidance (+6.6%/+4.5%/+6.0%/+6.5% APCDs FY26–29E) and private destinations (Royal Beach Clubs, Perfect Day Mexico Fall 2027), FY27E Adjusted EPS reaches $21.16 ($21.10 GAAP), clearing the Perfecta $20-handle target.",
        "**Ship CapEx Bulge & Elevated Rates Cap Near-Term FCF:** Committed ship obligations total $14.95B through 2032 (peaking at $4.92B ship / $6.37B total CapEx in FY28E). Paired with 4.94% 10Y UST yields (9.75% WACC), moderating CC Net Yields (+2.1% FY26E guide), and ~$3.0B Sandals 50% JV execution (closing early 2027), near-term margin of safety is limited.",
        "**Asymmetric Cyclical Risk ($164 Bear vs. $455 Bull):** BBB/Baa2 IG ratings and $7.4B liquidity protect solvency, yet a U.S. downturn or Caribbean supply surge (Carnival Celebration Key, MSC, Disney) could unwind RCL's $6.03B Customer Deposits float. We await <$295/sh or >4% Net Yield re-acceleration for a BUY entry."
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■", size=8.1, space_after=1.8)

    # Page 1 Figure 1 Stock Chart (sized cleanly at 4.55" so 100% of Page 1 tear sheet stays on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Royal Caribbean (RCL) 24-Month Price Performance vs. S&P 500 & $343.00 Target",
              "yfinance daily closes through 2026-11-27; Antigravity Equity Research.", width_in=4.55, compact=True)

    # Page 1 Financial Summary Table (FY2023A–FY2028E; includes GAAP Diluted EPS first for exact GAAP sync!)
    p1_cols = ["D", "E", "F", "H", "I", "J"]
    p1_hdrs = ["Summary Financials ($M, ex-EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenues", *[fmt_num(is_ws[f"{c}8"].value) for c in p1_cols]],
        ["   YoY Revenue Growth (%)", *[fmt_num(is_ws[f"{c}9"].value, "pct") for c in p1_cols]],
        ["Standalone Operating EBITDA (ex-TUI)", *[fmt_num(is_ws[f"{c}27"].value) for c in p1_cols]],
        ["   Standalone EBITDA Margin (%)", *[fmt_num(is_ws[f"{c}28"].value, "pct") for c in p1_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_num(is_ws[f"{c}44"].value, "usd2") for c in p1_cols]],
        ["Adjusted Diluted EPS (Non-GAAP)", *[fmt_num(is_ws[f"{c}48"].value, "usd2") for c in p1_cols]],
        ["Total Capital Expenditures", *[fmt_num(abs(cf_ws[f"{c}20"].value)) for c in p1_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_num(cf_ws[f"{c}23"].value) for c in p1_cols]],
        ["Net Debt / Standalone EBITDA (x)", *[fmt_num(bs_ws[f"{c}45"].value, "mult") for c in p1_cols]],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, col_aligns=["L"]+["R"]*6, highlight_rows={2, 4}, font_size=7.4, compact=True,
                     source="RCL FY23–25 Form 10-K, Q3 26 10-Q/8-K; FY26–28E Model [ASSUMPTION]. *Standalone EV excludes $4,290M 50% TUI JV valuation.")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Report Roadmap: Section 1 presents our Investment Thesis, Catalysts & Risk Matrix; Section 2 delivers Company 101 (Overview, History, Management, Fleet/Destinations, GTM, Industry, Competition & TAM); Section 3 details Financial Performance, Cruise Unit Economics, Projections & Scenarios; Section 4 provides full DCF, Comparable Company & Blended Valuation Analysis; Appendices A–C document Extended Schedules, Clickable Data Sources & Mandatory Disclosures.", size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. INVESTMENT THESIS, CATALYSTS & RISK MATRIX", level=1)
    thesis_body = extract_section(THESIS_MD.read_text(encoding="utf-8"), "## 1. CORE INVESTMENT THESIS", "## 5. CHRONOLOGICAL UPDATE LOG")
    render_markdown_section(doc, thesis_body, heading_offset=2)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. COMPANY 101: BUSINESS MODEL, FLEET, MANAGEMENT & INDUSTRY", level=1)
    t1_body = extract_section(task1_text, "## 1. COMPANY OVERVIEW", "## 10. DATA SOURCES")
    t1_inline_charts = {
        "combined fleet of": ("chart_08_fleet_and_orderbook_berths.png",
                              "Figure 8 — Global & Partner Brand Fleet Scale + Committed Orderbook (48.8k New Berths)",
                              "RCL FY2025 Form 10-K & Q3 2026 Form 10-Q."),
        "37 million passengers in 2025": ("chart_09_global_cruise_penetration_tam.png",
                                          "Figure 9 — Global Cruise Industry Passenger Growth & Regional Underpenetration",
                                          "RCL FY2025 Form 10-K (Item 1, p. 3; CLIA & G.P. Wild estimates)."),
    }
    render_markdown_section(doc, t1_body, heading_offset=2, inline_charts=t1_inline_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, UNIT ECONOMICS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. FINANCIAL ANALYSIS, CRUISE UNIT ECONOMICS & PROJECTIONS", level=1)

    add_heading_styled(doc, "3.1 Revenue Trajectory, Stream Mix & Geographic Disaggregation", level=2)
    add_body_p(doc, "Royal Caribbean has delivered one of the sharpest post-pandemic operating inflections in global consumer travel. Consolidated revenue expanded from $8,840M in FY2022A (partial reopening) to $13,900M in FY2023A (+57.2%), $16,484M in FY2024A (+18.6%), $17,935M in FY2025A (+8.8%), and $19,135M on an LTM Q3 2026 basis. Anchored to Q3 2026 8-K full-year guidance (+6.6% APCD capacity growth to 56.8M APCDs, +2.7% as-reported / +2.1% constant-currency Net Yield growth, and ~9% total revenue growth), our Base Case projects FY2026E revenue of $19,558M (+9.1% YoY), compounding at an 8.0% 5-year CAGR to $28,785M by FY2031E [ASSUMPTION].")
    add_chart(doc, "chart_02_revenue_growth.png", "Figure 2 — Consolidated Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2031E)", "RCL Form 10-K/10-Q & Financial Model [ASSUMPTION].")
    add_body_p(doc, "Structurally, higher-margin Onboard and Other Revenues (specialty dining, beverage packages, gaming, Starlink connectivity, shore excursions, and paid private destination day passes at Royal Beach Club Paradise Island, Cozumel, and Perfect Day Mexico) are projected to rise from 30.2% of revenue in FY2025A (31.1% in 9M 2026A) to 33.8% by FY2031E [ASSUMPTION]. Geographically by itinerary (ASC 606 Note 3), North America (Caribbean, Bahamas, Mexico, Alaska) remains the core profit engine at ~64%–65% of revenue ($11,542M FY25A; $12,304M LTM), complemented by Europe (~17%–18%, expanding via Celebrity River Cruises starting 2027) and Asia/Pacific (~8%–9%).")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Stream: Passenger Ticket vs. Onboard & Other (FY2022A–FY2031E)", "RCL Form 10-K/10-Q & Financial Model (`Revenue Model` tab) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Revenue by Itinerary Geography (ASC 606, FY2022A–FY2031E)", "RCL FY2023/FY2025 10-K Note 3, Q3 2026 10-Q Note 3 & Financial Model [ASSUMPTION].")

    # Cruise Unit Economics Table
    mod_cols = ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
    mod_hdrs = ["Cruise KPI / Revenue Line", "FY23A", "FY24A", "FY25A", "LTM 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    kpi_rows = [
        ["APCD Capacity (M)", *[fmt_num(rev_ws[f"{c}6"].value, "dec1") for c in mod_cols]],
        ["   APCD Growth (%)", *[fmt_num(rev_ws[f"{c}7"].value, "pct") for c in mod_cols]],
        ["Occupancy / Load Factor (%)", *[fmt_num(rev_ws[f"{c}8"].value, "pct") for c in mod_cols]],
        ["Net Yields ($/APCD)", *[fmt_num(rev_ws[f"{c}13"].value, "usd2") for c in mod_cols]],
        ["   Net Yield Growth (%)", *[fmt_num(rev_ws[f"{c}14"].value, "pct") for c in mod_cols]],
        ["NCC ex-Fuel ($/APCD)", *[fmt_num(is_ws[f"{c}52"].value, "usd2") for c in mod_cols]],
        ["Fuel Expense ($M)", *[fmt_num(rev_ws[f"{c}17"].value) for c in mod_cols]],
        ["Passenger Ticket Revenue ($M)", *[fmt_num(rev_ws[f"{c}20"].value) for c in mod_cols]],
        ["Onboard & Other Revenue ($M)", *[fmt_num(rev_ws[f"{c}21"].value) for c in mod_cols]],
        ["Total Consolidated Revenue ($M)", *[fmt_num(rev_ws[f"{c}22"].value) for c in mod_cols]],
    ]
    add_styled_table(doc, mod_hdrs, kpi_rows, col_aligns=["L"]+["R"]*10, highlight_rows={3, 9}, font_size=7.0,
                     title="Table 3.1 — Institutional Cruise Unit Economics & Revenue Model (FY2023A–FY2031E)",
                     source="RCL Form 10-K/10-Q/8-K; FY26E–FY31E Antigravity Financial Model (`Revenue Model` tab) [ASSUMPTION].")

    add_heading_styled(doc, "3.2 Cruise Operating Leverage, Fuel Hedging & Margin Expansion", level=2)
    add_body_p(doc, "Royal Caribbean's margin advantage stems from the positive unit-profit spread between Net Yields ($273.51/APCD in FY25A, rising to $335.61/APCD by FY31E) and disciplined Net Cruise Costs excluding Fuel ($127.57/APCD in FY25A, growing ~1.5% annually via scale procurement, direct-booking commission savings, and modern megaship labor efficiency). Bunker fuel exposure is actively mitigated: Q3 2026 8-K disclosures confirm 58% (2026), 53% (2027), 29% (2028), and 14% (2029) swap hedge coverage at highly favorable average hedge prices ($471, $405, $424, and $451/MT, respectively), paired with ~1.5% annual fuel-efficiency gains per APCD as LNG dual-fuel Icon-class vessels enter the fleet.")
    add_chart(doc, "chart_05_apcd_capacity_and_occupancy.png", "Figure 5 — Fleet Capacity (APCDs) & Load Factor Trajectory (FY2022A–FY2031E)", "RCL FY2025 10-K, Q3 2026 8-K & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_06_net_yield_vs_ncc_ex_fuel.png", "Figure 6 — Unit Economics Spread: Net Yields vs. NCC ex-Fuel per APCD (FY2022A–FY2031E)", "RCL Form 10-K/10-Q & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_07_fuel_economics_and_hedging.png", "Figure 7 — Bunker Fuel Economics & 2026–2029 Swap Hedge Coverage", "RCL Q3 2026 Earnings Release (8-K) & Financial Model [ASSUMPTION].")

    # Income Statement Summary Table
    is_rows = [
        ["Total Revenues ($M)", *[fmt_num(is_ws[f"{c}8"].value) for c in mod_cols]],
        ["Total Cruise Operating Expenses ($M)", *[fmt_num(is_ws[f"{c}17"].value) for c in mod_cols]],
        ["Marketing, Selling & Admin (incl. SBC)", *[fmt_num(is_ws[f"{c}20"].value) for c in mod_cols]],
        ["   Memo: Stock-Based Comp (Expensed)", *[fmt_num(is_ws[f"{c}21"].value) for c in mod_cols]],
        ["Depreciation & Amortization ($M)", *[fmt_num(is_ws[f"{c}22"].value) for c in mod_cols]],
        ["Standalone GAAP EBIT (ex-TUI JV)", *[fmt_num(is_ws[f"{c}23"].value) for c in mod_cols]],
        ["   GAAP EBIT Margin (%)", *[fmt_num(is_ws[f"{c}24"].value, "pct") for c in mod_cols]],
        ["Standalone Operating EBITDA (ex-TUI)", *[fmt_num(is_ws[f"{c}27"].value) for c in mod_cols]],
        ["   Standalone EBITDA Margin (%)", *[fmt_num(is_ws[f"{c}28"].value, "pct") for c in mod_cols]],
        ["Equity Investment Income (50% TUI JV)", *[fmt_num(is_ws[f"{c}32"].value) for c in mod_cols]],
        ["Interest Expense, Net of Cap. ($M)", *[fmt_num(is_ws[f"{c}31"].value) for c in mod_cols]],
        ["Provision for Income Taxes ($M)", *[fmt_num(is_ws[f"{c}35"].value) for c in mod_cols]],
        ["Net Income Attributable to RCL ($M)", *[fmt_num(is_ws[f"{c}39"].value) for c in mod_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_num(is_ws[f"{c}44"].value, "usd2") for c in mod_cols]],
        ["Adjusted Diluted EPS (Non-GAAP)", *[fmt_num(is_ws[f"{c}48"].value, "usd2") for c in mod_cols]],
        ["Mgmt Adjusted EBITDA (incl. TUI JV)", *[fmt_num(is_ws[f"{c}49"].value) for c in mod_cols]],
    ]
    add_styled_table(doc, mod_hdrs, is_rows, col_aligns=["L"]+["R"]*10, highlight_rows={5, 7, 12, 14}, font_size=6.8,
                     title="Table 3.2 — Consolidated Income Statement (US GAAP Primary + Non-GAAP Memo, FY2023A–FY2031E)",
                     source="RCL FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q; FY26E–FY31E Financial Model (`Income Statement` tab) [ASSUMPTION].")

    add_body_p(doc, "Two accounting conventions warrant explicit institutional attention: (1) Stock-Based Compensation ($175M FY25A; projected ~0.85% of revenue) is strictly retained as a real operating expense inside MS&A, GAAP EBIT, and DCF UFCF — never added back; and (2) TUI Cruises 50% equity-method income ($414M FY25A; $429M LTM; growing 6%/yr in Base Case following Mein Schiff Flow's June 2026 delivery) is strictly excluded from Standalone Operating EBIT and Operating EBITDA (37.3% LTM expanding to 41.8% by FY31E) so that valuing RCL's 50% JV stake separately in the equity bridge causes zero double-counting. Meanwhile, Liberian corporate incorporation under IRC Section 883 and the OECD Pillar Two international shipping exclusion hold RCL's effective tax rate to 1.8%–2.8% in our Base Case (versus 5.0% in Bear stress testing).")
    add_chart(doc, "chart_10_gross_and_operating_margins.png", "Figure 10 — Profitability Margin Expansion (Cruise Operating, GAAP Gross & Standalone EBIT)", "RCL Form 10-K/10-Q & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_adjusted_ebitda.png", "Figure 11 — Standalone Operating EBITDA (ex-TUI JV) vs. Management Adjusted EBITDA", "RCL Form 10-K/10-Q & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_and_perfecta_bridge.png", "Figure 13 — GAAP vs. Adjusted Diluted EPS Trajectory & Perfecta FY2027E $20-Handle Target", "RCL Form 10-K/8-K & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_17_tui_cruises_jv_earnings.png", "Figure 17 — 50% TUI Cruises JV Equity Investment Income vs. Cash Dividends Received", "RCL FY2025 10-K Note 7, Q3 2026 10-Q & Financial Model [ASSUMPTION].")

    add_heading_styled(doc, "3.3 Cash Flow Profile, Ship Orderbook CapEx Cycle, Customer Float & IG Balance Sheet", level=2)
    add_body_p(doc, "Cash generation is the central tension in Royal Caribbean's equity story. Operating Cash Flow surged to $6,465M in FY2025A ($6,897M LTM Q3 2026) and scales toward $12.1B by FY2031E. However, RCL is entering a heavy multi-year shipbuilding CapEx cycle: per Q3 2026 Form 10-Q (p. 34), contractual ship purchase obligations total $14.95B ($2,532M in FY27E, peaking at $4,918M in FY28E upon delivery of Oasis 7, Icon 5, and Celebrity Xcite, $3,605M in FY29E, and $2,066M in FY30E), layered atop ~$1.45B–$1.55B/yr of non-ship maintenance, private destination (Perfect Day Mexico, Royal Beach Clubs), and river cruise CapEx. Consequently, Levered Free Cash Flow dips to ~$2.4B in FY2028E before inflecting sharply above $6.5B–$8.2B in FY2030E–FY2031E as newbuild outlays normalize.")
    add_chart(doc, "chart_12_fcf_and_capex_cycle.png", "Figure 12 — Operating Cash Flow, Ship Orderbook vs. Non-Ship CapEx Bulge & Levered FCF", "RCL Form 10-K, Q3 2026 10-Q Ship Commitments & Financial Model [ASSUMPTION].")

    # Cash Flow & Balance Sheet Highlights Table
    cfbs_rows = [
        ["Cash from Operations (CFO, $M)", *[fmt_num(cf_ws[f"{c}16"].value) for c in mod_cols]],
        ["Ship Newbuild Orderbook CapEx ($M)", *[fmt_num(cf_ws[f"{c}18"].value) for c in mod_cols]],
        ["Non-Ship Maint. & Dest. CapEx ($M)", *[fmt_num(cf_ws[f"{c}19"].value) for c in mod_cols]],
        ["Total Capital Expenditures ($M)", *[fmt_num(cf_ws[f"{c}20"].value) for c in mod_cols]],
        ["Levered Free Cash Flow ($M)", *[fmt_num(cf_ws[f"{c}23"].value) for c in mod_cols]],
        ["Share Repurchases ($M)", *[fmt_num(cf_ws[f"{c}28"].value) for c in mod_cols]],
        ["Cash Dividends Paid ($M)", *[fmt_num(cf_ws[f"{c}29"].value) for c in mod_cols]],
        ["Cash & Equivalents (End, $M)", *[fmt_num(bs_ws[f"{c}6"].value) for c in mod_cols]],
        ["Unearned Customer Deposits ($M)", *[fmt_num(bs_ws[f"{c}24"].value) for c in mod_cols]],
        ["Total Gross Debt (Carrying, $M)", *[fmt_num(bs_ws[f"{c}43"].value) for c in mod_cols]],
        ["Net Debt ($M)", *[fmt_num(bs_ws[f"{c}44"].value) for c in mod_cols]],
        ["Net Debt / Standalone EBITDA (x)", *[fmt_num(bs_ws[f"{c}45"].value, "mult") for c in mod_cols]],
        ["Standalone ROIC (%)", *[fmt_num(bs_ws[f"{c}50"].value, "pct") for c in mod_cols]],
        ["Balance Sheet Check (A - L - E)", *[fmt_num(bs_ws[f"{c}40"].value, "usd2") for c in mod_cols]],
    ]
    add_styled_table(doc, mod_hdrs, cfbs_rows, col_aligns=["L"]+["R"]*10, highlight_rows={0, 4, 10, 11, 13}, font_size=6.8,
                     title="Table 3.3 — Cash Flow, Capital Expenditure, Float & Balance Sheet Highlights (FY2023A–FY2031E)",
                     source="RCL Form 10-K/10-Q; FY26E–FY31E Financial Model (`Cash Flow Statement` & `Balance Sheet` tabs) [ASSUMPTION].")

    add_body_p(doc, "Crucially, RCL funds ~75%–80% of newbuild deliveries with 12-year sovereign-guaranteed European Export Credit Agency (ECA) debt (Finnvera, Bpifrance) at fixed rates near 3.33%–3.41%, while maintaining $7.4B in available liquidity ($851M cash + $6.65B undrawn RCF) against $6.2B of scheduled debt maturities through 2028. Simultaneously, RCL's $6,034M unearned Customer Deposits float provides an interest-free structural funding source during expansions (growing toward $9.2B by FY31E in Base Case) — though investors must respect its cyclicality, as a recessionary booking pause can unwind $1B+ of float rapidly.")
    add_chart(doc, "chart_15_customer_deposits_float.png", "Figure 15 — Unearned Customer Deposits Float ($B & % of Revenue, FY2022A–FY2031E)", "RCL Form 10-K/10-Q & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_16_deleveraging_and_ig_credit.png", "Figure 16 — Investment-Grade Deleveraging (BBB/Baa2) & ROIC Progression (FY2023A–FY2031E)", "RCL Form 10-K/10-Q, S&P/Fitch BBB ratings & Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_profile.png", "Figure 18 — Scheduled Debt Maturities (Q4 2026–2030) vs. $7.4B Total Liquidity", "RCL Q3 2026 Earnings Release (8-K) & Form 10-Q Note 6.")

    add_heading_styled(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, "Our workbook's single live Case selector (Scenarios!C4 = 1 Bear / 2 Base / 3 Bull) stress-tests cruise capacity, Net Yields, bunker fuel, NCC ex-Fuel, Customer Deposits float, effective tax rates, and exit multiples simultaneously across all 9 tabs. In our Base Case (60% probability), RCL compounds revenue at 8.0% (FY26–31E) and expands Standalone EBITDA margin to 41.8%, driving a $343.18 blended value (+8.8%). In our Bear Case (20% probability — U.S. recession + Caribbean capacity glut + $1B float unwind + 5% tax creep), FY27E Adjusted EPS drops to $15.40 and valuation compresses to $164.20 (-48.0%). In our Bull Case (20% probability — experiential re-rating + 4%+ yield growth), FY31E EBITDA margin hits 45.2% and value reaches $454.79 (+44.3%).")
    add_chart(doc, "chart_14_scenario_revenue_and_ebitda.png", "Figure 14 — Bear / Base / Bull Scenario Operating & Blended Valuation Outcomes", "RCL Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (WACC, DCF, SENSITIVITIES, COMPS & BLENDED TARGET)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    t3_body = extract_section(task3_text, "## 1. EXECUTIVE VALUATION SUMMARY", "## 7. KEY CATALYSTS")
    t3_inline_charts = {
        "Table 4A: Perpetuity Growth": ("chart_28_dcf_sensitivity_heatmap.png",
                                        "Figure 19 — Perpetuity DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g, $/share)",
                                        "RCL Financial Model (`DCF` tab live 5×5 SUMPRODUCT grid); Base = $325.58."),
        "Implied Standalone EV =": ("chart_29_dcf_value_bridge_waterfall.png",
                                    "Figure 20 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($325.58/sh)",
                                    "RCL Financial Model (`DCF` tab, 268.67M diluted shares, $4,290M 50% TUI JV stake)."),
        "Applied Multiple Justification": ("chart_30_comps_margin_vs_multiple.png",
                                           "Figure 21 — Peer Positioning: LTM EBITDA Margin vs. LTM EV/EBITDA (10 Peers + RCL)",
                                           "yfinance as of 2026-11-27 close; RCL standalone metrics from Financial Model."),
    }
    render_markdown_section(doc, t3_body, heading_offset=2, inline_charts=t3_inline_charts)

    # Ensure Charts 28, 29, 30, 31, 32 are ALL explicitly embedded cleanly!
    for key_left, (cfn, ccp, csr) in t3_inline_charts.items():
        add_chart(doc, cfn, ccp, csr)
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 22 — Cruise & Global Experiential Travel Trading Multiples Comparison (EV/EBITDA & Fwd P/E)",
              "yfinance live market data as of 2026-11-27 close; RCL Financial Model (`Comparable Companies` tab).")
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 23 — Royal Caribbean (RCL) Valuation Football Field ($/Share; Current $315.35 vs. Target $343.00)",
              "RCL Financial Model (`Valuation Summary` & `DCF` tabs); white dots indicate Base/Midpoint values.")

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A: COMMITTED SHIP ORDERBOOK & CAPITAL SCHEDULE", level=1)
    ord_hdrs = ["Ship / Class", "Brand", "Shipyard", "Expected Delivery", "Approx. Berths"]
    ord_rows = [
        ["Hero of the Seas (Icon 4)", "Royal Caribbean", "Meyer Turku Oy", "Q3 2027", "5,600"],
        ["Oasis 7 (Unnamed Oasis-Class)", "Royal Caribbean", "Chantiers de l'Atlantique", "Q2 2028", "5,700"],
        ["Icon 5 (Unnamed Icon-Class)", "Royal Caribbean", "Meyer Turku Oy", "Q2 2028", "5,600"],
        ["Celebrity Xcite (Edge-Class)", "Celebrity Cruises", "Chantiers de l'Atlantique", "Q4 2028", "3,250"],
        ["Icon 6 (Unnamed Icon-Class)", "Royal Caribbean", "Meyer Turku Oy", "Q2 2029", "5,600"],
        ["Discovery 1 (Discovery-Class)", "Royal Caribbean", "Chantiers de l'Atlantique", "Q4 2029", "4,300"],
        ["Icon 7 (Unnamed Icon-Class)", "Royal Caribbean", "Meyer Turku Oy", "Q2 2030", "5,600"],
        ["Discovery 2 (Discovery-Class)", "Royal Caribbean", "Chantiers de l'Atlantique", "Q2 2032", "4,300"],
        ["Celebrity River (4 Initial Ships)", "Celebrity Cruises", "TeamCo Shipyard", "Q2 2027 – Q2 2028", "680"],
        ["Mein Schiff (2 Unnamed Ships)", "TUI Cruises (50% JV)", "Fincantieri", "Q1 2031 & Q4 2032", "8,200"],
        ["Total Committed Orderbook", "Global + Partner Brands", "4 European Shipyards", "2027 – 2032", "48,830"],
    ]
    add_styled_table(doc, ord_hdrs, ord_rows, col_aligns=["L", "L", "L", "C", "R"], highlight_rows={10}, font_size=8.2,
                     title="Table A.1 — Royal Caribbean Group Committed Ship Orderbook (as of September 30, 2026)",
                     source="RCL Q3 2026 Form 10-Q (Item 2, p. 33). Aggregate expected cost for Global Brands = $19.4B ($1.5B deposited; $14.95B contractual obligations; $12.9B committed ECA financing).")

    add_heading_styled(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources_list = [
        ("Royal Caribbean Cruises Ltd. FY2025 Form 10-K (filed February 11, 2026)", "https://www.sec.gov/Archives/edgar/data/884887/000088488726000010/rcl-20251231.htm"),
        ("Royal Caribbean Cruises Ltd. Q3 2026 Form 10-Q (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/884887/000088488726000051/rcl-20260930.htm"),
        ("Royal Caribbean Cruises Ltd. Q3 2026 Earnings Release & FY2026 Guidance Form 8-K (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/884887/000088488726000049/rcl-20261027.htm"),
        ("Royal Caribbean Cruises Ltd. Sandals & Beaches Resorts 50% JV Form 8-K (filed September 23, 2026)", "https://www.sec.gov/Archives/edgar/data/884887/000110465926109612/tm2625963d1_8k.htm"),
        ("Royal Caribbean Cruises Ltd. 2026 Proxy Statement Form DEF 14A (filed April 17, 2026)", "https://www.sec.gov/Archives/edgar/data/884887/000088488726000023/rcl-20260417.htm"),
        ("S&P Global Ratings — Royal Caribbean Cruises Ltd. Upgraded to 'BBB' (February 2, 2026)", "https://www.spglobal.com/ratings/en/regulatory/article/-/view/type/HTML/id/3511267"),
        ("Fitch Ratings — Royal Caribbean Cruises Ltd. Affirmed at 'BBB' (June 16, 2026; Upgraded Sep 22, 2025)", "https://www.fitchratings.com/research/corporate-finance/fitch-affirms-royal-caribbean-idr-at-bbb-outlook-stable-16-06-2026"),
    ]
    for idx, (stxt, surl) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3.0)
        rn = p.add_run(f"{idx}. ")
        rn.font.name = "Calibri"; rn.font.size = Pt(9.0); rn.font.bold = True
        add_hyperlink(p, stxt, surl)
    add_body_p(doc, "8. Live market pricing, 5-year daily return histories (RCL, ^GSPC, ^TNX), and 10-peer comparable trading multiples (CCL, NCLH, VIK, MAR, HLT, H, BKNG, EXPE, ABNB, DIS) retrieved via yfinance as of Market Close November 27, 2026.", size=9.0)

    add_heading_styled(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    add_body_p(doc, "DRAFT STATUS NOTICE: This research report is a preliminary internal working draft labeled DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been staged internally within the equity research workspace for human analyst verification and supervisory sign-off and MUST NOT be distributed externally, published, or relied upon as personalized investment advice, a solicitation, or an offer to buy or sell any security.", size=8.8)
    add_body_p(doc, "METHODOLOGY & ASSUMPTION DISCLOSURE: All historical financial figures are extracted directly from Royal Caribbean Cruises Ltd.'s SEC EDGAR filings (FY2023–FY2025 Form 10-K, Q1–Q3 2026 Form 10-Q, Form DEF 14A, and 2026 Form 8-K filings) and verified deterministically against SEC XBRL ground truth. All forward operating projections (FY2026E–FY2031E), scenario parameters, WACC inputs, terminal growth rates, exit multiples, and peer multiple assumptions are explicit analyst estimates tagged [ASSUMPTION] and carry material forecasting risk. GAAP and Non-GAAP metrics are explicitly separated throughout this report and companion Excel model; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow, and RCL's 50% TUI Cruises JV is excluded from standalone Operating EBIT/UFCF and valued separately in the equity bridge to prevent double-counting.", size=8.8)
    add_body_p(doc, "STANDARDIZED RATING DEFINITIONS: Buy (>= +15.0% expected 12-month price return); Hold (-10.0% to +15.0% expected 12-month price return); Sell (<= -10.0% expected 12-month price return).", size=8.8)

    sign_hdrs = ["Lead Covering Analyst", "Supervisory Analyst Review", "Report Date", "Distribution Status"]
    sign_rows = [["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30", "INTERNAL DRAFT ONLY"]]
    add_styled_table(doc, sign_hdrs, sign_rows, col_aligns=["C"]*4, font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()
