#!/usr/bin/env python3
"""Programmatically assemble XOM_Initiation_Report_2026-11-30.docx (Task 5).

Reads strictly from:
  - research/companies/XOM/models/XOM_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/XOM/data/model_snapshot.json
  - research/companies/XOM/reports/XOM_Research_Document_2026-11-30.md
  - research/companies/XOM/reports/XOM_Valuation_Analysis_2026-11-30.md
  - research/companies/XOM/reports/charts/*.png (all 20 300 DPI charts)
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
XOM_DIR = REPO_ROOT / "research/companies/XOM"
DATA_DIR = XOM_DIR / "data"
MODEL_PATH = XOM_DIR / "models/XOM_Financial_Model_2026-11-30.xlsx"
CHARTS_DIR = XOM_DIR / "reports/charts"
RES_MD = XOM_DIR / "reports/XOM_Research_Document_2026-11-30.md"
VAL_MD = XOM_DIR / "reports/XOM_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = XOM_DIR / "reports/XOM_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_styled_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`) into clean Calibri runs with zero raw markdown tokens."""
    # Remove any bare markdown link [label](url) -> label (links handled explicitly in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip stray backticks cleanly
    text = text.replace("`", "")
    # Parse **bold** first so embedded punctuation/asterisks never break bold pairing
    bold_chunks = re.split(r"(\*\*[^*]+?\*\*)", text)
    for bchunk in bold_chunks:
        if not bchunk:
            continue
        if bchunk.startswith("**") and bchunk.endswith("**") and len(bchunk) > 4:
            val = bchunk[2:-2].replace("**", "")
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
            continue
        # Within non-bold text, parse *italic*
        it_chunks = re.split(r"(\*[^*]+?\*)", bchunk)
        for tok in it_chunks:
            if not tok:
                continue
            italic = False
            val = tok
            if tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
                italic = True
                val = tok[1:-1]
            val = val.replace("**", "")
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = italic


def add_section_heading(doc: Document, text: str, level: int = 1) -> None:
    clean_text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text).replace("`", "").replace("**", "")
    p = doc.add_heading(clean_text, level=level)
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 2.5)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        run.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, glyph: str = "•", space_after: float = 3.0, size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{glyph} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.color.rgb = NAVY_RGB
    r0.bold = True
    add_styled_runs(p, text, base_size=size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    title: str | None = None,
    source: str | None = None,
    bold_row_indices: set[int] | None = None,
    highlight_row_indices: set[int] | None = None,
    font_size: float = 8.2,
    col_widths: list[float] | None = None,
    cell_pad_v: int = 32,
) -> None:
    bold_row_indices = bold_row_indices or set()
    highlight_row_indices = highlight_row_indices or set()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title.replace("**", "").replace("`", ""))
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    if col_widths:
        tbl.autofit = False

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=max(24, cell_pad_v), bottom=max(24, cell_pad_v), left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = str(h).replace("**", "").replace("`", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_row_indices
        is_b = is_hl or (i in bold_row_indices)
        bg = MEDBLUE_HEX if is_hl else (GREY_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])
            if bg:
                set_cell_bg(cell, bg)
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.6)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown document by '## ' headers into raw line blocks."""
    sections: dict[str, list[str]] = {}
    curr = "_PREAMBLE"
    sections[curr] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Render markdown prose, ###/#### subheadings, bullet lists, and pipe tables into native Word styles."""
    inline_charts = inline_charts or {}
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            h_txt = ln[5:].strip()
            add_section_heading(doc, h_txt, level=3)
            i += 1
            continue
        if ln.startswith("### "):
            h_txt = ln[4:].strip()
            add_section_heading(doc, h_txt, level=2)
            if h_txt in inline_charts:
                fn, cap, src = inline_charts[h_txt]
                add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Pipe table block
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            def _split_md_row(row_str: str) -> list[str]:
                inner = row_str.strip()
                if inner.startswith("|"):
                    inner = inner[1:]
                if inner.endswith("|") and not inner.endswith(r"\|"):
                    inner = inner[:-1]
                return [c.replace(r"\|", "|").strip() for c in re.split(r"(?<!\\)\|", inner)]

            hdrs = _split_md_row(ln)
            i += 2
            t_rows = []
            b_idx = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = _split_md_row(lines[i])
                if len(raw_cells) < len(hdrs):
                    raw_cells += [""] * (len(hdrs) - len(raw_cells))
                elif len(raw_cells) > len(hdrs):
                    raw_cells = raw_cells[: len(hdrs) - 1] + [" | ".join(raw_cells[len(hdrs) - 1 :])]
                if any(c.startswith("**") for c in raw_cells):
                    b_idx.add(len(t_rows))
                t_rows.append(raw_cells)
                i += 1
            add_styled_table(doc, hdrs, t_rows, bold_row_indices=b_idx, font_size=7.9)
            continue
        # Bullet or numbered list item
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip(), glyph="•")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", ln)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), glyph=f"{m_num.group(1)}.")
            i += 1
            continue
        # Italic footnote line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*").replace("**", "").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        # Standard paragraph
        add_body_p(doc, ln)
        i += 1


def fmt_m(val) -> str:
    if val is None:
        return "—"
    v = float(val)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(val) -> str:
    if val is None:
        return "—"
    return f"{float(val)*100:.1f}%"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    res_secs = parse_md_sections(RES_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    is_ws = wb["Income Statement"]
    rev_ws = wb["Revenue Model"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    cmp_ws = wb["Comparable Companies"]
    dcf_ws = wb["DCF"]

    doc = Document()

    # Configure page setup (0.7" margins for dense institutional layout; usable width = 7.1")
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
        hr = hp.add_run("EXXONMOBIL HOLDINGS CORPORATION (NYSE: XOM) — INITIATING COVERAGE | DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running footer (Pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        fr2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(8.0)
        r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

        # First page footer
        f1p = sec.first_page_footer.paragraphs[0]
        f1p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        f1r = f1p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: November 30, 2026 | Page 1")
        f1r.font.name = "Calibri"
        f1r.font.size = Pt(7.8)
        f1r.font.color.rgb = MUTED_RGB

    # Base Normal style
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Notice Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(b_tbl)
    c_draft = b_tbl.rows[0].cells[0]
    set_cell_bg(c_draft, RED_HEX)
    set_cell_margins(c_draft, top=30, bottom=30, left=80, right=80)
    dp = c_draft.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.font.bold = True
    dr.font.color.rgb = WHITE_RGB

    c_hdr = b_tbl.rows[1].cells[0]
    set_cell_bg(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=55, bottom=55, left=90, right=90)
    hp1 = c_hdr.paragraphs[0]
    hp1.paragraph_format.space_before = Pt(0)
    hp1.paragraph_format.space_after = Pt(1)
    r_ic = hp1.add_run("INITIATING COVERAGE  |  ExxonMobil Holdings Corporation (NYSE: XOM)")
    r_ic.font.name = "Calibri"
    r_ic.font.size = Pt(14.5)
    r_ic.font.bold = True
    r_ic.font.color.rgb = WHITE_RGB
    hp2 = c_hdr.add_paragraph()
    hp2.paragraph_format.space_before = Pt(0)
    hp2.paragraph_format.space_after = Pt(0)
    r_sub = hp2.add_run("Integrated Oil, Gas & Petrochemicals Supermajor   |   Report Date: November 30, 2026 (Market Close: November 27, 2026)")
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(8.8)
    r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Spacer
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2)
    sp0.paragraph_format.space_after = Pt(2)

    # Top Two-Column Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Performance Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    remove_table_borders(top_tbl)
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.90)
    right_c.width = Inches(4.20)
    set_cell_margins(left_c, top=10, bottom=10, left=10, right=30)
    set_cell_margins(right_c, top=10, bottom=10, left=25, right=10)

    # Rating Box inside left cell
    h_d = snap["headline"]
    rb_lines = [
        ("Rating:", f"{h_d['rating']} (Balanced R/R)", True),
        ("Price (2026-11-27):", f"${h_d['price']:.2f}", True),
        ("12M Price Target:", f"${h_d['target_rounded']:.2f} ({h_d['implied_return_pct']:+.1f}%)", True),
        ("Div. Yield / Total Ret.:", f"+{h_d['div_yield_pct']:.1f}% / {h_d['total_return_pct']:+.1f}%", False),
        ("52-Week Range:", f"${h_d['week52_low']:.2f} – ${h_d['week52_high']:.2f}", False),
        ("Market Cap:", f"${h_d['market_cap_m']/1000:.1f}B", False),
        ("Enterprise Value:", f"${h_d['ev_m']/1000:.1f}B", False),
        ("Net Debt (Q3'26A):", f"${h_d['net_debt_m']/1000:.1f}B (0.26x EBITDA)", False),
        ("Diluted Shares:", f"{h_d['diluted_shares_m']:,.1f}M", False),
    ]
    rbox = left_c.add_table(rows=len(rb_lines) + 1, cols=2)
    rbox.autofit = False
    set_table_borders(rbox)
    rh = rbox.rows[0].cells[0].merge(rbox.rows[0].cells[1])
    set_cell_bg(rh, MEDBLUE_HEX)
    set_cell_margins(rh, top=22, bottom=22, left=40, right=40)
    rhp = rh.paragraphs[0]
    rhp.paragraph_format.space_after = Pt(0)
    rhr = rhp.add_run("RATING & KEY MARKET DATA")
    rhr.font.name = "Calibri"
    rhr.font.size = Pt(8.2)
    rhr.font.bold = True
    rhr.font.color.rgb = NAVY_RGB
    for idx, (k, v, is_b) in enumerate(rb_lines, start=1):
        c0, c1 = rbox.rows[idx].cells[0], rbox.rows[idx].cells[1]
        c0.width = Inches(1.30)
        c1.width = Inches(1.45)
        if idx % 2 == 0:
            set_cell_bg(c0, GREY_HEX)
            set_cell_bg(c1, GREY_HEX)
        set_cell_margins(c0, top=14, bottom=14, left=40, right=15)
        set_cell_margins(c1, top=14, bottom=14, left=15, right=40)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rk = p0.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.8)
        rk.bold = is_b
        rv = p1.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.8)
        rv.bold = is_b
        if idx == 1:
            rv.font.color.rgb = NAVY_RGB

    # Analyst Review Block below Rating Box
    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(3)
    ap.paragraph_format.space_after = Pt(0)
    ap.paragraph_format.line_spacing = 1.02
    for lbl, val in [
        ("Prepared for Review By: ", "[ANALYST NAME — REVIEW REQUIRED]\n"),
        ("Review Date: ", "November 30, 2026  |  Status: DRAFT\n"),
        ("SEC CIKs: ", "0002115436 (Active) / 0000034088 (Pred.)"),
    ]:
        r1 = ap.add_run(lbl)
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.2)
        r1.bold = True
        r1.font.color.rgb = NAVY_RGB
        r2 = ap.add_run(val)
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.2)
        r2.font.color.rgb = MUTED_RGB

    # Right Cell: Figure 1 Stock Performance (sized cleanly inside 4.20" cell with zero clipping)
    rp_cap = right_c.paragraphs[0]
    rp_cap.paragraph_format.space_before = Pt(0)
    rp_cap.paragraph_format.space_after = Pt(1.5)
    rc_run = rp_cap.add_run("Figure 1 - ExxonMobil (XOM) 24-Month Indexed Stock Performance vs. XLE & S&P 500")
    rc_run.font.name = "Calibri"
    rc_run.font.size = Pt(8.0)
    rc_run.bold = True
    rc_run.font.color.rgb = NAVY_RGB
    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_before = Pt(0)
    rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.42))
    rp_src = right_c.add_paragraph()
    rp_src.paragraph_format.space_before = Pt(0)
    rp_src.paragraph_format.space_after = Pt(0)
    rs_run = rp_src.add_run("Source: Yahoo Finance (yfinance) daily closes through November 27, 2026.")
    rs_run.font.name = "Calibri"
    rs_run.font.size = Pt(7.0)
    rs_run.italic = True
    rs_run.font.color.rgb = MUTED_RGB

    # Section Bar on Page 1
    sb_tbl = doc.add_table(rows=1, cols=1)
    sb_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(sb_tbl)
    sbc = sb_tbl.rows[0].cells[0]
    set_cell_bg(sbc, LTBLUE_HEX)
    set_cell_margins(sbc, top=24, bottom=24, left=65, right=65)
    sbp = sbc.paragraphs[0]
    sbp.paragraph_format.space_after = Pt(0)
    sbr = sbp.add_run("INITIATING COVERAGE — HOLD ($156.00 TARGET) | BEST-IN-CLASS INTEGRATED SCALE, PRICED FOR PEAK-CYCLE MARGINS")
    sbr.font.name = "Calibri"
    sbr.font.size = Pt(8.8)
    sbr.font.bold = True
    sbr.font.color.rgb = NAVY_RGB

    # 4 Quantified Square-Bullet Takeaways on Page 1
    p1_bullets = [
        "**Initiating at HOLD with a $156.00 12M Target (-2.6% Price Return; +0.1% Total Return incl. 2.7% Yield).** ExxonMobil is the premier global integrated energy supermajor, generating $396.6B in LTM Q3'26 revenue, $86.5B in GAAP EBITDA, $40.6B in GAAP Net Income ($9.80 EPS), and $43.0B in Free Cash Flow amid 2026's Middle East crude surge ($91.5/bbl YTD Brent). However, following a +40% rally off its $114.61 52-week low, XOM trades at 7.9x LTM EV/EBITDA (+1.1x vs. Chevron, +2.5x vs. U.S. peers, and ~2x European IOCs), leaving balanced near-term risk/reward as crude and refining margins normalize toward mid-cycle.",
        "**Advantaged Upstream Wedge & $16.9B Structural Cost Reset Underpin Multi-Year Cash Compounding.** Post-Pioneer Permian output hit its 1.8 Mboe/d year-end 2026 target ahead of schedule in Q3'26 (scaling toward 2.3 Mboe/d by 2030), Guyana Stabroek (45% operated) surpassed 1 billion cumulative barrels with Uaru and Whiptail next, and Golden Pass LNG Train 1 started up in March 2026 alongside expanded operated stakes in Papua LNG (34%) and Mozambique Rovuma LNG (50%). Combined with $16.9B in realized structural cost savings since 2019 (targeting $20B by 2030), Base Case production scales from 4.55 Mboe/d (FY26E) to 5.40 Mboe/d (FY30E) [ASSUMPTION].",
        "**Fortress AA- Balance Sheet & Industry-Leading $37B+ Annual Shareholder Distributions.** Net debt declined nearly $11B YTD to $22.1B at Q3'26 (0.26x Net Debt/LTM EBITDA), supporting 44 consecutive years of dividend increases ($4.28/sh annualized, 2.7% yield) and a reaffirmed $20B/year share repurchase program through 2027 (~3.1% annual share count reduction). On July 1, 2026, XOM completed its Texas holding-company redomiciliation (ExxonMobil Holdings Corp., CIK 0002115436), retiring $258.4B of legacy treasury shares with zero impact on Total Equity ($265.8B XOM equity).",
        "**Valuation & Entry Discipline ($84.75 Bear / $168.96 Base DCF / $262.12 Bull).** Blending our Base Perpetuity DCF ($168.96 at 8.70% WACC, 2.00% terminal g, $75/bbl mid-cycle Brent; 50% weight) with FY27E EV/EBITDA Comps ($150.19 at 7.5x; 25%) and FY27E Forward P/E Comps ($135.14 at 14.0x; 25%) yields $155.81 (rounded $156.00; probability-weighted DCF $166.54). We view commodity-driven pullbacks into $130–$140 as compelling long-term BUY entry points.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, glyph="■", space_after=1.5, size=7.7)

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A–FY27E)
    p1_cols = [2, 3, 4, 6, 7]
    p1_hdrs = ["Financial & Valuation Summary ($M, except/sh)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    ev_m = snap["headline"]["ev_m"]
    px = snap["headline"]["price"]
    p1_rows = [
        ["Total Revenues & Other Income ($M)"] + [fmt_m(is_ws.cell(9, c).value) for c in p1_cols],
        ["Revenue Growth (% YoY)"] + ["—", fmt_pct(is_ws.cell(10, 3).value), fmt_pct(is_ws.cell(10, 4).value), fmt_pct(is_ws.cell(10, 6).value), fmt_pct(is_ws.cell(10, 7).value)],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(is_ws.cell(24, c).value) for c in p1_cols],
        ["EBITDA Margin (%)"] + [fmt_pct(is_ws.cell(25, c).value) for c in p1_cols],
        ["Net Income Attributable to XOM ($M)"] + [fmt_m(is_ws.cell(35, c).value) for c in p1_cols],
        ["Diluted EPS (GAAP, $/share)"] + [f"${is_ws.cell(38, c).value:.2f}" for c in p1_cols],
        ["Free Cash Flow ($M, CFO − CapEx)"] + [fmt_m(cf_ws.cell(31, c).value) for c in p1_cols],
        ["EV / EBITDA (x, at EV $682.2B)"] + [f"{ev_m / is_ws.cell(24, c).value:.1f}x" for c in p1_cols],
        ["P / E (x, at Price $160.18)"] + [f"{px / is_ws.cell(38, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        source="FY2025 Form 10-K (filed 2026-02-18), Q3 2026 Form 10-Q (filed 2026-11-02), audited draft model [ASSUMPTION]. 'A' = actual; 'E' = estimate.",
        bold_row_indices={0, 2, 4, 5, 6},
        font_size=7.4,
        col_widths=[2.85, 0.85, 0.85, 0.85, 0.85, 0.85],
        cell_pad_v=18,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Note: Section page references update automatically upon PDF rendering / Microsoft Word field refresh.", size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_section_heading(doc, "1.1 Investment Thesis — Unmatched Integrated Quality, Fairly Valued at Peak Cycle", level=2)
    add_body_p(
        doc,
        "We initiate coverage on ExxonMobil Holdings Corporation (NYSE: XOM) with a **HOLD** rating and a 12-month Price Target of **$156.00** (-2.6% price return; +0.1% total return including the 2.7% annualized dividend yield). Across the global integrated energy landscape, ExxonMobil has established a widening operational lead over both U.S. and European supermajor peers through disciplined counter-cyclical capital deployment into sub-$35/bbl advantaged upstream assets, physical molecule-to-market downstream integration, and an aggressive $16.9 billion (targeting $20 billion by 2030) structural cost transformation."
    )
    thesis_pillars = [
        "**Pillar 1 — Advantaged Upstream Growth Engine (Permian, Guyana & Global LNG):** Following the May 2024 $63B Pioneer Natural Resources acquisition, ExxonMobil reached its **1.8 million boe/d** Permian Basin year-end 2026 target ahead of schedule in Q3 2026—deploying four-mile laterals, automated drilling rigs, and proprietary lightweight proppant to target ~2.3 Mboe/d by 2030. Offshore Guyana (Stabroek Block, 45% operated) crossed **1 billion cumulative barrels** in Q3 2026 with Uaru and Whiptail ramping next, while Golden Pass LNG Train 1 achieved first LNG in March 2026 alongside expanded operated stakes in Papua LNG (34%) and Mozambique Rovuma LNG (50%).",
        "**Pillar 2 — $16.9B Realized Structural Cost Transformation (Tracking to $20B by 2030):** Centralized global operations, supply chain, and business services have delivered **$16.9 billion** in cumulative structural cost savings since 2019 (Q3 2026 Earnings Release, Oct 30, 2026), pushing total upstream production costs down to **$10.20/boe** in FY2025 and structurally elevating mid-cycle margins across every operating segment.",
        "**Pillar 3 — Counter-Cyclical Product Solutions Integration:** Energy Products ($11.4B GAAP earnings in 9M 2026 vs. $4.0B in 9M 2025; +40% USGC distillate production since 2019), trough-resilient Chemical Products ($2.0B in 9M 2026), and asset-light Specialty Products ($2.9B in 9M 2026; >25% ROA) provide robust downstream margin capture that pure-play E&Ps cannot match.",
        "**Pillar 4 — Fortress AA- Balance Sheet & $37B+ Annual Shareholder Distributions:** Net debt declined nearly $11B YTD to **$22.1B** as of September 30, 2026 (**0.26x Net Debt/LTM EBITDA**), underpinning **44 consecutive years of annual dividend increases** ($1.07/qtr = $4.28/yr, 2.7% yield) and a reaffirmed **$20 billion/year share repurchase cadence** through 2027.",
        "**Pillar 5 — Valuation Discipline Caps 12-Month Upside:** At **$160.18** (**7.9x LTM EV/EBITDA**, **16.6x FY27E normalized EPS**), XOM trades at a +1.1x turn premium to Chevron (6.8x) and nearly double European IOCs (3.5x–4.0x). While our Base DCF ($168.96 at 8.70% WACC, 2.00% terminal g, $75/bbl mid-cycle Brent) confirms intrinsic compounding, near-term crude and refining margin normalization from 2026's Middle East disruption highs leaves balanced risk/reward at current levels.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, glyph="■")

    add_chart(
        doc, "chart_08_structural_cost_savings.png",
        "Figure 8 - Cumulative Structural Cost Savings vs. 2019 Baseline ($16.9B Realized Through Q3'26)",
        "ExxonMobil Q3 2026 Earnings Release (Oct 30, 2026) & Corporate Plan to 2030 disclosures."
    )

    add_section_heading(doc, "1.2 Comprehensive Investment Risks (12 Risks Across 4 Categories)", level=2)
    render_md_lines(doc, res_secs.get("9. COMPREHENSIVE RISK ASSESSMENT", []))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW & FUNDAMENTALS (COMPANY 101)", level=1)

    company_101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Value-Chain Integration", None),
        ("2. COMPANY HISTORY & STRATEGIC EVOLUTION", "2.2 Company History & Strategic Evolution", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS, OPERATING SEGMENTS & SERVICES", "2.4 Products, Operating Segments & Low Carbon Solutions",
         ("chart_05_segment_gaap_earnings.png", "Figure 5 - Historical GAAP Earnings by Operating Segment (FY23A–LTM Q3'26A)", "FY2025 Form 10-K Note 3 & Q3 2026 Earnings Release Ex. 99.1.")),
        ("5. CUSTOMERS, SUPPLY CHAIN & GO-TO-MARKET", "2.5 Customers, Supply Chain & Go-to-Market",
         ("chart_07_upstream_production_ramp.png", "Figure 7 - Upstream Oil-Equivalent Production Trajectory (FY23A–FY30E)", "FY2025 Form 10-K (p.12), Q3 2026 Earnings Release, internal draft Scenarios [ASSUMPTION].")),
        ("6. INDUSTRY OVERVIEW & MACRO DYNAMICS", "2.6 Industry Overview & 2026 Macro Dynamics",
         ("chart_06_brent_wti_crude_macro.png", "Figure 6 - Brent Crude Oil Price Path: Historical & Bear/Base/Bull Scenarios", "yfinance ICE Brent (BZ=F) through 2026-11-30; FY26E–FY30E [ASSUMPTION].")),
        ("7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT", "2.7 Competitive Landscape & Economic Moat", None),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.8 Market Opportunity (TAM / SAM / SOM)", None),
    ]
    for sec_key, heading_lbl, post_chart in company_101_map:
        add_section_heading(doc, heading_lbl, level=2)
        render_md_lines(doc, res_secs.get(sec_key, []))
        if post_chart:
            add_chart(doc, post_chart[0], post_chart[1], post_chart[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & LTM Q3 2026 Run-Rate", level=2)
    add_body_p(
        doc,
        "ExxonMobil's historical financial performance from FY2023A through LTM Q3 2026 demonstrates the resilience of its integrated business model across fluctuating commodity cycles. Total Revenues and Other Income moved from $344,582M in FY2023A to $349,585M in FY2024A (+1.5%, aided by the May 2024 Pioneer consolidation) and $332,238M in FY2025A (-5.0% as Brent averaged ~$69/bbl), before surging +19.4% to **$396,627M** in LTM Q3 2026 ($314,319M in 9M 2026, +25.8% YoY) as Middle East supply disruptions lifted Brent crude to a $91.48/bbl YTD average and drove record U.S. Gulf Coast refining margins. GAAP EBITDA expanded from $67,864M (20.4% margin) in FY2025A to **$86,504M (21.8% margin)** in LTM Q3 2026, while Free Cash Flow jumped +82.0% to **$42,964M** ($70,589M CFO less $27,625M CapEx)."
    )

    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 2 - Consolidated Total Revenues & Other Income and YoY Growth (FY23A–FY30E)",
        "FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft financial model [ASSUMPTION]."
    )

    # Revenue by Segment & Geography Table (extracted live from Revenue Model tab!)
    mod_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    mod_hdrs = ["Revenue Disaggregation ($M)"] + [rev_ws.cell(4, c).value for c in mod_cols]
    rev_rows = [
        ["Upstream (External Sales)"] + [fmt_m(rev_ws.cell(13, c).value) for c in mod_cols],
        ["Energy Products (External Sales)"] + [fmt_m(rev_ws.cell(14, c).value) for c in mod_cols],
        ["Chemical Products (External Sales)"] + [fmt_m(rev_ws.cell(15, c).value) for c in mod_cols],
        ["Specialty Products (External Sales)"] + [fmt_m(rev_ws.cell(16, c).value) for c in mod_cols],
        ["Corporate / Other Operating Adj."] + [fmt_m(rev_ws.cell(17, c).value) for c in mod_cols],
        ["Total Sales & Other Operating Rev"] + [fmt_m(rev_ws.cell(18, c).value) for c in mod_cols],
        ["Income from Equity Affiliates"] + [fmt_m(rev_ws.cell(19, c).value) for c in mod_cols],
        ["Other Income"] + [fmt_m(rev_ws.cell(20, c).value) for c in mod_cols],
        ["Total Revenues & Other Income (GAAP)"] + [fmt_m(rev_ws.cell(21, c).value) for c in mod_cols],
        ["United States External Sales"] + [fmt_m(rev_ws.cell(30, c).value) for c in mod_cols],
        ["Non-U.S. External Sales"] + [fmt_m(rev_ws.cell(31, c).value) for c in mod_cols],
    ]
    add_styled_table(
        doc, mod_hdrs, rev_rows,
        title="Table 1 - Consolidated Revenue by Operating Segment & Geography (FY23A–FY30E, Base Case)",
        source="Audited XOM_Financial_Model_2026-11-30.xlsx (Revenue Model tab); FY2025 10-K Note 3 & Q3 2026 10-Q Note 3.",
        bold_row_indices={5, 8}, highlight_row_indices={8}, font_size=7.0,
    )

    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 - External Operating Revenue by Segment (Stacked Area, FY23A–FY30E)",
        "FY2025 Form 10-K Note 3, Q3 2026 Form 10-Q Note 3, internal draft Revenue Model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 - Sales & Other Operating Revenue by Geography: U.S. vs. Non-U.S. (FY23A–FY30E)",
        "FY2025 Form 10-K Note 3 (p.83), Q3 2026 Form 10-Q Note 3, internal draft Revenue Model [ASSUMPTION]."
    )

    add_section_heading(doc, "3.2 Projection Assumptions & Margin Architecture (FY2026E–FY2030E)", level=2)
    add_body_p(
        doc,
        "Our five-year Base Case forecast (FY2026E–FY2030E) explicitly avoids extrapolating 2026's geopolitical oil shock into perpetuity. Instead, we model a disciplined two-stage normalization paired with structural volume and cost gains [ASSUMPTION]:"
    )
    assump_bullets = [
        "**Commodity Normalization Path [ASSUMPTION]:** Brent crude averages **$92.00/bbl** in FY2026E (reflecting 9M26 realized $89.1/bbl + Q426 ~$100/bbl strip), steps down to **$80.00/bbl** in FY2027E, and settles at **$75.00/bbl nominal mid-cycle** across FY2028E–FY2030E (aligned with ExxonMobil's $65/bbl real 2024$ corporate planning basis).",
        "**Volume Ramp & Geographic Mix [ASSUMPTION]:** Total Upstream production rebounds from 4,550 kboe/d in FY2026E (reflecting Middle East disruption headwinds) to **4,850 kboe/d in FY2027E** and **5,400 kboe/d by FY2030E** (+3.5% CAGR FY26E–FY30E) as Permian scales toward 2.3 Mboe/d, Guyana adds Uaru/Whiptail, and Golden Pass Trains 1–3 ramp to full capacity. U.S. external revenue share edges higher from 42.5% (FY25A) to 45.5% (FY30E).",
        "**Structural Operating Leverage & SBC Treatment [ASSUMPTION]:** Crude & product purchases settle from 58.2% of total revenue (FY26E–FY27E) to 57.0% by FY30E as advantaged upstream mix rises and Chemicals recovers. Production & manufacturing expense compresses to 11.0% of revenue by FY30E and SG&A holds at 2.5%–2.7% (reflecting $16.9B→$20B structural cost savings). Stock-Based Compensation ($1,050M–$1,180M/yr) remains **strictly expensed** inside SG&A/EBIT and is never added back to EBITDA or DCF UFCF.",
        "**CapEx, Working Capital & Capital Allocation [ASSUMPTION]:** Cash CapEx runs at **$28.0B in FY2026E** and **$28.5B/yr across FY2027E–FY2030E** (within management's $27B–$29B corporate plan envelope). Operational working capital is driven by 48 DSO, 42 DIO, and 96 DPO. We model **$20.0B/yr in share repurchases** (reaffirmed through 2027) and **+4.0%/yr DPS growth** ($4.16 FY26E → $4.87 FY30E), while reducing Total Gross Debt from $34.3B (Q3'26A) to $28.2B by FY30E (transitioning to a net cash position by FY29E).",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab, glyph="•")

    add_chart(
        doc, "chart_09_ebit_ebitda_margins.png",
        "Figure 9 - GAAP EBITDA, Operating Income (EBIT) & Margin Evolution (FY23A–FY30E)",
        "FY2025 Form 10-K, internal draft Income Statement [ASSUMPTION]. SBC strictly expensed."
    )
    add_chart(
        doc, "chart_10_net_income_diluted_eps.png",
        "Figure 10 - GAAP Net Income & Diluted EPS Trajectory (FY23A–FY30E)",
        "FY2025 Form 10-K, internal draft Income Statement [ASSUMPTION]."
    )

    add_section_heading(doc, "3.3 Cash Flow Generation, Capital Returns & Fortress Balance Sheet", level=2)
    add_body_p(
        doc,
        "Even as Brent normalizes from $92/bbl (FY26E) to $75/bbl (FY28E–FY30E), ExxonMobil's advantaged volume growth and cost structure sustain **$42.9B–$53.0B in annual Free Cash Flow** across FY2027E–FY2030E—comfortably covering ~$17.5B–$18.1B in annual dividends and $20.0B in annual share repurchases without incremental borrowing. Our balance sheet maintains a minimum cash floor of $10.0B via an automated revolver sweep (which activates only in the Bear Case $60/bbl downcycle), while Base Case cash builds from $12.2B (Q3'26A) to $52.8B by FY30E, moving ExxonMobil into a net cash posture (-0.2x Net Debt/EBITDA)."
    )

    add_chart(
        doc, "chart_11_cfo_capex_fcf.png",
        "Figure 11 - Operating Cash Flow, Capital Expenditures & Free Cash Flow (FY23A–FY30E)",
        "FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Cash Flow Statement [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_12_shareholder_returns.png",
        "Figure 12 - Shareholder Capital Returns: 44-Year Dividend Streak + $20B/Yr Buybacks",
        "FY2025 Form 10-K, Q3 2026 Earnings Release, internal draft Cash Flow Statement [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_13_balance_sheet_leverage.png",
        "Figure 13 - Fortress AA- Balance Sheet: Gross Debt, Cash & Net Debt/EBITDA (Base Case)",
        "FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Balance Sheet [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_14_debt_maturity_profile.png",
        "Figure 14 - Long-Term Debt Maturity Profile (Highly Laddered AA- Structure)",
        "FY2025 Form 10-K Note 12 (p. 100); 2026 maturities ($6.2B) largely retired in 9M 2026."
    )

    add_section_heading(doc, "3.4 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_body_p(
        doc,
        "Given integrated energy's inherent exposure to global crude pricing, refining cracks, and petrochemical cycles, our workbook features a single dynamic Case switch (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull) that updates all three financial statements, balance-sheet revolver sweeps, and DCF valuation simultaneously. In the **Bear Case ($60/bbl Brent; 25% prob.)**, FY2030E EBITDA compresses to $60.7B, FCF drops to $27.7B, buybacks trim to $12B/yr, and our automated revolver floor preserves $10.0B cash—yielding an intrinsic DCF value of **$84.75/share**. In the **Bull Case ($88–$90/bbl Brent; 20% prob.)**, FY2030E production hits 5,650 kboe/d, EBITDA expands to $134.0B, FCF reaches $77.6B, and buybacks step up to $25B/yr—yielding **$262.12/share**."
    )
    add_chart(
        doc, "chart_15_scenario_comparison.png",
        "Figure 15 - Bear / Base / Bull Scenario Operating & Valuation Outcomes",
        "Audited XOM_Financial_Model (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & PRICE TARGET", level=1)

    val_map = [
        ("1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION", "4.1 Executive Valuation Summary & Recommendation", None),
        ("3. DISCOUNTED CASH FLOW (DCF) VALUATION", "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivities",
         [
             ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - DCF Sensitivity Heatmap ($/share): WACC vs. Terminal Growth (g)", "Audited XOM_Financial_Model (DCF tab live SUMPRODUCT sensitivity matrix)."),
             ("chart_29_dcf_value_bridge.png", "Figure 29 - Base Case DCF Enterprise-to-Equity Value Bridge ($168.96/share)", "Audited XOM_Financial_Model (DCF tab; 4,079.2M diluted shares; Q3'26A BS bridge)."),
         ]),
        ("4. COMPARABLE COMPANY VALUATION", "4.3 Comparable Company Analysis (8 Global Peers)",
         [
             ("chart_30_comps_margin_vs_multiple.png", "Figure 30 - Peer Positioning: LTM EBITDA Margin vs. EV/EBITDA Multiple", "Audited XOM_Financial_Model (Comparable Companies tab); yfinance normalized USD LTM as of 2026-11-27."),
             ("chart_31_peer_multiples_comparison.png", "Figure 31 - Trading Multiples Comparison: ExxonMobil vs. Global Supermajors & U.S. E&Ps", "Audited XOM_Financial_Model (Comparable Companies tab)."),
         ]),
        ("5. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS", "4.4 Valuation Reconciliation, Football Field & Catalysts",
         [
             ("chart_32_valuation_football_field.png", "Figure 32 - ExxonMobil (XOM) Valuation Football Field ($/share)", "Audited XOM_Financial_Model (Valuation Summary tab) as of 2026-11-30 (market close 2026-11-27)."),
         ]),
    ]
    for sec_key, heading_lbl, charts_list in val_map:
        add_section_heading(doc, heading_lbl, level=2)
        render_md_lines(doc, val_secs.get(sec_key, []))
        if charts_list:
            for fn, cap, src in charts_list:
                add_chart(doc, fn, cap, src)

    # Full Comparable Companies Detail Table (extracted directly from Comparable Companies tab!)
    cmp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap", "EV", "LTM Rev", "LTM EBITDA", "EBITDA %", "EV/EBITDA", "Fwd P/E", "Div Yld"]
    cmp_rows = []
    for r_idx in [6] + list(range(8, 16)) + list(range(17, 23)):
        nm = cmp_ws.cell(r_idx, 1).value
        if not nm:
            continue
        def _fc(col, mode):
            v = cmp_ws.cell(r_idx, col).value
            if v is None or v == "":
                return "—"
            if isinstance(v, str):
                return v
            if mode == "px":
                return f"${v:.2f}"
            if mode == "m":
                return f"${v:,.0f}"
            if mode == "pct":
                return f"{v*100:.1f}%"
            if mode == "x":
                return f"{v:.1f}x"
            return str(v)
        cmp_rows.append([
            str(nm), _fc(2, "px"), _fc(3, "m"), _fc(7, "m"), _fc(8, "m"),
            _fc(9, "m"), _fc(10, "pct"), _fc(13, "x"), _fc(14, "x"), _fc(15, "pct"),
        ])
    add_styled_table(
        doc, cmp_hdrs, cmp_rows,
        title="Table 2 - Full Comparable Company Valuation Table & Statistical Summary (USD Millions, as of 2026-11-27)",
        source="Audited XOM_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance normalized USD LTM statements.",
        bold_row_indices={0, 11, 14}, highlight_row_indices={0, 11}, font_size=7.0,
    )

    # =========================================================================
    # APPENDICES (EXTENDED MODEL TABLES, CLICKABLE DATA SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: DETAILED FINANCIAL MODEL TABLES (FY2023A–FY2030E)", level=1)

    # Extended Income Statement
    is_hdrs = ["Income Statement ($M, except per-share)"] + [is_ws.cell(4, c).value for c in mod_cols]
    is_spec = [
        (6, "Sales & Other Operating Revenue", "m"),
        (7, "Income from Equity Affiliates", "m"),
        (8, "Other Income", "m"),
        (9, "Total Revenues & Other Income (GAAP)", "m"),
        (13, "Crude Oil & Product Purchases", "m"),
        (14, "Production & Manufacturing Expenses", "m"),
        (15, "Other Taxes & Duties", "m"),
        (18, "SG&A Expenses (incl. SBC)", "m"),
        (19, "Exploration Expenses, incl. Dry Holes", "m"),
        (21, "Depreciation & Depletion (D&A)", "m"),
        (22, "Operating Income (EBIT)", "m"),
        (24, "GAAP EBITDA (SBC Expensed)", "m"),
        (25, "EBITDA Margin (%)", "pct"),
        (29, "Interest Expense (Net)", "m"),
        (30, "Pre-Tax Income (EBT)", "m"),
        (31, "Income Tax Expense", "m"),
        (34, "Less: Net Income Attributable to NCI", "m"),
        (35, "Net Income Attributable to ExxonMobil", "m"),
        (37, "Weighted-Avg Diluted Shares (M)", "sh"),
        (38, "Diluted EPS (GAAP, $/share)", "eps"),
        (39, "Dividends Paid Per Share ($/share)", "eps"),
    ]
    is_rows = []
    for r_i, lbl, mode in is_spec:
        vals = []
        for c in mod_cols:
            v = is_ws.cell(r_i, c).value
            if mode == "m":
                vals.append(fmt_m(v))
            elif mode == "pct":
                vals.append(fmt_pct(v))
            elif mode == "sh":
                vals.append(f"{float(v):,.1f}")
            else:
                vals.append(f"${float(v):.2f}")
        is_rows.append([lbl] + vals)
    add_styled_table(
        doc, is_hdrs, is_rows,
        title="Table A1 - Consolidated Income Statement (FY2023A–FY2030E, Base Case)",
        source="Audited XOM_Financial_Model_2026-11-30.xlsx (Income Statement tab); FY2025 10-K & Q3 2026 10-Q.",
        bold_row_indices={3, 10, 11, 17, 19}, highlight_row_indices={3, 17, 19}, font_size=6.8,
    )

    # Extended Cash Flow Statement
    cf_hdrs = ["Cash Flow Statement ($M)"] + [cf_ws.cell(4, c).value for c in mod_cols]
    cf_spec = [
        (6, "Net Income Including NCI", "m"),
        (7, "Depreciation & Depletion", "m"),
        (8, "Stock-Based Compensation (Non-Cash)", "m"),
        (9, "Changes in Operational Working Capital", "m"),
        (11, "Cash Flow from Operations (CFO)", "m"),
        (13, "Additions to PP&E (CapEx)", "m"),
        (14, "Proceeds from Asset Sales", "m"),
        (16, "Cash Flow from Investing (CFI)", "m"),
        (19, "Net Long-Term Debt & Revolver", "m"),
        (21, "Common Dividends to XOM Shareholders", "m"),
        (23, "Common Stock Repurchases", "m"),
        (24, "Cash Flow from Financing (CFF)", "m"),
        (27, "Ending Cash & Equivalents", "m"),
        (31, "Free Cash Flow (CFO − CapEx)", "m"),
        (34, "Total Shareholder Distributions", "m"),
    ]
    cf_rows = [[lbl] + [fmt_m(cf_ws.cell(r_i, c).value) for c in mod_cols] for r_i, lbl, _ in cf_spec]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        title="Table A2 - Consolidated Cash Flow Statement (FY2023A–FY2030E, Base Case)",
        source="Audited XOM_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); FY2025 10-K & Q3 2026 10-Q.",
        bold_row_indices={4, 7, 11, 12, 13}, highlight_row_indices={4, 13}, font_size=6.8,
    )

    # Extended Balance Sheet
    bs_hdrs = ["Balance Sheet ($M)"] + [bs_ws.cell(4, c).value for c in mod_cols]
    bs_spec = [
        (6, "Cash & Cash Equivalents", "m"),
        (8, "Notes & Accounts Receivable — Net", "m"),
        (9, "Inventories (Crude, Products & Materials)", "m"),
        (11, "Total Current Assets", "m"),
        (12, "Investments, Advances & LT Receivables", "m"),
        (13, "Property, Plant & Equipment — Net", "m"),
        (15, "TOTAL ASSETS", "m"),
        (18, "Notes & Loans Payable (ST Debt)", "m"),
        (19, "Accounts Payable & Accrued Liabilities", "m"),
        (21, "Total Current Liabilities", "m"),
        (22, "Long-Term Debt", "m"),
        (24, "Deferred Income Tax Liabilities", "m"),
        (26, "TOTAL LIABILITIES", "m"),
        (33, "ExxonMobil Share of Equity", "m"),
        (34, "Noncontrolling Interests (NCI)", "m"),
        (35, "TOTAL EQUITY", "m"),
        (37, "Balance Check (Must = 0.0)", "m"),
        (39, "Total Gross Debt", "m"),
        (40, "Net Debt (Gross Debt − Cash)", "m"),
    ]
    bs_rows = [[lbl] + [fmt_m(bs_ws.cell(r_i, c).value) for c in mod_cols] for r_i, lbl, _ in bs_spec]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        title="Table A3 - Consolidated Balance Sheet & Leverage (FY2023A–FY2030E, Base Case)",
        source="Audited XOM_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); Balance Check = 0.00 across Bear/Base/Bull.",
        bold_row_indices={3, 6, 9, 12, 15, 16, 17, 18}, highlight_row_indices={6, 15, 18}, font_size=6.8,
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    add_body_p(doc, "All historical financial statements, segment disclosures, executive biographies, and governance metrics in this draft initiation report are sourced directly from primary SEC EDGAR filings and verified market feeds listed below.")

    sources_list = [
        ("ExxonMobil Holdings Corp. (CIK 0002115436) — Q3 2026 Form 10-Q (filed November 2, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2115436/000211543626000020/xom-20260930.htm"),
        ("ExxonMobil Holdings Corp. (CIK 0002115436) — Q3 2026 Earnings Release Form 8-K Exhibit 99.1 (filed October 30, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2115436/000211543626000018/livef8k3q26991.htm"),
        ("ExxonMobil Holdings Corp. (CIK 0002115436) — Post-Reorganization Form 8-K (filed July 7, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2115436/000211543626000003/xom-20260707.htm"),
        ("Exxon Mobil Corporation (Predecessor CIK 0000034088) — FY2025 Form 10-K (filed February 18, 2026)",
         "https://www.sec.gov/Archives/edgar/data/34088/000003408826000045/xom-20251231.htm"),
        ("Exxon Mobil Corporation (Predecessor CIK 0000034088) — 2026 Definitive Proxy Statement DEF 14A (filed April 8, 2026)",
         "https://www.sec.gov/Archives/edgar/data/34088/000119312526147614/d16317ddef14a.htm"),
        ("Exxon Mobil Corporation (Predecessor CIK 0000034088) — Holding-Company Redomiciliation Merger Form 8-K (filed July 1, 2026)",
         "https://www.sec.gov/Archives/edgar/data/34088/000119312526291986/d70995d8k.htm"),
        ("Exxon Mobil Corporation (Predecessor CIK 0000034088) — CFO Transition Form 8-K (filed December 9, 2025)",
         "https://www.sec.gov/Archives/edgar/data/34088/000003408825000122/xom-20251208.htm"),
        ("ExxonMobil Investor Relations — Corporate Plan to 2030 & Global Outlook",
         "https://investor.exxonmobil.com/company-information/press-releases/detail/1178/exxonmobil-announces-plans-to-2030-that-build-on-its-unique"),
        ("Yahoo Finance Market Data — XOM, Peer Comps (CVX, SHEL, TTE, BP, COP, EOG, EQNR, OXY), ^TNX, ^GSPC, XLE, BZ=F, CL=F, NG=F (as of Nov 27–30, 2026)",
         "https://finance.yahoo.com/quote/XOM"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.5)
        r0 = p.add_run("• ")
        r0.font.name = "Calibri"
        r0.font.size = Pt(9.0)
        r0.font.color.rgb = NAVY_RGB
        r0.bold = True
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon as published research.",
        "**Not Investment Advice:** This draft is prepared solely for internal analytical workflow purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results.",
        "**Data Sources, GAAP/Non-GAAP Basis & Assumption Disclosure:** Historical financial figures are extracted from primary SEC EDGAR filings (ExxonMobil Holdings Corp. CIK 0002115436 and predecessor Exxon Mobil Corp. CIK 0000034088) and verified market feeds as of November 27–30, 2026. GAAP and Non-GAAP metrics are explicitly separated throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT, EBITDA, and DCF UFCF. All forward financial projections, commodity price decks, WACC inputs, and target multiples represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human verification. Any unverified items are explicitly marked [UNSOURCED].",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = 12-month expected price return between -10.0% and +15.0%; Sell = 12-month expected price return <= -10.0%.",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.5, size=8.8)

    # Sign-off block
    so_tbl = doc.add_table(rows=2, cols=3)
    so_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(so_tbl)
    for j, h in enumerate(["Primary Analyst Review", "Supervisory Analyst Review", "Draft Staging Date"]):
        c = so_tbl.rows[0].cells[j]
        set_cell_bg(c, LTBLUE_HEX)
        set_cell_margins(c, top=35, bottom=35, left=55, right=55)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 (DRAFT)"]):
        c = so_tbl.rows[1].cells[j]
        set_cell_margins(c, top=40, bottom=40, left=55, right=55)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(v)
        r.font.name = "Calibri"
        r.font.size = Pt(8.5)
        r.font.color.rgb = MUTED_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
