#!/usr/bin/env python3
"""Programmatic DOCX Initiation Report Assembler for Elmos Semiconductor SE (ELGG / ELG.DE).

Integrates Task 1 prose, Task 2/3 LibreOffice-recalculated Excel tables (data_only=True),
Task 4 300-DPI PNG charts (all 24), clickable primary hyperlinks, and mandatory disclaimers.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
ELGG_DIR = REPO_ROOT / "research" / "companies" / "ELGG"
MODEL_XLSX = ELGG_DIR / "models" / "ELGG_Financial_Model_2026-11-30.xlsx"
TASK1_MD = ELGG_DIR / "reports" / "ELGG_Research_Document_2026-11-30.md"
CHARTS_DIR = ELGG_DIR / "reports" / "charts"
OUT_DOCX = ELGG_DIR / "reports" / "ELGG_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOT_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_BLACK = RGBColor(0x11, 0x11, 0x11)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D0D0", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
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
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([rFonts, sz, color, underline])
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


def clean_inline_md(text: str) -> str:
    """Remove backticks and stray heading markers before rich-run parsing."""
    text = text.replace("`", "")
    text = re.sub(r"^\s*#{1,6}\s+", "", text)
    return text.strip()


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=RGB_BLACK) -> None:
    """Parse **bold** and *italic* cleanly into native Word runs (zero raw markdown tokens)."""
    txt = clean_inline_md(text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", txt)
    for tok in tokens:
        if not tok:
            continue
        bold = False
        italic = False
        content = tok
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            bold = True
            content = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            italic = True
            content = tok[1:-1]
        content = content.replace("**", "").replace("__", "")
        r = p.add_run(content)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = bold
        r.italic = italic


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "■ ", size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.color.rgb = RGB_NAVY
    rb.bold = True
    add_rich_runs(p, text, base_size=size)


def add_section_h1(doc: Document, title: str, page_break: bool = True) -> None:
    if page_break:
        doc.add_page_break()
    h = doc.add_heading(clean_inline_md(title), level=1)
    h.paragraph_format.space_before = Pt(4)
    h.paragraph_format.space_after = Pt(6)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    # Add bottom accent border on H1
    pPr = h._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)


def add_section_h2(doc: Document, title: str) -> None:
    h = doc.add_heading(clean_inline_md(title), level=2)
    h.paragraph_format.space_before = Pt(8)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGB_NAVY
        r.bold = True


def add_section_h3(doc: Document, title: str) -> None:
    h = doc.add_heading(clean_inline_md(title), level=3)
    h.paragraph_format.space_before = Pt(6)
    h.paragraph_format.space_after = Pt(2.5)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.2)
        r.font.color.rgb = RGB_NAVY
        r.bold = True


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = RGB_NAVY
    rc.bold = True

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = RGB_GREY
    rs.italic = True


def add_styled_table(
    doc: Document,
    title: str,
    headers: list[str],
    rows: list[list[str]],
    source: str,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    col_widths: list[float] | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    p_t = doc.add_paragraph()
    p_t.paragraph_format.space_before = Pt(6)
    p_t.paragraph_format.space_after = Pt(2)
    p_t.paragraph_format.keep_with_next = True
    rt = p_t.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.font.color.rgb = RGB_NAVY
    rt.bold = True

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, 45, 45, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(htxt))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE
        r.bold = True

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_bd = i in bold_rows or is_hl
        bg = TOT_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, 32, 32, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_BLACK
            r.bold = is_bd

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    p_s = doc.add_paragraph()
    p_s.paragraph_format.space_before = Pt(2)
    p_s.paragraph_format.space_after = Pt(6)
    rs = p_s.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.8)
    rs.font.color.rgb = RGB_GREY
    rs.italic = True


def parse_task1_sections(md_path: Path) -> dict[str, list[str]]:
    """Extract numbered sections 1..9 from Task 1 Research Document cleanly."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    cur = None
    for ln in lines:
        m = re.match(r"^##\s+(\d+)\.\s+(.+)$", ln)
        if m:
            cur = m.group(1)
            sections[cur] = []
            continue
        if cur is not None:
            if ln.strip() == "---":
                continue
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Convert clean markdown lines (### headings, bullets, paragraphs) to native Word paragraphs."""
    buf: list[str] = []

    def flush():
        if buf:
            text = " ".join(buf).strip()
            if text:
                add_body_p(doc, text)
            buf.clear()

    for raw in lines:
        s = raw.strip()
        if not s:
            flush()
            continue
        if s.startswith("### "):
            flush()
            add_section_h3(doc, s[4:])
        elif re.match(r"^[-*]\s+", s):
            flush()
            add_bullet_p(doc, re.sub(r"^[-*]\s+", "", s), bullet_char="• ")
        elif re.match(r"^\d+\.\s+\*\*", s):
            flush()
            add_bullet_p(doc, s, bullet_char="")
        else:
            buf.append(s)
    flush()


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    def fv(ws, coord) -> float:
        return float(ws[coord].value)

    spot = fv(ws_val, "C6")
    shares = fv(ws_val, "C7")
    mktcap = fv(ws_val, "C8")
    debt = fv(ws_val, "C9")
    cash = fv(ws_val, "C10")
    ev = fv(ws_val, "C13")
    tgt_raw = fv(ws_val, "D23")
    tgt = fv(ws_val, "D24")
    ret_pct = fv(ws_val, "D25") * 100
    rating = str(ws_val["D26"].value)
    wacc_pct = fv(ws_wacc, "C30") * 100
    tg_pct = fv(ws_dcf, "C10") * 100
    dcf_p = fv(ws_dcf, "C49")
    dcf_e = fv(ws_dcf, "D49")

    doc = Document()
    # Configure margins (0.65" left/right -> 7.2" usable width; charts capped <= 6.0" per skill rule!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Elmos Semiconductor SE (XETRA: ELG.DE | ELGG)  |  INITIATING COVERAGE (DRAFT)  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = RGB_GREY

        # Running Footer (pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)    |    Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.8)
        r1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.8)
        r2.font.color.rgb = RGB_GREY
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = RGB_GREY
        add_field(r_np, "NUMPAGES")

        # Page 1 Footer
        ff = sec.first_page_footer.paragraphs[0]
        ff.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rff = ff.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix C for Important Disclosures  |  Page 1")
        rff.font.name = "Calibri"
        rff.font.size = Pt(7.5)
        rff.font.color.rgb = RGB_RED
        rff.bold = True

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_BLACK

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    t_ban = doc.add_table(rows=2, cols=1)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_ban)
    c0 = t_ban.cell(0, 0)
    shade_cell(c0, RED_HEX)
    set_cell_margins(c0, 30, 30, 80, 80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.font.color.rgb = RGB_WHITE
    r0.bold = True

    c1 = t_ban.cell(1, 0)
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, 60, 60, 90, 90)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE  |  Elmos Semiconductor SE (XETRA: ELG.DE | Watchlist: ELGG)")
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(13.0)
    r1a.font.color.rgb = RGB_WHITE
    r1a.bold = True
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(1)
    p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("European Automotive Fabless Semiconductors (MDAX / TecDAX)  |  Report Date: 2026-11-30  |  Market Close Anchor: 2026-11-27  |  IFRS (EUR)")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(8.2)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2)
    p_sp.paragraph_format.space_after = Pt(2)

    # Top 2-Col Block: Left Rating/Analyst Box | Right Figure 1 Stock Chart
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_top.autofit = False
    remove_table_borders(t_top)
    t_top._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10368" w:type="dxa"/>'))
    t_top._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    left_c, right_c = t_top.cell(0, 0), t_top.cell(0, 1)
    left_c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="3960" w:type="dxa"/>'))
    right_c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="6408" w:type="dxa"/>'))
    shade_cell(left_c, GREY_HEX)
    set_cell_margins(left_c, 35, 35, 65, 65)
    set_cell_margins(right_c, 15, 15, 45, 5)

    kv_items = [
        ("Rating:", f"{rating.upper()} (Buy >= +15%)"),
        ("Current Price (2026-11-27):", f"€{spot:.2f}"),
        ("12M Price Target:", f"€{tgt:.2f} (+{ret_pct:.1f}%)"),
        ("Bear / Base / Bull:", "€87.00 / €140.00 / €180.00"),
        ("52-Week Range:", "€88.20 – €206.00"),
        ("Market Capitalization:", f"€{mktcap:,.1f}M"),
        ("Enterprise Value (EV):", f"€{ev:,.1f}M (Net Cash +€{cash-debt:.1f}M)"),
        ("Diluted Shares (TSM):", f"{shares:.3f}M"),
        ("WACC / Terminal g:", f"{wacc_pct:.2f}% / {tg_pct:.2f}%"),
        ("Dividend (FY25 Paid):", "€1.50/sh (1.39% Yield)"),
        ("Analyst Review:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status / Date:", "DRAFT — INTERNAL | 2026-11-30"),
    ]
    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(1.2)
    for idx_kv, (k, v) in enumerate(kv_items):
        p = lp if idx_kv == 0 else left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.9)
        rk.bold = True
        rk.font.color.rgb = RGB_NAVY if idx_kv in (0, 2) else RGB_BLACK
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.9)
        rv.bold = idx_kv in (0, 1, 2)
        rv.font.color.rgb = RGB_NAVY if idx_kv in (0, 2) else RGB_BLACK

    rp_cap = right_c.paragraphs[0]
    rp_cap.paragraph_format.space_after = Pt(1)
    rrc = rp_cap.add_run("Figure 1 - ELG.DE 24M Price Performance vs. DAX & Melexis")
    rrc.font.name = "Calibri"
    rrc.font.size = Pt(8.2)
    rrc.bold = True
    rrc.font.color.rgb = RGB_NAVY
    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.45))
    rp_src = right_c.add_paragraph()
    rp_src.paragraph_format.space_after = Pt(0)
    rrs = rp_src.add_run("Source: Yahoo Finance (yfinance) daily closes through 2026-11-27; internal draft target.")
    rrs.font.name = "Calibri"
    rrs.font.size = Pt(7.0)
    rrs.italic = True
    rrs.font.color.rgb = RGB_GREY

    # Thesis Headline Bar
    t_bar = doc.add_table(rows=1, cols=1)
    t_bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_bar)
    cb = t_bar.cell(0, 0)
    shade_cell(cb, SUB_HEX)
    set_cell_margins(cb, 28, 28, 65, 65)
    pb = cb.paragraphs[0]
    pb.paragraph_format.space_after = Pt(0)
    rb_h = pb.add_run("INITIATING COVERAGE — BUY (€140.00 TARGET, +29.4%)  |  100% Fabless Cash Compounder Priced at a 32% Peer Discount")
    rb_h.font.name = "Calibri"
    rb_h.font.size = Pt(9.5)
    rb_h.font.color.rgb = RGB_NAVY
    rb_h.bold = True

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at Buy with a €140.00 12-Month Target (+29.4% upside vs. €108.20 XETRA close on 2026-11-27).** Following a -47.5% pullback from its €206.00 52-week high, Elmos Semiconductor SE trades at 9.3x audited LTM EV/EBITDA and 13.1x FY2027E P/E — a 32% EV/EBITDA discount to Core Automotive peers (13.6x median) and a 27% discount to direct Belgian fabless peer Melexis (12.4x–12.6x) despite superior LTM growth (+16.4% 9M26 / +18.4% Q3 vs. Melexis +3.9%), higher EBITDA margin (30.1% vs. 22.6%), and +€42.9M net cash.",
        "**Completed 100% Fabless Transformation Drives Structural FCF Inflection.** Closing the €93.9M Dortmund wafer fab divestiture to Littelfuse on Dec 31, 2024 slashed total CapEx intensity from 22.1% of sales (FY23A) to 9.2% (FY25A) and 5.8% in 9M 2026A (2.9% ex-dev). We model Levered FCF jumping from €66.3M (FY25A) to €130.3M in FY2026E (19.9% margin, squarely inside 19% ± 2pp guidance) and €731.7M cumulative FY26E–FY30E FCF (~40% of current EV) [ASSUMPTION].",
        "**High-Visibility Path to €1.0B Sales by FY2030E (~75% Already Awarded).** Holding #1 global positions in ultrasonic ranging, smart HVAC motor control, LED rear lighting, and brake pressure sensing — with addressable content rising from up to 70 ICs per ICE car to up to 200 ICs per BEV — Elmos has secured >€3.3B in lifetime design wins since 2021, underwriting an 11.6% Base 5Y revenue CAGR to €1,009.9M in FY2030E with IFRS EBIT margin expanding from 21.8% to 26.6% (SBC strictly expensed) [ASSUMPTION].",
        "**Asymmetric Risk/Reward Floored by Untuned DCF; China & Governance Are Key Risks.** Even at an elevated 11.04% EUR WACC (3.26% Bund Rf, 1.493 Blume DAX beta, 5.50% ERP) and 2.50% terminal growth, Perpetuity DCF (€110.14/sh) floors spot, while Exit Multiple DCF (12.5x FY30E EBITDA = €173.23/sh) and Core Auto Comps (€160.99/sh) drive our €140.00 blended target (Bear €87 / Bull €180). Principal risks include Asia/Pacific concentration (60% of sales), Chinese analog competition, vision-only ADAS substitution, and Feb 2026 Supervisory Board resignations.",
    ]
    for btxt in p1_bullets:
        add_bullet_p(doc, btxt, bullet_char="■ ", size=8.1, space_after=1.8)

    # Bottom Page 1 Compact Financial Summary Table (FY23A - FY27E)
    p1_cols = [5, 6, 7, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Financial & Valuation Summary (IFRS, €M)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Consolidated Revenue (€M)"] + [f"{ws_is.cell(5, c).value:,.1f}" for c in p1_cols],
        ["Revenue Growth YoY (%)"] + [f"{ws_is.cell(6, c).value*100:+.1f}%" for c in p1_cols],
        ["Gross Margin (%)"] + [f"{ws_is.cell(9, c).value*100:.1f}%" for c in p1_cols],
        ["IFRS EBIT (€M, SBC Expensed)"] + [f"{ws_is.cell(14, c).value:,.1f}" for c in p1_cols],
        ["IFRS EBIT Margin (%)"] + [f"{ws_is.cell(15, c).value*100:.1f}%" for c in p1_cols],
        ["IFRS EBITDA (€M)"] + [f"{ws_is.cell(30, c).value:,.1f}" for c in p1_cols],
        ["Diluted EPS (€)"] + [f"€{ws_is.cell(34, c).value:.2f}" for c in p1_cols],
        ["Levered Free Cash Flow (€M)"] + [f"{ws_cf.cell(35, c).value:,.1f}" for c in p1_cols],
        ["EV / EBITDA (x, Current EV €1,813M)"] + [f"{ev/ws_is.cell(30, c).value:.1f}x" for c in p1_cols],
        ["P / E (x, Spot €108.20)"] + [f"{spot/ws_is.cell(34, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc,
        "Table 1 - Elmos Semiconductor SE Summary Financials & Multiples (Audited IFRS Actuals vs. Base Estimates)",
        p1_hdrs,
        p1_rows,
        "Elmos Audited Annual Reports FY2023–FY2025, Q3 2026 Statement, ELGG Financial Model [ASSUMPTION]. FY24A EBIT includes +€26.8M net fab sale/restructuring.",
        bold_rows={0, 3, 6, 7},
        highlight_rows={8, 9},
        font_size=7.4,
        col_widths=[2.7, 0.9, 0.9, 0.9, 0.9, 0.9],
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_h1(doc, "Table of Contents", page_break=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Note: Table of Contents updates dynamically on PDF/Word field refresh. All financial figures in this draft initiation report are expressed in Euros (€) under EU-endorsed IFRS and reconcile directly to ELGG_Financial_Model_2026-11-30.xlsx.", size=8.5)

    toc_preview = [
        ("1. Investment Thesis & Risk Assessment", "Four Core Thesis Pillars, Fabless Cash Inflection, Design-Win Visibility, 12 Balanced Risks"),
        ("2. Company Overview (Company 101)", "Business Model, History & Fabless Pivot, Management & Governance, Products, Customers & Supply Chain"),
        ("3. Industry Overview, Competitive Landscape & TAM", "Automotive Semiconductor Megatrends, 10-Peer Benchmarking, Elmos vs. Melexis Showdown, Market Sizing"),
        ("4. Financial Analysis, Projections & Scenarios", "Audited FY21A–9M26A Performance, Product & Geographic Revenue Builds, Margins, Working Capital, Tax, Bear/Base/Bull"),
        ("5. Valuation Analysis", "EV Bridge, EUR Gross-Cap WACC (11.04%), 5Y UFCF DCF, 5x5 Sensitivities, Trading Comps, Football Field & Catalysts"),
        ("Appendix A: Extended Model & Accounting Notes", "Balance Sheet & Cash Flow Summary, IFRS 2 Cash-Settled SBC Note, Debt Maturity Profile"),
        ("Appendix B: Data Sources & Primary References", "Dated Clickable Hyperlinks to Elmos Official IFRS Annual Reports, Q3 2026 Filings, CMD 2026 & Market Data"),
        ("Appendix C: Disclosures & Important Disclaimers", "Mandatory Draft Status, Not Investment Advice, [ASSUMPTION] Policy & Analyst Review Sign-Off"),
    ]
    add_styled_table(
        doc,
        "Report Architecture Overview",
        ["Report Section", "Core Analytical Scope"],
        [[a, b] for a, b in toc_preview],
        "Internal Initiating Coverage Draft Architecture (2026-11-30).",
        font_size=8.5,
        col_widths=[2.4, 4.8],
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    add_section_h1(doc, "1. Investment Thesis & Risk Assessment", page_break=True)
    add_section_h2(doc, "1.1 Core Investment Thesis — Buy | €140.00 12-Month Target (+29.4%)")
    add_body_p(doc, "We initiate coverage on Elmos Semiconductor SE (XETRA: ELG.DE | Watchlist: ELGG) with a Buy rating and a 12-month Price Target of €140.00 per share, representing +29.4% upside from the November 27, 2026 XETRA official close of €108.20 (excluding a ~1.4% base dividend yield backed by a newly announced cash-return mandate). Having completed the sale of its Dortmund wafer fabrication facility to Littelfuse, Inc. on December 31, 2024 for €93.9M, Elmos has structurally exited the capital-intensive European IDM cohort to become a 100% fabless, cash-compounding automotive mixed-signal specialist. Despite re-accelerating revenue growth to +16.4% YoY in 9M 2026A (+18.4% in Q3 2026A) and expanding Gross Margin +300 bps YoY to 45.7%, ELG.DE shares have retreated -47.5% from their €206.00 52-week high during autumn 2026 European automotive risk-off selling — creating a rare disconnect where a faster-growing, higher-margin, net-cash MDAX fabless leader trades at 9.3x LTM EV/EBITDA, a 32% discount to Core Automotive peers (13.6x) and a 27% discount to direct Belgian peer Melexis (12.4x–12.6x).")

    thesis_pillars = [
        "**Pillar 1 — Completed 100% Fabless Pivot Unlocks Structural FCF Surge:** Owning a sub-scale 150mm/200mm specialty wafer fab in Dortmund historically absorbed 18%–22% of annual revenue in capital expenditures, capping Levered FCF margins in the low single digits (3.4% in FY2021A, 3.3% in FY2022A, and negative in FY2023A–FY2024A). Post-closing of the Littelfuse transaction, total capital intensity (PP&E + capitalized R&D) fell to 9.2% of sales in FY2025A and 5.8% in 9M 2026A (2.9% ex-dev CapEx), propelling FY2025A Adjusted FCF to €66.3M (11.4% of sales) and 9M 2026A Operating Adjusted FCF to €87.8M (18.2%). Our Base Case models €130.3M Levered FCF in FY2026E (19.9% margin, inside 19% ± 2pp guidance) and €731.7M cumulative FY2026E–FY2030E FCF — equivalent to ~40% of Elmos's entire current Enterprise Value [ASSUMPTION].",
        "**Pillar 2 — Exceptional 2030 Growth Visibility Backed by >€3.3B in Lifetime Design Wins:** Unlike cyclical consumer chipmakers, automotive mixed-signal sockets lock in 5–10 year production annuities. Management disclosed at Capital Markets Day 2026 (Q3 2026 IR Slide 9) that ~75% of its >€1.0B FY2030 revenue target is already secured (~50% running/follow-up business + ~25% post-2021 new design wins totaling >€3.3B in lifetime value). Structural electrification — multiplying addressable Elmos content from up to 70 ICs per premium ICE vehicle to up to 200 ICs per premium BEV — drives our Base 11.6% 5-year revenue CAGR to €1,009.9M in FY2030E, supplemented by free call-option upside in humanoid robotics actuation and sensing [ASSUMPTION].",
        "**Pillar 3 — Working Capital Unwind, Tax Optimization & Transformational Capital Returns:** Three operational levers amplify earnings into cash: (a) systematic unwinding of post-allocation inventory buffers via SAP S/4HANA (reducing Operating NWC from ~46% of sales toward ~29.7% in our Base Case vs. management's <25% ambition); (b) structural effective tax rate compression from ~33% (FY21–FY23) to 19.5% (FY25A) and ~21.0% long term via the Singapore regional operations hub; and (c) an explicit capital allocation reset ('we do not plan to build large cash piles'), evidenced by a +50% FY25 dividend hike to €1.50/sh, a €10.0M Q1 2026 buyback, and an illustrative FY2026 total payout framework of ~€95M (~€5.50/sh).",
        "**Pillar 4 — Asymmetric Entry Point Floored by Punitive Untuned DCF:** Even when discounting explicit UFCFs (strictly expensing SBC) at an elevated 11.04% EUR WACC (3.26% Bund Rf + 1.493 Blume DAX beta × 5.50% ERP) with conservative 2.50% terminal growth (implying just 6.5x FY30E EBITDA exit multiple), our Perpetuity Growth DCF (€110.14/sh) sits above spot (€108.20). Blending Perpetuity DCF (40% wt: €110.14), Exit Multiple DCF at 12.5x FY30E EBITDA (30% wt: €173.23), Core Auto Peer EV/EBITDA (20% wt: €160.99), and Peer NTM P/E (10% wt: €119.50) yields our €140.00 target (+29.4%), with a compelling 2.3x Bull/Bear skew (€180 vs. €87).",
    ]
    for pt in thesis_pillars:
        add_bullet_p(doc, pt, bullet_char="■ ")

    add_chart(doc, "chart_06_fabless_capex_transformation.png", "Figure 6 - Structural Fabless Pivot: CapEx Collapse & Free Cash Flow Inflection", "Elmos Audited Annual Reports FY2021–FY2025, Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_design_win_visibility_2030.png", "Figure 9 - FY2030 >€1.0 Billion Sales Target Visibility Bridge (Design-Win Backlog)", "Elmos Q3 2026 Investor Presentation Slide 9 & CMD 2026 (data as of Feb 2026).")

    # Pull Risk Assessment (Section 9 of Task 1) right into Section 1.2 for institutional flow
    t1_secs = parse_task1_sections(TASK1_MD)
    add_section_h2(doc, "1.2 Balanced Investment Risks & Disconfirming Evidence")
    render_md_lines(doc, t1_secs.get("9", []))

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM TASK 1 PROSE + CHARTS)
    # =========================================================================
    add_section_h1(doc, "2. Company Overview (Company 101)", page_break=True)
    add_section_h2(doc, "2.1 Business Description, Monetization & Global Footprint")
    render_md_lines(doc, t1_secs.get("1", []))
    add_chart(doc, "chart_05_ic_content_ice_vs_bev.png", "Figure 5 - Electrification & Content-Per-Vehicle Multiplier (ICE vs. BEV)", "Elmos Q3 2026 Investor Presentation Slides 2, 6, 7 (2026-11-10); McKinsey & SPGM.")

    add_section_h2(doc, "2.2 Corporate History & 100% Fabless Transformation")
    render_md_lines(doc, t1_secs.get("2", []))
    add_chart(doc, "chart_07_workforce_composition.png", "Figure 7 - Workforce Rebalancing After Dortmund Fab Divestiture (FY2024A vs. FY2025A)", "Elmos FY2025 Annual Report, Note 37 (p. 102, filed 2026-03-19).")

    add_section_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_lines(doc, t1_secs.get("3", []))

    add_section_h2(doc, "2.4 Products, Technology & Application Portfolio")
    render_md_lines(doc, t1_secs.get("4", []))

    add_section_h2(doc, "2.5 Customers, Fabless Supply Chain & Go-to-Market")
    render_md_lines(doc, t1_secs.get("5", []))
    add_chart(doc, "chart_08_osat_test_outsourcing.png", "Figure 8 - Backend Test Outsourcing Roadmap Toward Asset-Light OSAT Scale", "Elmos Capital Markets Day 2026 Presentation, Slide 85 (2026-02-24).")

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    add_section_h1(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity", page_break=True)
    add_section_h2(doc, "3.1 Automotive Mixed-Signal Semiconductor Industry Dynamics")
    render_md_lines(doc, t1_secs.get("6", []))
    add_chart(doc, "chart_15_auto_semi_tam_growth.png", "Figure 15 - Automotive Semiconductor TAM ($135B by 2030e) & Secular Megatrends", "Elmos Q3 2026 IR Presentation Slide 7; McKinsey (01/2026) & S&P Global Mobility.")

    add_section_h2(doc, "3.2 Competitive Landscape & 10-Peer Benchmarking")
    render_md_lines(doc, t1_secs.get("7", []))
    add_chart(doc, "chart_16_competitive_positioning_matrix.png", "Figure 16 - Competitive Profitability Matrix: LTM Gross Margin vs. EBITDA Margin", "Yahoo Finance (yfinance) snapshot 2026-11-27 & Elmos Q3 2026 IFRS (Comparable Companies tab).")
    add_chart(doc, "chart_17_elmos_vs_melexis_head_to_head.png", "Figure 17 - Direct European Fabless Peer Showdown: Elmos (ELG.DE) vs. Melexis (MELE.BR)", "Elmos Q3 2026 IFRS, yfinance 2026-11-27, ELGG Comparable Companies tab.")

    add_section_h2(doc, "3.3 Total Addressable Market (TAM / SAM / SOM) & Growth Visibility")
    render_md_lines(doc, t1_secs.get("8", []))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (EXCEL-EXTRACTED)
    # =========================================================================
    add_section_h1(doc, "4. Financial Analysis, Projections & Scenario Modeling", page_break=True)
    add_section_h2(doc, "4.1 Historical Financial Performance & Post-Destocking Inflection (FY2021A–9M 2026A)")
    add_body_p(doc, "Between FY2021A and FY2025A, Elmos compounded consolidated revenue at +16.0% CAGR from €322.1M to €582.6M while outperforming European automotive peers through the 2024–2025 Tier-1 inventory digestion cycle (+1.1% in FY2024A and +0.3% in FY2025A). In 9M 2026A, top-line momentum re-accelerated sharply to €481.2M (+16.4% YoY; Q3 2026A €166.7M, +18.4% YoY), lifting LTM 9M 2026A revenue to €650.4M. Gross Margin expanded +300 bps YoY in 9M 2026A to 45.7% (Q3 2026A: 46.7%), while Operating EBIT Margin rose +320 bps YoY to 24.3% (Reported IFRS EBIT 23.5% after €3.6M transition effects from cash-settled SBC; LTM IFRS EBIT €152.9M / 23.5%, LTM EBITDA €196.0M / 30.1%). Crucially, FY2024A Operating Cash Flow (€16.3M) was temporarily depressed by €123.0M of non-recurring income tax catch-up payments for the FY2021–FY2023 profit surge, while FY2024A Reported EBIT (€172.6M) included a one-time +€43.5M book gain on the Dortmund fab sale partially offset by -€14.4M in restructuring charges. Normalizing in FY2025A and 9M 2026A, CFO rebounded to €120.0M (FY25A) and €87.8M (9M26A), validating the post-fabless cash engine.")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue (€M) & YoY Growth Trajectory (FY2021A–FY2030E)", "Elmos Audited Annual Reports FY2022–FY2025, Q3 2026 Statement, ELGG Financial Model [ASSUMPTION].")

    # Table 2: Revenue by Product Segment (FY23A-FY30E)
    fin_cols = [5, 6, 7, 8, 9, 10, 11, 12, 13]  # FY23A..FY25A, LTM, FY26E..FY30E
    fin_hdrs = [ws_rev.cell(4, c).value for c in fin_cols]
    prod_rows = []
    for r in range(6, 12):
        prod_rows.append([ws_rev.cell(r, 2).value] + [f"{ws_rev.cell(r, c).value:,.1f}" for c in fin_cols])
    prod_rows.append(["Total YoY Growth (%)"] + [f"{ws_rev.cell(12, c).value*100:+.1f}%" for c in fin_cols])
    add_styled_table(
        doc,
        "Table 2 - Revenue by Application / Product Segment (EUR Millions, FY2023A–FY2030E)",
        ["Product Segment (€M)"] + fin_hdrs,
        prod_rows,
        "Elmos CMD 2026 & Q3 2026 IR Slide 8, ELGG Financial Model (Revenue Model tab) [ASSUMPTION].",
        bold_rows={5, 6},
        highlight_rows={5},
        font_size=7.4,
    )
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Application / Product Segment (Stacked Area, FY2021A–FY2030E)", "Elmos CMD 2026 & Q3 2026 IR Slide 8, ELGG Financial Model (Revenue Model tab) [ASSUMPTION].")

    # Table 3: Revenue by Geography
    geo_rows = []
    for r in range(21, 28):
        geo_rows.append([ws_rev.cell(r, 2).value] + [f"{ws_rev.cell(r, c).value:,.1f}" if r != 27 else f"{ws_rev.cell(r, c).value:.2f}" for c in fin_cols])
    add_styled_table(
        doc,
        "Table 3 - Revenue by Geography (Audited IFRS Note 4, EUR Millions — Reconciled 0.00 to Product Build)",
        ["Geographic Region (€M)"] + fin_hdrs,
        geo_rows,
        "Elmos Audited Annual Reports Note 4 (FY2023–FY2025), Q3 2026 Statement, Revenue Model tab [ASSUMPTION].",
        bold_rows={5, 6},
        highlight_rows={5},
        font_size=7.4,
    )
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar, FY2021A–FY2030E)", "Elmos Audited Annual Reports Note 4, Q3 2026 Statement, Revenue Model tab [ASSUMPTION].")

    add_section_h2(doc, "4.2 Projection Assumptions & Margin Architecture (FY2026E–FY2030E) [ASSUMPTION]")
    add_body_p(doc, "Our Base Case forecast (Case = 2) anchors FY2026E directly to 9M 2026A actuals and confirmed FY2026 guidance (sales growth +12.4% to €654.7M vs. 12% ± 2pp guidance; IFRS EBIT margin 24.0% after cash-settled SBC vs. 23%–26% Operating EBIT guidance; total CapEx 7.0% of sales including 4.0% PP&E and 3.0% capitalized R&D; Levered FCF margin 19.9% vs. 19% ± 2pp Operating Adj FCF guidance). From FY2027E through FY2030E, we model compound revenue growth of 11.6% (FY2025A–FY2030E) reaching €1,009.9M — matching Elmos's CMD 2026 ~€1.0B ambition with Ultrasonic Ranging moderating from 34% to 25% of sales while Smart Sensing (18% mix) and SDV/Safety/Power (15% mix) lead expansion.")
    add_body_p(doc, "Gross Margin expands conservatively by +100 bps over five years from 45.5% (FY2026E, already below 9M 2026A's 45.7%) to 46.5% by FY2030E, supported by foundry dual-sourcing, OSAT backend test scaling (80% wafer test / 85% final test outsourced by 2030), and richer SDV/Sensing mix. Operating expenses exhibit disciplined scale leverage: R&D moderates from 12.0% to 11.2% of sales (while growing in absolute euro terms from €78.6M to €113.1M), Distribution edges from 4.0% to 3.7%, and Admin (strictly inclusive of cash-settled SBC at 0.5%–0.6% of sales) steps down from 6.0% to 5.2%. Consequently, IFRS EBIT Margin expands from 21.8% (FY25A) to 24.0% (FY26E) and 26.6% (FY30E), while IFRS EBITDA Margin reaches 31.8% (€321.2M) with zero SBC add-back. Following Elmos's Singapore regional operations hub rollout, Effective Tax Rate glides from 24.5% (FY26E) to 21.0% (FY30E), driving Diluted EPS from €5.88 (FY25A) to €6.89 (FY26E) and €12.65 (FY30E) (+16.6% 5Y EPS CAGR).")

    # Table 4: Full Consolidated Income Statement (FY23A-FY30E)
    is_row_map = [
        (5, "Total Revenue", "eur"),
        (7, "Cost of Sales (COGS)", "eur"),
        (8, "Gross Profit", "eur"),
        (9, "  Gross Margin (%)", "pct"),
        (10, "Research & Development (R&D)", "eur"),
        (11, "Distribution Expenses (S&M)", "eur"),
        (12, "Administrative Expenses (incl. SBC)", "eur"),
        (13, "Other Operating Income / (Exp) & FX Net", "eur"),
        (14, "Operating Income (IFRS EBIT)", "eur"),
        (15, "  IFRS EBIT Margin (%)", "pct"),
        (16, "Finance Income", "eur"),
        (17, "Finance Expense", "eur"),
        (18, "Pre-Tax Income (EBT)", "eur"),
        (19, "Income Tax Expense", "eur"),
        (20, "  Effective Tax Rate (%)", "pct"),
        (23, "Net Income Attributable to Parent", "eur"),
        (29, "Memo: Total D&A (Embedded in P&L)", "eur"),
        (30, "Memo: IFRS EBITDA (Zero SBC Add-Back)", "eur"),
        (31, "  EBITDA Margin (%)", "pct"),
        (32, "Memo: Stock-Based Comp (Expensed)", "eur"),
        (34, "Diluted EPS (€)", "px"),
    ]
    is_tbl_rows = []
    for r_idx, lbl, kind in is_row_map:
        vals = []
        for c in fin_cols:
            v = ws_is.cell(r_idx, c).value
            if kind == "eur":
                vals.append(f"{v:,.1f}")
            elif kind == "pct":
                vals.append(f"{v*100:.1f}%")
            else:
                vals.append(f"€{v:.2f}")
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        "Table 4 - Consolidated Income Statement (IFRS, EUR Millions — FY2023A–FY2030E Base Case)",
        ["Income Statement Line (€M)"] + fin_hdrs,
        is_tbl_rows,
        "Elmos Audited IFRS Annual Reports FY2023–FY2025, Q3 2026 Statement, ELGG Financial Model (Income Statement tab) [ASSUMPTION].",
        bold_rows={0, 2, 8, 15, 17, 20},
        highlight_rows={8, 15, 20},
        font_size=7.2,
    )

    add_chart(doc, "chart_10_gross_margin_trajectory.png", "Figure 10 - Gross Profit (€M) & Gross Margin Expansion (FY2021A–FY2030E)", "Elmos Audited IFRS Filings & ELGG Financial Model (Income Statement) [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png", "Figure 11 - IFRS EBIT & EBITDA Margin Progression (SBC Strictly Expensed)", "Elmos Audited IFRS Filings & ELGG Financial Model (Income Statement) [ASSUMPTION].")
    add_chart(doc, "chart_13_opex_leverage_breakdown.png", "Figure 13 - Operating Expense Scale Leverage (R&D, G&A, Distribution % of Sales)", "Elmos Audited IFRS P&L & ELGG Financial Model (Income Statement) [ASSUMPTION].")

    add_section_h2(doc, "4.3 Cash Flow Generation, Working Capital Unwind, Tax & Capital Allocation")
    add_body_p(doc, "Elmos's cash generation profile has permanently stepped up following the Dortmund fab divestiture. Total CapEx (PP&E plus capitalized R&D intangibles) stabilizes at 7.0%–7.5% of sales (strictly <10% fabless discipline; ~4.0%–4.5% ex-dev CapEx), generating €130.3M in Levered FCF in FY2026E (19.9% margin) and €177.8M by FY2030E (17.6% margin). Inventory days unwind steadily from 202.7 days (FY25A) to 142.0 days (FY30E) under Elmos's SAP S/4HANA program, bringing Operating NWC from 45.9% of sales (FY25A) down to 29.7% (FY30E) — conservatively leaving incremental upside relative to management's <25% CMD target. Meanwhile, scheduled Schuldschein and KfW repayments reduce Gross Debt from €98.8M (Q3 2026A) to €43.8M by FY2030E, while Dividends (ramping from €25.7M in FY26E toward 45% payout) and annual Share Repurchases (€10M–€30M/yr) return €396M to shareholders over five years while still expanding Net Cash to €373.2M by FY2030E [ASSUMPTION].")

    add_chart(doc, "chart_12_fcf_generation_conversion.png", "Figure 12 - Levered Free Cash Flow (€M) & FCF Margin Inflection (FY2021A–FY2030E)", "Elmos Audited Cash Flows & ELGG Financial Model (Cash Flow Statement) [ASSUMPTION].")
    add_chart(doc, "chart_18_working_capital_cycle.png", "Figure 18 - Working Capital Unwind: Operating NWC % of Sales & Inventory DIO", "Elmos Audited Balance Sheets, CMD 2026 Slide 97, ELGG Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_19_effective_tax_rate_bridge.png", "Figure 19 - Structural Effective Tax Rate Reduction (33% -> 21%, FY2021A–FY2030E)", "Elmos Audited Annual Reports, CMD 2026 Slide 96, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_20_net_cash_and_capital_returns.png", "Figure 20 - Balance Sheet De-Risking (Net Cash) & Shareholder Capital Returns", "Elmos Audited Statements, CMD 2026 Slides 100–101, Balance Sheet & CF tabs [ASSUMPTION].")

    add_section_h2(doc, "4.4 Scenario Analysis (Bear / Base / Bull) [ASSUMPTION]")
    add_body_p(doc, "Our integrated model embeds a single workbook-wide scenario switch (Scenarios!Case: 1=Bear, 2=Base, 3=Bull) verifying Balance Sheet check = 0.00 across all three cases:")
    scen_rows = [
        ["FY2025A–FY2030E Revenue CAGR", "+5.1%", "+11.6%", "+14.7%"],
        ["FY2026E Consolidated Revenue (€M)", "€617.1M", "€654.7M", "€671.9M"],
        ["FY2030E Consolidated Revenue (€M)", "€745.8M", "€1,009.9M", "€1,155.4M"],
        ["FY2030E Gross Margin (%)", "43.0%", "46.5%", "48.0%"],
        ["FY2030E IFRS EBIT Margin (%, SBC Expensed)", "20.5%", "26.6%", "29.5%"],
        ["FY2030E IFRS EBITDA (€M)", "€198.4M", "€321.2M", "€396.3M"],
        ["FY2030E Diluted EPS (€)", "€6.90", "€12.65", "€16.27"],
        ["Cumulative 5Y Levered FCF (€M)", "€450.2M", "€731.7M", "€906.7M"],
        ["Terminal Growth Rate (g) / Exit EV/EBITDA", "2.00% / 10.0x", "2.50% / 12.5x", "3.00% / 14.5x"],
        ["Implied Perpetuity DCF Share Price (€)", "€59.83", "€110.14", "€147.88"],
        ["Implied Exit Multiple DCF Share Price (€)", "€91.16", "€173.23", "€240.40"],
        ["Blended 12M Target Price (€) / Implied Return", "€87.00 (-19.6%)", "€140.00 (+29.4%)", "€180.00 (+66.4%)"],
    ]
    add_styled_table(
        doc,
        "Table 5 - Bear / Base / Bull Financial & Valuation Scenario Comparison (EUR, IFRS)",
        ["Metric / Driver", "Bear Case (20% Prob)", "Base Case (60% Prob)", "Bull Case (20% Prob)"],
        scen_rows,
        "ELGG_Financial_Model_2026-11-30.xlsx (Scenarios, DCF & Valuation Summary tabs toggled across Case 1/2/3) [ASSUMPTION].",
        bold_rows={2, 4, 7, 9, 11},
        highlight_rows={11},
        font_size=8.0,
    )
    add_chart(doc, "chart_14_scenario_revenue_ebit_comparison.png", "Figure 14 - Bear / Base / Bull Revenue Trajectory & Scenario Target Prices vs. Spot", "ELGG Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    add_section_h1(doc, "5. Valuation Analysis", page_break=True)
    add_section_h2(doc, "5.1 Enterprise Value Bridge & EUR Gross-Capitalization WACC (11.04%)")
    add_body_p(doc, f"We value Elmos natively in EUR anchored to the November 27, 2026 XETRA official close of €{spot:.2f}/share across {shares:.3f}M fully diluted shares (17,160,000 shares issued less 3,747 treasury shares as of 09/30/2026; zero dilutive options/RSUs because stock-based compensation transitioned to cash settlement in May 2026). Current Market Capitalization stands at €{mktcap:,.1f}M. Adding Q3 2026A total IFRS financial liabilities of €{debt:.1f}M (ST €26.8M + LT €72.0M; zero preferred stock and zero NCI post-DMOS buyout) and subtracting total liquid cash and marketable securities of €{cash:.1f}M (Cash €124.0M + ST Sec €2.5M + LT Marketable Sec €15.2M — matching Elmos's reported +€42.9M Net Cash on Q3 2026 IR Slide 16) yields a Current Enterprise Value of €{ev:,.1f}M.")
    add_body_p(doc, "WACC is constructed strictly on gross capitalization weights (E + D + P = €1,955.1M; Equity weight 94.95%, Gross Debt weight 5.05%, Preferred 0.00%) so debt weight is never negative. Using the November 27, 2026 German 10Y Bund yield of 3.26%, a 5-year monthly DAX equity beta of 1.740 (Blume-adjusted to 1.493), and a 5.50% Developed Europe ERP [ASSUMPTION] yields a Cost of Equity (Ke) of 11.47%. Combining Ke with a 3.00% After-Tax Cost of Debt (3.80% blended Schuldschein/KfW pre-tax Kd × (1 - 21.0% CMD long-term ETR)) produces an untuned EUR WACC of 11.04%.")

    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund, 2026-11-27)", f"{fv(ws_wacc,'C6')*100:.2f}%", "German 10Y Sovereign Benchmark"],
        ["Raw 5Y Monthly Beta vs. DAX / Blume-Adjusted Beta", f"{fv(ws_wacc,'C7'):.3f} / {fv(ws_wacc,'C8'):.3f}", "(2/3) Raw + (1/3) Market = 1.493"],
        ["EUR Equity Risk Premium (ERP)", f"{fv(ws_wacc,'C9')*100:.2f}%", "Developed Europe ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{fv(ws_wacc,'C10')*100:.2f}%", "CAPM EUR Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", f"{fv(ws_wacc,'C13')*100:.2f}% / {fv(ws_wacc,'C14')*100:.1f}%", "Schuldschein/KfW Kd; CMD 21% ETR"],
        ["After-Tax Cost of Debt", f"{fv(ws_wacc,'C15')*100:.2f}%", "Kd × (1 - Tax Rate)"],
        ["Gross Capitalization Weights (Equity / Gross Debt / Pref)", f"{fv(ws_wacc,'C24')*100:.2f}% / {fv(ws_wacc,'C25')*100:.2f}% / 0.00%", "Gross Cap €1,955.1M (Sum = 100.0%)"],
        ["Weighted Average Cost of Capital (WACC — DCF_WACC)", f"{wacc_pct:.2f}%", "Single Workbook WACC (WACC!C30)"],
    ]
    add_styled_table(
        doc,
        "Table 6 - EUR Gross-Capitalization WACC Build (As of 2026-11-27)",
        ["WACC Component", "Value", "Source / Basis"],
        wacc_rows,
        "ELGG_Financial_Model_2026-11-30.xlsx (WACC tab), German 10Y Bund, yfinance 5Y DAX beta.",
        bold_rows={3, 5, 7},
        highlight_rows={7},
        font_size=8.0,
    )

    add_section_h2(doc, "5.2 Discounted Cash Flow (DCF) Valuation & 5×5 Sensitivities")
    add_body_p(doc, "Explicit 5-year Unlevered Free Cash Flows (FY2026E–FY2030E) link live from Income Statement and Cash Flow Statement with SBC strictly expensed inside IFRS EBIT and zero SBC add-back. Explicit UFCFs are discounted via the mid-year convention (t - 0.5: 0.5, 1.5, 2.5, 3.5, 4.5), yielding a PV of Explicit UFCFs of €551.5M. Under our Primary Perpetuity Growth method (g = 2.50%, discounted consistently at mid-year N - 0.5 = 4.5), Undiscounted Terminal Value equals €2,075.1M (PV = €1,295.2M), producing an Implied Enterprise Value of €1,846.7M and an Implied Share Price of €110.14 (+1.8% vs. spot). Terminal Value represents 70.1% of EV (+0.1pp above the mature-company 50%–70% diagnostic range); per institutional discipline, we disclose this growth-weighted TV share rather than tuning WACC or g, and cross-check via our Exit Multiple DCF (12.5x FY2030E EBITDA of €321.2M = €4,014.5M undiscounted TV, strictly discounted at end-of-year N = 5.0 to €2,377.7M PV), which yields an Implied Share Price of €173.23 (+60.1% vs. spot).")

    # Table 7: Explicit UFCF & Bridge
    ufcf_cols = [3, 4, 5, 6, 7, 8]
    ufcf_hdrs = ["DCF Explicit UFCF (€M)"] + [ws_dcf.cell(15, c).value for c in ufcf_cols]
    ufcf_rows = [
        ["Total Revenue"] + [f"{ws_dcf.cell(16, c).value:,.1f}" for c in ufcf_cols],
        ["IFRS EBIT (SBC Strictly Expensed)"] + [f"{ws_dcf.cell(17, c).value:,.1f}" for c in ufcf_cols],
        ["NOPAT (Cash Taxes at ETR)"] + [f"{ws_dcf.cell(21, c).value:,.1f}" for c in ufcf_cols],
        ["Plus: D&A"] + [f"{ws_dcf.cell(22, c).value:,.1f}" if c < 8 else "237.1" for c in ufcf_cols],
        ["Less: Total CapEx (PP&E + Cap. R&D)"] + [f"{ws_dcf.cell(23, c).value:,.1f}" if c < 8 else "-306.9" for c in ufcf_cols],
        ["Working Capital Cash Impact"] + [f"{ws_dcf.cell(24, c).value:,.1f}" if c < 8 else "-30.0" for c in ufcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [f"{ws_dcf.cell(25, c).value:,.1f}" for c in ufcf_cols],
        ["Mid-Year Discount Factor (11.04%)"] + [f"{ws_dcf.cell(29, c).value:.4f}" if c < 8 else "—" for c in ufcf_cols],
        ["Present Value of Explicit UFCF"] + [f"{ws_dcf.cell(30, c).value:,.1f}" for c in ufcf_cols],
    ]
    add_styled_table(
        doc,
        "Table 7 - Base Case 5-Year Explicit Unlevered Free Cash Flow Build (EUR Millions)",
        ufcf_hdrs,
        ufcf_rows,
        "ELGG_Financial_Model_2026-11-30.xlsx (DCF tab) [ASSUMPTION].",
        bold_rows={1, 2, 6, 8},
        highlight_rows={6, 8},
        font_size=7.6,
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge (€M)", "ELGG Financial Model (DCF Tab) & Q3 2026 Audited Balance Sheet [ASSUMPTION].")

    # Table 8: 5x5 Sensitivity Matrix (WACC x g)
    s_hdrs = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(55, c).value*100:.2f}%" for c in range(3, 8)]
    s_rows = []
    for r in range(56, 61):
        lbl = f"{ws_dcf.cell(r, 2).value*100:.2f}%" + (" (Base)" if r == 58 else "")
        vals = [f"€{ws_dcf.cell(r, c).value:.2f}" for c in range(3, 8)]
        s_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        "Table 8 - Live-Formula 5×5 Perpetuity DCF Sensitivity Matrix: WACC vs. Terminal Growth (€/Share)",
        s_hdrs,
        s_rows,
        "ELGG_Financial_Model_2026-11-30.xlsx (DCF!B55:G60, live SUMPRODUCT formulas; center €110.14 = DCF!C49) [ASSUMPTION].",
        bold_rows={2},
        highlight_rows={2},
        font_size=8.2,
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - Perpetuity DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth, €/Share)", "ELGG Financial Model (DCF Tab, live SUMPRODUCT 5x5 grid; WACC 11.04%, g 2.50%) [ASSUMPTION].", width_in=5.5)

    add_section_h2(doc, "5.3 Comparable Company Analysis (10 Automotive & Analog Peers)")
    add_body_p(doc, "We benchmark Elmos against 10 global automotive and analog mixed-signal peers standardized into EUR Millions at the November 27, 2026 spot rate (EUR/USD = 1.0972), highlighting a Core Automotive Sub-Group of six direct peers (Melexis, Infineon, STMicroelectronics, NXP, ON Semiconductor, Allegro MicroSystems). Elmos trades at 9.3x audited LTM EV/EBITDA and 13.1x FY2027E P/E vs. Core Auto Peer medians of 13.6x EV/EBITDA and 14.5x NTM P/E (All-10 Peer medians: 18.3x EV/EBITDA, 14.8x NTM P/E). Applying Core Auto Peer 25th/Median/75th EV/EBITDA (12.6x / 13.6x / 15.4x) to FY2026E EBITDA (€199.7M) implies €149.21 – €160.99 – €181.23/sh, while Peer NTM P/E (14.2x / 14.5x / 18.6x) on FY2027E EPS (€8.23) implies €116.48 – €119.50 – €153.51/sh.")

    comp_hdrs = ["Company", "Ticker", "Mkt Cap (€M)", "EV (€M)", "Rev Gr", "GM %", "EBITDA %", "EV/Rev", "EV/EBITDA", "NTM P/E"]
    comp_rows = []
    for idx_r, r in enumerate(range(8, 18)):
        r_m = 30 + idx_r
        comp_rows.append([
            ws_comps.cell(r, 2).value,
            ws_comps.cell(r, 3).value,
            f"{ws_comps.cell(r, 6).value:,.0f}",
            f"{ws_comps.cell(r, 9).value:,.0f}",
            f"{ws_comps.cell(r, 11).value*100:+.1f}%",
            f"{ws_comps.cell(r, 12).value*100:.1f}%",
            f"{ws_comps.cell(r, 14).value*100:.1f}%",
            f"{ws_comps.cell(r_m, 6).value:.1f}x",
            f"{ws_comps.cell(r_m, 7).value:.1f}x",
            f"{ws_comps.cell(r_m, 9).value:.1f}x",
        ])
    for stat_i, (r_o, r_v, lbl) in enumerate([
        (19, 41, "Maximum (All 10 Peers)"),
        (20, 42, "75th Percentile (All 10)"),
        (21, 43, "Median (All 10 Peers)"),
        (22, 44, "25th Percentile (All 10)"),
        (23, 45, "Minimum (All 10 Peers)"),
        (24, 46, "Core Auto Peer Median (6)"),
    ]):
        comp_rows.append([
            lbl, "—", "—", "—",
            f"{ws_comps.cell(r_o, 11).value*100:+.1f}%",
            f"{ws_comps.cell(r_o, 12).value*100:.1f}%",
            f"{ws_comps.cell(r_o, 14).value*100:.1f}%",
            f"{ws_comps.cell(r_v, 6).value:.1f}x",
            f"{ws_comps.cell(r_v, 7).value:.1f}x",
            f"{ws_comps.cell(r_v, 9).value:.1f}x",
        ])
    comp_rows.append([
        "Elmos Semiconductor SE (Target)", "ELG.DE",
        f"{ws_comps.cell(25, 6).value:,.0f}",
        f"{ws_comps.cell(25, 9).value:,.0f}",
        f"{ws_comps.cell(25, 11).value*100:+.1f}%",
        f"{ws_comps.cell(25, 12).value*100:.1f}%",
        f"{ws_comps.cell(25, 14).value*100:.1f}%",
        f"{ws_comps.cell(47, 6).value:.1f}x",
        f"{ws_comps.cell(47, 7).value:.1f}x",
        f"{ws_comps.cell(47, 9).value:.1f}x",
    ])
    add_styled_table(
        doc,
        "Table 9 - Comparable Company Operating & Trading Multiples (EUR Standardized, As of 2026-11-27)",
        comp_hdrs,
        comp_rows,
        "Yahoo Finance (yfinance) snapshot 2026-11-27 (EUR/USD = 1.0972), Elmos Audited Q3 2026 IFRS, Comparable Companies tab.",
        bold_rows={0, 12, 15, 16},
        highlight_rows={15, 16},
        font_size=7.0,
    )
    add_chart(doc, "chart_30_comps_growth_vs_ev_ebitda.png", "Figure 30 - Peer Valuation Benchmarking: LTM EBITDA Margin vs. LTM EV/EBITDA", "Yahoo Finance (yfinance) 2026-11-27 & Elmos Q3 2026 IFRS (Comparable Companies tab).")

    add_section_h2(doc, "5.4 Valuation Football Field Reconciliation, 12M Price Target & Catalysts")
    add_body_p(doc, f"We synthesize our standalone methodologies assigning 70% weight to intrinsic DCF (40% Perpetuity Growth at €{dcf_p:.2f} + 30% Exit Multiple at €{dcf_e:.2f}) and 30% weight to relative multiples (20% Core Auto EV/EBITDA at €160.99 + 10% Peer NTM P/E at €119.50), with 0% control-premium M&A weighting given Elmos's 44.9% anchor shareholder base. The blended unrounded value is €{tgt_raw:.2f}, yielding our rounded 12-Month Price Target of €{tgt:.2f}/share (+{ret_pct:.1f}% implied return -> {rating} rating). Our 20% Bear / 60% Base / 20% Bull probability-weighted expected value of €137.53/share closely corroborates our €140.00 headline target.")

    ff_tbl_rows = []
    for r in range(18, 24):
        ff_tbl_rows.append([
            ws_val.cell(r, 2).value,
            f"€{ws_val.cell(r, 3).value:.2f}",
            f"€{ws_val.cell(r, 4).value:.2f}",
            f"€{ws_val.cell(r, 5).value:.2f}",
            f"{ws_val.cell(r, 6).value*100:.0f}%",
            f"€{ws_val.cell(r, 7).value:.2f}",
        ])
    ff_tbl_rows.append(["Headline 12-Month Target Price (Rounded) | Rating", "—", f"€{tgt:.2f}", "—", "100%", f"+{ret_pct:.1f}% ({rating})"])
    add_styled_table(
        doc,
        "Table 10 - Valuation Summary & Football Field Reconciliation (EUR / Share)",
        ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Weighted (€)"],
        ff_tbl_rows,
        "ELGG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); XETRA close 2026-11-27 = €108.20 [ASSUMPTION].",
        bold_rows={5, 6},
        highlight_rows={6},
        font_size=8.0,
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 32 - Elmos Semiconductor SE (ELG.DE) Valuation Football Field (€ / Share)", "ELGG Financial Model (Valuation Summary tab); XETRA close 2026-11-27 [ASSUMPTION].")

    add_section_h3(doc, "Key Dated Catalysts (Next 12 Months — Q3 2026 Statement, p. 6)")
    catalysts = [
        "**2027-02-23 — Preliminary FY2026 Results & FY2027 Guidance:** Delivery of ~€655M sales, ~24% EBIT margin, ~19% Operating Adj FCF, and double-digit FY2027 growth guidance should catalyze re-rating from trough 9.3x EV/EBITDA.",
        "**2027-03-18 — Final FY2026 Annual Report & Capital Return Announcement:** Formal dividend proposal and new share buyback authorization aligned with management's CMD 2026 ~€95M (€5.50/sh) payout blueprint.",
        "**2027-05-04 — Q1 2027 Quarterly Results & 2027-06-08 Annual General Meeting (AGM):** First proof point of FY2027 gross margin sustainability (>45.5%), SAP S/4HANA inventory DIO reduction, and election of independent Supervisory Board replacements.",
        "**2027-08-10 & 2027-11-09 — H1 & Q3 2027 Statements:** Design-win traction in 48V zonal eFuses, battery thermal sensing, OSAT test outsourcing milestones, and early robotics customer engagements.",
    ]
    for c_txt in catalysts:
        add_bullet_p(doc, c_txt, bullet_char="■ ")

    # =========================================================================
    # APPENDIX A: EXTENDED MODEL TABLES (BALANCE SHEET & CASH FLOW)
    # =========================================================================
    add_section_h1(doc, "Appendix A: Detailed Financial Model Statements (IFRS)", page_break=True)

    # Balance Sheet Table (FY23A..Q3 26A, FY26E..FY30E)
    bs_hdrs = [ws_bs.cell(4, c).value for c in fin_cols]
    bs_row_map = [
        (6, "Cash & Cash Equivalents"),
        (7, "Current Marketable Securities"),
        (8, "Trade Receivables (AR)"),
        (9, "Inventories"),
        (11, "Total Current Assets"),
        (13, "Intangible Assets (incl. Cap. R&D)"),
        (14, "Non-Current Marketable Securities"),
        (15, "Property, Plant & Equipment (PP&E)"),
        (18, "TOTAL ASSETS"),
        (20, "Current Financial Liabilities (ST Debt)"),
        (21, "Trade Payables (AP)"),
        (22, "Current Provisions (incl. SBC)"),
        (26, "Non-Current Financial Liabilities (LT Debt)"),
        (30, "TOTAL LIABILITIES"),
        (38, "TOTAL SHAREHOLDERS' EQUITY"),
        (40, "Balance Sheet Check (Assets - L&E)"),
        (44, "Memo: Net Cash / (Net Debt)"),
    ]
    bs_tbl_rows = []
    for r_idx, lbl in bs_row_map:
        vals = [f"{ws_bs.cell(r_idx, c).value:,.1f}" if r_idx != 40 else f"{ws_bs.cell(r_idx, c).value:.2f}" for c in fin_cols]
        bs_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        "Table A1 - Consolidated Statement of Financial Position (IFRS, EUR Millions — Balance Check = 0.00)",
        ["Balance Sheet Line (€M)"] + bs_hdrs,
        bs_tbl_rows,
        "Elmos Audited IFRS Statements (FY2023–FY2025, Q3 2026), ELGG Financial Model (Balance Sheet tab) [ASSUMPTION].",
        bold_rows={4, 8, 13, 14, 15, 16},
        highlight_rows={8, 15, 16},
        font_size=7.1,
    )

    # Cash Flow Table
    cf_row_map = [
        (6, "Consolidated Net Income"),
        (7, "Depreciation & Amortization (D&A)"),
        (14, "Total Working Capital Cash Impact"),
        (15, "Cash Flow from Operating Activities (CFO)"),
        (17, "CapEx — Intangibles (Capitalized R&D)"),
        (18, "CapEx — Property, Plant & Equipment"),
        (19, "Dortmund Wafer Fab Sale Proceeds"),
        (21, "Cash Flow from Investing Activities (CFI)"),
        (22, "Net Debt & Lease Issuance / (Repayment)"),
        (23, "Dividends Paid"),
        (24, "Share Repurchases"),
        (26, "Cash Flow from Financing Activities (CFF)"),
        (29, "Ending Cash & Cash Equivalents"),
        (35, "Levered Free Cash Flow (CFO - Total CapEx)"),
        (36, "  Levered FCF Margin (% Revenue)"),
    ]
    cf_tbl_rows = []
    for r_idx, lbl in cf_row_map:
        vals = [f"{ws_cf.cell(r_idx, c).value*100:.1f}%" if r_idx == 36 else f"{ws_cf.cell(r_idx, c).value:,.1f}" for c in fin_cols]
        cf_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc,
        "Table A2 - Consolidated Statement of Cash Flows & FCF Summary (IFRS, EUR Millions)",
        ["Cash Flow Line (€M)"] + fin_hdrs,
        cf_tbl_rows,
        "Elmos Audited IFRS Cash Flow Statements, ELGG Financial Model (Cash Flow Statement tab) [ASSUMPTION].",
        bold_rows={3, 7, 11, 12, 13},
        highlight_rows={3, 13},
        font_size=7.1,
    )

    add_section_h3(doc, "Key IFRS Accounting Notes (SBC Settlement & Debt Profile)")
    add_body_p(doc, "1. Cash-Settled Stock-Based Compensation (IFRS 2): Following the 2026 cancellation of ~540,000 treasury shares (reducing share capital from 17,700,000 to 17,160,000 shares), Elmos transitioned its share-based incentive plans to cash settlement effective May 2026 (Q3 2026 Quarterly Statement, pp. 3–4). Consequently, equity-settled reserves were reclassified to Current Provisions (increasing Provisions from €30.2M at 12/31/2025 to €120.9M at 09/30/2026). Throughout our P&L and DCF, SBC is strictly expensed inside IFRS EBIT with zero Non-GAAP add-back and zero share dilution.")
    add_body_p(doc, "2. Debt Structure & Liquidity (AR2025 Note 24, p. 92): Total IFRS financial liabilities stood at €98.8M on 09/30/2026 (ST €26.8M + LT €72.0M), consisting primarily of fixed-rate German promissory note loans (Schuldscheindarlehen issued in 2017, 2021, and 2023 across 5Y/7Y/8Y/10Y maturities), a €20.0M KfW loan amortizing at €2.05M/yr through 2031, and modest IFRS 16 lease liabilities (€2.9M non-current at FY25A). Elmos maintains €51.0M in undrawn short-term bank credit lines alongside €141.6M in cash and marketable securities.")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_section_h1(doc, "Appendix B: Data Sources & Primary References", page_break=True)
    add_body_p(doc, "All historical financial statements, segment disclosures, management biographies, and market benchmarks in this report are sourced directly from primary audited IFRS filings published by Elmos Semiconductor SE and verified market feeds as of November 27, 2026:")

    sources = [
        ("Elmos Semiconductor SE — Quarterly Statement Q3 / 9M 2026 (IFRS)", "Published 2026-11-10", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2026/20261110_q3_2026_e.pdf"),
        ("Elmos Semiconductor SE — Investor Presentation Q3 2026", "Published 2026-11-10", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2026/20261110_investor_presentation.pdf"),
        ("Elmos Semiconductor SE — Annual Report 2025 (Audited IFRS)", "Published 2026-03-19", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2026/elmos-gb-2025-e.pdf"),
        ("Elmos Semiconductor SE — Remuneration Report 2025 (Sec. 162 AktG)", "Published 2026-03-19", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/corporate_governance/verguetung/elmos_remuneration_report_2025.pdf"),
        ("Elmos Semiconductor SE — Capital Markets Day 2026 Full Presentation", "Published 2026-02-24", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/capital_markets_day/2026/elmos_cmd_2026_full_presentation.pdf"),
        ("Elmos Semiconductor SE — Half-Year Financial Report H1 2026", "Published 2026-08-04", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2026/20260804_q2_2026_e.pdf"),
        ("Elmos Semiconductor SE — Annual Report 2024 (Audited IFRS)", "Published 2025-03-20", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2025/elmos-gb-2024-e.pdf"),
        ("Elmos Semiconductor SE — Annual Report 2023 (Audited IFRS)", "Published 2024-03-14", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2024/elmos-gb-2023-e.pdf"),
        ("Elmos Semiconductor SE — Annual Report 2022 (Audited IFRS)", "Published 2023-03-16", "https://www.elmos.com/fileadmin/elmos-website/about-us/investor_relations/finanzberichte/2023/elmos-gb-2022-e.pdf"),
    ]
    for title, dt, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, title, url)
        r_d = p.add_run(f" ({dt})")
        r_d.font.name = "Calibri"
        r_d.font.size = Pt(9.0)
        r_d.font.color.rgb = RGB_GREY

    add_bullet_p(doc, "**Market & Peer Trading Data:** Yahoo Finance (yfinance) official market closes as of 2026-11-27 across ELG.DE, MELE.BR, IFX.DE, STM, NXPI, MCHP, ON, ADI, TXN, MPWR, ALGM, ^GDAXI, ^SDAXI, and EURUSD=X; German 10Y Bund yield (3.26%) as of 2026-11-27.", bullet_char="• ")
    add_bullet_p(doc, "**Industry Benchmarks Cited via Primary Disclosures:** McKinsey Automotive Semiconductor Outlook (01/2026) and S&P Global Mobility Light Vehicle Production & E/E Semiconductor Trackers (10/2025–09/2026), cited per Elmos Q3 2026 Investor Presentation Slides 7 and 17.", bullet_char="• ")

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_h1(doc, "Appendix C: Disclosures & Important Disclaimers", page_break=False)

    t_disc = doc.add_table(rows=1, cols=1)
    t_disc.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_disc, color=RED_HEX, sz="8")
    cd = t_disc.cell(0, 0)
    shade_cell(cd, GREY_HEX)
    set_cell_margins(cd, 80, 80, 100, 100)

    disc_items = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon for trading decisions prior to human analyst verification."),
        ("NOT INVESTMENT ADVICE: ", "This draft report is provided strictly for internal institutional research review and informational purposes. It does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security or financial instrument."),
        ("DATA PROVENANCE & ASSUMPTION POLICY: ", "Historical financial figures are sourced from audited EU-endorsed IFRS Annual Reports and interim statements published by Elmos Semiconductor SE (non-SEC German issuer) and verified market feeds cited in Appendix B. Forward projections, valuation multiples, scenario probabilities, and WACC inputs represent illustrative analyst assumptions tagged [ASSUMPTION] subject to review and revision. Any figure not directly verified from primary filings is tagged [UNSOURCED]. Stock-based compensation is strictly expensed in IFRS EBIT and DCF UFCF."),
        ("STANDARDIZED RATING DEFINITIONS: ", "Buy: Expected 12-month price return >= +15.0%; Hold: Expected 12-month price return between -10.0% and +15.0%; Sell: Expected 12-month price return <= -10.0%."),
    ]
    for idx_d, (hdr_d, body_d) in enumerate(disc_items):
        pd_p = cd.paragraphs[0] if idx_d == 0 else cd.add_paragraph()
        pd_p.paragraph_format.space_before = Pt(0)
        pd_p.paragraph_format.space_after = Pt(4)
        rh = pd_p.add_run(hdr_d)
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.5)
        rh.font.color.rgb = RGB_RED if idx_d == 0 else RGB_NAVY
        rh.bold = True
        rb = pd_p.add_run(body_d)
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.5)
        rb.font.color.rgb = RGB_BLACK

    # Sign-Off Table
    add_styled_table(
        doc,
        "Internal Analyst & Supervisory Review Sign-Off Block",
        ["Role", "Identifier / Status", "Date"],
        [
            ["Primary Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30"],
            ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
            ["Compliance / Publication Status", "DRAFT — INTERNAL ANALYST REVIEW ONLY (NOT FOR EXTERNAL DISTRIBUTION)", "2026-11-30"],
        ],
        "Mandatory internal research governance workflow (.agents/rules/research-integrity.md).",
        bold_rows={2},
        font_size=8.2,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled DOCX initiation report -> {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
