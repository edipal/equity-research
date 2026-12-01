#!/usr/bin/env python3
"""
Task 5: Assemble institutional-grade Initiating Coverage Report DOCX for
Lockheed Martin Corporation (NYSE: LMT) from Tasks 1-4 and the recalculated Excel model.
Zero raw markdown tokens; Calibri typography; all 20 300-DPI charts embedded <= 6.0" wide.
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

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/LMT")
MODEL_PATH = BASE / "models" / "LMT_Financial_Model_2026-11-30.xlsx"
RES_MD = BASE / "reports" / "LMT_Research_Document_2026-11-30.md"
VAL_MD = BASE / "reports" / "LMT_Valuation_Analysis_2026-11-30.md"
CHART_DIR = BASE / "reports" / "charts"
OUT_DOCX = BASE / "reports" / "LMT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
GRAY_HEX = "F2F2F2"
GOLD_HEX = "C55A11"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_GOLD = RGBColor(0xC5, 0x5A, 0x11)
RGB_SLATE = RGBColor(0x44, 0x44, 0x44)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_BLACK = RGBColor(0x00, 0x00, 0x00)
RGB_RED = RGBColor(0xB0, 0x00, 0x00)


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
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


def add_hyperlink(paragraph, url: str, text: str, font_size: float = 8.5) -> None:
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
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_page_number_field(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=RGB_BLACK) -> None:
    """Convert inline **bold**, *italic*, and `code` cleanly into Word runs with ZERO raw tokens."""
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **...** first
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    # Strip any stray markdown artifacts
                    clean = sp.replace("**", "").replace("##", "")
                    r = p.add_run(clean)
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_section_bar(doc: Document, title: str, space_before: float = 10) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pShd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>')
    pPr.append(pShd)
    r = p.add_run(f"  {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE


def add_sub_heading(doc: Document, title: str, space_before: float = 7) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", "").replace("**", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body(doc: Document, text: str, space_after: float = 4.0, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, glyph: str = "•", size: float = 9.2, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.1
    rg = p.add_run(f"{glyph} ")
    rg.font.name = "Calibri"
    rg.font.size = Pt(size)
    rg.font.bold = True
    rg.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.bold = True
        rc.font.color.rgb = RGB_NAVY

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
        set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = str(h).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    hi = highlight_rows or set()
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in hi
        bg = TOTAL_HEX if is_hi else (GRAY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_NAVY if is_hi else RGB_BLACK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(1.5)
        ps.paragraph_format.space_after = Pt(4)
        rs = ps.add_run(f"Source: {source.replace('`', '').replace('**', '')}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.3)
        rs.font.italic = True
        rs.font.color.rgb = RGB_SLATE


def add_chart(doc: Document, fig_num: int, fname: str, title: str, source: str, width_in: float = 5.9) -> None:
    p_t = doc.add_paragraph()
    p_t.paragraph_format.space_before = Pt(5)
    p_t.paragraph_format.space_after = Pt(2)
    p_t.paragraph_format.keep_with_next = True
    r = p_t.add_run(f"Figure {fig_num} – {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.2)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHART_DIR / fname), width=Inches(min(width_in, 6.0)))

    p_s = doc.add_paragraph()
    p_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_s.paragraph_format.space_before = Pt(0)
    p_s.paragraph_format.space_after = Pt(5)
    rs = p_s.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.5)
    rs.font.italic = True
    rs.font.color.rgb = RGB_SLATE


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse ## sections from Research Document so Task 1 prose is embedded verbatim cleanly."""
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render markdown paragraphs, ### subheadings, bullets, and pipe tables cleanly to DOCX."""
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Pipe table
        if line.startswith("|"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                hi_set = set()
                for row_str in tbl_lines[2:]:
                    cells = [c.strip() for c in row_str.strip("|").split("|")]
                    if cells and any(k in cells[0] for k in ("Total", "Median", "Blended", "Probability", "Lockheed Martin")):
                        hi_set.add(len(body_rows))
                    body_rows.append(cells)
                add_styled_table(doc, headers, body_rows, right_align_from=1, highlight_rows=hi_set, font_size=7.6)
            continue
        if line.startswith("### "):
            add_sub_heading(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), glyph="•")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            add_bullet(doc, f"**{m_num.group(1)}.** {m_num.group(2)}", glyph="▪")
            i += 1
            continue
        if line.startswith("*") and line.endswith("*") and line.lower().startswith("*source"):
            ps = doc.add_paragraph()
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(4)
            rs = ps.add_run(line.strip("*").replace("`", "").replace("**", ""))
            rs.font.name = "Calibri"
            rs.font.size = Pt(7.8)
            rs.font.italic = True
            rs.font.color.rgb = RGB_SLATE
            i += 1
            continue
        add_body(doc, line)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    if v < 0:
        return f"({abs(v):,.0f})"
    return f"{v:,.0f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):.2f}"


def fmt_x(v) -> str:
    if v is None:
        return "—"
    return f"{float(v):.1f}x"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    cur_px = float(ws_dcf["C6"].value)
    shares = float(ws_dcf["C7"].value)
    mcap = float(ws_dcf["C8"].value)
    gdebt = float(ws_dcf["C9"].value)
    cash_q3 = float(ws_dcf["C12"].value)
    cur_ev = float(ws_dcf["C13"].value)
    wacc_v = float(ws_dcf["C14"].value)
    tg_v = float(ws_dcf["C15"].value)
    exit_m = float(ws_dcf["C16"].value)
    dcf_perp = float(ws_dcf["C50"].value)
    dcf_exit = float(ws_dcf["D50"].value)
    tgt_raw = float(ws_val["B7"].value)
    tgt_rnd = int(round(float(ws_val["B8"].value)))
    imp_ret = float(ws_val["B9"].value)
    div_yld = float(ws_val["E9"].value)
    tot_ret = float(ws_val["B10"].value)
    rating = str(ws_val["B5"].value)

    doc = Document()
    # Page setup: compact institutional 0.50" top/bottom margins -> 7.3" content width (charts <= 6.0")
    for sec in doc.sections:
        sec.top_margin = Inches(0.48)
        sec.bottom_margin = Inches(0.48)
        sec.left_margin = Inches(0.6)
        sec.right_margin = Inches(0.6)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("LOCKHEED MARTIN CORPORATION (NYSE: LMT)  |  INITIATING COVERAGE  |  HOLD ($664 TARGET)  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_SLATE

        # Running footer (pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = RGB_SLATE
        add_page_number_field(fp.add_run())

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
        fr_f1.font.name = "Calibri"
        fr_f1.font.size = Pt(7.5)
        fr_f1.font.italic = True
        fr_f1.font.color.rgb = RGB_RED

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(2)
    pPr = p_draft._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="FCE4D6"/>'))
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.5)
    rd.font.bold = True
    rd.font.color.rgb = RGB_RED

    # Navy Header Banner
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(hdr_tbl)
    c_l, c_r = hdr_tbl.rows[0].cells
    c_l.width, c_r.width = Inches(5.1), Inches(2.2)
    set_cell_shading(c_l, NAVY_HEX)
    set_cell_shading(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=50, bottom=50, left=90, right=50)
    set_cell_margins(c_r, top=50, bottom=50, left=50, right=90)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(0)
    rl1 = pl.add_run("INITIATING COVERAGE\n")
    rl1.font.name, rl1.font.size, rl1.font.bold, rl1.font.color.rgb = "Calibri", Pt(13.5), True, RGB_WHITE
    rl2 = pl.add_run("Lockheed Martin Corporation (NYSE: LMT)  |  Aerospace & Defense")
    rl2.font.name, rl2.font.size, rl2.font.color.rgb = "Calibri", Pt(9.0), RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("November 30, 2026\n")
    rr1.font.name, rr1.font.size, rr1.font.bold, rr1.font.color.rgb = "Calibri", Pt(9.5), True, RGB_WHITE
    rr2 = pr.add_run("Market Data: Nov 27, 2026 Close")
    rr2.font.name, rr2.font.size, rr2.font.color.rgb = "Calibri", Pt(7.8), RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    tl, tr = top_tbl.rows[0].cells
    tl.width, tr.width = Inches(2.75), Inches(4.55)
    set_cell_margins(tl, top=30, bottom=15, left=15, right=45)
    set_cell_margins(tr, top=30, bottom=15, left=30, right=15)

    # Rating box inside left cell
    rbox = tl.add_table(rows=11, cols=2)
    set_table_borders(rbox, color="D9D9D9")
    r_items = [
        ("Rating", f"{rating} (Standardized)"),
        ("Price (2026-11-27)", f"${cur_px:.2f}"),
        ("12M Price Target", f"${tgt_rnd} ({imp_ret*100:+.1f}%)"),
        ("12M Total Return", f"{tot_ret*100:+.1f}% (incl. {div_yld*100:.2f}% div)"),
        ("52-Week Range", "$437.25 – $692.00"),
        ("Diluted Market Cap", f"${mcap/1000:.1f}B ({shares:.1f}M sh)"),
        ("Enterprise Value", f"${cur_ev/1000:.1f}B (Q3 Debt/Cash)"),
        ("Annual Dividend", "$14.40/sh (2.38% yield)"),
        ("Bear / Base / Bull", "$500 / $664 / $818"),
        ("Review Analyst", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Draft Status", "DRAFT — INTERNAL REVIEW ONLY"),
    ]
    for idx, (k, v) in enumerate(r_items):
        row = rbox.rows[idx]
        c0, c1 = row.cells
        c0.width, c1.width = Inches(1.08), Inches(1.58)
        bg = TOTAL_HEX if idx in (0, 2) else (GRAY_HEX if idx >= 9 else ("FFFFFF" if idx % 2 == 0 else "F9FAFC"))
        set_cell_shading(c0, bg)
        set_cell_shading(c1, bg)
        set_cell_margins(c0, top=16, bottom=16, left=30, right=15)
        set_cell_margins(c1, top=16, bottom=16, left=15, right=30)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rk = p0.add_run(k)
        rk.font.name, rk.font.size, rk.font.bold = "Calibri", Pt(7.1), True
        rk.font.color.rgb = RGB_NAVY if idx in (0, 2) else RGB_BLACK
        rv = p1.add_run(v)
        rv.font.name, rv.font.size, rv.font.bold = "Calibri", Pt(7.1), idx in (0, 1, 2, 8)
        rv.font.color.rgb = RGB_GOLD if idx == 0 else (RGB_RED if idx == 10 else RGB_BLACK)

    tl.paragraphs[0].paragraph_format.space_after = Pt(0)
    tl.paragraphs[0].paragraph_format.space_before = Pt(0)

    # Figure 1 in right cell (clean 4.10" fit inside 4.55" column — zero clipping!)
    p_f1t = tr.paragraphs[0]
    p_f1t.paragraph_format.space_before = Pt(0)
    p_f1t.paragraph_format.space_after = Pt(1)
    rf1t = p_f1t.add_run("Figure 1 – Lockheed Martin 24M Price Performance vs. S&P 500 & ITA ETF")
    rf1t.font.name, rf1t.font.size, rf1t.font.bold, rf1t.font.color.rgb = "Calibri", Pt(7.8), True, RGB_NAVY

    p_f1i = tr.add_paragraph()
    p_f1i.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1i.paragraph_format.space_after = Pt(0)
    p_f1i.add_run().add_picture(str(CHART_DIR / "chart_01_stock_performance.png"), width=Inches(3.95))

    # Section Headline Bar on Page 1
    add_section_bar(doc, f"INITIATING COVERAGE — {rating} | $292B BACKLOG & MUNITIONS RAMP BALANCED BY EO 14372 & LOT 20 OVERHANG", space_before=3)

    # 4 Quantified Executive Bullets (tight for Page 1 fit!)
    p1_bullets = [
        "**Initiating at HOLD with $664 Target (+9.6% Upside; +12.0% Total Return).** We initiate coverage on Lockheed Martin (NYSE: LMT) at HOLD following a +30.9% trailing 12-month rally to $605.88 (18.2x FY27E P/E vs. 19.1x core defense median; 12.6x EV/FY27E EBITDA vs. 13.0x median). Our $664 target blends 50% Perpetuity DCF ($697.83 at 7.68% WACC, 2.50% g, EOY t=5.0), 25% EV/FY27E EBITDA comps ($623.34), and 25% FY27E P/E comps ($637.10), matching our $661.71 Bear/Base/Bull expected value.",
        "**Record $292.0B Backlog & MFC Munitions Transformation.** Q3 2026 ending backlog jumped +50.8% YTD to $292.0B (3.69x LTM sales), driven by MFC tripling to $142.5B (8.8x LTM MFC sales) after a $52.5B 7-year PAC-3 MSE award and 4x THAAD expansion framework. We model MFC expanding from 19.3% of FY25A sales to 28.0% by FY30E at 14.1%–14.7% margins [ASSUMPTION], driving consolidated revenue from $75.0B (FY25A) to $102.9B (FY30E, 6.5% CAGR).",
        "**Clean 9M 2026 Execution & $3.45B Ultra Maritime Expansion.** After $3.58B of FY24–FY25 fixed-price reach-forward losses ($1,965M FY24; $1,615M FY25), LMT posted $0 reach-forward charges in 9M 2026, lifting GAAP EBIT +29.4% YoY to $6,985M and raising FY26E EPS guidance to $30.35–$30.75 (model: $30.71) and FCF to $7.8–$8.0B (aided by Section 174 R&D expensing). On Oct 26, 2026, LMT closed its $3.45B all-cash acquisition of Ultra Maritime, expanding RMS undersea warfare.",
        "**EO 14372 Buyback Pause, CapEx Surge & F-35 Lot 20 Keep Us Disciplined.** Following Executive Order 14372 (Jan 7, 2026), LMT executed $0 buybacks in 9M 2026 (vs. $3B–$6B/yr historically) while ramping CapEx +33% YoY to $2.20B (peaking at $2.68B in FY28E [ASSUMPTION]) and maintaining its 24-year dividend growth streak ($14.40/yr). Combined with Q3 2026's F-35 Lot 20 funding shortfall ($16.90B Contract Assets) and FY27 budget/CR risk, upside sits below our +15.0% BUY hurdle.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, glyph="■", size=7.9, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A–FY27E) — concise single-line labels fit 100% on Page 1!
    p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Financial & Valuation Summary ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(8, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["Business Segment Operating Margin (%)"] + [fmt_pct(ws_rev.cell(31, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(14, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M — SBC Expensed)"] + [fmt_m(ws_is.cell(38, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(27, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(35, c).value) for c in p1_cols],
        ["P/E Multiple at Current Price ($605.88)"] + [fmt_x(cur_px / float(ws_is.cell(27, c).value)) for c in p1_cols],
        ["EV / EBITDA at Current EV ($155.1B)"] + [fmt_x(cur_ev / float(ws_is.cell(38, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[3.05, 0.85, 0.85, 0.85, 0.85, 0.85],
        right_align_from=1, highlight_rows={0, 5, 6}, font_size=7.2,
        source="LMT FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Case=2 Base [ASSUMPTION]). GAAP basis throughout.",
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_bar(doc, "TABLE OF CONTENTS", space_before=0)
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet & Executive Summary", "Rating Box, Figure 1, Investment Call, Core Metrics"],
        ["Section 1", "Investment Thesis, Catalysts & Comprehensive Risk Assessment", "4 Core Thesis Pillars, 12 Risks Across 4 Categories"],
        ["Section 2", "Company Overview (Company 101)", "Business Model, History, Management Bios, Products, Customers & GTM"],
        ["Section 3", "Industry Overview, Competitive Landscape & TAM", "Global Rearmament, EO 14372, 8 Defense Peers, TAM/SAM/SOM"],
        ["Section 4", "Financial Analysis, Projection Assumptions & Scenarios", "Historical Performance, FY26E–FY30E Drivers, Bear/Base/Bull"],
        ["Section 5", "Multi-Methodology Valuation Analysis", "WACC, EOY DCF, 5×5 Sensitivity, Core Comps, Football Field"],
        ["Appendix A", "Extended Integrated Financial Model Extracts", "FY2022A–FY2030E Income Statement, Cash Flows & Balance Sheet"],
        ["Appendix B", "Data Sources & Primary Filing References", "SEC EDGAR Hyperlinks, Corporate Releases & Market Feeds"],
        ["Appendix C", "Disclosures & Important Disclaimers (Mandatory)", "Draft Notice, Non-Advice Disclaimer & Review Sign-Off"],
    ]
    add_styled_table(
        doc, ["Section", "Report Chapter", "Key Contents"], toc_rows,
        col_widths=[1.0, 3.0, 3.3], right_align_from=99, font_size=8.5,
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_section_bar(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT")
    add_sub_heading(doc, "Investment Thesis Overview — Munitions Compounder Priced Near Fair Value")
    add_body(
        doc,
        "Lockheed Martin enters FY2027 with the strongest demand visibility in its modern corporate history, underpinned by an all-time record **$291.98 billion backlog** (+50.8% YTD; 3.69x LTM sales) and clean 9M 2026 operating execution ($0 reach-forward losses after $3.58 billion of FY2024–FY2025 charges). Yet equity investing requires weighing fundamental momentum against valuation and capital-allocation friction. After surging **+30.9% over the past 12 months** to $605.88 per share (outperforming the S&P 500 by +26.0% and the ITA Defense ETF by +30.3%), Lockheed Martin trades at 18.20x FY2027E Diluted EPS ($33.30) and 12.62x EV/FY2027E EBITDA—leaving **+9.6% implied upside** to our **$664 blended 12-month target** (+12.0% total return with the 2.38% dividend yield). Because +9.6% sits below our +15.0% BUY threshold amid Executive Order 14372's buyback freeze, elevated munitions CapEx ($2.2B–$2.7B/yr), and F-35 Lot 20 funding friction, we initiate with a disciplined **HOLD** rating.",
    )

    thesis_pillars = [
        "**Pillar 1 — Precision Munitions Supercycle (MFC Backlog Triples to $142.5B):** Seven-year framework agreements to triple PAC-3 MSE interceptor output (~2,000/yr) and quadruple THAAD production propelled Q3 2026 MFC revenue up +24.2% YoY ($4,501M) at a 14.0% operating margin, while a $52.5B multi-year PAC-3 MSE award lifted MFC backlog to $142.52B (48.8% of total backlog, 8.76x LTM MFC sales). As MFC rises from 19.3% of FY25A sales to 28.0% by FY30E [ASSUMPTION], structural portfolio mix shifts toward higher-margin, multi-year fixed-price production.",
        "**Pillar 2 — Clean Execution & Margin Recovery Post-FY24/FY25 Kitchen-Sink Reset:** Following $1,965M of FY24 reach-forward losses and $1,615M in Q2 2025 ($950M Aero classified, $570M RMS CMHP, $95M RMS TUHP), Lockheed recorded $0 reach-forward charges in 9M 2026, driving GAAP operating profit +29.4% YoY to $6,985M (11.9% margin) and lifting FY26E EPS guidance to $30.35–$30.75 (model: $30.71). Holding clean execution expands consolidated segment margins from 9.0% (FY25A) to 11.7% (FY30E) [ASSUMPTION].",
        "**Pillar 3 — International Rearmament & Ultra Maritime Undersea Expansion:** Non-U.S. sales reached 28.4% of FY25A revenue ($21.34B, +15.3% YoY), led by Europe (+14.1% YoY) and Asia Pacific (+25.2% YoY), and are projected to approach 32.5% by FY30E [ASSUMPTION]. Closing the $3.45B all-cash Ultra Maritime acquisition on October 26, 2026 expands RMS's anti-submarine warfare (ASW) sonar/sonobuoy footprint across U.S., U.K., and AUKUS fleets.",
        "**Pillar 4 — Disciplined HOLD Due to EO 14372 Capital Shift & Budget Friction:** Executive Order 14372 (January 7, 2026) halted share repurchases ($0 in 9M 2026 vs. $3.0B–$6.0B/yr in FY22–FY25) while redirecting capital toward munitions factories ($2.20B FY26E CapEx, peaking at $2.68B in FY28E [ASSUMPTION]). Simultaneously, F-35 Lot 20 costs exceeded funding authorization in Q3 2026 (inflating Contract Assets to $16.90B), and post-midterm FY2027 U.S. defense budget negotiations introduce Continuing Resolution risk.",
    ]
    for p_txt in thesis_pillars:
        add_bullet(doc, p_txt, glyph="■")

    add_chart(doc, 2, "chart_05_segment_backlog_surge.png", "Record Backlog Expansion by Segment ($292.0B Q3 2026A; MFC Triples to $142.5B)", "LMT FY2025 10-K, Q3 2026 Earnings Release p. 17, internal draft model [ASSUMPTION].")

    # Parse Task 1 Research Document so Company 101 & Risks are embedded verbatim!
    res_sections = parse_md_sections(RES_MD.read_text())

    # Embed Section 9 Risk Assessment right here inside Section 1 per report template!
    add_sub_heading(doc, "Comprehensive Risk Assessment (12 Risks Across 4 Categories)")
    if "9. RISK ASSESSMENT" in res_sections:
        render_md_lines(doc, res_sections["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM FROM TASK 1)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)")

    add_sub_heading(doc, "2.1 Business Description, Segments & Defense Accounting")
    render_md_lines(doc, res_sections.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, 3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Business Segment Stacked Area (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K Note 3, Q3 2026 10-Q Note 4, internal draft model [ASSUMPTION].")
    add_chart(doc, 4, "chart_14_contract_type_product_mix.png", "FY2025A Consolidated Revenue Disaggregation ($75.05B Total)", "LMT FY2025 Form 10-K Note 3 Disaggregation of Sales (filed 2026-01-29).")

    add_sub_heading(doc, "2.2 Company History & Strategic Transformation")
    render_md_lines(doc, res_sections.get("2. COMPANY HISTORY", []))

    add_sub_heading(doc, "2.3 Management Team & Corporate Governance")
    render_md_lines(doc, res_sections.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_sub_heading(doc, "2.4 Products, Platforms & Mission Portfolio")
    render_md_lines(doc, res_sections.get("4. PRODUCTS & SERVICES", []))

    add_sub_heading(doc, "2.5 Customers, Geographic Mix & Go-to-Market")
    render_md_lines(doc, res_sections.get("5. CUSTOMERS & GO-TO-MARKET", []))
    add_chart(doc, 5, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geographic Region & International Share Expansion (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K Note 3, internal draft model [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY")

    add_sub_heading(doc, "3.1 Aerospace & Defense Industry Overview & 2026 Policy Shifts")
    render_md_lines(doc, res_sections.get("6. INDUSTRY OVERVIEW", []))

    add_sub_heading(doc, "3.2 Competitive Landscape & Moat Assessment")
    render_md_lines(doc, res_sections.get("7. COMPETITIVE LANDSCAPE", []))
    add_chart(doc, 6, "chart_16_peer_ev_ebitda_vs_margin.png", "Core Defense Primes: EV / FY27E EBITDA vs. LTM EBITDA Margin", "Yahoo Finance (2026-11-27 close) & LMT draft model (BA excluded as commercial outlier).")

    add_sub_heading(doc, "3.3 Total Addressable Market (TAM / SAM / SOM)")
    render_md_lines(doc, res_sections.get("8. MARKET OPPORTUNITY (TAM)", []))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "4. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS")

    add_sub_heading(doc, "4.1 Historical Financial Performance & 9M 2026 Inflection (FY2022A–LTM Q3 2026A)")
    add_body(
        doc,
        "Between FY2022A and FY2025A, Lockheed Martin expanded consolidated sales at a **+4.4% CAGR** ($65,984M to $75,048M), accelerating to **+5.6% YoY in FY2025A** and **+7.4% YoY in 9M 2026** ($58,795M vs. $54,727M; LTM Q3 2026A = **$79,116M**). GAAP profitability during FY2024–FY2025 was heavily masked by **$3,580 million in cumulative fixed-price reach-forward losses** ($1,965M in FY2024 and $1,615M in Q2 2025) plus a $479M Q4 2025 non-cash pension settlement charge, depressing FY2025A GAAP Diluted EPS to $21.49 (vs. $27.55 in FY2023A). In 9M 2026, with reach-forward losses dropping to **$0**, GAAP operating profit jumped **+29.4% YoY** to $6,985M (11.9% margin), GAAP Diluted EPS climbed **+42.5% YoY** to $22.36 (LTM $28.13), and Cash Flow from Operations surged **+29.1% YoY** to $6,893M (LTM $10,112M; Levered FCF $8,381M, or 10.6% margin)—prompting management on October 22, 2026 to raise FY2026E guidance across Sales ($80.0B–$82.0B), Segment Operating Profit ($8,575M–$8,675M), Diluted EPS ($30.35–$30.75), and Free Cash Flow ($7.8B–$8.0B; Q3 2026 Earnings Release).",
    )
    add_chart(doc, 7, "chart_02_revenue_and_growth.png", "Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, 8, "chart_06_segment_operating_margins.png", "Business Segment Operating Margin Trajectory (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

    add_sub_heading(doc, "4.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]")
    fc_assump = [
        "**Segment Revenue Build (+6.5% FY25A–FY30E CAGR):** Aeronautics grows +6.5% in FY26E ($32.22B) on F-35 production/sustainment and C-130J liquidations, moderating to +3.2%–3.8%/yr through FY30E ($37.02B) given F-35 ~156/yr steady production. MFC accelerates +19.5% in FY26E ($17.27B) and compounds +16.5%/+14.5%/+12.0%/+10.0% through FY30E ($28.43B, 27.6% of consolidated revenue) as PAC-3 MSE, THAAD, GMLRS, and PrSM facilities ramp against $142.5B backlog. RMS grows +3.8% in FY26E ($17.97B) and +6.5% in FY27E ($19.14B) on CH-53K/Aegis/radar growth and initial Ultra Maritime integration, settling at +3.2%–3.8%/yr ($21.29B FY30E). Space compounds +4.0%–5.8%/yr ($13.79B FY26E to $16.15B FY30E) on FBM, NGI, and Golden Dome sensors.",
        "**Segment Margins & Defense FAS/CAS Accounting Bridge:** Segment margins expand +270 bps from depressed FY25A (9.0%) to 10.6% in FY26E ($8,617M, midpoint of $8,575M–$8,675M guidance) and 11.7% by FY30E ($12,032M), driven by MFC mix (14.1%–14.7%) and clean Aeronautics/RMS execution. Unallocated FAS/CAS pension operating income tapers gradually from +$1,685M (FY26E guidance) to +$1,360M (FY30E), while intangible amortization steps up from -$210M (FY26E) to -$335M (FY27E) following Ultra Maritime closing. **Stock-Based Compensation (~0.44% of revenue; $357M–$453M/yr) remains strictly expensed inside Unallocated Corporate Items and GAAP EBIT.**",
        "**Taxes, Cash Flows, CapEx Surge & EO 14372 Capital Allocation:** Effective tax rate transitions from 15.6% (FY26E, matching 9M26 actual) to 16.5% by FY28E–FY30E, preserving FDDEI and R&D credit benefits. Capital expenditures surge +33.5% in FY26E to $2,202M (2.71% of sales, midpoint of $2.1B–$2.3B guidance) and peak at 3.0% ($2.61B–$2.68B) in FY27E–FY28E before moderating to 2.4% ($2.47B) by FY30E. FY26E Investing Cash Flow includes the -$3,450M Ultra Maritime cash outflow (closed Oct 26, 2026) and -$1,168M debt retirement. Under EO 14372, Base Case models $0 share buybacks in FY26E–FY27E before modest resumption ($1.5B/$2.5B/$3.0B in FY28E–FY30E), while cash dividends grow ~4.5%/yr from $13.95/sh (FY26E) to $16.65/sh (FY30E).",
    ]
    for a in fc_assump:
        add_bullet(doc, a, glyph="•")

    add_chart(doc, 9, "chart_07_fas_cas_ebit_bridge.png", "Defense Accounting Bridge: Segment OP to Consolidated GAAP EBIT", "LMT FY2025 10-K, Q3 2026 Earnings Release, internal draft model [ASSUMPTION].")
    add_chart(doc, 10, "chart_08_gross_ebit_ebitda_margins.png", "Consolidated GAAP Gross, EBIT, EBITDA & Net Margins (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, 11, "chart_09_diluted_eps_trajectory.png", "GAAP Diluted EPS Trajectory vs. FY26E Guidance Band (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 Earnings Release, internal draft model [ASSUMPTION].")
    add_chart(doc, 12, "chart_10_cfo_capex_fcf.png", "Operating Cash Flow, Munitions CapEx Surge & Levered FCF (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, 13, "chart_11_capital_allocation_eo14372.png", "Capital Allocation Regime Shift Under Executive Order 14372 (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, Executive Order 14372, internal draft model [ASSUMPTION].")
    add_chart(doc, 14, "chart_12_balance_sheet_leverage.png", "Balance Sheet De-Leveraging & Cash Build (FY2022A–FY2030E)", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, 15, "chart_13_working_capital_contract_assets.png", "Defense Working Capital Dynamics: Contract Assets vs. Customer Advances", "LMT FY2024/FY2025 10-K, Q3 2026 10-Q Note 5, internal draft model [ASSUMPTION].")

    add_sub_heading(doc, "4.3 Dynamic Scenario Analysis (Bear / Base / Bull via Scenarios!Case)")
    scen_rows = [
        ["Bear Case (Case = 1)", "25%", "3.65%", "$89,787", "10.35%", "$30.08", "$7,168", "2.00% / 12.0x", "$467.83", "$500.44 (-17.4%)"],
        ["Base Case (Case = 2)", "50%", "6.51%", "$102,886", "11.69%", "$43.04", "$9,959", "2.50% / 13.5x", "$697.83", "$664.02 (+9.6%)"],
        ["Bull Case (Case = 3)", "25%", "8.57%", "$113,223", "12.79%", "$55.01", "$12,336", "3.00% / 15.0x", "$939.02", "$818.37 (+35.1%)"],
        ["Probability-Weighted", "100%", "6.31%", "$102,195", "11.63%", "$42.79", "$9,856", "—", "$693.13", "$661.71 (+9.2%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY30E Rev ($M)", "FY30E Seg OM", "FY30E EPS", "FY30E FCF ($M)", "Term g / Exit", "DCF Perp", "Blended Value"],
        scen_rows, right_align_from=1, highlight_rows={1, 3}, font_size=7.2,
        caption="Table 4.1 – Bear / Base / Bull Financial & Valuation Comparison (Dynamic Case Toggle)",
        source="LMT_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) evaluated across Case = 1, 2, 3 [ASSUMPTION].",
    )
    add_chart(doc, 16, "chart_15_scenario_revenue_eps.png", "Dynamic Bear / Base / Bull Revenue & Diluted EPS Trajectories (FY2026E–FY2030E)", "LMT_Financial_Model_2026-11-30.xlsx evaluated across Case=1, 2, 3 [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "5. MULTI-METHODOLOGY VALUATION ANALYSIS")

    val_sections = parse_md_sections(VAL_MD.read_text())
    render_md_lines(doc, val_sections.get("1. EXECUTIVE VALUATION SUMMARY & RATING", []))
    add_sub_heading(doc, "5.1 Weighted Average Cost of Capital (Gross-Capitalization WACC)")
    render_md_lines(doc, val_sections.get("2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", []))

    add_sub_heading(doc, "5.2 Discounted Cash Flow Valuation (EOY Discounting, t = 5.0)")
    render_md_lines(doc, val_sections.get("3. DISCOUNTED CASH FLOW (DCF) VALUATION", []))
    add_chart(doc, 17, "chart_18_ufcf_pv_waterfall.png", "DCF Enterprise-to-Equity Valuation Bridge Waterfall (7.68% WACC, 2.50% g, EOY t = 5.0)", "LMT_Financial_Model_2026-11-30.xlsx (DCF tab); Q3 2026 10-Q debt & cash [ASSUMPTION].")
    add_chart(doc, 18, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Two-Way Sensitivity Heatmap — WACC vs. Terminal Growth Rate (g)", "LMT_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid, EOY t = 5.0) [ASSUMPTION].")

    add_sub_heading(doc, "5.3 Comparable Company Analysis (Core Defense Primes)")
    render_md_lines(doc, val_sections.get("4. COMPARABLE COMPANY ANALYSIS (CORE DEFENSE PRIMES)", []))
    add_chart(doc, 19, "chart_17_peer_multiples_comparison.png", "Core Defense Prime EV / FY27E EBITDA & FY27E Forward P/E Multiples", "Yahoo Finance consensus & prices as of 2026-11-27 close; LMT model-linked.")

    add_sub_heading(doc, "5.4 Valuation Reconciliation, Football Field & Catalysts")
    render_md_lines(doc, val_sections.get("5. MULTI-METHODOLOGY VALUATION RECONCILIATION & SCENARIO CROSS-CHECK", []))
    add_chart(doc, 20, "chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field (Current $605.88 vs. 12M Target $664)", "LMT_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27 close).")
    render_md_lines(doc, val_sections.get("6. CATALYSTS & RISKS TO PRICE TARGET", []))

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY22A–FY30E)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL EXTRACTS (FY2022A–FY2030E)")
    ext_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ext_hdrs = ["Line Item ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    is_ext_rows = [
        ["Aeronautics Sales"] + [fmt_m(ws_rev.cell(6, c).value) for c in ext_cols],
        ["MFC Sales"] + [fmt_m(ws_rev.cell(9, c).value) for c in ext_cols],
        ["RMS Sales"] + [fmt_m(ws_rev.cell(12, c).value) for c in ext_cols],
        ["Space Sales"] + [fmt_m(ws_rev.cell(15, c).value) for c in ext_cols],
        ["Total Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in ext_cols],
        ["Gross Profit (GAAP)"] + [fmt_m(ws_is.cell(11, c).value) for c in ext_cols],
        ["Segment Operating Profit"] + [fmt_m(ws_rev.cell(30, c).value) for c in ext_cols],
        ["FAS/CAS Operating Adj."] + [fmt_m(ws_is.cell(31, c).value) for c in ext_cols],
        ["GAAP Operating Profit (EBIT)"] + [fmt_m(ws_is.cell(14, c).value) for c in ext_cols],
        ["GAAP EBITDA (SBC Exp.)"] + [fmt_m(ws_is.cell(38, c).value) for c in ext_cols],
        ["Interest Expense"] + [fmt_m(ws_is.cell(16, c).value) for c in ext_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(19, c).value) for c in ext_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(20, c).value) for c in ext_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(22, c).value) for c in ext_cols],
        ["Diluted Shares (M)"] + [f"{float(ws_is.cell(25, c).value):.1f}" for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(27, c).value) for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, is_ext_rows, right_align_from=1, highlight_rows={4, 8, 13, 15}, font_size=7.0,
        caption="Table A.1 – Consolidated Income Statement & Segment Summary (FY2022A–FY2030E)",
        source="LMT FY2024/FY2025 10-K, Q3 2026 10-Q, LMT_Financial_Model_2026-11-30.xlsx (Case=2 Base [ASSUMPTION]).",
    )

    cf_ext_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in ext_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in ext_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in ext_cols],
        ["Deferred Income Taxes"] + [fmt_m(ws_cf.cell(9, c).value) for c in ext_cols],
        ["Change in Working Capital"] + [fmt_m(ws_cf.cell(12, c).value) for c in ext_cols],
        ["Cash Flow from Ops (CFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in ext_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(19, c).value) for c in ext_cols],
        ["Acquisitions & Other CFI"] + [fmt_m(ws_cf.cell(20, c).value) for c in ext_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(35, c).value) for c in ext_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(26, c).value) for c in ext_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(27, c).value) for c in ext_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(33, c).value) for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, cf_ext_rows, right_align_from=1, highlight_rows={5, 8, 11}, font_size=7.0,
        caption="Table A.2 – Consolidated Cash Flow Statement Summary (FY2022A–FY2030E)",
        source="LMT FY2024/FY2025 10-K, Q3 2026 10-Q, LMT_Financial_Model_2026-11-30.xlsx (Case=2 Base [ASSUMPTION]).",
    )

    bs_ext_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in ext_cols],
        ["Receivables & Contract Assets"] + [fmt_m(float(ws_bs.cell(7, c).value)+float(ws_bs.cell(8, c).value)) for c in ext_cols],
        ["Inventories & Other CA"] + [fmt_m(float(ws_bs.cell(9, c).value)+float(ws_bs.cell(10, c).value)) for c in ext_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in ext_cols],
        ["PP&E & Cap. Software, Net"] + [fmt_m(float(ws_bs.cell(13, c).value)+float(ws_bs.cell(14, c).value)) for c in ext_cols],
        ["Goodwill & Intangibles, Net"] + [fmt_m(float(ws_bs.cell(15, c).value)+float(ws_bs.cell(16, c).value)) for c in ext_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in ext_cols],
        ["Accounts Payable & Contract Liab."] + [fmt_m(float(ws_bs.cell(21, c).value)+float(ws_bs.cell(23, c).value)) for c in ext_cols],
        ["Total Gross Debt (ST + LT)"] + [fmt_m(ws_bs.cell(40, c).value) for c in ext_cols],
        ["Accrued Pension Liabilities"] + [fmt_m(ws_bs.cell(28, c).value) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in ext_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(35, c).value) for c in ext_cols],
        ["Balance Check (Assets - L&E)"] + [f"{float(ws_bs.cell(37, c).value):.2f}" for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, bs_ext_rows, right_align_from=1, highlight_rows={6, 10, 11, 12}, font_size=7.0,
        caption="Table A.3 – Consolidated Balance Sheet Summary (FY2022A–FY2030E; Balance Check = 0.00)",
        source="LMT FY2024/FY2025 10-K, Q3 2026 10-Q, LMT_Financial_Model_2026-11-30.xlsx (Case=2 Base [ASSUMPTION]).",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_section_bar(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES")
    links = [
        ("SEC EDGAR — Lockheed Martin FY2025 Form 10-K (filed January 29, 2026)", "https://www.sec.gov/Archives/edgar/data/936468/000162828026004195/lmt-20251231.htm"),
        ("SEC EDGAR — Lockheed Martin Q3 2026 Form 10-Q (filed October 22, 2026)", "https://www.sec.gov/Archives/edgar/data/936468/000162828026066928/lmt-20260927.htm"),
        ("SEC EDGAR — Lockheed Martin Q3 2026 Earnings Release Exhibit 99.1 (filed October 22, 2026)", "https://www.sec.gov/Archives/edgar/data/936468/000162828026066780/ex991q32026.htm"),
        ("SEC EDGAR — Lockheed Martin FY2026 DEF 14A Proxy Statement (filed March 26, 2026)", "https://www.sec.gov/Archives/edgar/data/936468/000093646826000004/lmt-20260326.htm"),
        ("SEC EDGAR — Lockheed Martin Company Filings & XBRL API (CIK 0000936468)", "https://www.sec.gov/edgar/browse/?CIK=0000936468"),
        ("Lockheed Martin Press Release — Ultra Maritime Acquisition Closed (October 26, 2026)", "https://news.lockheedmartin.com/2026-10-26-Lockheed-Martin-Closes-Ultra-Maritime-Acquisition"),
        ("Federal Register — Executive Order 14372: Prioritizing the Warfighter in Defense Contracting (January 7, 2026)", "https://www.federalregister.gov/documents/2026/01/13/2026-00554/prioritizing-the-warfighter-in-defense-contracting"),
        ("Yahoo Finance — Market Closes, 52W Range, 10Y Treasury (^TNX) & Defense Peer Consensus (November 27, 2026)", "https://finance.yahoo.com/quote/LMT/"),
    ]
    for label, url in links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name, r_b.font.size, r_b.font.bold, r_b.font.color.rgb = "Calibri", Pt(8.5), True, RGB_NAVY
        add_hyperlink(p, url, label, font_size=8.5)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(
        doc,
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated analytical assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is intended solely for internal analyst workflow review and may not be distributed externally, published, or relied upon for trading decisions.",
        size=8.5,
    )
    add_body(
        doc,
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security. Standardized ratings (BUY >= +15.0%, HOLD -10.0% to +15.0%, SELL <= -10.0% 12-month expected price return) reflect internal analytical draft thresholds only.",
        size=8.5,
    )
    add_body(
        doc,
        "**Data Sources, Assumptions & Accounting Basis:** Historical financial figures are extracted directly from Lockheed Martin Corporation's SEC Form 10-K, Form 10-Q, Form 8-K, and DEF 14A filings and verified against SEC EDGAR XBRL company facts and Yahoo Finance market feeds as of November 27, 2026. All forward projections (FY2026E–FY2030E), scenario parameters, WACC inputs, and TAM figures represent illustrative draft analyst estimates ([ASSUMPTION]) subject to human verification. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        size=8.5,
    )

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    s_hdrs = ["Lead Coverage Analyst", "Supervisory Analyst Sign-Off", "Draft Staging Date"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]
    for j in range(3):
        c0, c1 = sign_tbl.rows[0].cells[j], sign_tbl.rows[1].cells[j]
        set_cell_shading(c0, SUB_HEX)
        set_cell_shading(c1, GRAY_HEX)
        set_cell_margins(c0, top=40, bottom=40, left=60, right=60)
        set_cell_margins(c1, top=40, bottom=40, left=60, right=60)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.alignment = p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(s_hdrs[j])
        r0.font.name, r0.font.size, r0.font.bold, r0.font.color.rgb = "Calibri", Pt(8.5), True, RGB_NAVY
        r1 = p1.add_run(s_vals[j])
        r1.font.name, r1.font.size, r1.font.bold, r1.font.color.rgb = "Calibri", Pt(8.5), True, RGB_RED

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
