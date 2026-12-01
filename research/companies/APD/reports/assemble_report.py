#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage Draft Report (.docx)
for Air Products and Chemicals, Inc. (NYSE: APD).

Integrates:
  - Audited Excel Model: research/companies/APD/models/APD_Financial_Model_2026-11-30.xlsx
  - Task 1 Research Document: research/companies/APD/reports/APD_Research_Document_2026-11-30.md
  - Task 3 Valuation Analysis: research/companies/APD/reports/APD_Valuation_Analysis_2026-11-30.md
  - Task 4 Charts: 20 x 300 DPI PNG charts in research/companies/APD/reports/charts/
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO = Path("/home/antigravity/edipal/equity-research")
APD_DIR = REPO / "research/companies/APD"
MODEL_XLSX = APD_DIR / "models/APD_Financial_Model_2026-11-30.xlsx"
SUMMARY_JSON = APD_DIR / "data/model_summary.json"
RESEARCH_MD = APD_DIR / "reports/APD_Research_Document_2026-11-30.md"
VALUATION_MD = APD_DIR / "reports/APD_Valuation_Analysis_2026-11-30.md"
CHART_DIR = APD_DIR / "reports/charts"
OUT_DOCX = APD_DIR / "reports/APD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F2F2F2"
ACCENT_HEX = "BDD7EE"
RED_HEX = "B03A2E"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
RED_RGB = RGBColor(0xB0, 0x3A, 0x2E)


# =============================================================================
# XML / STYLING HELPERS
# =============================================================================
def set_cell_shading(cell, hex_color: str) -> None:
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
        '<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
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
    sz.set(qn("w:val"), "18")  # 9pt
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


def add_field(run, instr: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText")
    instr_el.set(qn("xml:space"), "preserve")
    instr_el.text = f" {instr} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr_el, fld_sep, fld_end])


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse **bold**, *italic*, and `code` inline markdown into native Word runs (zero raw tokens!)."""
    # Strip any stray backticks first
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_h1(doc, text: str) -> None:
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    # Bottom navy rule
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_h2(doc, text: str) -> None:
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB


def add_h3(doc, text: str) -> None:
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body(doc, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet(doc, text: str, square: bool = False, font_size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r_bul = p.add_run("■  " if square else "•  ")
    r_bul.font.name = "Calibri"
    r_bul.font.size = Pt(font_size)
    r_bul.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 6.0) -> None:
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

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
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = GREY_RGB


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    source_note: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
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
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB
        if col_widths:
            cell.width = Inches(col_widths[j])

    # Data rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = ACCENT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            raw = str(val).replace("`", "")
            is_bold = is_hl or (raw.startswith("**") and raw.endswith("**"))
            clean = raw.replace("**", "").replace("*", "")
            r = p.add_run(clean)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[j])

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source_note}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str) -> dict[str, str]:
    """Split markdown by ## headings."""
    sections: dict[str, str] = {}
    cur_key = "_preamble"
    buf: list[str] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            sections[cur_key] = "\n".join(buf).strip()
            cur_key = line[3:].strip()
            buf = []
        else:
            buf.append(line)
    sections[cur_key] = "\n".join(buf).strip()
    return sections


def render_markdown_block(doc, md_block: str) -> None:
    """Convert clean markdown prose, ### subheadings, bullets, and pipe tables into native Word styles."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h3(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("|"):
            # Collect pipe table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                data_rows = []
                hl_set = set()
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) < len(hdrs):
                        cells += [""] * (len(hdrs) - len(cells))
                    if any(k in cells[0].lower() for k in ("total", "median", "blended", "expected", "air products (apd)")):
                        hl_set.add(len(data_rows))
                    data_rows.append(cells[:len(hdrs)])
                add_styled_table(doc, hdrs, data_rows, highlight_rows=hl_set, font_size=7.9)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), square=False)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", line), square=False)
            i += 1
            continue
        if line.startswith("*Source:") or line.startswith("*Note:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Normal paragraph (join contiguous non-empty lines)
        para_parts = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt.startswith("- ") or nxt.startswith("* ") or re.match(r"^\d+\.\s+", nxt) or nxt == "---":
                break
            para_parts.append(nxt)
            i += 1
        add_body(doc, " ".join(para_parts))


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v):.1f}x"


# =============================================================================
# MAIN DOCUMENT ASSEMBLY
# =============================================================================
def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    summary = json.load(open(SUMMARY_JSON))
    bd = summary["base_detail"]
    cases = summary["cases"]

    res_secs = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    val_secs = parse_md_sections(VALUATION_MD.read_text(encoding="utf-8"))

    doc = Document()

    # Page Setup — US Letter, 0.75" left/right margins (7.0" usable width; charts capped <= 6.0"!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("Air Products and Chemicals, Inc. (NYSE: APD)  |  Initiating Coverage  |  HOLD ($311.00 Target)")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.0)
        rh.font.color.rgb = GREY_RGB

        # Running Footer (Pages 2+)
        ftr = section.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)        Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(8.0)
        rf1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(8.0); rf2.font.color.rgb = GREY_RGB
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.0); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

        # First-Page Footer
        ff = section.first_page_footer.paragraphs[0]
        ff.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rff = ff.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix C for Important Disclosures")
        rff.font.name = "Calibri"
        rff.font.size = Pt(7.8)
        rff.font.bold = True
        rff.font.color.rgb = RED_RGB

    # Default Normal style
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (Strictly 1 Page!)
    # =========================================================================
    # Top Draft Notice Banner
    ban_tbl = doc.add_table(rows=2, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(ban_tbl)
    c_draft = ban_tbl.rows[0].cells[0]
    set_cell_shading(c_draft, RED_HEX)
    set_cell_margins(c_draft, top=25, bottom=25, left=70, right=70)
    p_d = c_draft.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0); p_d.paragraph_format.space_after = Pt(0)
    rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.font.bold = True; rd.font.color.rgb = WHITE_RGB

    c_hdr = ban_tbl.rows[1].cells[0]
    set_cell_shading(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=55, bottom=55, left=90, right=90)
    p_h = c_hdr.paragraphs[0]
    p_h.paragraph_format.space_before = Pt(0); p_h.paragraph_format.space_after = Pt(0)
    r_ic = p_h.add_run("INITIATING COVERAGE   |   Air Products and Chemicals, Inc. (NYSE: APD)")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(13.5); r_ic.font.bold = True; r_ic.font.color.rgb = WHITE_RGB
    p_sub = c_hdr.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(1); p_sub.paragraph_format.space_after = Pt(0)
    r_sub = p_sub.add_run("Sector: Materials / Industrial Gases   |   Report Date: November 30, 2026 (Market Close: November 27, 2026)   |   FYE: September 30")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(8.5); r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.95)
    right_c.width = Inches(4.05)
    set_cell_margins(left_c, top=40, bottom=20, left=20, right=60)
    set_cell_margins(right_c, top=40, bottom=20, left=40, right=10)

    # Rating Box inside left cell
    rbox = left_c.add_table(rows=10, cols=2)
    set_table_borders(rbox, color="D9D9D9")
    rating_kv = [
        ("Rating", "HOLD"),
        ("Price (2026-11-27)", f"${bd['current_price']:.2f}"),
        ("12M Price Target", f"${bd['target_rounded']:.2f} ({bd['implied_return']*100:+.1f}%)"),
        ("Fwd Div. Yield / Total Ret.", f"{bd['fwd_div_yield']*100:.2f}% / {bd['total_return']*100:+.1f}%"),
        ("52-Week Range", bd["week52_range"]),
        ("Market Cap (223.3M sh)", f"${bd['market_cap']/1000:.1f}B (${bd['market_cap']:,.1f}M)"),
        ("Operating EV (ex-Eq. Aff.)", f"${bd['operating_ev']/1000:.1f}B (${bd['operating_ev']:,.1f}M)"),
        ("Headline Gross EV", f"${bd['headline_ev']/1000:.1f}B (Net Debt ${bd['net_debt']/1000:.1f}B)"),
        ("Bear / Base / Bull", f"${cases['Bear']['blended_target_raw']:.0f} / ${cases['Base']['blended_target_raw']:.0f} / ${cases['Bull']['blended_target_raw']:.0f}"),
        ("Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx, (k, v) in enumerate(rating_kv):
        row = rbox.rows[idx]
        c0, c1 = row.cells[0], row.cells[1]
        bg = ACCENT_HEX if idx in (0, 2) else (ZEBRA_HEX if idx % 2 == 1 else "FFFFFF")
        set_cell_shading(c0, bg); set_cell_shading(c1, bg)
        set_cell_margins(c0, top=22, bottom=22, left=45, right=30)
        set_cell_margins(c1, top=22, bottom=22, left=30, right=45)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k); r0.font.name = "Calibri"; r0.font.size = Pt(7.8); r0.font.bold = (idx in (0, 2)); r0.font.color.rgb = DARK_RGB
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v); r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.bold = (idx in (0, 1, 2)); r1.font.color.rgb = NAVY_RGB if idx in (0, 2) else DARK_RGB

    # Right cell: Figure 1 Stock Price Chart
    p_fig1_cap = right_c.paragraphs[0]
    p_fig1_cap.paragraph_format.space_before = Pt(0); p_fig1_cap.paragraph_format.space_after = Pt(2)
    r_f1 = p_fig1_cap.add_run("Figure 1 - Air Products (APD) 24-Month Stock Price vs. Benchmarks")
    r_f1.font.name = "Calibri"; r_f1.font.size = Pt(8.2); r_f1.font.bold = True; r_f1.font.color.rgb = NAVY_RGB
    p_img1 = right_c.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.paragraph_format.space_before = Pt(0); p_img1.paragraph_format.space_after = Pt(1)
    p_img1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_performance_24m.png"), width=Inches(3.65))
    p_f1_src = right_c.add_paragraph()
    p_f1_src.paragraph_format.space_before = Pt(0); p_f1_src.paragraph_format.space_after = Pt(0)
    r_s1 = p_f1_src.add_run("Source: Yahoo Finance closing prices through 2026-11-27; internal draft model.")
    r_s1.font.name = "Calibri"; r_s1.font.size = Pt(7.0); r_s1.font.italic = True; r_s1.font.color.rgb = GREY_RGB

    # Section Bar on Page 1
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bar_tbl)
    cb = bar_tbl.rows[0].cells[0]
    set_cell_shading(cb, SUBHDR_HEX)
    set_cell_margins(cb, top=24, bottom=24, left=70, right=70)
    pb = cb.paragraphs[0]; pb.paragraph_format.space_before = Pt(0); pb.paragraph_format.space_after = Pt(0)
    rb = pb.add_run("INITIATING COVERAGE — HOLD  |  Strategic Reset Executed & Priced In; Awaiting NEOM Proof & FCF Inflection")
    rb.font.name = "Calibri"; rb.font.size = Pt(9.5); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Strategic Reset Delivered by CEO Eduardo Menezes & Refreshed Board.** Following the January 2025 Mantle Ridge proxy contest, CEO Eduardo Menezes (ex-Linde/Praxair) decisively purged APD's return-dilutive clean-energy backlog—canceling the Louisiana Clean Energy Complex (LCEC) and Casa Grande AZ projects ($6.79B cumulative FY25–FY26 exit charges), cutting Non-GAAP CapEx by 35% in FY26 ($5.06B vs. $3.31B; GAAP CapEx down 40% to $4.20B), and signing Yara International to distribute NEOM green ammonia. Underlying FY26 Adjusted Operating Income jumped +11.1% YoY to $3,175.2M (24.4% margin, +70 bps) with Adjusted EPS up +12% to $13.45.",
        "**CapEx-to-FCF Inflection Protects 44-Year Dividend Aristocrat Streak.** Consolidated Free Cash Flow swung +$4.24B YoY from -$3,765.8M in FY25A to +$476.8M in FY26A and is projected to expand to $1,020.6M in FY27E, $2,324.7M in FY28E (covering APD's ~$1.71B dividend organically at 1.36x without incremental debt), and $4,185.5M by FY31E as GAAP CapEx normalizes toward 12.3% of revenue [ASSUMPTION].",
        "**Re-Rating Already Priced In at $319.09 — Balanced Risk/Reward Supports HOLD.** Shares have surged +39.3% off their $229.11 52-week low to within 1.5% of their $324.00 high, now trading at 18.1x LTM Operating EV/EBITDA (16.7x FY27E) and 22.2x FY27E Adjusted EPS ($14.37 vs. $14.15–$14.50 guidance). Our blended 12-month target of $311.00 (25% DCF Perp $225.69 at 7.93% WACC / 2.75% g + 25% DCF Exit $347.94 at 16.5x EOY + 30% Comps EV/EBITDA $337.27 + 20% Comps P/E $330.54) implies -2.5% price return (-0.2% total return incl. 2.32% yield).",
        "**Key Catalysts & Downside Watchpoints.** Near-term focus centers on Q1 FY27 execution ($3.35–$3.45 EPS guidance), absorbing the FY27–FY28 capitalized-interest cliff ($454.4M capitalized in FY26 rolls into P&L interest expense), and proving NEOM green ammonia netback economics via Yara. Pullbacks below $270 or faster CapEx/margin execution could unlock a BUY (Bull Case: $370); NEOM delays or China pricing relapse risk Bear Case downside to $257.",
    ]
    for btxt in p1_bullets:
        add_bullet(doc, btxt, square=True, font_size=8.1, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A-FY28E)
    p1_cols = [4, 5, 6, 7, 8]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Summary Financials ($M, except per share)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue YoY Growth %"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin %"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["Adjusted Operating Income (Non-GAAP)"] + [fmt_m(ws_is.cell(38, c).value) for c in p1_cols],
        ["Operating Adjusted EBITDA (ex-Eq. Aff.)"] + [fmt_m(ws_is.cell(42, c).value) for c in p1_cols],
        ["Management Adjusted EBITDA (incl. Eq. Aff.)"] + [fmt_m(ws_is.cell(44, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(34, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS ($) (Non-GAAP)"] + [fmt_eps(ws_is.cell(47, c).value) for c in p1_cols],
        ["Consolidated Levered FCF (CFO − GAAP CapEx)"] + [fmt_m(ws_cf.cell(34, c).value) for c in p1_cols],
        ["EV / Operating Adjusted EBITDA (x)"] + [fmt_x(bd["operating_ev"] / ws_is.cell(42, c).value) for c in p1_cols],
        ["P / E (Current Price / Adjusted EPS)"] + [fmt_x(bd["current_price"] / ws_is.cell(47, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.65, 0.87, 0.87, 0.87, 0.87, 0.87],
        highlight_rows={0, 4, 7, 8},
        font_size=7.4,
        source_note="APD FY24 & FY26 Form 10-K, Q4 FY26 ER (2026-11-05), and audited draft model [ASSUMPTION]. Multiples at $319.09 close & $84.9B Operating EV."
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    add_body(doc, "Note: Dynamic Word Table of Contents refreshes automatically upon LibreOffice/Word field update. Section Roadmap:", font_size=8.5)
    roadmap_rows = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating, Target Price, Figure 1 & Summary Financials"],
        ["Section 1", "Investment Thesis, CapEx-to-FCF Inflection & Comprehensive Risk Assessment (12 Risks)"],
        ["Section 2", "Company 101 — Business Overview, History, Management, Products, GTM, Industry & Peers"],
        ["Section 3", "Financial Analysis, 5-Year Projection Assumptions & Bear / Base / Bull Scenario Analysis"],
        ["Section 4", "Valuation Analysis — WACC, Perpetuity & Exit DCF, Sensitivities, Comps & Football Field"],
        ["Appendix A", "Extended Financial Model Tables (10-Year Income Statement, Cash Flow & Balance Sheet)"],
        ["Appendix B", "Data Sources & Primary Filing References (Clickable Public URLs)"],
        ["Appendix C", "Disclosures, Methodology Guardrails & Important Disclaimers (MANDATORY)"],
    ]
    add_styled_table(doc, ["Section", "Contents"], roadmap_rows, col_widths=[1.2, 5.8], font_size=8.5)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_h1(doc, "1. Investment Thesis & Key Risks")
    add_h2(doc, "1.1 Core Investment Thesis — HOLD ($311.00 12-Month Target Price)")
    add_body(doc, "We initiate coverage on Air Products and Chemicals, Inc. (NYSE: APD) with a HOLD rating and a 12-month price target of $311.00 (-2.5% implied price return; -0.2% total return including a 2.32% forward dividend yield vs. the $319.09 close on November 27, 2026). Air Products owns one of the highest-quality oligopolistic industrial gas franchises globally—anchored by #1 market share in outsourced hydrogen, a 54.1% take-or-pay on-site mix ($28.0 billion remaining performance obligations), 36.2% Operating Adjusted EBITDA margins, and $5.71 billion in high-return international equity affiliates. Under CEO Eduardo Menezes (appointed February 2025 following Mantle Ridge's proxy victory), the company has successfully pivoted away from speculative uncontracted clean-energy mega-projects back to capital-disciplined core industrial gases. However, after a +39.3% rally off its $229.11 52-week low, shares already discount much of the FY27–FY28 operational recovery while confronting a 4.94% U.S. 10-year Treasury yield, a looming capitalized-interest P&L step-up, and unproven NEOM green ammonia netback economics.")

    thesis_pillars = [
        ("Pillar 1 — Decisive Portfolio Reset & CapEx-to-FCF Inflection",
         "During FY2025–FY2026, CEO Eduardo Menezes and the Mantle Ridge-refreshed Board recorded $6,790.3 million in cumulative project exit charges—canceling the Louisiana Clean Energy Complex (LCEC), Casa Grande AZ liquid hydrogen, World Energy SAF, Massena NY, and impairing two China coal gasification plants (one sold October 2026 for ~$275 million; FY2026 Form 10-K Note 4). Consequently, consolidated GAAP CapEx fell 40.1% YoY from $7,022.6 million in FY2025 to $4,203.9 million in FY2026 (Non-GAAP CapEx down 34.7% from $5,064.1 million to $3,305.8 million). Management guides FY2027 Non-GAAP CapEx to $3.0B–$3.5B (with >$1B directed to core industrial gas backlog). In our Base Case [ASSUMPTION], consolidated GAAP CapEx normalizes further to $3,351.0M (FY27E), $2,758.6M (FY28E), and $2,170.4M (12.3% of sales by FY31E, matching Linde's steady-state reinvestment intensity). Consolidated Levered Free Cash Flow swings from -$3,765.8M (FY25A) and +$476.8M (FY26A) to $1,020.6M (FY27E), $2,324.7M (FY28E), and $4,185.5M (FY31E)—restoring organic dividend coverage (>1.35x) in FY28E and enabling ~$2.8B of net debt reduction plus $1.7B of share repurchases across FY29E–FY31E."),
        ("Pillar 2 — Resilient Core Industrial Gas Margins & Praxair Operational Playbook",
         "Stripping out clean-energy exit charges, Air Products' underlying industrial gas engine demonstrated impressive resilience in FY2026: consolidated sales rebounded +7.9% YoY to $12,990.9 million, Adjusted Operating Income climbed +11.1% YoY to $3,175.2 million (+70 bps margin expansion to 24.4%), and all three core regional segments operated at 28%–29% operating margins (Americas 28.9%, Asia 28.3%, Europe 28.0%). With 3,600+ global headcount reductions substantially complete ($207.7M cumulative severance since June 2023), a streamlined two-group operating structure instituted in November 2026, and LTIP compensation newly tied 50% to Return on Capital, we model consolidated Adjusted Operating Margin expanding +520 bps from 24.4% (FY26A) to 29.6% by FY31E (40.8% Operating Adjusted EBITDA margin) [ASSUMPTION]."),
        ("Pillar 3 — High-Cash-Conversion Equity Affiliate Portfolio ($5.71B Carrying Value)",
         "Air Products' unconsolidated joint ventures—led by 51%-net JIGPC Jazan ($3.2B book value, 25-year Aramco contract), 50% INOX Air Products (India), 49% Sapio (Italy), and 40% INFRA (Mexico)—delivered $745.9M GAAP equity affiliates' income (+15.2% YoY) and $552.4M cash dividends (74.1% cash conversion) in FY2026 (Note 8). We model Equity Affiliates' Income compounding at +5.3% annually to $965.6M by FY31E [ASSUMPTION], providing a steady cash and valuation cushion conservatively carried at $5,714.0M book value (7.6x earnings) in our EV bridge."),
        ("Pillar 4 — Why HOLD at $319.09: Valuation Full Against 4.94% UST & NEOM/Interest Headwinds",
         "At $319.09, APD trades at 18.1x LTM Operating EV/EBITDA (16.7x FY27E Operating EBITDA of $5,081.7M) and 22.2x FY27E Adjusted EPS ($14.37)—narrowing its discount to Air Liquide (18.1x EV/EBITDA) and Linde (19.3x) before proving NEOM green ammonia commercial netbacks via Yara and before absorbing the FY27–FY28 capitalized-interest cliff ($454.4M capitalized interest in FY26 rolls onto the income statement as NEOM/Alberta start up, pushing P&L interest expense from $220.4M in FY26A to ~$367M in FY27E and ~$534M in FY28E). At a 7.93% WACC anchored to 4.94% 10-year Treasuries, our Perpetuity DCF yields $225.69/share while Exit Multiple ($347.94) and Comps ($330.54–$337.27) anchor the upper end—leaving a balanced $311.00 blended target."),
    ]
    for title, body in thesis_pillars:
        add_h3(doc, title)
        add_body(doc, body)

    add_chart(doc, "chart_10_capex_to_fcf_inflection.png",
              "Figure 10 - Air Products CapEx-to-FCF Inflection: CFO vs. GAAP CapEx & Levered FCF (FY22A–FY31E)",
              "APD FY24 & FY26 Form 10-K Cash Flow Statements; Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_dividend_aristocrat_coverage.png",
              "Figure 11 - 44-Year Dividend Aristocrat Streak & Organic FCF Coverage Ratio (FY22A–FY31E)",
              "APD FY26 Form 10-K Item 5 & Note 18; Base Case draft model [ASSUMPTION].")

    add_h2(doc, "1.2 Comprehensive Risk Assessment (12 Risks Across Four Categories)")
    render_markdown_block(doc, res_secs.get("9. Risk Assessment", ""))

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Sections 1-8 + Inline Charts)
    # =========================================================================
    add_h1(doc, "2. Company Overview (Company 101)")

    add_h2(doc, "2.1 Business Description & Scale")
    render_markdown_block(doc, res_secs.get("1. Company Overview", ""))
    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Consolidated Revenue ($B) & YoY Growth Trajectory (FY22A–FY31E)",
              "APD FY24 & FY26 Form 10-K; Base Case model projections [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Reportable Segment — Stacked Area (FY22A–FY31E)",
              "APD FY24 & FY26 Form 10-K Note 24; Base Case model projections [ASSUMPTION].")

    add_h2(doc, "2.2 Company History & The 2025–2026 Strategic Reset")
    render_markdown_block(doc, res_secs.get("2. Company History & Strategic Reset", ""))
    add_chart(doc, "chart_08_gaap_vs_adjusted_oi_bridge.png",
              "Figure 8 - GAAP vs. Adjusted Operating Income & Clean-Energy Exit Reset (FY22A–FY27E)",
              "APD FY24 & FY26 Form 10-K Note 4; Q4 FY26 Earnings Release (2026-11-05).")

    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_markdown_block(doc, res_secs.get("3. Management Team & Corporate Governance", ""))

    add_h2(doc, "2.4 Products, Supply Modes & Technology")
    render_markdown_block(doc, res_secs.get("4. Products, Supply Modes & Technology", ""))
    add_chart(doc, "chart_05_supply_mode_mix.png",
              "Figure 5 - Revenue by Supply Mode: On-site vs. Merchant vs. Equipment (FY22A–FY31E)",
              "APD FY24 Form 10-K Note 7 & FY26 Form 10-K Note 5; Base Case model [ASSUMPTION].")

    add_h2(doc, "2.5 Customers & Go-to-Market Strategy")
    render_markdown_block(doc, res_secs.get("5. Customers & Go-to-Market Strategy", ""))
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Revenue by Geography (Country of Origin) — Stacked Bar (FY22A–FY31E)",
              "APD FY24 & FY26 Form 10-K Note 24; Base Case model [ASSUMPTION].")

    add_h2(doc, "2.6 Industry Overview & Competitive Landscape")
    render_markdown_block(doc, res_secs.get("6. Industry Overview", ""))
    render_markdown_block(doc, res_secs.get("7. Competitive Landscape", ""))
    add_chart(doc, "chart_06_segment_operating_margins.png",
              "Figure 6 - Regional Segment Operating Margins vs. Consolidated Adjusted OM (FY22A–FY31E)",
              "APD FY24 & FY26 Form 10-K Note 24; Base Case model [ASSUMPTION].")

    add_h2(doc, "2.7 Market Opportunity (TAM / SAM / SOM)")
    render_markdown_block(doc, res_secs.get("8. Market Opportunity (TAM / SAM / SOM)", ""))
    add_chart(doc, "chart_09_equity_affiliates_income_and_dividends.png",
              "Figure 9 - Equity Affiliates' Income & Cash Dividend Conversion (FY22A–FY31E)",
              "APD FY26 Form 10-K Note 8; Base Case model (75% cash dividend payout [ASSUMPTION]).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis")

    add_h2(doc, "3.1 Historical Financial Performance (FY2022A–FY2026A)")
    add_body(doc, "Air Products' five-year historical record illustrates the sharp divergence between its resilient underlying industrial gas cash flows and the GAAP earnings volatility caused by its 2021–2024 clean-energy investment surge and subsequent 2025–2026 strategic reset. Consolidated revenue moved from $12,698.6M in FY2022A (elevated by European natural gas energy pass-through) to $12,037.3M in FY2025A (reflecting the September 30, 2024 Honeywell LNG divestiture), before rebounding +7.9% YoY to $12,990.9M in FY2026A driven by Americas on-site volumes (+10.8% segment sales), Europe pricing/energy pass-through (+8.6%), and Asia electronics/helium recovery (+5.7%).")
    add_body(doc, "Critically, underlying Adjusted Operating Income expanded steadily from $2,412.5M (19.0% margin) in FY2022A to $3,175.2M (24.4% margin) in FY2026A—a +540 bps structural margin expansion over four years. Meanwhile, Operating Adjusted EBITDA (ex-Equity Affiliates, SBC expensed) rose from $3,750.7M (29.5% margin) in FY2022A to $4,697.1M (36.2% margin) in FY2026A, and Management Adjusted EBITDA (including Equity Affiliates) climbed from $4,247.0M (33.4%) to $5,445.0M (41.9%). On a GAAP basis, Operating Income swung from +$4,466.1M in FY2024A (boosted by the $1,575.6M LNG sale gain) to -$877.0M in FY2025A and +$23.3M in FY2026A due to $6,898.9M of combined FY25–FY26 Business and Asset Actions.")

    # Extracted Historical & Projected Summary Income Statement (FY22A-FY31E split cleanly into Hist + Proj or compact 8-yr FY24A-FY31E)
    yrs_8 = [4, 5, 6, 7, 8, 9, 10, 11]  # FY24A..FY31E
    is_hdrs = ["Income Statement ($M, except EPS)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Consolidated Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in yrs_8],
        ["YoY Growth %"] + [fmt_pct(ws_is.cell(7, c).value) for c in yrs_8],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(8, c).value) for c in yrs_8],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in yrs_8],
        ["Gross Margin %"] + [fmt_pct(ws_is.cell(10, c).value) for c in yrs_8],
        ["Selling & Administrative (incl. SBC)"] + [fmt_m(ws_is.cell(11, c).value) for c in yrs_8],
        ["Research & Development"] + [fmt_m(ws_is.cell(12, c).value) for c in yrs_8],
        ["Special Items (BAA / Activism / Gains)"] + [fmt_m(-ws_is.cell(13, c).value - ws_is.cell(14, c).value + ws_is.cell(15, c).value) for c in yrs_8],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(17, c).value) for c in yrs_8],
        ["Adjusted Operating Income (Non-GAAP)"] + [fmt_m(ws_is.cell(38, c).value) for c in yrs_8],
        ["Adjusted Operating Margin %"] + [fmt_pct(ws_is.cell(39, c).value) for c in yrs_8],
        ["Equity Affiliates' Income"] + [fmt_m(ws_is.cell(19, c).value) for c in yrs_8],
        ["Interest Expense (Net of Capitalized)"] + [fmt_m(ws_is.cell(20, c).value) for c in yrs_8],
        ["Income Tax Expense (Benefit)"] + [fmt_m(ws_is.cell(23, c).value) for c in yrs_8],
        ["Net Income Attributable to APD (GAAP)"] + [fmt_m(ws_is.cell(29, c).value) for c in yrs_8],
        ["Adjusted Net Income (Non-GAAP)"] + [fmt_m(ws_is.cell(46, c).value) for c in yrs_8],
        ["Operating Adjusted EBITDA (ex-Eq. Aff.)"] + [fmt_m(ws_is.cell(42, c).value) for c in yrs_8],
        ["Management Adjusted EBITDA (incl. Eq.)"] + [fmt_m(ws_is.cell(44, c).value) for c in yrs_8],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(34, c).value) for c in yrs_8],
        ["Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(47, c).value) for c in yrs_8],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[2.20] + [0.60]*8,
        highlight_rows={0, 9, 16, 19},
        font_size=7.4,
        source_note="Audited APD Financial Model (Income Statement tab); FY24A–FY26A exact per FY26 Form 10-K; FY27E–FY31E Base Case [ASSUMPTION]."
    )

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2027E–FY2031E [ASSUMPTION])")
    proj_bullets = [
        "**Segment Revenue Build (6.3% 5-Year CAGR to $17,645.4M):** Americas compounds at +5.6% CAGR ($5,681.7M → $7,424.9M) on U.S. Gulf Coast hydrogen pipeline pricing, new on-sites, and the Alberta net-zero H₂ start-up in FY28E. Asia grows +5.1% CAGR ($3,458.7M → $4,436.6M) on semiconductor electronics gases and helium stabilization. Europe grows +4.3% CAGR ($3,242.2M → $4,002.6M). Middle East & India ramps sharply from $129.1M (FY26A) to $1,196.7M by FY31E as consolidated NEOM green ammonia commercial sales scale via the Yara distribution agreement across FY27E–FY29E.",
        "**Gross Margin & OpEx Leverage (+520 bps Adjusted OM Expansion):** Consolidated Gross Margin expands from 31.6% (FY26A) to 32.2% (FY27E) and 36.0% by FY31E as high-margin take-or-pay on-site mix rises toward 57.8% and NEOM/Alberta generate positive fixed-cost leverage. Selling & Administrative expense falls from 7.0% of sales (FY26A) to 6.0% by FY31E via global cost-reduction savings, while R&D holds steady at 0.7% and SBC remains strictly expensed at 0.42% of revenue.",
        "**The Capitalized-Interest Step-Up (Crucial EPS Driver):** Gross interest incurred rises moderately from $674.8M (FY26A) to ~$710M–$755M (FY27E–FY29E) as low-coupon legacy notes (e.g., 1.85% 2027 notes) refinance at higher rates, before falling toward $699M by FY31E on debt paydown. Simultaneously, capitalized interest drops sharply from $454.4M (FY26A) to $351.9M (FY27E), $206.9M (FY28E), and $86.8M (FY31E) as construction projects enter commercial service—driving GAAP P&L interest expense from $220.4M (FY26A) to $350.4M (FY27E), $534.3M (FY28E), and $612.6M (FY31E). This explains why FY27E Adjusted EPS ($14.37, +6.8% YoY, matching $14.15–$14.50 guidance) grows slower than Adjusted Operating Income (+9.4%).",
        "**CapEx Normalization, Working Capital & Capital Allocation:** Consolidated GAAP CapEx steps down from $4,203.9M (FY26A, 32.4% of sales) to $3,351.0M (FY27E, 24.4%; Non-GAAP CapEx $3.30B inside $3.0B–$3.5B guidance), $2,758.6M (FY28E, 18.6%), $2,411.3M (FY29E, 15.1%), $2,244.8M (FY30E, 13.3%), and $2,170.4M (FY31E, 12.3%). Working capital absorbs -$372.5M in FY27E (reflecting cash settlement of FY26 accrued project exit/severance liabilities as DPO normalizes from 146.6d to 132.0d), aided by $247.6M net proceeds from the October 2026 China coal gasifier sale. Dividends increase 2.5%–6.0% annually ($7.22 → $8.95/sh), Net Debt declines by $3.4B ($16.45B → $13.04B; Net Debt/Op. EBITDA falls from 3.50x to 1.81x), and disciplined share repurchases ($300M–$800M/yr) resume in FY29E.",
    ]
    for pb in proj_bullets:
        add_bullet(doc, pb, square=False)

    add_chart(doc, "chart_07_margin_expansion_trajectory.png",
              "Figure 7 - Consolidated Profitability Margin Progression (FY22A–FY31E)",
              "APD FY24 & FY26 Form 10-K; Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_12_eps_trajectory_and_guidance.png",
              "Figure 12 - Adjusted Diluted EPS Trajectory vs. FY2027 Management Guidance ($14.15–$14.50)",
              "APD Q4 FY26 Earnings Release (2026-11-05); Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_capitalized_interest_cliff.png",
              "Figure 13 - Gross Interest Incurred vs. Capitalized Interest & P&L Interest Expense (FY22A–FY31E)",
              "APD FY26 Form 10-K Note 15; Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_and_deleveraging.png",
              "Figure 14 - Principal Debt Maturity Schedule (FY26 10-K Note 15) & Net Leverage Deleveraging",
              "APD FY26 Form 10-K Note 15; Base Case draft model [ASSUMPTION].")

    add_h2(doc, "3.3 Scenario Analysis (Bear / Base / Bull)")
    add_body(doc, "Our workbook's single live scenario switch (Scenarios!C5: 1=Bear, 2=Base, 3=Bull) stress-tests revenue growth, gross margin, OpEx leverage, CapEx normalization, equity affiliate growth, tax rates, terminal growth, and exit multiples simultaneously across all three financial statements and valuation tabs with zero balance-sheet discrepancy (0.00 across all 10 years in all 3 cases).")

    scen_hdrs = ["Scenario Metric (FY26A–FY31E)", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    scen_rows = [
        ["FY26A–FY31E Revenue CAGR", fmt_pct(cases["Bear"]["rev_cagr"]), fmt_pct(cases["Base"]["rev_cagr"]), fmt_pct(cases["Bull"]["rev_cagr"])],
        ["FY2031E Consolidated Revenue ($M)", fmt_m(cases["Bear"]["rev_fy26_31"][-1]), fmt_m(cases["Base"]["rev_fy26_31"][-1]), fmt_m(cases["Bull"]["rev_fy26_31"][-1])],
        ["FY2031E Adjusted Operating Margin %", fmt_pct(cases["Bear"]["fy31_ebit_margin"]), fmt_pct(cases["Base"]["fy31_ebit_margin"]), fmt_pct(cases["Bull"]["fy31_ebit_margin"])],
        ["FY2031E Operating Adjusted EBITDA ($M)", fmt_m(cases["Bear"]["op_ebitda_fy26_31"][-1]), fmt_m(cases["Base"]["op_ebitda_fy26_31"][-1]), fmt_m(cases["Bull"]["op_ebitda_fy26_31"][-1])],
        ["FY2027E Adjusted Diluted EPS ($)", fmt_eps(cases["Bear"]["adj_eps_fy26_31"][1]), fmt_eps(cases["Base"]["adj_eps_fy26_31"][1]), fmt_eps(cases["Bull"]["adj_eps_fy26_31"][1])],
        ["FY2031E Adjusted Diluted EPS ($)", fmt_eps(cases["Bear"]["adj_eps_fy26_31"][-1]), fmt_eps(cases["Base"]["adj_eps_fy26_31"][-1]), fmt_eps(cases["Bull"]["adj_eps_fy26_31"][-1])],
        ["FY2031E Consolidated Levered FCF ($M)", fmt_m(cases["Bear"]["fcf_fy26_31"][-1]), fmt_m(cases["Base"]["fcf_fy26_31"][-1]), fmt_m(cases["Bull"]["fcf_fy26_31"][-1])],
        ["FY2031E Net Debt ($M)", fmt_m(cases["Bear"]["net_debt_fy26_31"][-1]), fmt_m(cases["Base"]["net_debt_fy26_31"][-1]), fmt_m(cases["Bull"]["net_debt_fy26_31"][-1])],
        ["Terminal Growth (g) / Exit Multiple", "2.25% / 15.0x", "2.75% / 16.5x", "3.25% / 18.0x"],
        ["Implied Perpetuity DCF / Exit DCF ($)", f"${cases['Bear']['perp_dcf_price']:.2f} / ${cases['Bear']['exit_dcf_price']:.2f}", f"${cases['Base']['perp_dcf_price']:.2f} / ${cases['Base']['exit_dcf_price']:.2f}", f"${cases['Bull']['perp_dcf_price']:.2f} / ${cases['Bull']['exit_dcf_price']:.2f}"],
        ["Blended Implied Value ($ / vs. $319.09)", f"${cases['Bear']['blended_target_raw']:.2f} (-19.4%, SELL)", f"${cases['Base']['blended_target_raw']:.2f} (-2.6%, HOLD)", f"${cases['Bull']['blended_target_raw']:.2f} (+16.0%, BUY)"],
    ]
    add_styled_table(
        doc, scen_hdrs, scen_rows,
        col_widths=[2.65, 1.45, 1.45, 1.45],
        highlight_rows={6, 10},
        font_size=8.1,
        source_note="Audited Excel model Scenarios & Valuation Summary tabs (verified across Case 1, Case 2, Case 3) [ASSUMPTION]."
    )
    add_chart(doc, "chart_15_scenario_revenue_and_fcf.png",
              "Figure 15 - Bear / Base / Bull Scenario Revenue & Levered FCF Pathways (FY26A–FY31E)",
              "Audited Excel model Scenarios tab [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    add_h1(doc, "4. Valuation Analysis & 12-Month Price Target")

    add_h2(doc, "4.1 Valuation Methodology & Accounting Symmetry")
    render_markdown_block(doc, val_secs.get("2. Accounting & Enterprise Value Bridge Precision (Zero Double-Counting)", ""))

    add_h2(doc, "4.2 Weighted Average Cost of Capital (WACC)")
    render_markdown_block(doc, val_secs.get("3. Weighted Average Cost of Capital (WACC) Build", ""))

    add_h2(doc, "4.3 Discounted Cash Flow (DCF) Analysis & Sensitivity Matrices")
    render_markdown_block(doc, val_secs.get("4. Discounted Cash Flow (DCF) Analysis", ""))
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18 - DCF Perpetuity Growth 5×5 Sensitivity Heatmap (WACC × Terminal g)",
              "Audited model DCF tab (live SUMPRODUCT 5×5 sensitivity table; center E76 = $225.69).", width_in=5.7)
    add_chart(doc, "chart_29_dcf_exit_sensitivity_heatmap.png",
              "Figure 19 - DCF Exit Multiple 5×5 Sensitivity Heatmap (WACC × Exit EV/EBITDA, Strict EOY t=5.0)",
              "Audited model DCF tab (live SUMPRODUCT 5×5 sensitivity table; center E85 = $347.94).", width_in=5.7)

    add_h2(doc, "4.4 Comparable Company Analysis")
    render_markdown_block(doc, val_secs.get("5. Comparable Company Analysis", ""))
    add_chart(doc, "chart_16_peer_ev_ebitda_benchmarking.png",
              "Figure 16 - Peer Benchmarking: LTM Operating EV/EBITDA vs. EBITDA Margin",
              "Yahoo Finance market data (2026-11-27); audited Comparable Companies tab.")
    add_chart(doc, "chart_17_peer_forward_pe_comparison.png",
              "Figure 17 - Forward P/E Multiple Comparison Across Industrial Gases & Specialty Chemicals",
              "Yahoo Finance consensus forward P/E (2026-11-27); APD Base Case FY27E Adjusted EPS ($14.37).")

    add_h2(doc, "4.5 Blended Price Target, Football Field & Catalysts")
    render_markdown_block(doc, val_secs.get("6. Blended 12-Month Target Price & Scenario Probability Cross-Check", ""))
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 20 - Air Products (NYSE: APD) Valuation Football Field Summary",
              "Audited model Valuation Summary tab; Yahoo Finance 52-week range (2026-11-27).")
    render_markdown_block(doc, val_secs.get("7. Key Upcoming Catalysts & Rating Upgrade/Downgrade Triggers", ""))

    doc.add_page_break()

    # =========================================================================
    # APPENDICES A, B, AND C (MANDATORY)
    # =========================================================================
    add_h1(doc, "Appendix A: Extended Financial Model Schedules")

    add_h2(doc, "A.1 Cash Flow Statement Summary (FY2024A–FY2031E, $M)")
    cf_hdrs = ["Cash Flow Line Item ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_rows = [
        ["Net Income (Cont. Ops, APD)"] + [fmt_m(ws_cf.cell(6, c).value) for c in yrs_8],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in yrs_8],
        ["Business & Asset Actions (Non-Cash)"] + [fmt_m(ws_cf.cell(9, c).value) for c in yrs_8],
        ["Undistributed Eq. Aff. Earnings"] + [fmt_m(ws_cf.cell(11, c).value) for c in yrs_8],
        ["Share-Based Compensation"] + [fmt_m(ws_cf.cell(12, c).value) for c in yrs_8],
        ["Working Capital Changes"] + [fmt_m(ws_cf.cell(14, c).value) for c in yrs_8],
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(15, c).value) for c in yrs_8],
        ["GAAP Capital Expenditures"] + [fmt_m(ws_cf.cell(17, c).value) for c in yrs_8],
        ["Cash Used for Investing (CFI)"] + [fmt_m(ws_cf.cell(20, c).value) for c in yrs_8],
        ["Net Debt Issuance / (Repayment)"] + [fmt_m(ws_cf.cell(22, c).value) for c in yrs_8],
        ["Dividends Paid to Shareholders"] + [fmt_m(ws_cf.cell(23, c).value) for c in yrs_8],
        ["Share Repurchases / Other CFF"] + [fmt_m(ws_cf.cell(25, c).value) for c in yrs_8],
        ["Cash from Financing (CFF)"] + [fmt_m(ws_cf.cell(26, c).value) for c in yrs_8],
        ["Ending Cash and Cash Items"] + [fmt_m(ws_cf.cell(30, c).value) for c in yrs_8],
        ["Consolidated Levered FCF"] + [fmt_m(ws_cf.cell(34, c).value) for c in yrs_8],
        ["Memo: Non-GAAP CapEx"] + [fmt_m(ws_cf.cell(38, c).value) for c in yrs_8],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.20] + [0.60]*8,
        highlight_rows={6, 13, 14},
        font_size=7.4,
        source_note="Audited APD Financial Model (Cash Flow Statement tab); FY24A–FY26A exact per FY26 Form 10-K; FY27E–FY31E Base Case [ASSUMPTION]."
    )

    add_h2(doc, "A.2 Consolidated Balance Sheet & Credit Metrics (FY2024A–FY2031E, $M)")
    bs_hdrs = ["Balance Sheet & Credit ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash and Cash Items"] + [fmt_m(ws_bs.cell(6, c).value) for c in yrs_8],
        ["Trade Receivables, Net"] + [fmt_m(ws_bs.cell(8, c).value) for c in yrs_8],
        ["Inventories"] + [fmt_m(ws_bs.cell(9, c).value) for c in yrs_8],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(13, c).value) for c in yrs_8],
        ["Investment in Equity Affiliates"] + [fmt_m(ws_bs.cell(15, c).value) for c in yrs_8],
        ["Plant and Equipment, Net"] + [fmt_m(ws_bs.cell(16, c).value) for c in yrs_8],
        ["Total Assets"] + [fmt_m(ws_bs.cell(24, c).value) for c in yrs_8],
        ["Payables & Accrued Liabilities"] + [fmt_m(ws_bs.cell(27, c).value) for c in yrs_8],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(32, c).value) for c in yrs_8],
        ["Total Gross Debt (All Tranches)"] + [fmt_m(ws_bs.cell(54, c).value) for c in yrs_8],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(40, c).value) for c in yrs_8],
        ["APD Shareholders' Equity"] + [fmt_m(ws_bs.cell(47, c).value) for c in yrs_8],
        ["Noncontrolling Interests (NCI)"] + [fmt_m(ws_bs.cell(48, c).value) for c in yrs_8],
        ["Total Liabilities & Equity"] + [fmt_m(ws_bs.cell(50, c).value) for c in yrs_8],
        ["Balance Sheet Check (= 0.0)"] + [fmt_m(ws_bs.cell(51, c).value) for c in yrs_8],
        ["Net Debt (Gross Debt − Cash)"] + [fmt_m(ws_bs.cell(56, c).value) for c in yrs_8],
        ["Net Debt / Operating Adj. EBITDA"] + [fmt_x(ws_bs.cell(58, c).value) for c in yrs_8],
        ["Interest Coverage (Op. EBITDA / Int.)"] + [fmt_x(ws_bs.cell(60, c).value) for c in yrs_8],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.20] + [0.60]*8,
        highlight_rows={6, 13, 14, 15},
        font_size=7.4,
        source_note="Audited APD Financial Model (Balance Sheet tab); Balance Check = 0.0 in all 10 historical & projected years across Bear, Base, and Bull."
    )

    add_h1(doc, "Appendix B: Data Sources & Primary Filing References")
    sources = [
        ("SEC EDGAR — Air Products FY2026 Form 10-K (FY Ended Sept 30, 2026; filed Nov 19, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2969/000000296926000050/apd-20260930.htm"),
        ("SEC EDGAR — Q4 FY2026 Earnings Release, Form 8-K Exhibit 99.1 (filed Nov 5, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2969/000000296926000043/exhibit99130sep26.htm"),
        ("SEC EDGAR — Form 8-K: Board Nomination of Carol Williams (filed Nov 18, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2969/000119312526467126/d136262dex991.htm"),
        ("SEC EDGAR — Form 8-K: Louisiana Clean Energy Complex Exit & Yara NEOM Agreement (filed Jun 30, 2026)",
         "https://www.sec.gov/Archives/edgar/data/2969/000119312526289427/d97956dex991.htm"),
        ("SEC EDGAR — 2026 Definitive Proxy Statement, DEF 14A (filed Dec 11, 2025)",
         "https://www.sec.gov/Archives/edgar/data/2969/000130817925000643/apd-20251210.htm"),
        ("SEC EDGAR — Air Products FY2024 Form 10-K (filed Nov 21, 2024)",
         "https://www.sec.gov/Archives/edgar/data/2969/000000296924000056/apd-20240930.htm"),
        ("SEC EDGAR XBRL CompanyFacts Structured Feed (CIK 0000002969; accessed Nov 30, 2026)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000002969.json"),
        ("Yahoo Finance Market & Peer Data (APD, LIN, AI.PA, 4091.T, ECL, SHW, PPG, DD, EMN, ^GSPC, XLB, ^TNX; as of Nov 27, 2026)",
         "https://finance.yahoo.com/quote/APD/"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        r_b = p.add_run("•  ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    disclosures = [
        ("Draft Status Notice:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading or portfolio execution."),
        ("Not Investment Advice:", "This draft is prepared solely for internal informational and analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument."),
        ("Data Sources, GAAP vs. Non-GAAP & Assumption Disclosure:", "Historical financial data are extracted directly from Air Products and Chemicals, Inc.'s primary SEC filings (FY2026 Form 10-K filed November 19, 2026; FY2024 Form 10-K filed November 21, 2024; Q4 FY2026 Earnings Release filed November 5, 2026; 2026 DEF 14A filed December 11, 2025) and market feeds as of November 27, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial projections and valuation multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human review and revision. Any figure that could not be verified from a primary source is marked [UNSOURCED]."),
        ("Standardized Rating Definitions:", "BUY: Implied 12-month expected price return >= +15.0%. HOLD: Implied 12-month expected price return between -10.0% and +15.0%. SELL: Implied 12-month expected price return <= -10.0%."),
    ]
    for heading, text in disclosures:
        add_bullet(doc, f"**{heading}** {text}", square=False, font_size=8.8, space_after=4.0)

    signoff_rows = [
        ["Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Date / Market Data As-Of", "November 30, 2026 / November 27, 2026 Close ($319.09)"],
        ["Status", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
    ]
    add_styled_table(doc, ["Review Sign-Off Field", "Status / Placeholder"], signoff_rows, col_widths=[2.4, 4.6], highlight_rows={3}, font_size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
