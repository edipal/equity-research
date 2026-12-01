#!/usr/bin/env python3
"""
FactSet Research Systems Inc. (NYSE: FDS) — Task 5 Institutional Initiation Report Builder (.docx)
Programmatically assembles FDS_Initiation_Report_2026-11-30.docx integrating:
  - Page 1 Institutional INITIATING COVERAGE Tearsheet (compact, fits Page 1 cleanly)
  - Page 2 Dynamic Word TOC field + Document Footers (DRAFT banner + Page X of Y)
  - Investment Thesis & Risks
  - Verbatim Task 1 Company 101 prose (converted cleanly to native Word styles; zero raw markdown)
  - Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios (tables read live from audited Excel)
  - Multi-Methodology Valuation Analysis (WACC, EOY DCF, 5x5 Sensitivities, 10-Peer Comps, 50/25/25 Blend, Football Field)
  - All 22 embedded 300 DPI PNG charts (sized <= 6.0" width)
  - Appendices A (Extended Model Tables), B (Clickable Hyperlink References), C (Mandatory Disclosures & Disclaimers)
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
FDS_DIR = REPO_ROOT / "research" / "companies" / "FDS"
MODEL_PATH = FDS_DIR / "models" / "FDS_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = FDS_DIR / "reports" / "FDS_Research_Document_2026-11-30.md"
VALUATION_MD = FDS_DIR / "reports" / "FDS_Valuation_Analysis_2026-11-30.md"
CHART_DIR = FDS_DIR / "reports" / "charts"
OUT_DOCX = FDS_DIR / "reports" / "FDS_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
WARN_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)


# ---------------------------------------------------------------------------
# XML & Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` markdown cleanly into native Word runs (zero raw tokens left!)."""
    # Strip backticks cleanly (keep inner text)
    clean = text.replace("`", "")
    # Split on **...** and *...*
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_re.finditer(clean):
        if m.start() > pos:
            r = p.add_run(clean[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(clean):
        r = p.add_run(clean[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color


def add_h1(doc, text: str) -> None:
    p = doc.add_heading(level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("`", ""))
    r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    # Bottom accent line
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)


def add_h2(doc, text: str) -> None:
    p = doc.add_heading(level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("`", ""))
    r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB


def add_h3(doc, text: str) -> None:
    p = doc.add_heading(level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("`", ""))
    r.font.name = "Calibri"; r.font.size = Pt(10.2); r.font.bold = True; r.font.color.rgb = DARK_RGB


def add_body_p(doc, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet_p(doc, text: str, glyph: str = "•", space_after: float = 3.5, font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.08
    r_g = p.add_run(f"{glyph} ")
    r_g.font.name = "Calibri"; r_g.font.size = Pt(font_size); r_g.font.bold = True; r_g.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    rc = cap_p.add_run(caption.replace("`", ""))
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source.replace('`', '')}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.italic = True; rs.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    cell_pad: int = 35,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        rc = cp.add_run(caption.replace("`", ""))
        rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]._tr
    hdr_trPr = hdr_tr.get_or_add_trPr()
    hdr_trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for c_idx, h in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("`", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths:
            cell.width = Inches(col_widths[c_idx])

    # Data rows
    for r_idx, row_data in enumerate(rows):
        tr = tbl.rows[r_idx + 1]
        is_hl = r_idx in highlight_rows
        is_b = r_idx in bold_rows or is_hl
        fill = TOTAL_HEX if is_hl else (ZEBRA_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            cell = tr.cells[c_idx]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=max(18, cell_pad - 8), bottom=max(18, cell_pad - 8), left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_b; r.font.color.rgb = DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[c_idx])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(4)
        rs = sp.add_run(f"Source: {source.replace('`', '')}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.6); rs.font.italic = True; rs.font.color.rgb = MUTED_RGB


def fmt_curr(v, dec=1) -> str:
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    if v < 0:
        return f"(${abs(v):,.{dec}f})"
    return f"${v:,.{dec}f}"


def fmt_pct(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v * 100:.{dec}f}%"


def fmt_mult(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:.{dec}f}x"


def parse_research_sections(md_text: str) -> dict[str, list[str]]:
    """Split Task 1 Research Document into clean numbered sections (1..9)."""
    sections: dict[str, list[str]] = {}
    curr_key = None
    for raw_ln in md_text.splitlines():
        ln = raw_ln.strip()
        m = re.match(r"^##\s+(\d+)\.\s+(.*)$", ln)
        if m:
            curr_key = m.group(1)
            sections[curr_key] = [m.group(2)]
            continue
        if curr_key is not None:
            if ln.startswith("---"):
                continue
            sections[curr_key].append(raw_ln)
    return sections


def render_md_lines(doc, lines: list[str]) -> None:
    """Render Task 1 markdown lines (paragraphs, ### subheadings, bullets, markdown tables) cleanly into Word."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln:
            i += 1
            continue
        if ln.startswith("### "):
            add_h3(doc, ln[4:].replace("**", "").replace("`", ""))
            i += 1
            continue
        # Detect markdown pipe table
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s\-:|]+\|$", lines[i + 1].strip()):
            hdr = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            # Clean widths proportionally to fit 6.8" text width
            n_c = len(hdr)
            cw = [1.4, 1.0, 2.1, 2.3] if n_c == 4 else [6.8 / n_c] * n_c
            add_styled_table(doc, hdr, t_rows, col_widths=cw, font_size=7.8)
            continue
        if ln.startswith("- "):
            add_bullet_p(doc, ln[2:], glyph="•", space_after=3.0, font_size=9.3)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), glyph="▪", space_after=3.5, font_size=9.3)
            i += 1
            continue
        add_body_p(doc, ln, space_after=4.2, font_size=9.4)
        i += 1


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    curr_px = float(ws_dcf["C8"].value)
    target_px = float(ws_val["B8"].value)
    target_raw = float(ws_val["F19"].value)
    ret_px = float(ws_val["B9"].value)
    div_yld = float(ws_val["B10"].value)
    tot_ret = float(ws_val["B11"].value)
    mcap = float(ws_dcf["C12"].value)
    ev_curr = float(ws_dcf["C18"].value)
    gross_debt = float(ws_dcf["C13"].value)
    cash_sti = float(ws_dcf["C16"].value)
    net_debt = float(ws_dcf["C19"].value)
    dil_sh = float(ws_dcf["C11"].value)
    wacc_v = float(ws_wacc["C28"].value)
    rf_v = float(ws_wacc["C6"].value)
    rating = str(ws_val["B6"].value)

    doc = docx.Document()
    # Page setup: US Letter, 0.75" left/right, 0.65" top/bottom -> 7.0" printable width
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Footer: Draft disclaimer + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   FactSet Research Systems Inc. (NYSE: FDS)   |   Page ")
        r_f1.font.name = "Calibri"; r_f1.font.size = Pt(7.5); r_f1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        r_f2 = fp.add_run(" of ")
        r_f2.font.name = "Calibri"; r_f2.font.size = Pt(7.5); r_f2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_d = t_draft.rows[0].cells[0]
    c_d.width = Inches(7.0)
    set_cell_shading(c_d, WARN_HEX)
    set_cell_margins(c_d, top=30, bottom=30, left=60, right=60)
    p_d = c_d.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0); p_d.paragraph_format.space_after = Pt(0)
    rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.font.bold = True; rd.font.color.rgb = RED_RGB

    # Masthead Header Bar
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_hdr)
    c_hl, c_hr = t_hdr.rows[0].cells[0], t_hdr.rows[0].cells[1]
    c_hl.width = Inches(4.7); c_hr.width = Inches(2.3)
    set_cell_shading(c_hl, NAVY_HEX); set_cell_shading(c_hr, NAVY_HEX)
    set_cell_margins(c_hl, top=55, bottom=55, left=80, right=60)
    set_cell_margins(c_hr, top=55, bottom=55, left=60, right=80)
    p_hl = c_hl.paragraphs[0]; p_hl.paragraph_format.space_after = Pt(0)
    r1 = p_hl.add_run("INITIATING COVERAGE\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(9.0); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p_hl.add_run("FactSet Research Systems Inc. (NYSE: FDS)")
    r2.font.name = "Calibri"; r2.font.size = Pt(14.5); r2.font.bold = True; r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p_hr = c_hr.paragraphs[0]; p_hr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p_hr.paragraph_format.space_after = Pt(0)
    r3 = p_hr.add_run("Financial Data & Analytics\nReport Date: November 30, 2026\nMarket Close: November 27, 2026")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.2); r3.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Top Split Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(2); p_sp.paragraph_format.space_after = Pt(2)
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_top)
    c_tl, c_tr = t_top.rows[0].cells[0], t_top.rows[0].cells[1]
    c_tl.width = Inches(2.85); c_tr.width = Inches(4.15)
    set_cell_margins(c_tl, top=30, bottom=30, left=40, right=60)
    set_cell_margins(c_tr, top=20, bottom=20, left=40, right=20)

    # Rating Box inside left cell
    set_cell_shading(c_tl, ZEBRA_HEX)
    p_rb = c_tl.paragraphs[0]; p_rb.paragraph_format.space_after = Pt(2); p_rb.paragraph_format.line_spacing = 1.08
    r_rt = p_rb.add_run(f"Rating: {rating.upper()}\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(12.5); r_rt.font.bold = True; r_rt.font.color.rgb = GREEN_RGB
    kv_lines = [
        ("Price (2026-11-27):", f"${curr_px:.2f}"),
        ("12M Target Price:", f"${target_px:.2f} ({ret_px*100:+.1f}%)"),
        ("12M Total Return:", f"{tot_ret*100:+.1f}% (incl. {div_yld*100:.1f}% div)"),
        ("52-Week Range:", "$185.00 – $348.00"),
        ("Market Cap (TSM):", f"${mcap/1000:.2f}B ({dil_sh:.2f}M sh)"),
        ("Enterprise Value:", f"${ev_curr/1000:.2f}B"),
        ("Net Debt / EBITDA:", "1.25x ($1,105M Net Debt)"),
        ("Bear / Base / Bull:", "$280 / $402 / $514"),
    ]
    for k, v in kv_lines:
        rk = p_rb.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.bold = True; rk.font.color.rgb = DARK_RGB
        rv = p_rb.add_run(f"{v}\n")
        rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = DARK_RGB
    r_an = p_rb.add_run("\nPrepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: November 30, 2026 | SEC CIK: 0001013237")
    r_an.font.name = "Calibri"; r_an.font.size = Pt(7.5); r_an.font.italic = True; r_an.font.color.rgb = MUTED_RGB

    # Figure 1 inside right cell
    p_fig1 = c_tr.paragraphs[0]; p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_vs_sp500.png"), width=Inches(3.50))
    p_f1s = c_tr.add_paragraph(); p_f1s.paragraph_format.space_before = Pt(0); p_f1s.paragraph_format.space_after = Pt(0)
    rf1s = p_f1s.add_run("Figure 1: FDS 24M Price vs. S&P 500. Source: Yahoo Finance (2026-11-27), draft model.")
    rf1s.font.name = "Calibri"; rf1s.font.size = Pt(7.0); rf1s.font.italic = True; rf1s.font.color.rgb = MUTED_RGB

    # Section Thesis Bar
    p_sp2 = doc.add_paragraph(); p_sp2.paragraph_format.space_before = Pt(1); p_sp2.paragraph_format.space_after = Pt(1)
    t_bar = doc.add_table(rows=1, cols=1)
    t_bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    cb = t_bar.rows[0].cells[0]; cb.width = Inches(7.0)
    set_cell_shading(cb, LTBLUE_HEX); set_cell_margins(cb, top=25, bottom=25, left=60, right=60)
    pb = cb.paragraphs[0]; pb.paragraph_format.space_after = Pt(0)
    rbar = pb.add_run("INITIATING COVERAGE — BUY ($402.00 PT) | GENAI FEARS MISPRICE A 47-YEAR COMPOUNDER AT 14.4x EBITDA")
    rbar.font.name = "Calibri"; rbar.font.size = Pt(9.0); rbar.font.bold = True; rbar.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiate at Buy with a $402.00 12-Month Target (+24.4% Price Upside; +25.9% Total Return).** FactSet's drawdown from ~$490 highs to a $185 trough left shares at 14.4x LTM EV/EBITDA (12.7x FY27E) and a 6.1% FCF yield (-27% vs. 19.8x peers). Our 50/25/25 target (EOY Perpetuity DCF $379.84 @ 8.46% WACC / 2.75% g; Exit DCF $433.93 @ 15.5x; Comps $415.97 @ 16.0x) keeps SBC expensed and offers ~2.5:1 Bull/Bear skew ($514 vs. $280).",
        "**Q4 FY2026 Commercial Inflection Refutes AI Obsolescence.** Organic ASV accelerated to a 3-year high of +7.0% YoY ($2,568.2M; record +$86M Q4), AI ASV more than doubled YoY, and Q4 renewal lengths rose ~30% alongside FactSet's first-to-market production MCP server and FactSet AI agents. Annual ASV retention stayed >95% across 9,258 clients (+2.9%) and 260,671 users (+9.8%), with Q4 growth in Wealth (+9%), Dealmakers (+9%), Infrastructure (+8%), and Buy-Side (+5%).",
        "**Post-Restructuring GAAP Margin Inflection Under New JPMorgan/BlackRock C-Suite.** FY2026 GAAP operating margin fell -395 bps to 28.3% due to $65.7M of non-recurring restructuring ($46.2M) and CEO onboarding ($19.5M) charges. CEO Sanoke Viswanathan (ex-JPMorgan) and CFO Joshua Warren (ex-Envestnet/BlackRock) reaffirmed FY2027 guidance ($2,600M–$2,625M rev, 31.0%–32.0% GAAP margin) and FY2029 targets (~6% org. rev CAGR, >=36% Adj. EBIT margin, ~10% Adj. EPS CAGR) [ASSUMPTION].",
        "**CUSIP Monopoly, >100% FCF Conversion & 27-Year Dividend Aristocrat.** Exclusive ABA CUSIP/CINS authority ($1,385M net intangible) plus LiquidityBook OMS and Irwin IR anchor $707.5M FY2026 Levered FCF (28.6% margin). FDS returned $808.1M in FY2026 ($644.0M buybacks retiring 2.61M shares + $164.2M dividends) at 1.25x Net Debt/EBITDA (Baa3 / BBB+). Risks: GenAI seat erosion, Mar 2027 $500M debt refinancing, C-suite execution, and active-to-passive outflows.",
    ]
    p_sp3 = doc.add_paragraph(); p_sp3.paragraph_format.space_before = Pt(1); p_sp3.paragraph_format.space_after = Pt(1)
    for btxt in p1_bullets:
        add_bullet_p(doc, btxt, glyph="■", space_after=1.8, font_size=7.9)

    # Bottom Financial Summary Table on Page 1 (FY24A-FY28E pulled live from Excel)
    p1_cols = [4, 5, 6, 7, 8]  # D..H = FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdr = ["Financial & Valuation Summary ($M)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_curr(ws_is.cell(6, c).value, 1) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value, 1) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_curr(ws_is.cell(14, c).value, 1) for c in p1_cols],
        ["GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(15, c).value, 1) for c in p1_cols],
        ["Adjusted Operating Margin (Non-GAAP)"] + [fmt_pct(ws_is.cell(43, c).value, 1) for c in p1_cols],
        ["GAAP Operating EBITDA ($M, SBC Exp.)"] + [fmt_curr(ws_is.cell(34, c).value, 1) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(28, c).value:.2f}" for c in p1_cols],
        ["Adjusted Diluted EPS (Non-GAAP, $)"] + [f"${ws_is.cell(45, c).value:.2f}" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_curr(ws_cf.cell(38, c).value, 1) for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [fmt_mult(ev_curr / ws_is.cell(34, c).value, 1) for c in p1_cols],
        ["P / Adjusted Diluted EPS (x)"] + [fmt_mult(curr_px / ws_is.cell(45, c).value, 1) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        col_widths=[2.60, 0.88, 0.88, 0.88, 0.88, 0.88],
        bold_rows={0, 2, 5, 7, 8},
        highlight_rows={9, 10},
        font_size=7.3,
        cell_pad=22,
        source="FactSet FY2026 Form 10-K (filed 2026-10-20), internal draft model (A=Actual, E=Estimate [ASSUMPTION]); valuation multiples at $323.12 (2026-11-27).",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(4)
    rtoc_n = p_toc_note.add_run("Dynamic Table of Contents (automatically populated on Word/LibreOffice rendering):")
    rtoc_n.font.name = "Calibri"; rtoc_n.font.size = Pt(8.5); rtoc_n.font.italic = True; rtoc_n.font.color.rgb = MUTED_RGB

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    # Clean visual roadmap box on Page 2
    roadmap_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "Rating (Buy), $402.00 PT (+24.4%), Stock Chart, 4 Thesis Bullets, Summary Financials"],
        ["Section 1", "Investment Thesis & Key Risks", "5 Quantified Pillars, Disconfirming Evidence, Thesis-Break Triggers, Risk Summary"],
        ["Section 2", "Company 101 (Task 1 Research)", "Overview, History, C-Suite Bios, Products/AI/CUSIP, Customers, Industry, 10 Peers, TAM, 12 Risks"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY22A–FY26A Performance, FY27E–FY31E Drivers [ASSUMPTION], Bear/Base/Bull, IS/CF/BS Tables"],
        ["Section 4", "Valuation Analysis", "Gross-Cap WACC (8.46%), EOY DCF (Perp & Exit), 5×5 Sensitivities, 10-Peer Comps, Football Field"],
        ["Appendices", "Model Tables, Sources & Disclosures", "Appendix A (10-Year Statements), Appendix B (SEC Hyperlinks), Appendix C (Mandatory Disclaimers)"],
    ]
    add_styled_table(
        doc, ["Report Section", "Title", "Key Analytical Scope"], roadmap_rows,
        col_widths=[1.05, 2.25, 3.70], bold_rows={0}, font_size=8.3,
        caption="Report Navigation & Deliverable Architecture",
        source="Internal draft initiation workflow (`initiating-coverage` Tasks 1–5; audited workbook FDS_Financial_Model_2026-11-30.xlsx).",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & KEY RISKS")
    add_body_p(
        doc,
        "We initiate coverage of **FactSet Research Systems Inc. (NYSE: FDS)** with a **Buy** rating and a **12-month Price Target of $402.00** (+24.4% price upside from the November 27, 2026 close of $323.12; +25.9% total return including a 1.5% forward dividend yield). Over the past 18 months, FDS suffered a sharp valuation de-rating — falling from ~$490 highs to an early-2026 trough of $185.00 — as investors extrapolated generative AI seat-compression fears and reacted negatively to temporary FY2026 GAAP margin compression (-395 bps to 28.3%). Our deep fundamental audit of FactSet's FY2026 Form 10-K (filed October 20, 2026), Q4 FY2026 results, and November 10, 2026 Investor Day outlook reveals that the market is mispricing a mission-critical, 95%+ retention recurring financial data compounder at **14.4x LTM EV/EBITDA (12.7x FY27E)** — a **-27% discount** to its 19.8x peer median — precisely as commercial momentum and GAAP margins inflect higher."
    )

    add_h2(doc, "1.1 Five Quantified Investment Thesis Pillars")
    thesis_pillars = [
        "**Pillar 1 — GenAI Is Expanding Data & Workflow Monetization, Not Eroding FactSet's Moat:** Rather than losing relevance to public LLMs, FactSet's FY2026 commercial performance accelerated sharply: Organic ASV grew **+7.0% YoY to $2,568.2M** (record +$168.2M full-year and +$86M Q4 additions — its strongest growth in three years), **AI solutions ASV more than doubled YoY**, and average Q4 renewal contract lengths jumped **~30%** as FactSet migrated clients onto multi-year enterprise platform agreements combining subscription minimums with consumption-based API/AI tiers (FY2026 Form 10-K; Q4 FY2026 Earnings Release). Launching the industry's first production-grade **Model Context Protocol (MCP)** server positions FactSet as the authoritative, deterministic, audit-trailed data backbone for institutional AI agents.",
        "**Pillar 2 — Immediate +330 bps GAAP Margin Inflection in FY2027E Under Refreshed Leadership:** FY2026 GAAP operating margin dipped to 28.3% primarily due to **$65.7M of non-recurring items** ($46.2M restructuring/severance and $19.5M CEO onboarding charges), while Non-GAAP Adjusted operating margin held resilient at 34.5%. With headcount streamlined by -2.8% YoY to 12,444 and one-time charges rolling off, new CEO Sanoke Viswanathan (ex-JPMorgan Operating Committee) and CFO Joshua Warren (ex-Envestnet/BlackRock) reaffirmed FY2027 GAAP operating margin guidance of **31.0%–32.0%** (our Base model: **31.6%**) and a medium-term FY2029 algorithm targeting **>=36% Adjusted operating margin** [ASSUMPTION].",
        "**Pillar 3 — CUSIP Global Services Quasi-Monopoly & Multi-Vertical Diversification:** FactSet's $1.925B acquisition of **CUSIP Global Services** (exclusive ABA global identifier issuer; $1,385.1M net intangible amortized over 36 years) plus FY2025 acquisitions **LiquidityBook** ($243.2M cloud-native OMS/IBOR/FIX network) and **Irwin** ($120.2M corporate IR platform) broaden FactSet far beyond active-equity terminals. In Q4 FY2026, Organic ASV grew across every client vertical: **Wealth (+9%)**, **Dealmakers (+9%)**, **Market Infrastructure (+8%)**, and **Institutional Buy-Side (+5%)**.",
        "**Pillar 4 — Elite Cash Conversion (>100% Adj. NI) Fueling Disciplined Share Retirement & 27-Year Dividend Streak:** FactSet generated **$822.2M of Operating Cash Flow (+13.2% YoY)** and **$707.5M of Levered Free Cash Flow (28.6% FCF margin; 107% of Adjusted Net Income)** in FY2026. Management opportunistically repurchased **2.61M shares ($644.0M at ~$247/sh avg.)** and paid $164.2M in dividends (raising its quarterly payout +5.5% to $1.16/sh — its **27th consecutive annual increase**). Even after returning $808.1M (114% of FCF), Net Leverage sits at a conservative **1.25x GAAP EBITDA** (`Baa3` / `BBB+`), enabling Base Case Adjusted EPS to compound at **11.5% CAGR** through FY2031E (vs. Investor Day ~10% target) [ASSUMPTION].",
        "**Pillar 5 — Dislocated Valuation with Asymmetric ~2.5:1 Bull/Bear Skew:** Trading at 14.4x LTM EV/EBITDA, 16.4x FY27E Adjusted P/E, and a 6.1% FCF yield (double the 3.1% peer median), FDS prices in near-zero terminal growth. Even after conservatively **expensing 100% of SBC ($81M–$92M/yr)** in GAAP EBIT and DCF UFCF, applying EOY discounting at 8.46% WACC, and applying a discounted 15.5x–16.0x EBITDA multiple vs. 19.8x peers, our blended target reaches **$402.00 (+24.4%)** with **$514 Bull (+59.2%) vs. $280 Bear (-13.2%)**.",
    ]
    for p_txt in thesis_pillars:
        add_bullet_p(doc, p_txt, glyph="■", space_after=4.0, font_size=9.3)

    add_chart(
        doc, "chart_05_organic_asv_and_growth.png",
        "Figure 5 - Ending Annual Subscription Value (ASV) & Organic ASV Growth Inflection (FY2022A–FY2031E)",
        "FactSet FY2024–FY2026 Form 10-K MD&A; internal draft model estimates (FY27E–FY31E [ASSUMPTION]).",
    )

    add_h2(doc, "1.2 Balanced Assessment: Disconfirming Evidence & Thesis-Break Triggers")
    add_body_p(
        doc,
        "Maintaining analytical objectivity requires acknowledging meaningful disconfirming signals observed in FY2026: (i) GAAP operating margin declined -395 bps to 28.3% while Cost of Services rose +210 bps to 49.4% on cloud hosting and capitalized software amortization; (ii) client logo retention ticked down -100 bps (from 91% to 90%) despite >95% dollar ASV retention; (iii) sweeping C-suite turnover (CEO, CFO, CTO, CAIO, CPO within 12 months) creates transitional execution risk; and (iv) refinancing $500M of 2.90% Senior Notes maturing March 1, 2027 in a ~4.94% 10-year Treasury market will raise annual interest expense. Our hard **thesis-break triggers** requiring an immediate downgrade review are: (1) Organic ASV growth falling below **3.5%** for two consecutive quarters or Annual ASV retention dropping below **93.5%**; (2) FY2027 GAAP operating margin missing the **31.0%** guidance floor; or (3) any adverse ABA/regulatory disruption to CUSIP Global Services."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY OVERVIEW & INDUSTRY DEEP DIVE (COMPANY 101)")
    res_sections = parse_research_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    # Render Sections 1..9 from Task 1 verbatim with strategic inline charts
    sec_chart_map = {
        "1": ("chart_08_segment_operating_margins.png", "Figure 8 - FY2026A GAAP Segment Revenue & Operating Income Profitability (Note 16)", "FactSet FY2026 Form 10-K Note 16 (Segment Information)."),
        "4": ("chart_06_clients_and_users_growth.png", "Figure 6 - Institutional Client Base & Professional User Expansion (FY2022A–FY2031E)", "FactSet FY2024–FY2026 Form 10-K; internal draft model [ASSUMPTION]."),
        "5": ("chart_07_asv_per_client_and_retention.png", "Figure 7 - Implied ASV per Client ($K) & Annual ASV Retention (>95%)", "FactSet FY2026 Form 10-K MD&A; internal draft model [ASSUMPTION]."),
    }
    for sec_num in [str(n) for n in range(1, 10)]:
        if sec_num not in res_sections:
            continue
        sec_title = res_sections[sec_num][0]
        add_h2(doc, f"2.{sec_num} {sec_title.title()}")
        render_md_lines(doc, res_sections[sec_num][1:])
        if sec_num in sec_chart_map:
            cfn, ccap, csrc = sec_chart_map[sec_num]
            add_chart(doc, cfn, ccap, csrc)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Performance (FY2022A–FY2026A)")
    add_body_p(
        doc,
        "Over the five-year period from FY2022A through FY2026A, FactSet compounded consolidated GAAP revenues at **7.7% annually** (from $1,843.9M to $2,476.3M), boosted initially by the March 2022 CUSIP Global Services acquisition (+13.1% in FY2023) before stabilizing into mid-to-high single-digit organic expansion (+5.6% in FY2024, +5.4% in FY2025, and accelerating to **+6.7% in FY2026**). Following post-CUSIP integration, GAAP operating margin expanded +645 bps from 25.8% (FY2022) to 32.2% (FY2025) before stepping down temporarily to **28.3% in FY2026** due to $46.2M in restructuring/severance and $19.5M in CEO onboarding costs. Crucially, underlying cash generation never faltered: Operating Cash Flow expanded at an **11.2% 4-year CAGR** (from $538.3M to $822.2M), and Levered Free Cash Flow surged **+14.6% YoY in FY2026 to $707.5M** (28.6% FCF margin; 107.3% conversion of Adjusted Net Income)."
    )

    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 2 - FactSet Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)",
        "FactSet FY2024 & FY2026 Form 10-K; internal draft model estimates [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 - FactSet Revenue by Workflow Solution Pillar (FY2022A–FY2031E)",
        "FactSet management disclosures, FY2026 Form 10-K total revenue, internal workflow mix estimates [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 - FactSet GAAP Revenue by Geographic Segment (FY2022A–FY2031E)",
        "FactSet FY2024 & FY2026 Form 10-K Note 16; internal draft model estimates [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_09_geographic_country_mix.png",
        "Figure 9 - Geographic Revenue by Country of Client Domicile (FY2024A–FY2031E)",
        "FactSet FY2026 Form 10-K Note 16; internal draft model estimates [ASSUMPTION].",
    )

    # Segment & KPI Table (FY24A-FY31E)
    seg_cols = [4, 5, 6, 7, 8, 9, 10, 11]  # FY24A..FY31E
    seg_hdr = ["Revenue Model & KPIs", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    seg_rows = [
        ["Americas ($M)"] + [fmt_curr(ws_rev.cell(6, c).value, 1) for c in seg_cols],
        ["EMEA ($M)"] + [fmt_curr(ws_rev.cell(9, c).value, 1) for c in seg_cols],
        ["Asia Pacific ($M)"] + [fmt_curr(ws_rev.cell(12, c).value, 1) for c in seg_cols],
        ["Total GAAP Revenue ($M)"] + [fmt_curr(ws_rev.cell(15, c).value, 1) for c in seg_cols],
        ["Total YoY Growth (%)"] + [fmt_pct(ws_rev.cell(16, c).value, 1) for c in seg_cols],
        ["Ending ASV ($M)"] + [fmt_curr(ws_rev.cell(30, c).value, 1) for c in seg_cols],
        ["Organic ASV Growth (%)"] + [fmt_pct(ws_rev.cell(31, c).value, 1) for c in seg_cols],
        ["Total Clients (ASV >=$10k)"] + [f"{int(round(ws_rev.cell(32, c).value)):,}" for c in seg_cols],
        ["Total Users (Professionals)"] + [f"{int(round(ws_rev.cell(33, c).value)):,}" for c in seg_cols],
        ["ASV per Client ($K)"] + [fmt_curr(ws_rev.cell(34, c).value, 1) for c in seg_cols],
    ]
    add_styled_table(
        doc, seg_hdr, seg_rows,
        col_widths=[1.88, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64],
        bold_rows={3, 5}, highlight_rows={3}, font_size=7.4,
        caption="Table 1 - Revenue Model by GAAP Segment & Subscription KPIs (FY2024A–FY2031E)",
        source="FactSet FY2026 Form 10-K (Note 16 & MD&A); internal draft model (`Revenue Model` tab; FY27E–FY31E [ASSUMPTION]).",
    )

    add_h2(doc, "3.2 Base Case Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    add_body_p(
        doc,
        "Our Base Case (`Case = 2`) anchors FY2027E strictly within management's reaffirmed November 10, 2026 Investor Day guidance and extends through FY2031E in alignment with FactSet's FY2029 medium-term financial algorithm:"
    )
    assump_bullets = [
        "**Revenue Growth (5.9% FY26A–FY31E CAGR):** FY2027E total revenue reaches **$2,614.9M (+5.6% YoY)** — dead-center of management's $2,600M–$2,625M guidance — driven by Americas (+5.6% to +6.2%), EMEA (+4.8% to +5.4%), and Asia Pacific (+7.5% to +8.2%). Revenue reaches **$3,303.0M by FY2031E**, supported by Wealth, Dealmakers, LiquidityBook OMS cross-sell, and AI/MCP data-feed consumption.",
        "**Gross & Operating Margin Inflection (+580 bps GAAP EBIT Expansion FY26A–FY31E):** Cost of Services improves from 49.4% (FY26A) to 48.3% (FY27E) and 46.8% (FY31E) as FY2026 restructuring charges roll off and existing intangible amortization steps down from $141.3M (FY27E) to $72.1M (FY31E) per Note 7. SG&A normalizes from 22.3% (FY26A, inflated by $19.5M CEO onboarding) to 20.1% (FY27E) and 19.1% (FY31E). Resulting **GAAP Operating Margin rebounds +330 bps to 31.6% in FY2027E** (midpoint of 31.0%–32.0% guidance) and reaches **34.1% by FY2031E** (Non-GAAP Adjusted Operating Margin reaches **36.0%**, matching Investor Day's >=36% target).",
        "**Strict SBC Expensing & Reinvestment Discipline:** Stock-Based Compensation normalizes from 3.4% in FY26A (elevated by CEO PSO onboarding) to 2.8%–3.1% ($81M–$92M/yr) and remains **100% expensed in GAAP EBIT, EBITDA, and DCF UFCF** (zero add-back). CapEx (PP&E + capitalized internal-use software) moderates gradually from 4.6% (FY26A) to 4.2% (FY31E) as initial AI Foundry platform investments scale.",
        "**Taxes, Interest & Capital Allocation:** Effective tax rate normalizes from 17.9% (FY26A, aided by -1.4% UTP resolution in Note 8) to 19.5% in FY27E and 19.0% thereafter. In FY27E, FactSet retires its maturing $500M 2.90% 2027 Senior Notes via $375M refinancing plus $125M net paydown (reducing Gross Debt to $1,245.6M), followed by $25M/yr deleveraging, **$350M–$550M/yr FCF-funded share repurchases** (shrinking diluted shares from 36.61M in FY26A to **30.44M by FY31E**), and +5.5%–6.0% annual dividend growth ($4.52 -> $6.02/sh).",
    ]
    for a_b in assump_bullets:
        add_bullet_p(doc, a_b, glyph="•", space_after=3.5, font_size=9.2)

    add_chart(
        doc, "chart_10_gross_and_operating_margins.png",
        "Figure 10 - Profitability Margins: FY2026 Trough to FY2027E–FY2031E Margin Expansion",
        "FactSet FY2026 Form 10-K; Nov 10, 2026 Investor Day 8-K; internal draft model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_11_ebitda_and_margin.png",
        "Figure 11 - GAAP Operating EBITDA ($M) & Margin % (SBC Strictly Expensed)",
        "FactSet Form 10-Ks (GAAP EBIT + D&A); internal draft model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_13_gaap_vs_adj_eps_bridge.png",
        "Figure 13 - GAAP Diluted EPS vs. Adjusted Diluted EPS Compounding (FY2022A–FY2031E)",
        "FactSet FY2026 Form 10-K; internal draft model [ASSUMPTION].",
    )

    add_h2(doc, "3.3 Cash Flow, Capital Returns & Balance Sheet Strength")
    add_body_p(
        doc,
        "FactSet's subscription billing model generates negative incremental working capital drag and exceptional free cash flow conversion. In our Base Case, Levered Free Cash Flow grows from **$707.5M (FY26A)** to **$745.7M (FY27E)** and **$1,028.0M by FY31E** (31.1% FCF margin; averaging **108.8% conversion of Adjusted Net Income**, comfortably exceeding management's >90% Investor Day benchmark). Over FY2027E–FY2031E, cumulative Levered FCF totals **$4,440.0M** — funding **$3,245.4M in cumulative buybacks and dividends** while transitioning FactSet's balance sheet from **1.25x Net Debt/EBITDA ($1,104.7M Net Debt)** at FY26-end to a **Net Cash position (-0.22x; -$289.9M Net Debt)** by FY31E."
    )

    add_chart(
        doc, "chart_12_fcf_and_conversion.png",
        "Figure 12 - Operating Cash Flow, Levered Free Cash Flow ($M) & FCF Margin (%)",
        "FactSet FY2024 & FY2026 Form 10-K; internal draft model (`Cash Flow Statement` tab) [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_15_capital_allocation_and_buybacks.png",
        "Figure 15 - Capital Return Engine (Buybacks + Dividends) & Diluted Share Count Shrinkage",
        "FactSet Form 10-Ks; internal draft model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_16_leverage_and_debt_maturity.png",
        "Figure 16 - Post-CUSIP Deleveraging & Contractual Debt Maturity Profile ($1,375M Principal)",
        "FactSet FY2026 Form 10-K Note 10 (Debt) & Balance Sheet; internal draft model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_17_sbc_and_capex_intensity.png",
        "Figure 17 - Reinvestment & Non-Cash Intensity: D&A, CapEx & Strictly Expensed SBC",
        "FactSet FY2026 Form 10-K Note 7 & Note 14; internal draft model [ASSUMPTION].",
    )

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (`Scenarios` Tab)")
    add_body_p(
        doc,
        "Our integrated workbook contains a single live `Case` selector (`1=Bear, 2=Base, 3=Bull`) on the `Scenarios` tab driving all three statements and DCF valuation simultaneously (verified Balance Sheet Check = `$0.00` across every year in all three cases):"
    )
    scen_hdr = ["Scenario Parameter / Output", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    scen_rows = [
        ["Scenario Probability Weight [ASSUMPTION]", "20%", "60%", "20%"],
        ["FY2027E Revenue ($M)", "$2,566.6", "$2,614.9", "$2,640.4"],
        ["FY2031E Revenue ($M)", "$2,863.4", "$3,303.0", "$3,555.1"],
        ["5-Year Revenue CAGR (FY26A–FY31E)", "3.0%", "5.9%", "7.5%"],
        ["FY2027E GAAP Operating Margin (%)", "30.3%", "31.6%", "32.4%"],
        ["FY2031E GAAP Operating Margin (%)", "29.5%", "34.1%", "37.2%"],
        ["FY2027E GAAP / Adjusted Diluted EPS ($)", "$16.44 / $18.40", "$17.73 / $19.70", "$18.62 / $20.60"],
        ["Perpetuity Terminal Growth (g) / Exit Mult", "2.00% / 13.0x", "2.75% / 15.5x", "3.25% / 18.0x"],
        ["DCF Perpetuity / Exit / Comps ($/sh)", "$253 / $287 / $329", "$380 / $434 / $416", "$491 / $574 / $500"],
        ["Blended 12M Value (50/25/25) ($/sh)", "$280.38 (-13.2%)", "$402.40 (+24.5%)", "$514.40 (+59.2%)"],
    ]
    add_styled_table(
        doc, scen_hdr, scen_rows,
        col_widths=[2.65, 1.45, 1.45, 1.45],
        bold_rows={3, 5, 9}, highlight_rows={9}, font_size=8.0,
        caption="Table 2 - Bear / Base / Bull Scenario Operating & Valuation Comparison",
        source="Internal draft model (`Scenarios` & `Valuation Summary` tabs; LibreOffice-verified across Case 1/2/3).",
    )
    add_chart(
        doc, "chart_14_bear_base_bull_revenue.png",
        "Figure 14 - Bear / Base / Bull Scenario Revenue Trajectories (FY2026A–FY2031E)",
        "FactSet FY2026 Form 10-K baseline; internal draft `Scenarios` tab [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS")

    add_h2(doc, "4.1 Gross-Capitalization WACC Build (8.46%)")
    add_body_p(
        doc,
        "We derive FactSet's **8.46% WACC** using a gross-capitalization 3-tranche structure (`Market Cap E + Total Gross Debt D + Preferred Stock P`; strictly bounded 0%–100% and summing to 100.00%, never Net Debt weights), anchored to live November 27, 2026 market yields (`^TNX` 10-Year US Treasury = **4.94%**), a 5-year monthly Blume-adjusted equity beta of **0.80** (`raw 0.694`), a standard **5.00% ERP**, and FactSet's Moody's `Baa3` / Fitch `BBB+` Stable investment-grade debt cost (**6.09% pre-tax**; **4.58% after-tax** using the 24.7% U.S. federal + state statutory tax rate from FY26 10-K Note 8)."
    )
    wacc_rows = [
        ["Risk-Free Rate (10-Year U.S. Treasury, ^TNX)", "4.94%", "Live ^TNX closing yield on 2026-11-27 (4.936%)"],
        ["5Y Monthly Raw Beta / Blume-Adjusted Beta", "0.69 / 0.80", "59-month regression vs. ^GSPC; (2/3)*0.694 + (1/3)*1.0"],
        ["Equity Risk Premium (ERP) -> Cost of Equity (Ke)", "5.00% -> 8.92%", "CAPM: 4.94% + 0.80 × 5.00% [ASSUMPTION]"],
        ["Pre-Tax Kd (Rf + 115 bps IG Spread) -> After-Tax Kd", "6.09% -> 4.58%", "Moody's Baa3 / Fitch BBB+ Stable; 24.7% marginal tax rate"],
        ["Gross Cap Weights (Equity / Gross Debt / Preferred)", "89.40% / 10.60% / 0.00%", "$11,556.7M MCap / $1,370.0M Gross Debt / $0 Pref"],
        ["Weighted Average Cost of Capital (WACC)", "8.46%", "89.40% × 8.92% + 10.60% × 4.58% (Weights Sum = 100.0%)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Institutional Methodology"], wacc_rows,
        col_widths=[2.55, 1.45, 3.00], bold_rows={2, 3, 5}, highlight_rows={5}, font_size=8.0,
        caption="Table 3 - Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="Internal draft model (`WACC` tab), Yahoo Finance (`^TNX`, `FDS`, `^GSPC`), Moody's/Fitch, FY2026 10-K Note 8 & Note 10.",
    )

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation — EOY Discounting & SBC Strictly Expensed")
    add_body_p(
        doc,
        "Our 5-year explicit DCF (`FY2027E–FY2031E`) pulls every cash flow line live from the integrated 3-statement model, treats Stock-Based Compensation strictly as an economic cash expense inside GAAP EBIT/NOPAT, and discounts all explicit cash flows and terminal values using **End-of-Year (EOY) discounting (`t = 1..5`)**. Under our Base Case (`8.46% WACC`), PV of Explicit UFCFs totals **$3,250.9M**. Adding Perpetuity Growth Terminal Value (`g = 2.75%`, PV **$11,439.3M**) yields an Enterprise Value of **$14,690.2M**, Equity Value of **$13,585.5M** (after deducting $1,370.0M Gross Debt and adding $265.3M Cash & ST Investments), and **$379.84/share (+17.6%)** across 35.77M TSM diluted shares. Cross-checking via our Exit Multiple DCF (`15.5x` FY31E GAAP EBITDA of `$1,294.8M`, discounted strictly at `(1+WACC)^5`) yields **$433.93/share (+34.3%)**."
    )
    add_body_p(
        doc,
        "**Terminal Value Concentration Diagnostic Disclosure:** PV of Terminal Value represents **77.9%** of Perpetuity Enterprise Value (80.4% in Exit Multiple DCF), exceeding the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain fundamental WACC (8.46%) and terminal growth (2.75%) inputs rather than tuning assumptions to suppress this informational warning. Elevated TV share reflects FactSet's multi-decade subscription durability (>95% retention, 47-year revenue growth streak, 36-year CUSIP life); notably, our Perpetuity TV implies a conservative exit multiple of only **13.3x FY31E GAAP EBITDA** (well below the 19.8x peer median)."
    )

    # DCF UFCF Table
    dcf_cols = [3, 4, 5, 6, 7]  # C..G = FY27E..FY31E
    dcf_hdr = ["DCF UFCF Build ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    dcf_rows = [
        ["Total Revenue"] + [fmt_curr(ws_dcf.cell(27, c).value, 1) for c in dcf_cols],
        ["GAAP EBIT (SBC Strictly Expensed)"] + [fmt_curr(ws_dcf.cell(28, c).value, 1) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT"] + [fmt_curr(ws_dcf.cell(31, c).value, 1) for c in dcf_cols],
        ["NOPAT (EBIAT)"] + [fmt_curr(ws_dcf.cell(32, c).value, 1) for c in dcf_cols],
        ["(+) Depreciation & Amortization"] + [fmt_curr(ws_dcf.cell(33, c).value, 1) for c in dcf_cols],
        ["(-) Capital Expenditures"] + [fmt_curr(ws_dcf.cell(34, c).value, 1) for c in dcf_cols],
        ["(+/-) Working Capital Cash Impact"] + [fmt_curr(ws_dcf.cell(35, c).value, 1) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_curr(ws_dcf.cell(36, c).value, 1) for c in dcf_cols],
        ["Memo: GAAP Operating EBITDA"] + [fmt_curr(ws_dcf.cell(38, c).value, 1) for c in dcf_cols],
        ["EOY Discount Factor (8.46% WACC)"] + [f"{ws_dcf.cell(40, c).value:.4f}" for c in dcf_cols],
        ["Present Value of Explicit UFCF ($M)"] + [fmt_curr(ws_dcf.cell(41, c).value, 1) for c in dcf_cols],
    ]
    add_styled_table(
        doc, dcf_hdr, dcf_rows,
        col_widths=[2.50, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_rows={0, 3, 7, 10}, highlight_rows={7, 10}, font_size=7.9,
        caption="Table 4 - 5-Year Unlevered Free Cash Flow Schedule (Base Case, EOY Discounting)",
        source="Internal draft model (`DCF` tab, live-linked to 3-statement tabs; SBC strictly expensed) [ASSUMPTION].",
    )

    add_chart(
        doc, "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 29 - Base Case DCF (Perpetuity Method) Enterprise-to-Equity Value Bridge",
        "Internal draft `DCF` tab (8.46% WACC, 2.75% g, EOY discounting; FY26 BS Gross Debt & Cash).",
    )
    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 28 - DCF Perpetuity Sensitivity 5×5 Heatmap (WACC vs. Terminal Growth g, $/share)",
        "Internal draft `DCF` tab (live SUMPRODUCT 5×5 matrix; highlighted center cell = $379.84).",
        width_in=5.65,
    )

    add_h2(doc, "4.3 Comparable Company Analysis (10 Financial Data & Analytics Peers)")
    add_body_p(
        doc,
        "Across our 10-company Financial Data & Analytics peer group (`SPGI`, `MCO`, `MSCI`, `LSEG.L`, `TRI`, `MORN`, `VRSK`, `SSNC`, `ICE`, `NDAQ`), the peer median trades at **19.8x LTM EV/EBITDA** (25th–75th IQR: **17.6x–21.3x**) and **22.9x Forward P/E** (IQR: **19.3x–23.3x**) with a **3.1% FCF yield**. FactSet trades at just **14.4x LTM EV/EBITDA (12.7x FY27E)**, **16.4x FY27E Adjusted P/E**, and a **6.1% FCF yield**. Recognizing FactSet's lower margin profile relative to proprietary-IP monopolies (`SPGI`, `MCO`, `MSCI`), we apply a conservative, regression-discounted **16.0x Base FY27E EV/EBITDA multiple** (13.5x Low / 18.5x High — still -19% below the peer median and below the 25th percentile!) to FY27E GAAP EBITDA ($998.9M), yielding **$415.97/share** ($346.15–$485.79 range)."
    )

    # Full Comps Table with mandatory Max/75th/Median/25th/Min statistics
    c_hdr = ["Company", "Ticker", "MCap ($M)", "EV ($M)", "Rev Gr.", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E", "FCF Yld"]
    c_rows = []
    for r in list(range(6, 16)) + list(range(17, 22)) + [23]:
        nm = str(ws_comps.cell(r, 1).value)
        tk = str(ws_comps.cell(r, 2).value or "")
        mc = f"${ws_comps.cell(r, 3).value:,.0f}" if isinstance(ws_comps.cell(r, 3).value, (int, float)) else "—"
        evv = f"${ws_comps.cell(r, 4).value:,.0f}" if isinstance(ws_comps.cell(r, 4).value, (int, float)) else "—"
        rg = fmt_pct(ws_comps.cell(r, 7).value, 1)
        em = fmt_pct(ws_comps.cell(r, 8).value, 1)
        er = fmt_mult(ws_comps.cell(r, 9).value, 1)
        ee = fmt_mult(ws_comps.cell(r, 11).value, 1)
        fp = fmt_mult(ws_comps.cell(r, 12).value, 1)
        fy = fmt_pct(ws_comps.cell(r, 13).value, 1)
        c_rows.append([nm, tk, mc, evv, rg, em, er, ee, fp, fy])
    add_styled_table(
        doc, c_hdr, c_rows,
        col_widths=[1.76, 0.54, 0.66, 0.66, 0.56, 0.64, 0.54, 0.62, 0.52, 0.50],
        bold_rows={10, 11, 12, 13, 14, 15}, highlight_rows={12, 15}, font_size=7.0,
        caption="Table 5 - Financial Data & Analytics Comparable Companies & Quartile Benchmarks",
        source="Yahoo Finance market data as of 2026-11-27 (LSEG.L converted @ GBP/USD 1.3045); FDS subject row linked to audited model (`Comparable Companies` tab).",
    )

    add_chart(
        doc, "chart_30_comps_margin_vs_multiple.png",
        "Figure 30 - Financial Data & Analytics Comps: LTM EBITDA Margin vs. EV/EBITDA Multiple",
        "Yahoo Finance peer multiples as of 2026-11-27; internal draft `Comparable Companies` tab.",
    )
    add_chart(
        doc, "chart_31_peer_multiples_comparison.png",
        "Figure 31 - Peer Relative Valuation: EV/LTM EBITDA & Forward NTM P/E Comparison",
        "Yahoo Finance peer multiples as of 2026-11-27; FDS multiples linked to audited model.",
    )

    add_h2(doc, "4.4 Blended Valuation Summary, Football Field & Catalysts")
    val_hdr = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted", "vs. $323.12"]
    val_rows = [
        ["DCF — Perpetuity Growth (EOY; 8.46% WACC / 2.75% g)", "$334.35", "$379.84", "$439.03", "50%", "$189.92", "+17.6%"],
        ["DCF — Exit Multiple (EOY; 15.5x FY31E EBITDA)", "$388.83", "$433.93", "$480.96", "25%", "$108.48", "+34.3%"],
        ["Financial Data & Analytics Comps (16.0x FY27E EBITDA)", "$346.15", "$415.97", "$485.79", "25%", "$103.99", "+28.7%"],
        ["Blended 12-Month Intrinsic Value (50% / 25% / 25%)", "$350.92", "$402.40", "$461.20", "100%", "$402.40", "+24.5%"],
        ["Headline 12-Month Target Price (Rounded to $1)", "—", "$402.00", "—", "—", "$402.00", "+24.4% (BUY)"],
        ["Cross-Check: Probability-Weighted Scenarios (20/60/20)", "$280.38", "$400.39", "$514.40", "0%", "—", "+23.9%"],
    ]
    add_styled_table(
        doc, val_hdr, val_rows,
        col_widths=[2.50, 0.72, 0.76, 0.72, 0.58, 0.76, 0.96],
        bold_rows={3, 4}, highlight_rows={4}, font_size=7.7,
        caption="Table 6 - Multi-Methodology Blended 12-Month Target Price Reconciliation",
        source="Internal draft `Valuation Summary` tab (FDS_Financial_Model_2026-11-30.xlsx); Market Close 2026-11-27.",
    )

    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 32 - FactSet (NYSE: FDS) Valuation Football Field Summary ($/share)",
        "Internal draft `Valuation Summary` tab; Market Close $323.12 (2026-11-27) vs. 12M Target $402.00 (BUY).",
    )

    add_body_p(
        doc,
        "**Key 12-Month Catalysts:** (1) **Q1 FY2027 Earnings (Late Dec 2026)** confirming +300+ bps post-restructuring GAAP margin expansion and sustained 5.0%–6.5% Organic ASV growth; (2) **March 1, 2027 $500M Senior Notes Refinancing** executed smoothly via FactSet's newly upsized $1.5B credit facility; (3) **Mid-FY2027 Share Repurchase Reload** ($500M+ fresh authorization as the $356M residual pool depletes); and (4) **Quarterly AI/MCP & LiquidityBook Cross-Sell Proof Points** demonstrating rising multi-year enterprise platform penetration."
    )

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED 10-YEAR FINANCIAL MODEL TABLES (FY2022A–FY2031E)")
    all_c = list(range(2, 12))
    yr_hdr = ["Line Item ($M)"] + [ws_is.cell(5, c).value.replace("FY20", "") for c in all_c]

    is_ext_rows = [
        ["Total Revenues"] + [fmt_curr(ws_is.cell(6, c).value, 1) for c in all_c],
        ["Cost of Services"] + [fmt_curr(ws_is.cell(8, c).value, 1) for c in all_c],
        ["Gross Profit"] + [fmt_curr(ws_is.cell(9, c).value, 1) for c in all_c],
        ["SG&A (+ FY22-23 Impair.)"] + [fmt_curr(ws_is.cell(11, c).value + ws_is.cell(12, c).value, 1) for c in all_c],
        ["GAAP Operating Income (EBIT)"] + [fmt_curr(ws_is.cell(14, c).value, 1) for c in all_c],
        ["Net Interest & Other"] + [fmt_curr(ws_is.cell(19, c).value, 1) for c in all_c],
        ["Pre-Tax Income (EBT)"] + [fmt_curr(ws_is.cell(20, c).value, 1) for c in all_c],
        ["Income Tax Provision"] + [fmt_curr(ws_is.cell(21, c).value, 1) for c in all_c],
        ["GAAP Net Income"] + [fmt_curr(ws_is.cell(23, c).value, 1) for c in all_c],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(26, c).value:.2f}" for c in all_c],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(28, c).value:.2f}" for c in all_c],
        ["Adjusted Diluted EPS ($)"] + [f"${ws_is.cell(45, c).value:.2f}" for c in all_c],
        ["GAAP EBITDA (SBC Exp.)"] + [fmt_curr(ws_is.cell(34, c).value, 1) for c in all_c],
        ["D&A (Embedded)"] + [fmt_curr(ws_is.cell(33, c).value, 1) for c in all_c],
        ["SBC (Strictly Expensed)"] + [fmt_curr(ws_is.cell(36, c).value, 1) for c in all_c],
    ]
    add_styled_table(
        doc, yr_hdr, is_ext_rows,
        col_widths=[1.40] + [0.56] * 10, bold_rows={0, 2, 4, 8, 10, 11, 12}, highlight_rows={4, 8, 11}, font_size=6.5,
        caption="Table A1 - Consolidated Income Statement (FY2022A–FY2031E, Base Case)",
        source="FactSet FY2024 & FY2026 Form 10-K; internal draft model (`Income Statement` tab; FY27E–FY31E [ASSUMPTION]).",
    )

    cf_bs_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_curr(ws_cf.cell(16, c).value, 1) for c in all_c],
        ["Capital Expenditures"] + [fmt_curr(ws_cf.cell(18, c).value, 1) for c in all_c],
        ["Levered Free Cash Flow"] + [fmt_curr(ws_cf.cell(38, c).value, 1) for c in all_c],
        ["Share Repurchases"] + [fmt_curr(ws_cf.cell(27, c).value, 1) for c in all_c],
        ["Cash Dividends Paid"] + [fmt_curr(ws_cf.cell(25, c).value, 1) for c in all_c],
        ["Ending Cash & Equivalents"] + [fmt_curr(ws_bs.cell(6, c).value, 1) for c in all_c],
        ["Total Assets"] + [fmt_curr(ws_bs.cell(18, c).value, 1) for c in all_c],
        ["Total Gross Debt"] + [fmt_curr(ws_bs.cell(46, c).value, 1) for c in all_c],
        ["Net Debt / (Net Cash)"] + [fmt_curr(ws_bs.cell(48, c).value, 1) for c in all_c],
        ["Total Stockholders' Equity"] + [fmt_curr(ws_bs.cell(41, c).value, 1) for c in all_c],
        ["Balance Sheet Check ($M)"] + [fmt_curr(ws_bs.cell(43, c).value, 2) for c in all_c],
        ["Net Debt / GAAP EBITDA"] + [fmt_mult(ws_bs.cell(50, c).value, 2) for c in all_c],
    ]
    add_styled_table(
        doc, yr_hdr, cf_bs_rows,
        col_widths=[1.40] + [0.56] * 10, bold_rows={0, 2, 6, 7, 8, 9, 10}, highlight_rows={2, 10}, font_size=6.5,
        caption="Table A2 - Cash Flow & Balance Sheet Highlights (FY2022A–FY2031E, Base Case)",
        source="FactSet FY2024 & FY2026 Form 10-K; internal draft model (`Cash Flow Statement` & `Balance Sheet` tabs).",
    )

    # Appendix B: Clickable Hyperlink References
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    refs = [
        ("FactSet FY2026 Form 10-K (FY Ended August 31, 2026; filed October 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1013237/000162828026066391/fds-20260831.htm"),
        ("FactSet 2026 Definitive Proxy Statement (DEF 14A; filed October 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1013237/000162828026067145/fds-20261026.htm"),
        ("FactSet Form 8-K — 2026 Investor Day Medium-Term Outlook & Reaffirmed FY2027 Guidance (November 10, 2026)", "https://www.sec.gov/Archives/edgar/data/1013237/000162828026072750/fds-20261110.htm"),
        ("FactSet Form 8-K — Q4 & Full-Year FY2026 Earnings Release (September 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1013237/000162828026063888/fds-20260924.htm"),
        ("FactSet Form 8-K — Credit Agreement Amendment No. 1 ($1.5B Revolver Extension, August 31, 2026)", "https://www.sec.gov/Archives/edgar/data/1013237/000095015726000966/form8-k.htm"),
        ("FactSet Form 8-K — CFO Transition / Appointment of Joshua Warren (April 8, 2026)", "https://www.sec.gov/Archives/edgar/data/1013237/000095010326005447/dp244995_8k.htm"),
        ("FactSet Form 8-K — CEO Succession / Appointment of Sanoke Viswanathan (June 3, 2025)", "https://www.sec.gov/Archives/edgar/data/1013237/000110465925055713/tm2516664d1_8k.htm"),
        ("SEC EDGAR Company Filings Portal — FactSet Research Systems Inc. (CIK: 0001013237)", "https://www.sec.gov/edgar/browse/?CIK=0001013237"),
        ("Fitch Ratings — FactSet Research Systems Affirmed at 'BBB+'; Outlook Stable (April 6, 2026)", "https://www.fitchratings.com/research/corporate-finance/fitch-affirms-factset-at-bbb-outlook-stable-06-04-2026"),
        ("FactSet Investor Relations Portal (Investor Day Materials & Earnings Releases)", "https://investor.factset.com/"),
    ]
    for title_r, url_r in refs:
        p_r = doc.add_paragraph()
        p_r.paragraph_format.left_indent = Inches(0.18)
        p_r.paragraph_format.first_line_indent = Inches(-0.14)
        p_r.paragraph_format.space_after = Pt(2.5)
        rb = p_r.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p_r, title_r, url_r)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI workflow assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions prior to independent human review.",
        "**Not Investment Advice:** This draft report is provided solely for internal analytical evaluation and informational purposes. Nothing herein constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument.",
        "**Data Sources, Assumptions & Accounting Basis:** All historical financial figures (FY2022A–FY2026A) are extracted directly from FactSet Research Systems Inc.'s audited SEC Form 10-K filings (CIK 0001013237) and verified against live SEC EDGAR XBRL feeds. Market prices, Treasury yields (^TNX), and peer multiples reflect Yahoo Finance closing data as of November 27, 2026. Forward projections (FY2027E–FY2031E), scenario probabilities, workflow mix estimates, and TAM figures represent illustrative analyst assumptions ([ASSUMPTION]) subject to revision. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating Definitions (Standardized 12-Month Expected Return Scale):** Buy = Expected 12-month return >= +15.0%; Hold = Expected 12-month return between -10.0% and +15.0%; Sell = Expected 12-month return <= -10.0%.",
        "**Analyst Sign-Off Block:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 30, 2026.",
    ]
    for d_txt in disc_items:
        add_body_p(doc, d_txt, space_after=4.5, font_size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
