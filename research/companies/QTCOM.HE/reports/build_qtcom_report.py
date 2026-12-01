#!/usr/bin/env python3
"""
Qt Group Oyj (NASDAQ Helsinki: QTCOM.HE) — Institutional Initiating Coverage Report Assembly (Task 5)
Builds research/companies/QTCOM.HE/reports/QTCOM.HE_Initiation_Report_2026-11-30.docx
programmatically via python-docx + openpyxl (data_only=True on LibreOffice-recalculated model).
Zero raw markdown tokens, Calibri typography, <= 6.0" charts, clickable hyperlinks, mandatory Disclosures.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
COMP_DIR = REPO_ROOT / "research" / "companies" / "QTCOM.HE"
DATA_DIR = COMP_DIR / "data"
MODEL_PATH = COMP_DIR / "models" / "QTCOM.HE_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COMP_DIR / "reports" / "QTCOM.HE_Research_Document_2026-11-30.md"
VALUATION_MD = COMP_DIR / "reports" / "QTCOM.HE_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = COMP_DIR / "reports" / "charts"
OUT_DOCX = COMP_DIR / "reports" / "QTCOM.HE_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FA"
HIGHLIGHT_HEX = "BDD7EE"
DRAFT_BG_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
GREEN_RGB = RGBColor(0x16, 0x65, 0x34)
RED_RGB = RGBColor(0x99, 0x1B, 0x1B)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=80, right=80) -> None:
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
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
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
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, color: RGBColor = DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` tokens cleanly into Word runs — zero raw markdown left!"""
    # Strip backticks cleanly (keep inner text)
    clean = text.replace("`", "")
    # Split on **bold** first
    parts = re.split(r"(\*\*[^*]+\*\*)", clean)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = paragraph.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
        else:
            # Split on *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = paragraph.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = paragraph.add_run(sp)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = color


def add_section_banner(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_heading(title.replace("`", ""), level=level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(13.5 if level == 1 else (11.5 if level == 2 else 10.5))
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, bullet_char: str = "• ", font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.2)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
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
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths:
            cell.width = Inches(col_widths[j])

    highlight_rows = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = HIGHLIGHT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = MUTED_RGB


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    p_path = CHARTS_DIR / filename
    if not p_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {p_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = MUTED_RGB


def render_markdown_section(doc: Document, md_text: str) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word styles (zero raw markdown)."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Skip markdown tables cleanly -> convert to styled Word table
        if line.strip().startswith("|") and i + 1 < len(lines) and "|---" in lines[i + 1].replace(" ", ""):
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip().strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                t_rows.append(vals)
                i += 1
            add_styled_table(doc, hdrs, t_rows, font_size=7.8)
            continue
        if line.startswith("#### "):
            add_section_banner(doc, line[5:].strip(), level=3)
        elif line.startswith("### "):
            add_section_banner(doc, line[4:].strip(), level=2)
        elif line.startswith("## "):
            add_section_banner(doc, line[3:].strip(), level=2)
        elif re.match(r"^[-*]\s+", line.strip()):
            add_bullet(doc, re.sub(r"^[-*]\s+", "", line.strip()))
        elif re.match(r"^\d+\.\s+", line.strip()):
            m = re.match(r"^(\d+\.\s+)(.*)$", line.strip())
            add_bullet(doc, m.group(2), bullet_char=m.group(1))
        else:
            add_body(doc, line.strip())
        i += 1


def extract_md_section(full_md: str, start_heading: str, end_heading: str | None = None) -> str:
    idx1 = full_md.find(start_heading)
    if idx1 == -1:
        return ""
    idx1 += len(start_heading)
    if end_heading:
        idx2 = full_md.find(end_heading, idx1)
        return full_md[idx1:idx2].strip() if idx2 != -1 else full_md[idx1:].strip()
    return full_md[idx1:].strip()


def fmt_eur(v, dec=1) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.{dec}f})" if v < 0 else f"{v:,.{dec}f}"


def fmt_pct(v, dec=1) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    scenarios = json.loads((DATA_DIR / "model_scenarios_audit.json").read_text(encoding="utf-8"))
    research_txt = RESEARCH_MD.read_text(encoding="utf-8")

    spot_px = float(ws_val["C6"].value)
    tgt_raw = float(ws_val["C7"].value)
    tgt_px = float(ws_val["C8"].value)
    upside = float(ws_val["C9"].value)
    rating = str(ws_val["C5"].value)
    mkt_cap = float(ws_val["F6"].value)
    cur_ev = float(ws_val["F11"].value)
    dil_sh = float(ws_val["F5"].value)
    wacc_val = float(ws_wacc["C30"].value)
    tg_val = float(ws_dcf["C43"].value)
    fx_val = float(ws_val["C12"].value)

    doc = Document()

    # Page Setup — Clean institutional margins (0.65" L/R -> 7.2" usable width on Letter; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr_p = sec.header.paragraphs[0]
        hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr_p.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  Qt Group Oyj (QTCOM.HE) — Initiating Coverage  |  November 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running Footer (Pages 2+)
        ftr_p = sec.footer.paragraphs[0]
        ftr_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = MUTED_RGB
        r_pg = ftr_p.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr_p.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = MUTED_RGB
        r_num = ftr_p.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(8.0); r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

        # First-Page Footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix C for Important Disclosures  |  Page 1")
        ffr.font.name = "Calibri"; ffr.font.size = Pt(7.8); ffr.font.color.rgb = RED_RGB; ffr.bold = True

    # Base Normal Style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    shade_cell(dc, DRAFT_BG_HEX)
    set_cell_margins(dc, top=30, bottom=30, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.bold = True; dr.font.name = "Calibri"; dr.font.size = Pt(8.8); dr.font.color.rgb = RED_RGB

    # Main Navy Header Bar
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(hdr_tbl)
    c_l, c_r = hdr_tbl.rows[0].cells
    c_l.width = Inches(4.7); c_r.width = Inches(2.5)
    shade_cell(c_l, NAVY_HEX); shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=60, bottom=60, left=90, right=60)
    set_cell_margins(c_r, top=60, bottom=60, left=60, right=90)
    pl = c_l.paragraphs[0]; pl.paragraph_format.space_after = Pt(0)
    rl1 = pl.add_run("INITIATING COVERAGE\n"); rl1.bold = True; rl1.font.size = Pt(14); rl1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rl2 = pl.add_run("Qt Group Oyj (NASDAQ Helsinki: QTCOM.HE)"); rl2.bold = True; rl2.font.size = Pt(11); rl2.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("November 30, 2026\n"); rr1.bold = True; rr1.font.size = Pt(10); rr1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr2 = pr.add_run("Nordic Embedded Software & DevTools\nMarket Anchor: November 27, 2026"); rr2.font.size = Pt(8.2); rr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Two-Column Split: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(2)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    tblPr_t = top_tbl._tbl.tblPr
    tblPr_t.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblPr_t.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(7.2*1440)}" w:type="dxa"/>'))
    # Explicitly update w:gridCol widths for LibreOffice Writer
    tblGrid = top_tbl._tbl.tblGrid
    for gc, w_in in zip(tblGrid.findall(qn("w:gridCol")), (2.55, 4.65)):
        gc.set(qn("w:w"), str(int(w_in * 1440)))
    remove_table_borders(top_tbl)
    tl, tr = top_tbl.rows[0].cells
    tl.width = Inches(2.55); tr.width = Inches(4.65)
    for cell_w, w_in in ((tl, 2.55), (tr, 4.65)):
        tcPr = cell_w._tc.get_or_add_tcPr()
        for existing_w in tcPr.findall(qn("w:tcW")):
            tcPr.remove(existing_w)
        tcW = OxmlElement("w:tcW")
        tcW.set(qn("w:w"), str(int(w_in * 1440)))
        tcW.set(qn("w:type"), "dxa")
        tcPr.append(tcW)
    shade_cell(tl, ZEBRA_HEX)
    set_cell_margins(tl, top=40, bottom=40, left=65, right=60)
    set_cell_margins(tr, top=10, bottom=10, left=40, right=10)

    # Left Rating Box Content
    pl_box = tl.paragraphs[0]; pl_box.paragraph_format.space_after = Pt(0); pl_box.paragraph_format.line_spacing = 1.06
    r_rat = pl_box.add_run(f"Rating: {rating.upper()}\n")
    r_rat.bold = True; r_rat.font.size = Pt(12); r_rat.font.color.rgb = GREEN_RGB
    box_lines = [
        ("Current Price (2026-11-27): ", f"EUR {spot_px:.2f}"),
        ("12M Target Price: ", f"EUR {tgt_px:.2f} ({upside*100:+.1f}%)"),
        ("Blended Raw Target: ", f"EUR {tgt_raw:.2f}"),
        ("52-Week Range: ", "EUR 18.04 – EUR 37.74"),
        ("Market Cap (Diluted): ", f"EUR {mkt_cap:,.1f}M"),
        ("Enterprise Value: ", f"EUR {cur_ev:,.1f}M"),
        ("Fully Diluted Shares: ", f"{dil_sh:.3f}M"),
        ("WACC / Terminal g: ", f"{wacc_val*100:.2f}% / {tg_val*100:.2f}%"),
        ("Spot EUR/USD FX: ", f"{fx_val:.4f}"),
        ("Dividend Yield: ", "0.0% (Deleveraging)"),
    ]
    for k_txt, v_txt in box_lines:
        rk = pl_box.add_run(k_txt); rk.font.size = Pt(8.0); rk.font.color.rgb = MUTED_RGB
        rv = pl_box.add_run(v_txt + "\n"); rv.bold = True; rv.font.size = Pt(8.0); rv.font.color.rgb = DARK_RGB
    r_an = pl_box.add_run("\nPrepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    r_an.font.size = Pt(7.3); r_an.italic = True; r_an.font.color.rgb = RED_RGB

    # Right Figure 1 Chart (clean fit with zero clipping inside 4.65in cell)
    pr_box = tr.paragraphs[0]; pr_box.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr_box.paragraph_format.space_after = Pt(1)
    pr_box.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.30))
    pr_src = tr.add_paragraph(); pr_src.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr_src.paragraph_format.space_after = Pt(0)
    rs1 = pr_src.add_run("Figure 1: QTCOM.HE 24M Price vs. OMXH25 & STOXX50E (Yahoo Finance, 2026-11-27)")
    rs1.italic = True; rs1.font.size = Pt(7.3); rs1.font.color.rgb = MUTED_RGB

    # Thesis Headline Bar
    th_tbl = doc.add_table(rows=1, cols=1)
    th_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    thc = th_tbl.rows[0].cells[0]
    shade_cell(thc, SUBHDR_HEX)
    set_cell_margins(thc, top=28, bottom=28, left=75, right=75)
    thp = thc.paragraphs[0]; thp.paragraph_format.space_after = Pt(0)
    thr = thp.add_run("INITIATING COVERAGE — BUY | EUR 43.00 TARGET (+45.2%): POST-IAR MARGIN INFLECTION & EUR 20M REORG AT 10.7x FY27E EBITDA")
    thr.bold = True; thr.font.size = Pt(8.9); thr.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets (tightened cleanly so entire tearsheet stays on Page 1)
    p1_bullets = [
        "**Initiate at Buy with EUR 43.00 12M Target (+45.2% Upside):** Following a 68% drawdown from its Feb 2025 peak (EUR 92.10), Qt Group trades at just 10.7x FY2027E EV/EBITDA and 3.0x FY2027E EV/Revenue—a ~42% discount to European/Nordic software peers (18.4x LTM median). Our blended target (50% EUR Gross-Cap Perpetuity DCF at EUR 45.45 + 50% 14.0x FY27E EV/EBITDA Comps at EUR 39.67) implies +45.2% upside with a ~5:1 Bull-to-Bear skew (Bear EUR 23.47 vs. Bull EUR 60.40).",
        "**Q3 2026 Confirms Top-Line Inflection & EUR 20M+ Restructuring Leverage:** Q3 2026 net sales jumped +27.0% YoY to EUR 51.7M while ARR compounded +32.1% YoY constant-currency to EUR 164.1M, delivering a 21.4% adjusted EBITA margin ex-restructuring. With all EUR 9.7M of reorganization severance already booked in 9M 2026 and EUR 20M+ of annual cost savings (+EUR 3M IAR security exit) fully entering FY2027E, we forecast EBITA margin snapping back from 18.0% (FY26E) to 26.0% (FY27E) and 30.5% (FY30E) [ASSUMPTION].",
        "**IAR Systems Unlocks Silicon-to-Screen Moat & Rapid Deleveraging:** The EUR 205.1M October 2025 acquisition of Swedish MCU compiler leader IAR Systems gives Qt Day-1 access to 9,000+ embedded OEM accounts and high-margin cross-sell for Qt for MCUs and Axivion/Squish QA tools. Asset-light cash conversion (EUR 40M–97M annual FCF; ~1.3% CapEx/sales) and zero dividends rapidly eliminate post-IAR Net Debt (EUR 76.5M at Q3 26), returning Qt to net cash by FY2027E–FY2028E.",
        "**Key Risks Balanced in Bear Case (EUR 23.47, -20.8%):** Downside risks include prolonged European automotive/industrial OEM capex weakness, IAR subscription-transition friction, high post-M&A goodwill/intangibles (EUR 281.0M, 132% of equity), and long-term AI seat-compression risk (mitigated by Qt's open-source LLM corpus advantage, Oct 2026 Clate AI UX launch, and pivot toward capacity-based CI/CD pricing).",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(1.8)
        p.paragraph_format.line_spacing = 1.04
        rb = p.add_run("■ "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(8.1); rb.font.color.rgb = NAVY_RGB
        add_rich_runs(p, b, font_size=8.1)

    # Page 1 Financial Summary Table (FY23A–FY28E) — compact padding to fit 100% on Page 1
    p1_cols = ["E", "F", "G", "I", "J", "K"]
    p1_hdrs = ["Financial Summary (IFRS, EUR M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Sales (Revenue)"] + [fmt_eur(ws_is[f"{c}5"].value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is[f"{c}6"].value) for c in p1_cols],
        ["Operating Profit (EBITA)"] + [fmt_eur(ws_is[f"{c}18"].value) for c in p1_cols],
        ["  EBITA Margin (%)"] + [fmt_pct(ws_is[f"{c}19"].value) for c in p1_cols],
        ["EBITDA (IFRS Reported)"] + [fmt_eur(ws_is[f"{c}15"].value) for c in p1_cols],
        ["Operating Profit (EBIT — IFRS)"] + [fmt_eur(ws_is[f"{c}21"].value) for c in p1_cols],
        ["Net Income (IFRS)"] + [fmt_eur(ws_is[f"{c}29"].value) for c in p1_cols],
        ["Diluted EPS (EUR)"] + [fmt_eur(ws_is[f"{c}34"].value, 2) for c in p1_cols],
        ["Levered Free Cash Flow"] + [fmt_eur(ws_cf[f"{c}18"].value) for c in p1_cols],
        ["EV / EBITDA (at EUR 29.62)"] + [f"{cur_ev / float(ws_is[f'{c}15'].value):.1f}x" for c in p1_cols],
        ["P / E (Diluted, at EUR 29.62)"] + [f"{spot_px / float(ws_is[f'{c}34'].value):.1f}x" for c in p1_cols],
    ]
    tbl_p1 = doc.add_table(rows=1 + len(p1_rows), cols=len(p1_hdrs))
    tbl_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_p1)
    p1_w = [2.4, 0.8, 0.8, 0.8, 0.8, 0.8, 0.8]
    for j, h in enumerate(p1_hdrs):
        cell = tbl_p1.rows[0].cells[j]; shade_cell(cell, NAVY_HEX); set_cell_margins(cell, 22, 22, 45, 45)
        cell.width = Inches(p1_w[j])
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(7.5); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, rv in enumerate(p1_rows):
        is_hl = i in {0, 2, 7}
        bg = HIGHLIGHT_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rv):
            cell = tbl_p1.rows[i + 1].cells[j]; shade_cell(cell, bg); set_cell_margins(cell, 18, 18, 45, 45)
            cell.width = Inches(p1_w[j])
            p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val)); r.bold = is_hl; r.font.name = "Calibri"; r.font.size = Pt(7.4); r.font.color.rgb = DARK_RGB
    sp1 = doc.add_paragraph(); sp1.paragraph_format.space_before = Pt(2); sp1.paragraph_format.space_after = Pt(0)
    sr1 = sp1.add_run("Source: Qt Group FY2023–FY2025 Audited Annual Reports; Q3 2026 Interim Report; internal draft model FY2026E–FY2028E [ASSUMPTION].")
    sr1.italic = True; sr1.font.name = "Calibri"; sr1.font.size = Pt(7.2); sr1.font.color.rgb = MUTED_RGB

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "Note: Page numbers update automatically upon PDF export / Word field refresh. All historical figures are audited IFRS from Qt Group Annual Reports (FY2021–FY2025) and Q1–Q3 2026 Interim Reports; all forward estimates are tagged [ASSUMPTION].", font_size=8.5)

    # Quick Guide Box on Page 2
    add_styled_table(
        doc,
        ["Report Section", "Key Analytical Focus & Embedded Deliverables"],
        [
            ["1. Investment Thesis & Key Risks", "Four core thesis pillars, disconfirming evidence, kill-switches, 12 risks across 4 categories"],
            ["2. Company 101 (Business, History, Governance)", "Full Task 1 deep dive: Dual-licensing moat, IAR M&A, 4 executive bios, products, GTM, competition, TAM"],
            ["3. Financial Analysis, Projections & Scenarios", "FY21A–FY30E IS/CF/BS & Revenue Model tables, EUR 20M reorg opex bridge, Bear/Base/Bull scenarios"],
            ["4. Valuation Analysis", "EUR Gross-Cap WACC (9.12%), Mid-Year DCF (€45.45), 5x5 Sensitivity, 10-Peer Comps (€39.67), Football Field"],
            ["Appendices A, B & C", "Extended 10-Year Financial Model Tables, Clickable Data Sources, Mandatory Draft Disclosures"],
        ],
        col_widths=[2.4, 4.8], font_size=8.4,
        caption="Table 1 — Report Navigation & Coverage Architecture"
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_body(doc, "We initiate coverage on **Qt Group Oyj (NASDAQ Helsinki: QTCOM.HE)** with a **Buy** rating and a **12-month Price Target of EUR 43.00** (blended raw EUR 42.56, **+45.2% implied upside** vs. the November 27, 2026 close of EUR 29.62). The market's severe de-rating of Qt Group from EUR 92.10 in February 2025 to below EUR 30 reflects backward-looking trauma from two FY2025 profit warnings, leverage incurred to acquire Swedish embedded compiler leader IAR Systems (EUR 205.1M in October 2025), and depressed headline 9M 2026 EBITA margins (12.1%) burdened by EUR 9.7M of one-off restructuring charges. Our bottom-up analysis indicates that **fundamental inflection has already begun in Q3 2026**, leaving investors an opportunity to buy a high-moat, 26%–30%+ EBITA-margin European software compounder at just **10.7x FY2027E EV/EBITDA**.")

    add_section_banner(doc, "1.1 Four Core Investment Thesis Pillars", level=2)
    pillars_text = [
        "**Pillar 1 — EUR 20M+ Operational Reorganization Unlocks a Mechanical FY2027E Margin Inflection:** Launched on April 20, 2026 to eliminate post-M&A duplication across Qt, froglogic, Axivion, and IAR, the reorganization targets at least EUR 20M in annual cost savings (up to 200 positions, with headcount already reduced from 1,136 at YE2025 to 1,002 by Q3 2026) plus an additional EUR 3M annual saving from discontinuing IAR's non-core embedded security sub-unit. Crucially, management confirmed in the Q3 2026 Interim Report that cumulative 9M 2026 restructuring charges of EUR 9.7M represent the estimated total severance cost to close all negotiations—meaning FY2027E opens with a clean cost base. We project Reported EBITA margin rebounding +800 bps YoY from **18.0% in FY2026E to 26.0% in FY2027E** (clearing management's strict 25.0% Performance Share Plan hurdle) and expanding to **30.5% by FY2030E** [ASSUMPTION].",
        "**Pillar 2 — Transformational IAR Systems Integration & Subscription Inflection:** Paying EUR 205.1M for IAR Systems gave Qt Group ownership of the industry-standard commercial C/C++ optimizing compiler across 15,000+ microcontroller devices and **9,000+ global embedded OEM accounts**. Because engineering teams select their MCU compiler on Day 1 of a hardware program, IAR pulls Qt upstream in the R&D funnel and creates high-margin cross-sell for Qt for MCUs, Squish, and Axivion. While IAR's FY2026 shift from perpetual licenses to ratable per-seat and capacity-based subscriptions creates temporary optical top-line drag, ARR already climbed sequentially every quarter in 2026 to **EUR 164.1M (+32.1% YoY constant currency)**, setting up IAR's return to double-digit growth in FY2027E.",
        "**Pillar 3 — Structural AI-Readiness & Regulatory Compliance Moat:** While software investors fear AI coding agents will shrink developer seats, embedded software faces stringent safety and cybersecurity mandates (EU Cyber Resilience Act, ISO 26262, IEC 62304, NVIDIA Halos CUDA safety). AI-generated code dramatically expands testing, static compliance, and certified compilation demand—directly benefiting Axivion, Squish, Coco, and IAR. Meanwhile, Qt's open-source dual-licensing model ensures its C++/QML codebase is deeply represented in frontier LLM training corpora, complemented by the October 2026 launch of the AI-native embedded UX workspace *Clate* and a deliberate shift toward hybrid seat-plus-capacity pricing.",
        "**Pillar 4 — Asset-Light Cash Generation & Rapid Deleveraging Close the ~42% Peer Discount:** Qt Group requires minimal physical capital (~1.3% CapEx/sales), generating EUR 29.5M of 9M 2026 CFO even while absorbing restructuring cash outflows. Having already repaid EUR 15.0M of bank loans in June 2026, Qt reduced Net Debt from EUR 103.1M at YE2025 to EUR 76.5M at Q3 2026. With zero dividends and EUR 60M–97M in annual FY2027E–FY2030E FCF, we model Qt returning to a **net cash position by FY2027E–FY2028E**, catalyzing multiple re-rating from **10.7x toward 14.0x FY27E EV/EBITDA** (still a conservative ~24% discount to European/Nordic peers at 18.4x).",
    ]
    for p_txt in pillars_text:
        add_body(doc, p_txt)

    add_chart(doc, "chart_05_arr_progression_quarterly.png", "Figure 2 — Annual Recurring Revenue (ARR) Progression (Q1 2025–FY2030E)", "Qt Group Q1–Q3 2026 Interim Reports; internal draft Revenue Model [ASSUMPTION].")

    add_section_banner(doc, "1.2 Disconfirming Evidence & Key Investment Risks", level=2)
    add_body(doc, "Analytical objectivity requires highlighting counter-thesis signals currently visible in primary filings: (1) **Distribution runtime softness** (-9.4% YoY in 9M 2026 to EUR 39.5M vs. peak 9M 2025); (2) **Elevated C-suite turnover** across 2025–2026 (departures of CFO Jouni Lintunen, SVP Sales, SVP SQS, and BU IAR head); (3) **High post-M&A intangibles** (EUR 166.9M goodwill + EUR 114.2M acquired intangibles = 132% of shareholders' equity); and (4) **European automotive OEM distress**. Full risk descriptions across all four institutional risk categories (Company, Industry, Financial, Macroeconomic) are detailed in Section 2.9 below and quantified in our EUR 23.47 Bear Case.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. COMPANY 101: BUSINESS, GOVERNANCE, PRODUCTS & INDUSTRY", level=1)

    sec_map = [
        ("## 1. COMPANY OVERVIEW", "## 2. COMPANY HISTORY", "2.1 Company Overview & Business Model", None),
        ("## 2. COMPANY HISTORY", "## 3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.2 Company History & M&A Evolution", ("chart_07_company_milestones_timeline.png", "Figure 3 — Qt Group Corporate History & Strategic M&A Evolution (1995–2026)", "Qt Group IR (qt.io/group) & Audited Annual Reports FY2022–FY2025.")),
        ("## 3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "## 4. PRODUCTS & SERVICES", "2.3 Management Team & Corporate Governance", ("chart_18_ownership_structure.png", "Figure 4 — Qt Group Shareholder Base & Governance Alignment (June 30, 2026)", "Qt Group Q2 2026 Half-Year Report (p. 17, Euroclear Finland Oy).")),
        ("## 4. PRODUCTS & SERVICES", "## 5. CUSTOMERS & GO-TO-MARKET", "2.4 Products, Technology & Pricing Architecture", ("chart_08_product_platform_architecture.png", "Figure 5 — Integrated Embedded Toolchain: Silicon-to-Screen-to-Certification", "Qt Group FY2025 Annual Report & 2026 Product Releases (IAR, SQS, Clate).")),
        ("## 5. CUSTOMERS & GO-TO-MARKET", "## 6. INDUSTRY OVERVIEW", "2.5 Customers, Verticals & Go-to-Market", ("chart_09_headcount_by_geography.png", "Figure 6 — Global Workforce Trajectory & FY2026 Reorganization Right-Sizing", "Qt Group Annual Reports (Note 5) & Q3 2026 Interim Report (p. 6).")),
        ("## 6. INDUSTRY OVERVIEW", "## 7. COMPETITIVE LANDSCAPE", "2.6 Industry Overview & Secular Trends", None),
        ("## 7. COMPETITIVE LANDSCAPE", "## 8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.7 Competitive Landscape & Economic Moat", ("chart_16_competitive_positioning_matrix.png", "Figure 7 — Competitive Positioning Matrix: Embedded Toolchain Landscape", "Analyst competitive assessment based on primary filings [ASSUMPTION].")),
        ("## 8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "## 9. RISK ASSESSMENT", "2.8 Market Opportunity (TAM / SAM / SOM)", ("chart_15_tam_sam_som_opportunity.png", "Figure 8 — Addressable Embedded Software & QA Market Opportunity", "Mordor Intelligence / IDC benchmarks cited in Qt IR & analyst estimates [ASSUMPTION].")),
        ("## 9. RISK ASSESSMENT", "## 10. DATA SOURCES & REFERENCES", "2.9 Comprehensive Risk Assessment", None),
    ]
    for s_hdr, e_hdr, disp_title, chart_info in sec_map:
        add_section_banner(doc, disp_title, level=2)
        chunk = extract_md_section(research_txt, s_hdr, e_hdr)
        render_markdown_section(doc, chunk)
        if chart_info:
            add_chart(doc, chart_info[0], chart_info[1], chart_info[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_section_banner(doc, "3.1 Historical Financial Performance & 2025–2026 Inflection", level=2)
    add_body(doc, "Between FY2021 and FY2024, Qt Group compounded net sales at a **19.9% 3-year CAGR** (from EUR 121.1M to EUR 209.1M) while expanding EBITA margin +810 bps to a peak **34.1% (EUR 71.2M)** in FY2024. Macroeconomic uncertainty and European automotive OEM spending delays abruptly stalled standalone organic growth in FY2025 (reported net sales +3.5% to EUR 216.3M, including EUR 8.1M of Q4 IAR Systems revenue; EBITA margin compressed to 24.0% including EUR 5.8M in one-off M&A fees). Through 9M 2026, consolidated revenue accelerated **+19.1% YoY (+21.7% CC) to EUR 165.7M**, led by a standout **Q3 2026 (+27.0% YoY to EUR 51.7M)**, lifting LTM Q3 2026 net sales to **EUR 242.8M**. While reported 9M 2026 EBITA was EUR 20.0M (12.1% margin), adjusting for EUR 9.7M of one-off reorganization severance reveals an underlying **17.9% 9M adjusted EBITA margin** and **21.4% Q3 adjusted EBITA margin**—demonstrating healthy core profitability even during Q3's seasonal trough.")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 9 — Consolidated Net Sales & YoY Growth Trajectory (FY2021A–FY2030E)", "Qt Group Audited Annual Reports; internal draft Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_06_quarterly_seasonality_cadence.png", "Figure 10 — Quarterly Revenue Seasonality & Underlying Margin Inflection (Q1 2025–Q3 2026)", "Qt Group FY2025 Bulletin & Q1–Q3 2026 Interim Statements.")

    add_section_banner(doc, "3.2 Revenue Model Disaggregation & Projection Assumptions [ASSUMPTION]", level=2)
    add_body(doc, "Our 5-year Base Case revenue forecast (**FY2026E EUR 246.3M -> FY2030E EUR 362.8M; 10.9% FY25–30E CAGR**) mirrors Qt Group's statutory Note 2 monetization streams and 4-region geographic breakdown (reconciling to exact `0.00` variance across all periods):")
    add_bullet(doc, "**Developer Licenses, QA (SQS), IAR & Consulting (65%–68% of Sales):** Modeled at +14.5% in FY2026E (reflecting full-year IAR consolidation offset by IAR's perpetual-to-subscription deferral), moderating smoothly from +13.0% (FY27E as IAR re-accelerates) to +9.0% (FY30E) on IAR cross-sell, Clate AI UX, and Axivion CUDA compliance demand [ASSUMPTION].")
    add_bullet(doc, "**Distribution Licenses / Embedded Runtimes (20%–21% of Sales):** Modeled at -8.5% in FY2026E (tracking 9M 2026A -9.4% against an exceptionally high FY2025 comparison base of EUR 56.8M), before recovering +7.5% to +8.5% in FY2027E–FY2029E as FY2023–FY2026 developer seat cohorts enter OEM mass production [ASSUMPTION].")
    add_bullet(doc, "**Maintenance Revenue (12%–13% of Sales):** Jumps +81.0% to EUR 32.0M in FY2026E on full-year IAR support/maintenance consolidation (9M 2026A already EUR 25.1M, +165.4% YoY), compounding +7.5% to +13.0% annually thereafter as recurring subscriptions scale [ASSUMPTION].")

    rev_cols = ["E", "F", "G", "H", "I", "J", "K", "L", "M"]
    rev_hdrs = ["Revenue Model (EUR M)", "FY23A", "FY24A", "FY25A", "LTM 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Dev Licenses, QA, IAR & Consulting"] + [fmt_eur(ws_rev[f"{c}6"].value) for c in rev_cols],
        ["Distribution Licenses (Runtimes)"] + [fmt_eur(ws_rev[f"{c}8"].value) for c in rev_cols],
        ["Maintenance Revenue"] + [fmt_eur(ws_rev[f"{c}11"].value) for c in rev_cols],
        ["Total Consolidated Net Sales"] + [fmt_eur(ws_rev[f"{c}13"].value) for c in rev_cols],
        ["  YoY Net Sales Growth (%)"] + [fmt_pct(ws_rev[f"{c}14"].value) for c in rev_cols],
        ["Rest of Europe (EMEA ex-FI)"] + [fmt_eur(ws_rev[f"{c}22"].value) for c in rev_cols],
        ["Finland (Domestic)"] + [fmt_eur(ws_rev[f"{c}23"].value) for c in rev_cols],
        ["North America"] + [fmt_eur(ws_rev[f"{c}24"].value) for c in rev_cols],
        ["Asia-Pacific (APAC)"] + [fmt_eur(ws_rev[f"{c}25"].value) for c in rev_cols],
        ["Ending ARR (Memo, EUR M)"] + ["N/D", "N/D"] + [fmt_eur(ws_rev[f"{c}36"].value) for c in rev_cols[2:]],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[2.16] + [0.56]*9, highlight_rows={3, 9}, font_size=7.4,
        caption="Table 2 — Disaggregated Revenue Model by Monetization Type & Geography (FY2023A–FY2030E)",
        source="Qt Group FY2023–FY2025 Annual Reports (Note 2), Q3 2026 Interim Report, and internal draft Revenue Model [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 11 — Revenue by Monetization Type (Stacked Area, FY2021A–FY2030E)", "Qt Group Note 2 Audited Filings & internal draft Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 12 — Revenue by Geographic Region (Stacked Bar, FY2023A–FY2030E)", "Qt Group Note 2 Audited Filings & internal draft Revenue Model [ASSUMPTION].")

    add_section_banner(doc, "3.3 Profitability, Margin Bridge & Operating Leverage Assumptions", level=2)
    add_body(doc, "Under Finnish IFRS reporting by nature, Qt Group's cost structure is dominated by **Personnel Expenses** (51.4% of net sales in FY2025; 58.3% ex-restructuring in 9M 2026) and **Other Operating Expenses** (IT, marketing, travel, premises; 20.6% in FY2025 incl. EUR 5.8M M&A fees). In our Base Case, **Personnel Expenses ex-restructuring compress from 55.5% (FY26E) to 52.0% (FY27E) and 48.8% (FY30E)** as the EUR 20M reorganization + EUR 3M IAR security exit fully annualize, while **Other Operating Expenses scale down from 18.2% to 16.8%**. Share-Based Compensation (0.5%–0.7% of revenue) remains strictly expensed inside Personnel Expenses. Acquisition-related **PPA Amortization** runs at EUR 13.1M in FY2026E–FY2027E before stepping down modestly to EUR 11.8M by FY2030E as older froglogic/Axivion cohorts amortize off. Consequently, **Reported EBITA expands from EUR 44.3M (18.0%) in FY2026E to EUR 71.7M (26.0%) in FY2027E and EUR 110.6M (30.5%) by FY2030E**—still 360 bps below Qt's peak standalone FY2024 margin (34.1%) to preserve conservatism [ASSUMPTION].")

    add_chart(doc, "chart_10_ebita_vs_ifrs_ebit_bridge.png", "Figure 13 — Margin Inflection: Adjusted EBITA vs. Reported EBITA vs. IFRS EBIT (FY2021A–FY2030E)", "Qt Group Audited Filings & internal draft Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_structure_and_reorg.png", "Figure 14 — Operating Cost Structure Compression & EUR 20M Reorganization Leverage", "Qt Group Audited Filings & internal draft Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_and_net_income.png", "Figure 15 — IFRS Net Income & Diluted EPS Trajectory (FY2021A–FY2030E)", "Qt Group Audited Annual Reports (Note 11) & internal draft Income Statement [ASSUMPTION].")

    add_section_banner(doc, "3.4 Cash Flow, Working Capital & Post-IAR Balance Sheet Deleveraging", level=2)
    add_body(doc, "Qt Group's asset-light business model requires minimal capital intensity (**CapEx modeled at 1.3%–1.4% of revenue**, covering office IT and selective IAS 38 capitalized development costs at IAR, vs. 0.5%–0.8% historically). Working capital gradually becomes a modest cash source (`+EUR 1.8M–5.2M/yr`) as DSO normalizes from FY2025's acquisition-distorted 98 days toward 77–84 days (already 76 days in Q3 2026) and IAR's subscription transition builds upfront short-term deferred revenue (24.0% -> 27.0% of sales). **Levered Free Cash Flow expands from EUR 39.5M (16.0% margin) in FY2026E to EUR 59.6M (21.6%) in FY2027E and EUR 96.6M (26.6%) in FY2030E**—enabling full scheduled retirement of the EUR 120M IAR bank facility across FY2026E–FY2029E (EUR 32.2M / EUR 35.0M / EUR 40.0M / EUR 20.0M) and turning **Net Debt (EUR 76.5M at Q3 2026) into Net Cash of EUR 6.1M by YE2027E and EUR 87.9M by YE2028E** [ASSUMPTION].")

    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png", "Figure 16 — Levered Free Cash Flow & FCF Margin Progression (FY2021A–FY2030E)", "Qt Group Audited Cash Flow Statements & internal draft Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_17_deleveraging_and_debt_maturity.png", "Figure 17 — Post-IAR Balance Sheet Deleveraging Pathway (FY2021A–FY2030E)", "Qt Group Audited Balance Sheets (Note 20) & internal draft Balance Sheet [ASSUMPTION].")

    add_section_banner(doc, "3.5 Bear / Base / Bull Scenario Analysis (`Scenarios` Tab)", level=2)
    add_body(doc, "All financial statements and DCF outputs dynamically toggle via a single workbook-wide `Case` selector (`Scenarios!C4`), maintaining exact `0.00` Balance Sheet and Cash Flow reconciliation across all three scenarios:")

    sc_rows = [
        ["Bear Case (Case = 1 | 20% Prob)", f"{scenarios['Bear']['cagr_25_30']*100:.1f}%", f"€{scenarios['Bear']['rev_proj'][-1]:.1f}M", f"{scenarios['Bear']['ebita_margin_pct'][1]:.1f}%", f"{scenarios['Bear']['ebita_margin_pct'][-1]:.1f}%", f"€{scenarios['Bear']['eps_proj'][1]:.2f}", f"€{scenarios['Bear']['fcf_proj'][-1]:.1f}M", f"€{scenarios['Bear']['blended_case_px']:.2f}"],
        ["Base Case (Case = 2 | 60% Prob)", f"{scenarios['Base']['cagr_25_30']*100:.1f}%", f"€{scenarios['Base']['rev_proj'][-1]:.1f}M", f"{scenarios['Base']['ebita_margin_pct'][1]:.1f}%", f"{scenarios['Base']['ebita_margin_pct'][-1]:.1f}%", f"€{scenarios['Base']['eps_proj'][1]:.2f}", f"€{scenarios['Base']['fcf_proj'][-1]:.1f}M", f"€{scenarios['Base']['blended_case_px']:.2f}"],
        ["Bull Case (Case = 3 | 20% Prob)", f"{scenarios['Bull']['cagr_25_30']*100:.1f}%", f"€{scenarios['Bull']['rev_proj'][-1]:.1f}M", f"{scenarios['Bull']['ebita_margin_pct'][1]:.1f}%", f"{scenarios['Bull']['ebita_margin_pct'][-1]:.1f}%", f"€{scenarios['Bull']['eps_proj'][1]:.2f}", f"€{scenarios['Bull']['fcf_proj'][-1]:.1f}M", f"€{scenarios['Bull']['blended_case_px']:.2f}"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "FY25–30E CAGR", "FY30E Rev", "FY27E EBITA%", "FY30E EBITA%", "FY27E EPS", "FY30E FCF", "Blended Target"],
        sc_rows,
        col_widths=[1.85, 0.78, 0.78, 0.78, 0.78, 0.70, 0.73, 0.80], highlight_rows={1}, font_size=7.6,
        caption="Table 3 — Bear / Base / Bull Scenario Operating & Valuation Summary [ASSUMPTION]",
        source="Internal draft Scenarios & Valuation Summary tabs audited across Case=1, Case=2, and Case=3."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebita.png", "Figure 18 — Bear / Base / Bull Scenario Operating Pathways (FY2026E–FY2030E)", "Internal draft Scenarios tab [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_banner(doc, "4.1 EUR Gross-Capitalization WACC & Discounted Cash Flow (50% Weight)", level=2)
    add_body(doc, "Our primary intrinsic valuation employs a 5-year **EUR Gross-Capitalization DCF** (`WACC` and `DCF` tabs) linked live to our 3-statement model. WACC is derived strictly on gross capitalization weights (`E + D + P = EUR 881.9M`, `85.64%` Equity / `14.36%` Gross Debt / `0.00%` Preferred), using the November 27, 2026 **Bank of Finland 10-Year Finnish Government Benchmark Bond yield of 3.39%** (German 10Y Bund: 3.26%), a **Blume-adjusted 5Y monthly Beta of 1.267** (raw 1.400 vs. `^STOXX50E`, n=60), a **5.25% Eurozone ERP** (`Ke = 10.04%`), and a **4.50% pre-tax cost of debt** (`3.60%` after-tax at Finland's 20.0% statutory corporate tax rate), yielding **WACC = 9.12%**. Explicit UFCFs are discounted on a mid-year convention (`0.5..4.5`), cash taxes are calculated conservatively on EBITA to avoid any phantom cash tax shield on non-deductible IFRS 3 PPA amortization, and SBC remains strictly expensed.")

    # WACC Summary Table
    wacc_rows = [
        ["Risk-Free Rate (Finnish 10Y Gov Benchmark, 2026-11-27)", "3.39%", "Bank of Finland / Suomen Pankki (German 10Y Bund: 3.26%)"],
        ["Blume-Adjusted Equity Beta (Raw 1.400 vs. ^STOXX50E)", "1.267", "(2/3) * 1.400 + (1/3) * 1.000 (60-month OLS regression)"],
        ["Eurozone Equity Risk Premium (ERP)", "5.25%", "Institutional Eurozone ERP + Nordic mid-cap nuance [ASSUMPTION]"],
        ["Cost of Equity (Ke)", "10.04%", "Rf + Blume Beta * ERP"],
        ["Pre-Tax / After-Tax Cost of Debt (Finland 20% Statutory Tax)", "4.50% / 3.60%", "EURIBOR + credit spread on EUR 120M IAR term loan [ASSUMPTION]"],
        ["Gross Capitalization Weights (Equity / Gross Debt / Preferred)", "85.64% / 14.36% / 0.00%", "E = €755.3M, D = €126.7M (incl. €6.7M IFRS 16 leases), P = €0"],
        ["Weighted Average Cost of Capital (WACC)", "9.12%", "Single source of WACC (WACC!C30 -> DCF!C21)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows, col_widths=[2.7, 1.35, 3.15], highlight_rows={3, 6}, font_size=7.9, caption="Table 4 — EUR Gross-Capitalization WACC Build (As of November 27, 2026)", source="Bank of Finland (2026-11-27), Yahoo Finance, Qt Group Q3 2026 BS, internal draft WACC tab.")

    # Explicit UFCF & Equity Bridge Table
    dcf_cols = ["C", "D", "E", "F", "G"]
    ufcf_rows = [
        ["Net Sales (Revenue)"] + [fmt_eur(ws_dcf[f"{c}25"].value) for c in dcf_cols],
        ["Operating Profit (EBIT — IFRS)"] + [fmt_eur(ws_dcf[f"{c}27"].value) for c in dcf_cols],
        ["Less: Cash Taxes (On EBITA, Non-Deductible PPA)"] + [fmt_eur(ws_dcf[f"{c}30"].value) for c in dcf_cols],
        ["NOPAT"] + [fmt_eur(ws_dcf[f"{c}31"].value) for c in dcf_cols],
        ["(+) Total D&A (Incl. PPA)"] + [fmt_eur(ws_dcf[f"{c}32"].value) for c in dcf_cols],
        ["(-) Capital Expenditures"] + [fmt_eur(ws_dcf[f"{c}33"].value) for c in dcf_cols],
        ["(+/-) Change in Operating NWC"] + [fmt_eur(ws_dcf[f"{c}34"].value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_eur(ws_dcf[f"{c}35"].value) for c in dcf_cols],
        ["Mid-Year Discount Factor (9.12% WACC)"] + [f"{float(ws_dcf[f'{c}39'].value):.4f}" for c in dcf_cols],
        ["Present Value of Explicit UFCF"] + [fmt_eur(ws_dcf[f"{c}40"].value) for c in dcf_cols],
    ]
    add_styled_table(
        doc, ["Base Case UFCF Build (EUR M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], ufcf_rows,
        col_widths=[3.2, 0.8, 0.8, 0.8, 0.8, 0.8], highlight_rows={7, 9}, font_size=7.9,
        caption="Table 5 — Base Case 5-Year Unlevered Free Cash Flow Projections (FY2026E–FY2030E)",
        source="Internal draft DCF tab linked live to Income Statement & Cash Flow Statement [ASSUMPTION]."
    )

    add_body(doc, "Applying a **2.50% perpetuity terminal growth rate** (`g < WACC 9.12%` and `<= 3.39% Rf`) discounted on a consistent mid-year perpetuity basis at `(1 + WACC)^4.5` yields **PV of Terminal Value = EUR 961.1M (77.8% of Enterprise Value)** and **PV of Explicit 5Y UFCF = EUR 274.3M (22.2%)**, for an **Implied Enterprise Value of EUR 1,235.4M** (implying a conservative **12.1x FY2030E Exit EV/EBITDA**). *Diagnostic Disclosure:* While TV represents 77.8% of EV (above the 50%–70% mature-company benchmark), we retain our fundamental WACC and `g` inputs without artificial tuning, noting that elevated TV share is economically expected for an asset-light software platform emerging from a restructuring year; our strict end-of-year (`N = 5.0`) **Exit Multiple DCF cross-check (13.5x FY30E EBITDA) yields EUR 48.10/sh**, confirming our **EUR 45.45/sh** Perpetuity DCF is conservative. Deducting Q3 2026 Gross Debt (`EUR 126.7M`, incl. IFRS 16 leases) and adding Q3 2026 Cash (`EUR 50.2M`) gives **Implied Equity Value = EUR 1,158.9M**, or **EUR 45.45 per diluted share** (`25.498M` TSM shares; `+53.4%` vs. spot EUR 29.62).")

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge Waterfall", "Internal draft DCF tab (WACC 9.12%, g 2.50%, Q3 2026 BS cash/debt, 25.498M diluted shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20 — DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate, EUR/Share)", "Internal draft DCF tab live 5x5 SUMPRODUCT sensitivity grid (Center = EUR 45.45/sh).")

    add_section_banner(doc, "4.2 Comparable Company Analysis (50% Weight)", level=2)
    add_body(doc, "We benchmark Qt Group against **10 profitable European/Nordic and Global industrial, embedded, and developer-tools software peers**, converted to EUR at verified November 27, 2026 spot FX rates. Our core **European & Nordic 6-Peer subset** (`DSY.PA`, `NEM.DE`, `SGE.L`, `HMS.ST`, `LAGR-B.ST`, `VIT-B.ST`) trades at a median **18.4x LTM EV/EBITDA**, **4.6x LTM EV/Revenue**, and **21.4x Forward P/E** (full 10-peer median: **22.3x EV/EBITDA**, **5.7x EV/Revenue**, **22.2x Forward P/E**). On normalized post-reorganization FY2027E numbers (**28.2% EBITDA margin; 40.0% Rule of 40**—matching the Euro/Nordic 28.2% EBITDA margin median), Qt Group trades at just **10.7x FY2027E EV/EBITDA** and **3.0x FY2027E EV/Revenue**. Applying a conservative **14.0x multiple (12.0x–16.0x range, ~24% discount to Euro/Nordic peers)** to FY2027E IFRS EBITDA (`EUR 77.7M`) implies **EUR 39.67/sh** (range **EUR 33.57 – EUR 45.77/sh**).")

    # Comps Table extracted directly from Excel
    c_rows = []
    for r in range(6, 16):
        c_rows.append([
            str(ws_comps[f"B{r}"].value),
            f"{float(ws_comps[f'F{r}'].value):,.0f}",
            fmt_pct(ws_comps[f"H{r}"].value),
            fmt_pct(ws_comps[f"J{r}"].value),
            f"{float(ws_comps[f'K{r}'].value):.1f}x",
            f"{float(ws_comps[f'L{r}'].value):.1f}x",
            f"{float(ws_comps[f'M{r}'].value):.1f}x",
            fmt_pct(ws_comps[f"N{r}"].value),
        ])
    for r in (17, 18, 19, 20, 21, 22, 24, 25):
        c_rows.append([
            str(ws_comps[f"B{r}"].value),
            "—" if r < 24 else f"{float(ws_comps[f'F{r}'].value):,.0f}",
            fmt_pct(ws_comps[f"H{r}"].value),
            fmt_pct(ws_comps[f"J{r}"].value),
            f"{float(ws_comps[f'K{r}'].value):.1f}x",
            f"{float(ws_comps[f'L{r}'].value):.1f}x",
            f"{float(ws_comps[f'M{r}'].value):.1f}x",
            fmt_pct(ws_comps[f"N{r}"].value),
        ])
    add_styled_table(
        doc,
        ["Company / Peer Statistic", "EV (€M)", "Rev Gr%", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E", "Rule of 40"],
        c_rows,
        col_widths=[2.45, 0.68, 0.65, 0.68, 0.65, 0.74, 0.65, 0.70],
        highlight_rows={12, 15, 16, 17}, font_size=7.4,
        caption="Table 6 — Comparable Companies Operating & Valuation Multiples (EUR Millions, As of November 27, 2026)",
        source="Yahoo Finance (2026-11-27), FX converted (EUR/USD 1.0886, EUR/GBP 0.8346, EUR/SEK 11.2058), and Comparable Companies tab."
    )

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 21 — Comparable Companies: Rule of 40 vs. EV/EBITDA Regression", "Yahoo Finance (2026-11-27) & Comparable Companies tab.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 22 — Peer Trading Multiples Comparison: EV/EBITDA & EV/Revenue", "Yahoo Finance (2026-11-27) & Comparable Companies tab.")

    add_section_banner(doc, "4.3 Multi-Methodology Valuation Summary, Football Field & Catalysts", level=2)
    add_body(doc, "Blending our primary **Perpetuity DCF (50% weight, EUR 45.45)** and **Trading Comps FY2027E EV/EBITDA (50% weight, EUR 39.67)** yields a **Blended 12-Month Target Price of EUR 42.56 raw -> EUR 43.00 rounded (+45.2% upside -> Buy)**. Precedent embedded software M&A (`16.0x–20.0x` FY27E EBITDA -> `EUR 45.77–57.96/sh`) is assigned **0% weight** as a strategic takeover floor only, given anchor shareholder Ingman Group's 21.6% long-term stake. Our probability-weighted scenario cross-check (**20% Bear EUR 23.47 + 60% Base EUR 42.56 + 20% Bull EUR 60.40 = EUR 42.31**) tightly corroborates our EUR 43.00 headline target.")

    val_rows = []
    for r in range(20, 27):
        val_rows.append([
            str(ws_val[f"B{r}"].value),
            f"€{float(ws_val[f'C{r}'].value):.2f}",
            f"€{float(ws_val[f'D{r}'].value):.2f}",
            f"€{float(ws_val[f'E{r}'].value):.2f}",
            fmt_pct(ws_val[f"F{r}"].value, 0),
            f"€{float(ws_val[f'G{r}'].value):.2f}",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low (€/sh)", "Base (€/sh)", "High (€/sh)", "Weight", "Weighted Base"],
        val_rows,
        col_widths=[3.25, 0.78, 0.78, 0.78, 0.70, 0.91], highlight_rows={0, 1, 6}, font_size=7.9,
        caption="Table 7 — Multi-Methodology Valuation Summary & Blended 12-Month Price Target",
        source="Internal draft Valuation Summary tab (Headline Rounded Target = EUR 43.00; +45.2% vs. EUR 29.62 spot)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 23 — Qt Group (QTCOM.HE) Valuation Football Field Summary", "Internal draft Valuation Summary tab & Yahoo Finance 52-week range.")
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 24 — Bear / Base / Bull Implied Share Prices & Probability-Weighted Expected Value", "Internal draft Valuation Summary & Scenarios tabs.")

    add_section_banner(doc, "4.4 Upcoming Catalysts & Quantified Risks to Target", level=2)
    add_bullet(doc, "**February 2027 — FY2026 Financial Statements Bulletin & FY2027 Guidance:** Confirmation of FY2026 revenue (>10% CC floor) and EBITA margin (>15% floor) alongside inaugural FY2027 guidance showcasing EUR 20M reorganization leverage toward 25%+ EBITA.")
    add_bullet(doc, "**April 6, 2027 — Annual General Meeting:** Capital allocation confirmation prioritizing zero dividends and rapid retirement of the IAR term loan.")
    add_bullet(doc, "**May & August 2027 — Q1 & Q2 2027 Interim Prints:** First restructuring-free quarters demonstrating step-change H1 margin recovery (22%–26%+) and IAR returning to double-digit YoY growth post-subscription transition.")
    add_bullet(doc, "**H1–H2 2027 — Clate AI UX & Usage-Based Pricing Rollout:** Commercial monetization milestones for Clate, NVIDIA Halos CUDA safety deployments, and hybrid seat+capacity licensing.")

    # =========================================================================
    # APPENDIX A: EXTENDED 10-YEAR FINANCIAL MODEL TABLES
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY2021A–FY2030E)", level=1)

    app_cols = ["C", "D", "E", "F", "G", "I", "J", "K", "L", "M"]
    app_hdrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    is_app_rows = [
        ["Net Sales (Revenue)"] + [fmt_eur(ws_is[f"{c}5"].value) for c in app_cols],
        ["Other Operating Income"] + [fmt_eur(ws_is[f"{c}7"].value) for c in app_cols],
        ["Materials & Services"] + [fmt_eur(ws_is[f"{c}8"].value) for c in app_cols],
        ["Personnel Expenses (incl. SBC/Reorg)"] + [fmt_eur(ws_is[f"{c}11"].value) for c in app_cols],
        ["Other Operating Expenses"] + [fmt_eur(ws_is[f"{c}14"].value) for c in app_cols],
        ["EBITDA (IFRS Reported)"] + [fmt_eur(ws_is[f"{c}15"].value) for c in app_cols],
        ["Non-PPA D&A"] + [fmt_eur(ws_is[f"{c}17"].value) for c in app_cols],
        ["Operating Profit (EBITA)"] + [fmt_eur(ws_is[f"{c}18"].value) for c in app_cols],
        ["  EBITA Margin (%)"] + [fmt_pct(ws_is[f"{c}19"].value) for c in app_cols],
        ["PPA Amortization"] + [fmt_eur(ws_is[f"{c}20"].value) for c in app_cols],
        ["Operating Profit (EBIT — IFRS)"] + [fmt_eur(ws_is[f"{c}21"].value) for c in app_cols],
        ["Net Financial Items"] + [fmt_eur(float(ws_is[f"{c}24"].value) + float(ws_is[f"{c}25"].value)) for c in app_cols],
        ["Income Taxes"] + [fmt_eur(ws_is[f"{c}27"].value) for c in app_cols],
        ["Net Income (IFRS)"] + [fmt_eur(ws_is[f"{c}29"].value) for c in app_cols],
        ["Diluted EPS (EUR)"] + [fmt_eur(ws_is[f"{c}34"].value, 2) for c in app_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Income Statement (EUR M)"] + app_hdrs, is_app_rows,
        col_widths=[2.0] + [0.52]*10, highlight_rows={0, 5, 7, 10, 13, 14}, font_size=7.0,
        caption="Table A1 — Consolidated Income Statement (IFRS, FY2021A–FY2030E)",
        source="Qt Group Audited Annual Reports FY2022–FY2025; internal draft Income Statement tab [ASSUMPTION]."
    )

    cf_app_rows = [
        ["Net Income (IFRS)"] + [fmt_eur(ws_cf[f"{c}6"].value) for c in app_cols],
        ["Total D&A + SBC + Non-Cash"] + [fmt_eur(float(ws_cf[f"{c}7"].value) + float(ws_cf[f"{c}8"].value) + float(ws_cf[f"{c}9"].value)) for c in app_cols],
        ["Change in Working Capital"] + [fmt_eur(ws_cf[f"{c}10"].value) for c in app_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_eur(ws_cf[f"{c}11"].value) for c in app_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_eur(ws_cf[f"{c}16"].value) for c in app_cols],
        ["Acquisitions (Net of Cash)"] + [fmt_eur(ws_cf[f"{c}15"].value) for c in app_cols],
        ["Cash Flow from Investing (CFI)"] + [fmt_eur(ws_cf[f"{c}17"].value) for c in app_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_eur(ws_cf[f"{c}18"].value) for c in app_cols],
        ["Cash Flow from Financing (CFF)"] + [fmt_eur(ws_cf[f"{c}23"].value) for c in app_cols],
        ["Ending Cash & Equivalents"] + [fmt_eur(ws_cf[f"{c}27"].value) for c in app_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Cash Flow (EUR M)"] + app_hdrs, cf_app_rows,
        col_widths=[2.0] + [0.52]*10, highlight_rows={3, 7, 9}, font_size=7.0,
        caption="Table A2 — Consolidated Cash Flow Statement (IFRS, FY2021A–FY2030E)",
        source="Qt Group Audited Annual Reports FY2022–FY2025; internal draft Cash Flow Statement tab [ASSUMPTION]."
    )

    bs_app_rows = [
        ["Goodwill"] + [fmt_eur(ws_bs[f"{c}6"].value) for c in app_cols],
        ["Other Intangible Assets (PPA)"] + [fmt_eur(ws_bs[f"{c}7"].value) for c in app_cols],
        ["Tangible & Other Non-Current Assets"] + [fmt_eur(float(ws_bs[f"{c}8"].value) + float(ws_bs[f"{c}9"].value) + float(ws_bs[f"{c}10"].value)) for c in app_cols],
        ["Cash & Cash Equivalents"] + [fmt_eur(ws_bs[f"{c}14"].value) for c in app_cols],
        ["Trade Receivables & Other Current"] + [fmt_eur(float(ws_bs[f"{c}13"].value) + float(ws_bs[f"{c}15"].value) + float(ws_bs[f"{c}16"].value)) for c in app_cols],
        ["Total Assets"] + [fmt_eur(ws_bs[f"{c}18"].value) for c in app_cols],
        ["Total Shareholders' Equity"] + [fmt_eur(ws_bs[f"{c}23"].value) for c in app_cols],
        ["Total Interest-Bearing Debt (Incl. Leases)"] + [fmt_eur(ws_bs[f"{c}38"].value) for c in app_cols],
        ["Other LT & ST Liabilities (Incl. DTL/Def Rev)"] + [fmt_eur(float(ws_bs[f"{c}33"].value) - float(ws_bs[f"{c}38"].value)) for c in app_cols],
        ["Net Debt / (Net Cash)"] + [fmt_eur(ws_bs[f"{c}39"].value) for c in app_cols],
        ["Balance Sheet Check (= 0.00)"] + [fmt_eur(ws_bs[f"{c}35"].value, 2) for c in app_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Balance Sheet (EUR M)"] + app_hdrs, bs_app_rows,
        col_widths=[2.0] + [0.52]*10, highlight_rows={5, 6, 9, 10}, font_size=7.0,
        caption="Table A3 — Consolidated Balance Sheet Summary (IFRS, FY2021A–FY2030E; Check = 0.00)",
        source="Qt Group Audited Annual Reports FY2022–FY2025; internal draft Balance Sheet tab [ASSUMPTION]."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    refs = [
        ("Qt Group Plc — Annual Report 2025 (Audited IFRS, KPMG Oy Ab, Published March 2026)", "https://www.qt.io/hubfs/_website/QtV2/QtV2%20Investors/2025/Qt_AnnualReport_2025-EN.pdf?hsLang=en"),
        ("Qt Group Plc — Interim Statement January 1 – September 30, 2026 (Q3 2026, Published October 29, 2026)", "https://storage.mfn.se/033f8d8e-9f03-4d74-bdbc-855e24a5cf4d/qt-group-2026-q3-en.pdf"),
        ("Qt Group Plc — Half-Year Report January 1 – June 30, 2026 (Q2 2026, Published August 6, 2026)", "https://oam.fi/cns-web/oam/viewAttachment.action?messageAttachmentId=344839"),
        ("Qt Group Plc — Interim Statement January 1 – March 31, 2026 (Q1 2026, Published May 13, 2026)", "https://storage.mfn.se/0cb17f9b-a722-4dfc-b5d2-7eb3e3a6d318/2026-q1-eng.pdf"),
        ("Qt Group Plc — Financial Statements Bulletin FY2025 (Published February 2026)", "https://storage.mfn.se/da194bf9-6209-480c-b461-84fedd21e1cf/qt-group-plc-2025-q4-en.pdf"),
        ("Qt Group Plc — Corporate Governance Statement 2025 (Published March 2026)", "https://www.qt.io/hubfs/_website/QtV2/QtV2%20Investors/2026/Annual%20report/Qt_CorporateGovernanace_2025-EN.pdf?hsLang=en"),
        ("Qt Group Plc — Remuneration Report 2025 (Published March 2026)", "https://www.qt.io/hubfs/_website/QtV2/QtV2%20Investors/2026/Annual%20report/Qt_RemunerationReport_2025-EN.pdf?hsLang=en"),
        ("Qt Group Plc — Annual Report 2024 (Audited IFRS)", "https://www.qt.io/hubfs/_website/QtV2/QtV2%20Investors/2025/AGM/Qt-AnnualReport-2024-ENG.pdf?hsLang=en"),
        ("Qt Group Plc — Annual Report 2023 (Audited IFRS)", "https://www.qt.io/hubfs/_website/QtV2/QtV2%20Investors/2023/Annual%20Report/Qt-AnnualReport-2023.pdf"),
        ("Qt Group Plc — Annual Report 2022 (Audited IFRS, Incl. FY2021 Comparatives)", "https://www.qt.io/hubfs/_website/QtV2/QtV2%20Investors/2022/Annual%20Report%202022%20files/Qt-AnnualReport-2022-EN.pdf?hsLang=en"),
        ("Qt Group Investor Relations & Product News (Clate AI UX & Corporate History)", "https://www.qt.io/investors"),
        ("Bank of Finland (Suomen Pankki) — Finnish Government Benchmark Bond Yields (2026-11-27)", "https://www.suomenpankki.fi/en/statistics/data-and-charts/securities-statistics/tables/arvopaperit-taulukot-en/viitelainojen_korot_en/"),
        ("Deutsche Bundesbank — Daily Yields of Current 10-Year Federal Securities (2026-11-27)", "https://www.bundesbank.de/en/statistics/money-and-capital-markets/interest-rates-and-yields/daily-yields-of-current-federal-securities-772220"),
        ("Yahoo Finance — Market Data for QTCOM.HE, Benchmarks & Comparable Software Peers (2026-11-27)", "https://finance.yahoo.com/quote/QTCOM.HE/"),
    ]
    for idx, (label, url) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.25)
        rn = p.add_run(f"{idx}. ")
        rn.bold = True; rn.font.name = "Calibri"; rn.font.size = Pt(9.0); rn.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_banner(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions prior to independent human review.",
        "**Not Investment Advice / No Solicitation:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results. Investing in public equities—particularly mid-capitalization European software companies exposed to industrial cycles, M&A integration, and foreign exchange fluctuations—involves substantial risk of capital loss.",
        "**Data Sources, IFRS Accounting & Assumptions Disclosure:** Historical financial data (FY2021–FY2025 and 9M 2026) are extracted directly from Qt Group Oyj's audited IFRS Annual Reports (audited by KPMG Oy Ab) and published Nasdaq Helsinki Interim Reports. Non-IFRS operational metrics (EBITA, Adjusted EBITA, ARR) are explicitly separated from statutory IFRS EBIT and Net Income. Stock-Based Compensation is treated as a real economic expense in both IFRS operating profit and DCF unlevered free cash flow. Forward financial estimates, market sizing, and valuation multiples represent illustrative analyst assumptions tagged [ASSUMPTION] and are subject to material revision. Any figure unavailable from primary filings is explicitly tagged [UNSOURCED].",
        "**Rating System Definitions:** Buy: 12-month expected total return >= +15.0%; Hold: 12-month expected total return between -10.0% and +15.0%; Sell: 12-month expected total return <= -10.0%.",
    ]
    for d_txt in disc_items:
        add_body(doc, d_txt, space_after=5.0, font_size=8.8)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    s_hdrs = ["Primary Analyst Review", "Supervisory / Compliance Review", "Draft Date & Status"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 | INTERNAL DRAFT"]
    for j in range(3):
        c0 = sign_tbl.rows[0].cells[j]; shade_cell(c0, SUBHDR_HEX); set_cell_margins(c0, 40, 40, 60, 60)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(s_hdrs[j]); r0.bold = True; r0.font.size = Pt(8.5); r0.font.color.rgb = NAVY_RGB
        c1 = sign_tbl.rows[1].cells[j]; set_cell_margins(c1, 50, 50, 60, 60)
        p1 = c1.paragraphs[0]; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(s_vals[j]); r1.bold = True; r1.font.size = Pt(8.5); r1.font.color.rgb = RED_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
