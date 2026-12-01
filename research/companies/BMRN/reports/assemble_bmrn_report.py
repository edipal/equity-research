#!/usr/bin/env python3
"""
BioMarin Pharmaceutical Inc. (NASDAQ: BMRN) — Institutional Initiation Report DOCX Assembler (Task 5)
Assembles research/companies/BMRN/reports/BMRN_Initiation_Report_2026-11-30.docx programmatically
from verified Task 1 prose, Task 2+3 LibreOffice-recalculated Excel tables (data_only=True),
and Task 4 300-DPI PNG charts (<= 6.0" width), with clickable hyperlinks, live TOC & page numbers,
and mandatory Disclosures & Important Disclaimers appendix.
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
BMRN_DIR = REPO_ROOT / "research/companies/BMRN"
MODEL_PATH = BMRN_DIR / "models/BMRN_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BMRN_DIR / "reports/BMRN_Research_Document_2026-11-30.md"
VALUATION_MD = BMRN_DIR / "reports/BMRN_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BMRN_DIR / "thesis.md"
CHARTS_DIR = BMRN_DIR / "reports/charts"
OUT_DOCX = BMRN_DIR / "reports/BMRN_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x3A)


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
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "19")
    r_pr.extend([r_fonts, color, u, sz])
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text: str, base_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly — zero raw markdown tokens left!"""
    # Strip backticks cleanly
    cleaned = text.replace("`", "")
    # Strip markdown links [label](url) -> keep label
    cleaned = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", cleaned)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(cleaned)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = paragraph.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = paragraph.add_run(part[1:-1])
            r.italic = True
        else:
            r = paragraph.add_run(part)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5, bold_prefix: str | None = None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.bold = True
        rp.font.name = "Calibri"; rp.font.size = Pt(size); rp.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc: Document, text: str, bullet_char: str = "• ", size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(size); rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_sec_heading(doc: Document, text: str, level: int = 1):
    clean_text = text.replace("`", "").replace("**", "").strip()
    h = doc.add_heading(clean_text, level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = RGB_NAVY
        r.font.size = Pt(13 if level == 1 else (11 if level == 2 else 10))
        r.bold = True
    if level == 1:
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return h


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.0,
                     right_align_from: int = 1,
                     caption: str | None = None,
                     source: str | None = None):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6); cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h_txt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h_txt)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_WHITE

    highlight_rows = highlight_rows or set()
    for i, r_data in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(r_data):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            txt_clean = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(txt_clean)
            r.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_DARK

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.color.rgb = RGB_GREY
    return tbl


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    p_img = CHARTS_DIR / filename
    if not p_img.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {p_img}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(5); cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0); pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_img), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.color.rgb = RGB_GREY


def render_md_section_to_doc(doc: Document, md_text: str) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Subheading ###
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            def split_md_row(row_s: str) -> list[str]:
                inner = row_s.strip()
                if inner.startswith("|"):
                    inner = inner[1:]
                if inner.endswith("|"):
                    inner = inner[:-1]
                return [c.replace("\\|", "|").strip() for c in re.split(r"(?<!\\)\|", inner)]

            hdrs = [c.replace("**", "").replace("`", "") for c in split_md_row(ln)]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = split_md_row(lines[i])
                if len(cells) < len(hdrs):
                    cells.extend([""] * (len(hdrs) - len(cells)))
                elif len(cells) > len(hdrs):
                    cells = cells[:len(hdrs) - 1] + [" | ".join(cells[len(hdrs) - 1:])]
                t_rows.append(cells)
                i += 1
            add_styled_table(doc, hdrs, t_rows, font_size=7.4, right_align_from=1)
            continue
        # Bullets (- or numbered)
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip())
            i += 1
            continue
        m_num = re.match(r"^(\d+\.\s+)(.+)$", ln)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), bullet_char=m_num.group(1))
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, ln)
        i += 1


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}" if v >= 0 else f"(${abs(v):,.2f})"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.1f}x"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    # Page setup: Letter, 0.65" margins -> 7.2" printable width (charts capped at <= 6.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("BioMarin Pharmaceutical Inc. (NASDAQ: BMRN)  |  Initiating Coverage  |  November 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = RGB_GREY

        # Running Footer (pages 2+ AND first page)
        for ftr in (sec.footer, sec.first_page_footer):
            fp = ftr.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
            r1.font.name = "Calibri"; r1.font.size = Pt(7.5); r1.font.color.rgb = RGB_GREY
            add_field(fp.add_run(), "PAGE")
            r2 = fp.add_run(" of ")
            r2.font.name = "Calibri"; r2.font.size = Pt(7.5); r2.font.color.rgb = RGB_GREY
            add_field(fp.add_run(), "NUMPAGES")
            for rr in fp.runs:
                rr.font.name = "Calibri"; rr.font.size = Pt(7.5); rr.font.color.rgb = RGB_GREY

    # Default Normal style
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9); br.font.color.rgb = RGB_WHITE

    # Masthead Table (2 columns: Left = INITIATING COVERAGE + Company, Right = Rating Box)
    mh = doc.add_table(rows=1, cols=2)
    mh.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mh.cell(0, 0), mh.cell(0, 1)
    c_l.width = Inches(4.8); c_r.width = Inches(2.4)
    set_cell_shading(c_l, NAVY_HEX); set_cell_shading(c_r, SUBHDR_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_r, top=60, bottom=60, left=80, right=80)

    p_l1 = c_l.paragraphs[0]
    p_l1.paragraph_format.space_after = Pt(2)
    r_ic = p_l1.add_run("INITIATING COVERAGE  |  BIOTECHNOLOGY & RARE DISEASES")
    r_ic.bold = True; r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    p_l2 = c_l.add_paragraph(); p_l2.paragraph_format.space_after = Pt(2)
    r_co = p_l2.add_run("BioMarin Pharmaceutical Inc. (NASDAQ: BMRN)")
    r_co.bold = True; r_co.font.name = "Calibri"; r_co.font.size = Pt(15); r_co.font.color.rgb = RGB_WHITE
    p_l3 = c_l.add_paragraph(); p_l3.paragraph_format.space_after = Pt(0)
    r_dt = p_l3.add_run("November 30, 2026  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.5); r_dt.font.color.rgb = RGB_WHITE

    p_r1 = c_r.paragraphs[0]; p_r1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_r1.paragraph_format.space_after = Pt(1)
    rr1 = p_r1.add_run("RATING: BUY")
    rr1.bold = True; rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.color.rgb = RGB_GREEN
    p_r2 = c_r.add_paragraph(); p_r2.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_r2.paragraph_format.space_after = Pt(1)
    rr2 = p_r2.add_run("12-Month Target Price: $84.00")
    rr2.bold = True; rr2.font.name = "Calibri"; rr2.font.size = Pt(11); rr2.font.color.rgb = RGB_NAVY
    p_r3 = c_r.add_paragraph(); p_r3.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_r3.paragraph_format.space_after = Pt(0)
    rr3 = p_r3.add_run("Spot Price (2026-11-30): $65.05\nImplied Return: +29.1%  |  52W: $49.26–$70.98")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.2); rr3.font.color.rgb = RGB_DARK

    # Headline Hook
    p_hk = doc.add_paragraph()
    p_hk.paragraph_format.space_before = Pt(5); p_hk.paragraph_format.space_after = Pt(3)
    rhk = p_hk.add_run("Amicus Diversification, HCH Expansion & Rapid Deleveraging Outweigh Oral Achondroplasia Fear; Initiate at Buy ($84 PT)")
    rhk.bold = True; rhk.font.name = "Calibri"; rhk.font.size = Pt(10.5); rhk.font.color.rgb = RGB_NAVY

    # 4 Quantified Executive Summary Bullets (■)
    p1_bullets = [
        "**Initiate at Buy with $84.00 12-Month Target Price (+29.1% Upside):** Trading at just **11.0x FY2027E Non-GAAP EPS ($5.93)** and **11.3x EV/GAAP EBITDA ($1,457M)** — a ~31% discount to rare-disease biopharma peers (16.1x P/E, 16.3x EV/EBITDA) — BMRN offers an asymmetric 2.2:1 risk/reward skew (Bear DCF $52.43 vs. Base DCF $93.24 and Bull DCF $143.36; blended target $84.22 rounded to $84.00).",
        "**Amicus Integration Transforms Revenue Quality (Metabolic Conditions 73% of FY27E Sales):** Closed April 27, 2026 ($5.32B total consideration), GALAFOLD ($151.8M Q3'26; $645M FY27E) and POMBILITI + OPFOLDA ($48.6M Q3'26; $240M FY27E) pushed Q3'26 revenue past $1.02B (+32% YoY) and cut VOXZOGO concentration from 28.8% (FY25A) to 23.8% (FY27E).",
        "**Multi-Layered Defense for VOXZOGO Ahead of 2027 Oral Competition:** While BridgeBio's oral infigratinib (positive Ph3 PROPEL 3) poses a real U.S. achondroplasia headwind, BioMarin counters with (i) **May 30, 2027 FDA PDUFA in hypochondroplasia (HCH)**, (ii) **20% U.S. / 18% ex-U.S. Ascendis Yuviwel settlement royalties** through May 2030 ($60M–$120M/yr Base hedge), (iii) ~70% ex-U.S. footprint, and (iv) Ph2/3 long-acting CNP **BMN 333** (2027 data).",
        "**Margin Inflection to 40%+ Non-GAAP & Rapid Deleveraging:** Exiting ROCTAVIAN and capturing $280M GAAP ($220M Non-GAAP) Amicus synergies lift Non-GAAP operating margin to **39.2% (FY27E)** and **41.9% (FY31E)**. Levered FCF of **$1.14B (FY27E; 8.8% FCF yield)** retires $600M May 2027 Convertibles in cash, lowering Gross Debt/EBITDA to **2.31x (FY27E)** and turning **Net Cash by FY2029E**.",
    ]
    for b_txt in p1_bullets:
        add_bullet_p(doc, b_txt, bullet_char="■ ", size=8.6, space_after=2.2)

    # Compact Figure 1 on Page 1 (sized to keep ALL of Table 1 cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — BioMarin (BMRN) 24-Month Share Price vs. Biotech & S&P 500 Benchmarks",
              "Yahoo Finance (yfinance) daily closes through 2026-11-30; SEC Form 8-K filings.", width_in=4.25)

    # Compact Page 1 Financial Summary Table (FY2024A–FY2028E)
    p1_cols = [5, 6, 8, 9, 10]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Key Metrics ($M, ex-EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["**Total Revenues**"] + [fmt_m(ws_is.cell(8, c).value) for c in p1_cols],
        ["  YoY Revenue Growth %"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["  Non-GAAP Operating Margin %"] + [fmt_pct(ws_is.cell(42, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(36, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(ws_is.cell(32, c).value) for c in p1_cols],
        ["**Non-GAAP Diluted EPS ($/sh)**"] + [fmt_px(ws_is.cell(46, c).value) for c in p1_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
        ["Gross Debt / GAAP EBITDA"] + [fmt_x(ws_bs.cell(55, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 6}, font_size=7.4,
                     caption="Table 1 — Financial Summary & Valuation Snapshot (Market Cap $13.00B | EV $16.44B | Diluted Shares 199.9M)",
                     source="BioMarin SEC Form 10-K/10-Q; Analyst Model [ASSUMPTION] FY2026E–FY2028E. FY2026E reflects 8 mos Amicus + $357.7M IPR&D.")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(8)
    add_field(p_toc.add_run(), 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Right-click and select 'Update Field' in Microsoft Word (or export via LibreOffice) to refresh dynamic page numbers.", size=8.5)

    # Quick Coverage Snapshot Box on Page 2
    snap_rows = [
        ["Ticker / Exchange / CIK", "NASDAQ: BMRN (SEC CIK 0001048477)", "Valuation Anchor Date", "November 30, 2026"],
        ["Current Share Price (2026-11-30)", "$65.05", "12-Month Target Price / Rating", "$84.00 (+29.1%) — BUY"],
        ["52-Week Trading Range", "$49.26 – $70.98", "WACC / Terminal g / Exit Mult.", "8.70% / 2.00% / 11.5x"],
        ["Market Cap / Enterprise Value", "$13,002.5M / $16,440.2M", "Bear / Base / Bull DCF Targets", "$52.43 / $93.24 / $143.36"],
        ["Q3'26 Gross Debt / Cash", "$4,173.7M / $736.0M", "FY27E Levered FCF / Yield", "$1,144.8M / 8.8%"],
        ["FY27E EV/EBITDA / Fwd P/E", "11.3x / 11.0x (Non-GAAP)", "Fully Diluted Shares (TSM)", "199.885M"],
    ]
    add_styled_table(doc, ["Company & Market Profile", "Value", "Valuation & Rating Profile", "Value"],
                     snap_rows, font_size=8.3, right_align_from=4,
                     caption="Table 2 — Coverage Initiation Key Reference Data",
                     source="Q3 2026 Form 10-Q (filed 2026-11-03); Yahoo Finance (2026-11-30); Audited Financial Model.")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, KEY PILLARS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "1. INVESTMENT THESIS & RISK SUMMARY", level=1)
    thesis_txt = THESIS_MD.read_text(encoding="utf-8")
    # Extract sections 1-5 of thesis.md cleanly
    t_body = thesis_txt[thesis_txt.find("## 1. EXECUTIVE THESIS HOOK"):]
    for sec_chunk in re.split(r"\n## ", t_body):
        sec_chunk = sec_chunk.strip()
        if not sec_chunk:
            continue
        first_nl = sec_chunk.find("\n")
        hdr = sec_chunk[:first_nl].replace("## ", "").strip()
        body = sec_chunk[first_nl+1:].strip() if first_nl != -1 else ""
        add_sec_heading(doc, hdr, level=2)
        render_md_section_to_doc(doc, body)

    add_chart(doc, "chart_18_catalyst_timeline.png",
              "Figure 18 — Key Regulatory, Clinical & Financial Catalyst Roadmap (2026–2028)",
              "BioMarin Q3 2026 Earnings Release (Nov 2, 2026) & Q3 2026 Form 10-Q.", width_in=5.95)

    # =========================================================================
    # SECTION 2: COMPANY 101 & COMPETITIVE DEEP-DIVE (VERBATIM TASK 1 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "2. COMPANY 101, PRODUCTS & COMPETITIVE LANDSCAPE", level=1)
    res_txt = RESEARCH_MD.read_text(encoding="utf-8")
    # Split Task 1 into sections 1..9 (excluding Data Sources which goes to Appendix B)
    sec_splits = re.split(r"\n## (\d+\.\s+[^\n]+)\n", res_txt)
    # sec_splits = [preamble, hdr1, body1, hdr2, body2, ...]
    chart_after_sec = {
        "1.": ("chart_05_portfolio_diversification_shift.png",
               "Figure 5 — Portfolio De-Risking: Amicus Integration Cuts VOXZOGO Revenue Concentration",
               "BioMarin FY2025 Form 10-K Note 12, Q3 2026 Form 10-Q; Analyst Model [ASSUMPTION]."),
        "3.": ("chart_17_institutional_ownership.png",
               "Figure 17 — Beneficial Ownership Structure (Top Institutional Holders & Insiders)",
               "BioMarin 2026 Definitive Proxy Statement (DEF 14A, filed April 21, 2026)."),
        "4.": [
            ("chart_07_amicus_commercial_ramp.png",
             "Figure 7 — Amicus Acquired Commercial Assets Ramp (GALAFOLD & POMBILITI + OPFOLDA)",
             "Q3 2026 Form 10-Q Note 11; Analyst Model [ASSUMPTION] FY2026E–FY2031E."),
            ("chart_16_patent_and_exclusivity_runway.png",
             "Figure 16 — Commercial Franchise Patent, Exclusivity & Royalty Runway (2026–2042)",
             "FY2025 Form 10-K Item 1, Q3 2026 Form 10-Q Note 2, Ascendis Form 8-K (Aug 31, 2026)."),
        ],
        "7.": ("chart_06_voxzogo_trajectory_scenarios.png",
               "Figure 6 — VOXZOGO Bear/Base/Bull Scenarios vs. Ascendis Yuviwel 20%/18% Royalty Hedge",
               "BioMarin SEC Filings (FY2023–FY2025 10-K, Aug 31, 2026 8-K); Analyst Model [ASSUMPTION]."),
    }

    for k in range(1, len(sec_splits), 2):
        sec_title = sec_splits[k].strip()
        sec_body = sec_splits[k + 1].strip()
        if sec_title.startswith("10."):
            continue  # Data Sources goes cleanly to Appendix B with clickable hyperlinks
        add_sec_heading(doc, f"2.{sec_title}", level=2)
        render_md_section_to_doc(doc, sec_body)
        prefix = sec_title.split()[0]
        if prefix in chart_after_sec:
            c_spec = chart_after_sec[prefix]
            if isinstance(c_spec, list):
                for fn, cap, sr in c_spec:
                    add_chart(doc, fn, cap, sr)
            else:
                add_chart(doc, *c_spec)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_sec_heading(doc, "3.1 Historical Performance & Revenue Disaggregation", level=2)
    add_body_p(doc,
        "BioMarin has delivered five consecutive years of double-digit consolidated revenue expansion, compounding top-line sales from **$1,846.3M** in FY2021A to **$3,221.3M** in FY2025A (**14.9% 4Y CAGR**) and **$3,655.1M** on an LTM Q3 2026A basis (FY2023–FY2025 Form 10-Ks; Q3 2026 Form 10-Q). Following the April 27, 2026 close of Amicus Therapeutics, Q3 2026 marked BioMarin's first billion-dollar quarter (**$1,024.6M**, +32.0% YoY). Under our Base Case [ASSUMPTION], consolidated revenue reaches **$3,870.2M** in FY2026E (+20.1% YoY, squarely within November 2, 2026 guidance of $3,800M–$3,900M), steps up to **$4,343.8M** in FY2027E (+12.2% YoY, first full year of GALAFOLD and POMBILITI + OPFOLDA plus HCH launch and Ascendis Yuviwel royalties), and expands at a **6.1% 5-year CAGR** to **$5,198.6M** by FY2031E."
    )

    add_chart(doc, "chart_02_total_revenue_and_growth.png",
              "Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2021A–FY2031E)",
              "BioMarin FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q; Analyst Model [ASSUMPTION].")

    # Product Revenue Table (FY2023A–FY2031E)
    r_cols = [4, 5, 6, 8, 9, 10, 11, 12, 13]  # FY23A..FY25A, FY26E..FY31E
    r_hdrs = ["Product / Segment ($M)"] + [str(ws_rev.cell(7, c).value) for c in r_cols]
    prod_rows_idx = [
        (8, "VOXZOGO (Skeletal Conditions)"),
        (12, "VIMIZIM (MPS IVA)"),
        (13, "NAGLAZYME (MPS VI)"),
        (14, "PALYNZIQ (PKU)"),
        (15, "GALAFOLD (Fabry - Amicus)"),
        (16, "POMBILITI + OPFOLDA (Pompe)"),
        (17, "BRINEURA (CLN2)"),
        (18, "ALDURAZYME (MPS I - Sanofi)"),
        (19, "**Total Metabolic Conditions**"),
        (22, "KUVAN (Legacy PKU)"),
        (23, "ROCTAVIAN (Exited 2026)"),
        (24, "Risk-Adj. Pipeline (BMN 820/440/450)"),
        (26, "Royalty & Other (incl. Yuviwel)"),
        (27, "**Total Consolidated Revenues**"),
        (28, "  YoY Growth %"),
    ]
    t_prod = []
    for r_i, lbl in prod_rows_idx:
        if r_i == 28:
            t_prod.append([lbl] + [fmt_pct(ws_rev.cell(r_i, c).value) for c in r_cols])
        else:
            t_prod.append([lbl] + [fmt_m(ws_rev.cell(r_i, c).value) for c in r_cols])
    add_styled_table(doc, r_hdrs, t_prod, highlight_rows={8, 13}, font_size=7.0,
                     caption="Table 3 — Disaggregated Revenue by Commercial Product & Business Unit (FY2023A–FY2031E, $M)",
                     source="BioMarin FY2025 Form 10-K Note 12, Q3 2026 Form 10-Q Note 11; Analyst Model [ASSUMPTION].")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue by Commercial Product & Franchise (FY2021A–FY2031E)",
              "BioMarin Form 10-K/10-Q; Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Consolidated Revenue by Geographic Region (FY2021A–FY2031E)",
              "BioMarin Form 10-K Note 12, Q3 2026 10-Q Note 11; Analyst Model [ASSUMPTION].")

    # Geographic Revenue Table
    geo_rows_idx = [
        (39, "United States (Direct)"),
        (40, "Europe (Direct)"),
        (41, "Latin America (Direct)"),
        (42, "Rest of World (Direct)"),
        (43, "ALDURAZYME (Worldwide via Sanofi)"),
        (44, "Royalty & Other Revenues"),
        (45, "**Total Revenues by Geography**"),
    ]
    t_geo = [[lbl] + [fmt_m(ws_rev.cell(r_i, c).value) for c in r_cols] for r_i, lbl in geo_rows_idx]
    add_styled_table(doc, ["Geographic Region ($M)"] + [str(ws_rev.cell(7, c).value) for c in r_cols],
                     t_geo, highlight_rows={6}, font_size=7.1,
                     caption="Table 4 — Geographic Revenue Disaggregation (Reconciled $0.00 to Product Revenue, $M)",
                     source="BioMarin FY2025 Form 10-K Note 12, Q3 2026 Form 10-Q Note 11; Analyst Model [ASSUMPTION].")

    add_sec_heading(doc, "3.2 Profitability, GAAP vs. Non-GAAP Reconciliation & Cost Synergies", level=2)
    add_body_p(doc,
        "Separating GAAP and Non-GAAP profitability is essential to analyzing BioMarin post-Amicus. Under U.S. GAAP, FY2026E operating margin is temporarily depressed to **9.1% ($352.2M EBIT)** by four discrete items: (1) **$357.7M** of upfront acquired IPR&D charges ($287.7M Alesta + $70.0M BMN 450), (2) **$277.0M** of non-cash intangible amortization, (3) **$185.0M** of Amicus transaction/integration costs in SG&A, and (4) **$47.0M** of acquired inventory step-up amortization in Cost of Sales. Beginning in FY2027E, as one-time IPR&D and integration costs roll off and BioMarin captures its targeted **$280M GAAP ($220M Non-GAAP)** Amicus cost synergies by 2028, GAAP operating margin expands sharply to **21.9% (FY27E)**, **25.4% (FY28E)**, and **29.3% (FY31E)** — while **Non-GAAP Operating Margin** (excluding $402M/yr non-cash Amicus amortization, ~$238M/yr SBC, inventory step-up, and restructuring) reaches **39.2% in FY2027E**, **40.7% in FY2028E**, and **41.9% by FY2031E**, squarely achieving CEO Alexander Hardy's 40%+ long-term profitability target."
    )
    add_body_p(doc,
        "**Forensic Note on FY2026E Non-GAAP EPS & SBC Discipline:** Management's November 2, 2026 FY2026E Non-GAAP Diluted EPS guidance of $2.80–$3.10 incorporates the full non-tax-deductible -$1.55/sh impact of Alesta IPR&D and -$0.32/sh impact of BMN 450 (normalized ex-IPR&D baseline ~$4.67–$4.97/sh), bridging cleanly to our FY2027E Non-GAAP Diluted EPS estimate of **$5.93** (GAAP Diluted EPS **$2.97**). Critically, while we track Non-GAAP EPS for peer P/E benchmarking, **Stock-Based Compensation ($228M–$240M/yr, 4.5%–5.9% of revenue) is strictly retained as a real economic expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow.**"
    )

    # Income Statement Summary Table (FY2023A–FY2031E)
    is_rows_spec = [
        (8,  "**Total Revenues**", fmt_m),
        (10, "Cost of Sales", fmt_m),
        (11, "**Gross Profit**", fmt_m),
        (12, "  GAAP Gross Margin %", fmt_pct),
        (13, "Research & Development (Recurring)", fmt_m),
        (14, "Acquired IPR&D Expense", fmt_m),
        (15, "Selling, General & Administrative", fmt_m),
        (16, "Intangible Asset Amortization", fmt_m),
        (19, "**GAAP Operating Income (EBIT)**", fmt_m),
        (20, "  GAAP Operating Margin %", fmt_pct),
        (22, "Interest Expense", fmt_m),
        (27, "**GAAP Net Income**", fmt_m),
        (32, "**GAAP Diluted EPS ($/sh)**", fmt_px),
        (36, "**GAAP EBITDA (SBC Expensed)**", fmt_m),
        (38, "Memo: Stock-Based Compensation", fmt_m),
        (41, "**Non-GAAP Operating Income**", fmt_m),
        (42, "  Non-GAAP Operating Margin %", fmt_pct),
        (46, "**Non-GAAP Diluted EPS ($/sh)**", fmt_px),
    ]
    t_is = [[lbl] + [fn(ws_is.cell(r_i, c).value) for c in r_cols] for r_i, lbl, fn in is_rows_spec]
    add_styled_table(doc, ["Income Statement ($M, ex-EPS)"] + [str(ws_is.cell(7, c).value) for c in r_cols],
                     t_is, highlight_rows={0, 8, 12, 15, 17}, font_size=6.9,
                     caption="Table 5 — Consolidated Income Statement & GAAP-to-Non-GAAP Reconciliation (FY2023A–FY2031E)",
                     source="BioMarin FY2025 Form 10-K, Q3 2026 Form 10-Q; Analyst Model [ASSUMPTION].")

    add_chart(doc, "chart_08_gross_margin_trajectory.png",
              "Figure 8 — GAAP Gross Profit & Gross Margin Trajectory (FY2021A–FY2031E)",
              "BioMarin Form 10-K/10-Q; Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_09_gaap_vs_nongaap_margin_bridge.png",
              "Figure 9 — GAAP vs. Non-GAAP Operating Margin Inflection Toward 40%+ Target",
              "BioMarin FY2025 10-K & Earnings Releases; Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_10_opex_operating_leverage.png",
              "Figure 10 — Operating Expense & Stock-Based Compensation Leverage (FY2021A–FY2031E)",
              "BioMarin Form 10-K/10-Q; Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_eps_growth.png",
              "Figure 11 — GAAP EBITDA & GAAP vs. Non-GAAP Diluted EPS Growth (FY2021A–FY2031E)",
              "BioMarin Form 10-K/10-Q; Analyst Model [ASSUMPTION].")

    add_sec_heading(doc, "3.3 Cash Flow Generation, Balance Sheet & Deleveraging Trajectory", level=2)
    add_body_p(doc,
        "BioMarin's cash-generation profile is the cornerstone of our investment thesis. Operating Cash Flow surged more than fivefold from **$159.3M** in FY2023A to **$828.0M** in FY2025A, and is projected to expand to **$1,266.4M** in FY2027E and **$2,004.6M** by FY2031E [ASSUMPTION]. Because biologic manufacturing capacity in Novato and Shanbally is already built out, CapEx remains capital-light at **2.5%–2.8% of revenue ($122M–$130M/yr)**, producing **$1,144.8M** of Levered Free Cash Flow in FY2027E (**26.4% FCF margin; 8.8% FCF yield**) and **$7.80 billion** of cumulative Levered FCF across FY2027E–FY2031E."
    )
    add_body_p(doc,
        "To fund the $5.32B Amicus acquisition, BioMarin liquidated its marketable securities ($741M at YE2025) and issued $3.65B of new non-convertible debt ($850M 5.50% Senior Unsecured Notes due Feb 2034, $800M Term Loan A due Apr 2031, and $2.0B Term Loan B due Apr 2033), bringing September 30, 2026 carrying gross debt to **$4,173.7M** ($4,235.0M principal) against **$736.0M** cash ($3,437.7M net debt; Q3 2026 Form 10-Q Note 7). Critically, our Cash Flow and Balance Sheet model demonstrates that BioMarin can retire its **$600.0M 1.25% Convertible Notes in cash at maturity in May 2027** (zero equity dilution; conversion price $137.46 is deep out-of-the-money) while simultaneously prepaying Term Loan B balances, reducing **Gross Debt / GAAP EBITDA to 2.31x by YE 2027E** (beating management's 2.5x target), **1.72x in FY2028E**, and achieving a **Net Cash position (-$1,098M Net Debt) by FY2029E**!"
    )

    cf_bs_spec = [
        (ws_cf, 18, "**Operating Cash Flow (CFO)**", fmt_m),
        (ws_cf, 20, "Capital Expenditures (CapEx)", fmt_m),
        (ws_cf, 36, "**Levered Free Cash Flow (FCF)**", fmt_m),
        (ws_cf, 37, "  Levered FCF Margin %", fmt_pct),
        (ws_cf, 27, "Debt Repayments", fmt_m),
        (ws_bs, 8,  "Ending Cash & Equivalents", fmt_m),
        (ws_bs, 53, "**Total Gross Debt (Carrying)**", fmt_m),
        (ws_bs, 54, "**Net Debt / (Net Cash)**", fmt_m),
        (ws_bs, 55, "Gross Debt / GAAP EBITDA", fmt_x),
        (ws_bs, 56, "Net Debt / GAAP EBITDA", fmt_x),
        (ws_bs, 37, "Total Stockholders' Equity", fmt_m),
    ]
    t_cfbs = [[lbl] + [fn(ws.cell(r_i, c).value) for c in r_cols] for ws, r_i, lbl, fn in cf_bs_spec]
    add_styled_table(doc, ["Cash Flow & Credit Profile ($M)"] + [str(ws_cf.cell(7, c).value) for c in r_cols],
                     t_cfbs, highlight_rows={0, 2, 6, 7}, font_size=7.0,
                     caption="Table 6 — Free Cash Flow, Balance Sheet & Deleveraging Trajectory (FY2023A–FY2031E)",
                     source="BioMarin FY2025 Form 10-K, Q3 2026 Form 10-Q; Analyst Model [ASSUMPTION]. BS Check = $0.00 every period.")

    add_chart(doc, "chart_12_free_cash_flow_and_conversion.png",
              "Figure 12 — Operating Cash Flow & Levered Free Cash Flow Expansion (FY2021A–FY2031E)",
              "BioMarin Form 10-K/10-Q; Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_and_deleveraging.png",
              "Figure 13 — Post-Amicus Debt Paydown & Rapid Deleveraging Profile (Q3'26A–FY31E)",
              "BioMarin Q3 2026 Form 10-Q Note 7; Analyst Model [ASSUMPTION].")
    add_chart(doc, "chart_14_working_capital_efficiency.png",
              "Figure 14 — Working Capital Cycle & Inventory Normalization (FY2021A–FY2031E)",
              "BioMarin Form 10-K/10-Q; Analyst Model [ASSUMPTION].")

    add_sec_heading(doc, "3.4 Bear / Base / Bull Scenario Operating Analysis", level=2)
    add_body_p(doc,
        "Our integrated workbook houses a single workbook-wide scenario switch (Scenarios!Case: 1=Bear, 2=Base, 3=Bull) that dynamically drives all 9 tabs with verified $0.00 Balance Sheet and Geographic reconciliation checks across every case. In our **Bear Case (25% probability)**, aggressive switching to BridgeBio's oral infigratinib drives a -5% to -10%/yr contraction in VOXZOGO ($975M FY26E to $696M FY31E), stalling consolidated revenue at $3,750M (0.0% 5Y CAGR) and capping FY31E Non-GAAP EBIT margin at 34.2% — yet the 73% Metabolic Conditions core and $75M–$150M/yr Ascendis Yuviwel royalties establish a resilient **$52.43/sh DCF floor (-19.4%)**. In our **Bull Case (20% probability)**, first-mover HCH adoption plus BMN 333 lifts Skeletal Conditions to $1,605M, POMBILITI reaches $575M, and pipeline launches (BMN 820, BMN 440, BMN 450) contribute $380M, pushing FY31E revenue to $6,549M (10.6% CAGR), Non-GAAP EBIT margin to 48.4%, and DCF value to **$143.36/sh (+120.4%)**."
    )
    add_chart(doc, "chart_15_scenario_revenue_ebitda_comparison.png",
              "Figure 15 — Bear / Base / Bull Operating Outcomes (FY2031E Revenue & Margins)",
              "BioMarin Integrated Financial Model (Scenarios tab recalculated across Cases 1, 2, 3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FULL TASK 3 PROSE, TABLES & VALUATION CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "4. COMPREHENSIVE VALUATION ANALYSIS", level=1)
    val_txt = VALUATION_MD.read_text(encoding="utf-8")
    v_splits = re.split(r"\n## (\d+\.\s+[^\n]+)\n", val_txt)
    val_charts = {
        "3.": [
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 28 — DCF Sensitivity Matrix: Implied Share Price ($/sh) across WACC & Terminal Growth (g)",
             "BioMarin Financial Model (DCF tab; Base WACC 8.70%, g 2.00%, Center = $93.24) [ASSUMPTION]."),
            ("chart_29_dcf_value_bridge_waterfall.png",
             "Figure 29 — DCF Enterprise-to-Equity Value Bridge Waterfall (Base Case)",
             "BioMarin Financial Model (DCF tab; Q3 2026A Debt & Cash; 199.885M TSM Shares) [ASSUMPTION]."),
        ],
        "4.": [
            ("chart_30_comps_growth_vs_multiple_scatter.png",
             "Figure 30 — Peer Positioning: EBITDA Margin vs. Forward P/E Multiple (BMRN vs. 10 Peers)",
             "Yahoo Finance (yfinance) 2026-11-30; BMRN FY2027E from Audited Model [ASSUMPTION]."),
            ("chart_31_peer_multiples_benchmarking.png",
             "Figure 31 — Comparable Company Valuation Multiples (Forward P/E & EV/EBITDA)",
             "Yahoo Finance (yfinance) 2026-11-30; BMRN FY2027E from Audited Model [ASSUMPTION]."),
        ],
        "5.": [
            ("chart_32_valuation_football_field.png",
             "Figure 32 — BioMarin Valuation Football Field (12-Month Target Price = $84.00)",
             "BioMarin Financial Model (Valuation Summary tab); 2026-11-30 Spot $65.05 [ASSUMPTION]."),
            ("chart_33_scenario_implied_prices.png",
             "Figure 33 — Bear / Base / Bull Implied Share Prices & Asymmetric Risk/Reward",
             "BioMarin Financial Model (Valuation Summary tab) [ASSUMPTION]."),
        ],
    }
    for k in range(1, len(v_splits), 2):
        v_title = v_splits[k].strip()
        v_body = v_splits[k + 1].strip()
        add_sec_heading(doc, f"4.{v_title}", level=2)
        render_md_section_to_doc(doc, v_body)
        prefix = v_title.split()[0]
        if prefix in val_charts:
            for fn, cap, sr in val_charts[prefix]:
                add_chart(doc, fn, cap, sr)

    # =========================================================================
    # APPENDIX A: EXTENDED HISTORICAL & PROJECTED BALANCE SHEET (FY2021A–FY2031E)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX A: EXTENDED BALANCE SHEET & CAPITAL STRUCTURE SCHEDULE", level=1)
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13]  # FY21A..Q3'26A, FY26E..FY28E, FY30E, FY31E
    bs_hdrs = ["Balance Sheet ($M)"] + [str(ws_bs.cell(7, c).value) for c in bs_cols]
    bs_rows_spec = [
        (8,  "Cash & Cash Equivalents"),
        (9,  "Short-Term Investments"),
        (10, "Accounts Receivable, Net"),
        (11, "Inventory"),
        (13, "**Total Current Assets**"),
        (16, "PP&E, Net"),
        (17, "Intangible Assets, Net"),
        (18, "Goodwill"),
        (19, "Deferred Tax Assets, Net"),
        (21, "**TOTAL ASSETS**"),
        (23, "AP & Accrued Liabilities"),
        (25, "Current Portion of Debt"),
        (26, "**Total Current Liabilities**"),
        (28, "Long-Term Debt, Net"),
        (30, "**TOTAL LIABILITIES**"),
        (37, "**TOTAL STOCKHOLDERS' EQUITY**"),
        (39, "Balance Check (A - L - E)"),
    ]
    t_bs = [[lbl] + [fmt_m(ws_bs.cell(r_i, c).value) for c in bs_cols] for r_i, lbl in bs_rows_spec]
    add_styled_table(doc, bs_hdrs, t_bs, highlight_rows={4, 9, 14, 15}, font_size=6.5,
                     caption="Table A-1 — Consolidated Balance Sheet History & Forecast (FY2021A–FY2031E, $M)",
                     source="BioMarin FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q; Analyst Model [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_sec_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    add_body_p(doc, "All historical financial statements, product/geographic disaggregations, debt schedules, acquisition purchase price allocations, patent expirations, and governance facts in this draft report are verified directly against primary SEC EDGAR filings and live market data as of November 30, 2026:", size=9.0)

    refs = [
        ("BioMarin Pharmaceutical Inc. — Form 10-Q for the Period Ended September 30, 2026 (Filed 2026-11-03)",
         "https://www.sec.gov/Archives/edgar/data/1048477/000104847726000023/bmrn-20260930.htm"),
        ("BioMarin Pharmaceutical Inc. — Q3 2026 Earnings Release & Updated FY2026 Guidance (Form 8-K Ex. 99.1, Filed 2026-11-02)",
         "https://www.sec.gov/Archives/edgar/data/1048477/000104847726000021/earningsrelease-2nov26ex991.htm"),
        ("BioMarin Pharmaceutical Inc. — Form 10-K for the Fiscal Year Ended December 31, 2025 (Filed 2026-02-26)",
         "https://www.sec.gov/Archives/edgar/data/1048477/000104847726000004/bmrn-20251231.htm"),
        ("BioMarin Pharmaceutical Inc. — 2026 Definitive Proxy Statement (DEF 14A, Filed 2026-04-21)",
         "https://www.sec.gov/Archives/edgar/data/1048477/000162828026026290/bmrn-20260421.htm"),
        ("BioMarin Pharmaceutical Inc. — Form 8-K Global Settlement & License Term Sheet with Ascendis Pharma A/S (Filed 2026-08-31)",
         "https://www.sec.gov/Archives/edgar/data/1048477/000119312526375275/d110137d8k.htm"),
        ("BioMarin Pharmaceutical Inc. — SEC EDGAR Full Filing Archive (CIK 0001048477)",
         "https://www.sec.gov/edgar/browse/?CIK=0001048477"),
        ("BridgeBio Pharma, Inc. — Phase 3 PROPEL 3 Trial of Oral Infigratinib in Children with Achondroplasia (NEJM, Sept 3, 2026)",
         "https://pubmed.ncbi.nlm.nih.gov/42370681/"),
    ]
    for idx, (lbl, url) in enumerate(refs, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22); p.paragraph_format.space_after = Pt(3)
        r_n = p.add_run(f"{idx}. ")
        r_n.bold = True; r_n.font.name = "Calibri"; r_n.font.size = Pt(8.8); r_n.font.color.rgb = RGB_NAVY
        add_hyperlink(p, lbl, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_sec_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        ("Draft Status & Internal Review Only: ",
         "THIS DOCUMENT IS A PRELIMINARY RESEARCH DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been staged for supervisory and human analyst verification and must not be published, redistributed externally, emailed to clients, or relied upon as personalized investment advice or a solicitation to buy or sell any security."),
        ("Methodology, Assumptions & Source Provenance: ",
         "All historical financial figures are sourced from BioMarin Pharmaceutical Inc.'s SEC Form 10-K, Form 10-Q, Form 8-K, and DEF 14A filings and cross-verified deterministically against SEC EDGAR XBRL facts. Market prices, benchmark indices, Treasury yields, and peer trading multiples are anchored to November 30, 2026 live Yahoo Finance (yfinance) closing data. All forward projections, scenario parameters, WACC inputs, and peer multiple discounts are explicit analyst estimates tagged [ASSUMPTION] and are subject to substantial clinical, regulatory, competitive, and financial risk."),
        ("GAAP vs. Non-GAAP Presentation: ",
         "Non-GAAP operating margins and Non-GAAP diluted EPS are presented strictly alongside and reconciled to U.S. GAAP metrics for institutional benchmarking against management guidance and biopharma peers. Stock-Based Compensation is treated strictly as a real economic operating expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow."),
        ("Rating Scale Definition: ",
         "Standardized 12-month expected total return rating bands: Buy (>= +15.0% expected return), Hold (-10.0% to +15.0%), Sell (<= -10.0%). BioMarin Pharmaceutical Inc. currently pays $0.00 in common dividends."),
    ]
    for pref, body in disclaimers:
        add_body_p(doc, body, space_after=4.5, size=8.8, bold_prefix=pref)

    # Sign-off Box
    sign_rows = [
        ["Lead Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status", "DRAFT — PENDING REVIEW"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Draft Date", "November 30, 2026"],
    ]
    add_styled_table(doc, ["Review Role", "Sign-Off Placeholder", "Field", "Value"],
                     sign_rows, font_size=8.5, right_align_from=4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
