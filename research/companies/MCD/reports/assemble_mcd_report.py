#!/usr/bin/env python3
"""
Task 5 Programmatic Initiation Report Assembler for McDonald's Corporation (NYSE: MCD)
Builds research/companies/MCD/reports/MCD_Initiation_Report_2026-11-30.docx
combining Task 1 prose, Task 2/3 live Excel tables (data_only=True), Task 4 300 DPI PNG charts,
clickable SEC EDGAR hyperlinks, Word TOC & Page Number fields, and mandatory Disclosures.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
MCD_DIR = REPO_ROOT / "research" / "companies" / "MCD"
MODEL_PATH = MCD_DIR / "models" / "MCD_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = MCD_DIR / "reports" / "MCD_Research_Document_2026-11-30.md"
VALUATION_MD = MCD_DIR / "reports" / "MCD_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = MCD_DIR / "reports" / "charts"
OUT_DOCX = MCD_DIR / "reports" / "MCD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_GREY_HEX = "F2F2F2"
HIGHLIGHT_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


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
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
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


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly into Word runs — zero raw markdown tokens left."""
    # Strip markdown link syntax [label](url) -> label (for inline body prose)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
        else:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1):
    h = doc.add_heading(title, level=level)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        if level == 1:
            r.font.size = Pt(14)
        elif level == 2:
            r.font.size = Pt(11.5)
        else:
            r.font.size = Pt(10.5)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(3)
    h.paragraph_format.keep_with_next = True
    return h


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc: Document, text: str, bullet_char: str = "•", font_size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r_b = p.add_run(f"{bullet_char} ")
    r_b.font.name = "Calibri"
    r_b.font.size = Pt(font_size)
    r_b.bold = True
    r_b.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    right_align_from: int = 1,
    font_size: float = 8.2,
    source_note: str | None = None,
):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = tbl.cell(0, j)
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, rdata in enumerate(rows):
        is_hl = i in highlight_rows
        bg = HIGHLIGHT_HEX if is_hl else (LIGHT_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = tbl.cell(i + 1, j)
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = re.sub(r"[*`]", "", str(val))
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hl or (j == 0 and (str(val).startswith("**") or "Total" in clean_v or "Blended" in clean_v or "Median" in clean_v or "McDonald" in clean_v))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.9):
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(5)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.italic = True
    sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split a markdown document by level-2 (## ) headings into dict of heading -> lines."""
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str]):
    """Convert markdown paragraphs, ### / #### headings, bullets, numbered lists, and pipe tables into native Word."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Pipe table block
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            for tl in tbl_lines[2:]:
                cols = [c.strip() for c in tl.strip("|").split("|")]
                if len(cols) == len(hdrs):
                    body_rows.append(cols)
            hl = {idx for idx, r in enumerate(body_rows) if "Total" in r[0] or "Blended" in r[0] or "Median" in r[0] or "MCD" in r[0] or "Probability-Weighted" in r[0]}
            add_styled_table(doc, hdrs, body_rows, highlight_rows=hl, font_size=7.9)
            continue
        # Headings
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("#### "):
            add_section_heading(doc, ln[5:].strip(), level=3)
            i += 1
            continue
        # Italic footnote line (*Source:...*)
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        # Bullets or numbered lists
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                add_bullet_p(doc, ln[2:].strip(), bullet_char="•")
            else:
                m = re.match(r"^(\d+\.)\s+(.*)$", ln)
                add_bullet_p(doc, m.group(2).strip(), bullet_char=m.group(1))
            i += 1
            continue
        # Standard paragraph
        add_body_p(doc, ln)
        i += 1


def fmt_curr(v, dec=0):
    if v is None:
        return "—"
    v = float(v)
    if dec == 0:
        return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
    return f"${v:,.{dec}f}" if v >= 0 else f"(${abs(v):,.{dec}f})"


def fmt_pct(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_mult(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v):.{dec}f}x"


def build_docx():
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

    # Configure margins (0.75" left/right, 0.65" top/bottom -> 7.0" printable width!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("McDonald's Corporation (NYSE: MCD) — Initiating Coverage | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = MUTED_RGB

        # Footer with DRAFT banner + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = ban_tbl.cell(0, 0)
    set_cell_shading(c0, "FFF2CC")
    set_cell_margins(c0, top=40, bottom=40, left=80, right=80)
    bp = c0.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.8)
    br.bold = True
    br.font.color.rgb = RED_RGB

    # Navy Masthead Table (INITIATING COVERAGE + Company + Rating Box)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = mast.cell(0, 0), mast.cell(0, 1)
    set_cell_shading(mc0, NAVY_HEX)
    set_cell_shading(mc1, SUBHDR_HEX)
    set_cell_margins(mc0, top=80, bottom=80, left=100, right=80)
    set_cell_margins(mc1, top=80, bottom=80, left=80, right=80)
    mc0.width = Inches(4.65)
    mc1.width = Inches(2.35)

    p0 = mc0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r_ic = p0.add_run("INITIATING COVERAGE  |  CONSUMER DISCRETIONARY — GLOBAL QSR\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.bold = True; r_ic.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    r_co = p0.add_run("McDonald's Corporation (NYSE: MCD)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(14.5); r_co.bold = True; r_co.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r_sub = p0.add_run("Unmatched Franchised Real Estate Moat Meets Value Reset & Peak CapEx; Initiate at Hold ($313 PT)")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.2); r_sub.italic = True; r_sub.font.color.rgb = RGBColor(0xF2, 0xF2, 0xF2)

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(0)
    r_rl = p1.add_run("RATING: ")
    r_rl.font.name = "Calibri"; r_rl.font.size = Pt(11); r_rl.bold = True; r_rl.font.color.rgb = NAVY_RGB
    r_rv = p1.add_run("HOLD\n")
    r_rv.font.name = "Calibri"; r_rv.font.size = Pt(16); r_rv.bold = True; r_rv.font.color.rgb = NAVY_RGB
    r_pt = p1.add_run("12M Target Price: $313.00\n")
    r_pt.font.name = "Calibri"; r_pt.font.size = Pt(10.5); r_pt.bold = True; r_pt.font.color.rgb = DARK_RGB
    r_cp = p1.add_run("Current Price (11/27/26): $282.62\nImplied Return: +10.7% (+13.5% Total)")
    r_cp.font.name = "Calibri"; r_cp.font.size = Pt(8.5); r_cp.font.color.rgb = DARK_RGB

    # Metadata & Snapshot Strip
    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(4)
    meta_p.paragraph_format.space_after = Pt(4)
    mr = meta_p.add_run(
        "Report Date: November 30, 2026   |   Analyst: [ANALYST NAME — REVIEW REQUIRED]   |   SEC CIK: 0000063908   |   "
        "52W Range: $229.20 – $341.75   |   Diluted Mkt Cap: $200.3B   |   EV (Fin. Debt): $238.9B   |   Div Yield: 2.73% ($7.72)"
    )
    mr.font.name = "Calibri"; mr.font.size = Pt(7.9); mr.bold = True; mr.font.color.rgb = MUTED_RGB

    # 4 Quantified ■ Thesis Bullets (Compact Page 1 Executive Pitch)
    p1_bullets = [
        "**Initiate at Hold with $313.00 12M Price Target (+10.7% Upside; +13.5% Total Return):** Following a 17.3% pullback from its $341.75 52-week high, MCD trades at 15.6x financial-debt LTM EV/EBITDA ($238.9B EV) and 20.5x FY27E EPS ($13.77)—a discount to QSR peers (17.4x EV/EBITDA, 22.3x Fwd P/E). However, near-term U.S. guest-count softness (-0.2% Q3 2026 U.S. comps), peak $3.7B FY26E unit-growth CapEx, and a 4.94% 10Y UST (7.27% WACC) cap 12-month intrinsic upside below our +15% Buy threshold.",
        "**Irreplaceable 95.9%-Franchised Real Estate & Royalty Moat:** Across 46,554 global restaurants (114 countries), MCD owns ~56% of land and ~80% of buildings in consolidated markets, converting $139.4B FY25 Systemwide sales into 84.2% franchised gross margins ($16,548M franchised rev: 63.1% rent, 36.4% royalties) and 46.9% LTM GAAP EBIT margins—expanding toward 51.1% by FY30E as franchised mix rises and U.S. 4%->5% royalty renewals layer in.",
        "**McDonald's > NEXT Strategy, ArchIQ AI & Path to 50,000 Units by End-2028:** Management's 2026 strategy targets +1.5pp global share gains in both chicken and beverages by 2030, ~250 bps of gross restaurant efficiency via its generative AI operating system (ArchIQ), and 50,000+ global units by end-2028 (~2,100 net adds/yr, 72% capital-light IDL led by China's 8,395 stores), anchored by $41B TTM loyalty Systemwide sales across 70 markets.",
        "**50-Year Dividend King Floor & Balanced Scenario Skew ($236 Bear / $313 Base / $380 Bull):** LTM operating cash flow of $10,951M and Levered FCF of $7,491M (83.3% conversion) fund a $7.72/sh dividend (+4% Q3 hike) and $2.3B–$3.8B annual buybacks (7.9% FY25–30E EPS CAGR to $17.49). Our 70% DCF ($294.11 Perpetuity / $333.63 Exit Multiple) + 30% Trading Comps ($353.05 EV/EBITDA / $306.45 Fwd P/E) blend yields $312.70 -> $313.00 (probability-weighted cross-check: $310.86).",
    ]
    for btxt in p1_bullets:
        add_bullet_p(doc, btxt, bullet_char="■", font_size=8.3, space_after=2.5)

    # Compact Financial Summary Table on Page 1 (FY23A..FY28E pulled live from Excel!)
    sum_cols = [3, 4, 5, 7, 8, 9]
    sum_hdrs = ["Financial Summary ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    sum_rows = [
        ["Total Consolidated Revenues"] + [fmt_curr(ws_is.cell(9, c).value) for c in sum_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in sum_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_curr(ws_is.cell(24, c).value) for c in sum_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(25, c).value) for c in sum_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_curr(ws_is.cell(42, c).value) for c in sum_cols],
        ["GAAP Net Income"] + [fmt_curr(ws_is.cell(32, c).value) for c in sum_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_curr(ws_is.cell(37, c).value, 2) for c in sum_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_curr(ws_cf.cell(30, c).value) for c in sum_cols],
        ["Global Systemwide Restaurants"] + [f"{int(round(ws_rev.cell(38, c).value)):,}" for c in sum_cols],
        ["EV / EBITDA (at Current $282.62)"] + [fmt_mult(float(ws_dcf['C17'].value) / float(ws_is.cell(42, c).value)) for c in sum_cols],
        ["P / E (at Current $282.62)"] + [fmt_mult(282.62 / float(ws_is.cell(37, c).value)) for c in sum_cols],
    ]
    add_styled_table(
        doc, sum_hdrs, sum_rows,
        col_widths=[2.32, 0.78, 0.78, 0.78, 0.78, 0.78, 0.78],
        highlight_rows={0, 4, 6},
        font_size=7.6,
        source_note="FY2023–FY2025 Form 10-Ks; FY2026E–FY2028E Base Case Model [ASSUMPTION]; Current EV = $238,914M (financial-debt basis)."
    )

    # =========================================================================
    # PAGE 2: FIGURE 1 SHARE PRICE CHART & TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_chart(
        doc, "chart_01_stock_price_performance.png",
        "Figure 1 — McDonald's (MCD) 24-Month Share Price vs. 12M Target ($313.00) & S&P 500 / XLY",
        "Yahoo Finance daily closing prices through 2026-11-27.",
        width_inches=5.6,
    )
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(
        doc,
        "Note: Word Table of Contents fields automatically refresh upon PDF export or desktop Word open. "
        "Key sections include: (1) Investment Thesis & Risk Summary, (2) Company 101 & Competitive Landscape, "
        "(3) Financial Performance, Projection Assumptions & Scenarios, (4) Valuation Analysis (WACC, DCF, Comps & Football Field), "
        "and Appendices A–C (Extended Financial Tables, Data Sources & References, Disclosures & Disclaimers).",
        font_size=8.5,
    )
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, KEY PILLARS & RISK SUMMARY
    # =========================================================================
    add_section_heading(doc, "1. Investment Thesis & Risk Summary", level=1)
    add_body_p(
        doc,
        "We initiate coverage of **McDonald's Corporation (NYSE: MCD)** with a **Hold** rating and a **12-month Price Target of $313.00**, "
        "representing **+10.7% price appreciation** and **+13.5% total return** (including McDonald's $7.72 annualized dividend, a 2.73% yield) "
        "from the November 27, 2026 closing price of **$282.62**. McDonald's operates one of the highest-quality business models in global public equities: "
        "a 95.9%-franchised real estate and brand-royalty tollbooth across 46,554 restaurants in 114 countries that generates 84.2% franchised gross margins, "
        "46.9% LTM GAAP operating margins, $10.95B in LTM operating cash flow, and 50 consecutive years of dividend increases. "
        "Our Hold rating reflects a disciplined balance between an attractive 17.3% share-price pullback from 52-week highs ($341.75) and three transitional headwinds—"
        "negative U.S. comparable guest counts in Q3 2026 (-0.2% U.S. comps), elevated unit-development CapEx ($3.7B guided in FY2026E), "
        "and a 4.94% 10-year U.S. Treasury benchmark (7.27% WACC)—that hold 12-month intrinsic upside below our +15.0% Buy hurdle."
    )

    add_section_heading(doc, "Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Inflation-Indexed Real Estate & Royalty Compounding:** Unlike asset-light franchisors that collect only royalty streams, McDonald's owns ~56% of land and ~80% of buildings across consolidated markets ($22.8B net franchised PP&E; $31.5B future minimum rent receivables). Rent ($10,442M, 63.1%) and royalties ($6,018M, 36.4%) generate an 84.2% franchised gross margin (~91% of total restaurant margin dollars). Ongoing refranchising and U.S. 4%->5% royalty rate renewals expand GAAP EBIT margins by +500 bps from 46.1% (FY25A) to 51.1% (FY30E) [ASSUMPTION].",
        "**Pillar 2 — Accelerated Global Unit Expansion Past 50,000 Restaurants by End-2028:** Management targets ~2,500 gross (~2,100 net) annual restaurant additions in FY2026E (~2.5% structural constant-currency Systemwide sales contribution), crossing 51,300 units by FY2028E and 54,856 by FY2030E [ASSUMPTION]. Roughly 72% of gross openings occur in capital-light IDL markets funded by local partners (China reached 8,395 units, +893 YoY at Q3 2026).",
        "**Pillar 3 — McDonald's > NEXT Category Share Gains & $41B Loyalty Ecosystem:** Unveiled in 2026 (Q3 2026 10-Q pp. 16–17), McDonald's > NEXT targets +1.5pp global market share gains in both chicken and beverages by 2030 (integrating CosMc's cold-beverage innovations across ~29,000 global drive-thrus), ~250 bps of gross restaurant-level efficiency from its generative AI operating system (ArchIQ), and deeper visit frequency across $41B TTM loyalty Systemwide sales (70 loyalty markets; >$11B in Q3 2026).",
        "**Pillar 4 — Capital Return Durability & Dividend King Support:** Even during peak $3.7B development CapEx, McDonald's generates $7.79B in FY26E Levered FCF expanding to $11.53B by FY30E (83%–96% FCF conversion of GAAP net income), funding +4.5% annual dividend growth ($7.51 FY26E -> $8.95 FY30E) and $2.3B–$3.8B annual share buybacks that drive a +7.9% GAAP Diluted EPS CAGR ($11.95 FY25A -> $17.49 FY30E) [ASSUMPTION].",
    ]
    for pt in pillars:
        add_bullet_p(doc, pt, bullet_char="■")

    add_section_heading(doc, "Key Thesis Risks & Disconfirming Evidence", level=2)
    add_body_p(
        doc,
        "Maintaining analytical objectivity requires monitoring four critical disconfirming risk vectors: "
        "(1) **U.S. Guest Count Persistence**—if McValue promotions fail to reverse negative U.S. guest counts (-0.2% Q3 2026 U.S. comps) without margin-dilutive mix shift, U.S. franchised revenue growth could stall near ~2%; "
        "(2) **China Macro Deflation & Local QSR Competition**—China posted negative Q3 2026 comps despite +893 net store openings, threatening returns on MCD's $2,177M 48% Grand Foods Holding stake; "
        "(3) **Refinancing Rate Reset on $39.8B Financial Debt**—with $15.0B maturing across 2027–2030 and fresh MTNs pricing at 5.20%–5.60% (Nov 17, 2026 8-K), interest expense climbs +4%–6% annually; and "
        "(4) **GLP-1 Adoption & Franchisee Labor Inflation**—long-term caloric moderation alongside minimum-wage mandates (e.g., California $20/hr) could compress store-level cash flows if ArchIQ efficiencies lag expectations."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Business Model, Management, Industry & Competitive Landscape", level=1)

    res_sections = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    # Map Task 1 sections and inline charts
    sec_order = [
        ("1. Company Overview", [("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Revenue by Stream: Franchised vs. Company-Owned & Other (FY22A–FY30E)", "FY2023–FY2025 Form 10-Ks & Revenue Model [ASSUMPTION]."),
                                  ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Revenue by Operating Segment / Geography (ASC 280, FY22A–FY30E)", "FY2023–FY2025 Form 10-Ks & Revenue Model [ASSUMPTION].")]),
        ("2. Company History", []),
        ("3. Management Team & Corporate Governance", []),
        ("4. Products & Services", [("chart_06_franchised_revenue_mix_and_take_rate.png", "Figure 6 — FY2025 Franchised Revenue Disaggregation (Rents vs. Royalties) & Regional Take-Rates", "FY2025 Form 10-K (p. 14 & p. 53).")]),
        ("5. Customers & Go-to-Market Strategy", [("chart_05_franchised_vs_coop_margins.png", "Figure 5 — Franchised (~84%) vs. Company-Owned (~15%) Restaurant Gross Margins & Margin Dollars", "FY2023–FY2025 Form 10-Ks & Income Statement Model [ASSUMPTION].")]),
        ("6. Industry Overview", [("chart_08_systemwide_sales_and_comps.png", "Figure 8 — Global Systemwide Sales Trajectory ($B) & Historical Comparable Sales Cycles", "FY2023–FY2025 Form 10-Ks, Q3 2026 Ex. 99.1 & Model [ASSUMPTION].")]),
        ("7. Competitive Landscape", [("chart_18_competitive_margin_vs_growth.png", "Figure 18 — Global QSR Competitive Positioning: EBITDA Margin vs. NTM Revenue Growth", "Comparable Companies tab; Yahoo Finance (2026-11-27).")]),
        ("8. Market Opportunity (TAM / SAM / SOM)", [("chart_07_global_restaurant_count_50k.png", "Figure 7 — Global Restaurant Footprint Expansion: Path Past 50,000 Units by End-2028", "FY2023–FY2025 Form 10-Ks, Q3 2026 Ex. 99.2 & Model [ASSUMPTION].")]),
        ("9. Risk Assessment", []),
    ]
    for sec_title, chart_list in sec_order:
        add_section_heading(doc, f"2.{sec_title}", level=2)
        if sec_title in res_sections:
            render_md_lines(doc, res_sections[sec_title])
        for cfn, ccap, csrc in chart_list:
            add_chart(doc, cfn, ccap, csrc, width_inches=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL PERFORMANCE, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 FY2026)", level=2)
    add_body_p(
        doc,
        "Between FY2022A and LTM Q3 FY2026 (ended September 30, 2026), McDonald's demonstrated exceptional top-line and profit resilience through post-pandemic inflation, "
        "the 2022 Russia exit, and the 2024–2026 consumer value reset. Consolidated revenues expanded from **$23,183M (FY2022A)** to **$26,885M (FY2025A)** and **$27,782M (LTM Q3 FY2026)**, "
        "powered by Franchised Revenues climbing from $14,106M to $17,197M (+21.9% cumulative; 61.9% of LTM revenue). GAAP Operating Income grew from $9,371M (40.4% margin, depressed by "
        "$1.3B Russia exit charges in FY22) to $12,393M (46.1% margin) in FY2025A and **$13,043M (46.9% margin) LTM Q3 FY2026**. GAAP EBITDA (with Stock-Based Compensation strictly expensed) "
        "reached **$15,317M (55.1% margin) LTM Q3 FY2026**, while GAAP Diluted EPS advanced from $8.33 (FY22A) to $11.95 (FY25A) and **$12.64 LTM Q3 FY2026**."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2030E)", "FY2023–FY2025 Form 10-Ks & Base Case Financial Model [ASSUMPTION].", width_inches=5.85)

    # Full Consolidated Income Statement Table (FY22A..FY30E — compact 9-col layout: FY22A..FY25A, LTM, FY26E..FY30E -> show FY23A..FY30E + LTM = 9 cols for crisp readability!)
    is_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdrs = ["Income Statement ($M, excl. EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows_spec = [
        ("Franchised Revenues", 6, "curr"),
        ("Company-Owned Sales", 7, "curr"),
        ("Other Revenues", 8, "curr"),
        ("Total Revenues", 9, "curr"),
        ("  YoY Growth (%)", 10, "pct"),
        ("Franchised Occupancy Exp.", 12, "curr"),
        ("Company-Owned Store Exp.", 13, "curr"),
        ("Other Restaurant Exp.", 14, "curr"),
        ("Gross Profit (Rest. Margin + Oth.)", 16, "curr"),
        ("  Gross Margin (%)", 17, "pct"),
        ("SG&A (Incl. D&A & SBC)", None, "sga"),
        ("Other Operating (Inc.) / Exp.", 22, "curr"),
        ("Operating Income (GAAP EBIT)", 24, "curr"),
        ("  GAAP EBIT Margin (%)", 25, "pct"),
        ("Interest Expense", 27, "curr"),
        ("Nonoperating (Inc.) / Exp.", 28, "curr"),
        ("Pre-Tax Income (EBT)", 29, "curr"),
        ("Provision for Income Taxes", 30, "curr"),
        ("GAAP Net Income", 32, "curr"),
        ("GAAP Diluted EPS ($)", 37, "eps"),
        ("Memo: Total D&A", 41, "curr"),
        ("Memo: GAAP EBITDA (SBC Exp.)", 42, "curr"),
        ("  GAAP EBITDA Margin (%)", 43, "pct"),
    ]
    is_tbl_rows = []
    for lbl, r_idx, kind in is_rows_spec:
        row_v = [lbl]
        for c in is_cols:
            if kind == "sga":
                val = float(ws_is.cell(20, c).value) + float(ws_is.cell(21, c).value)
                row_v.append(fmt_curr(val))
            elif kind == "curr":
                row_v.append(fmt_curr(ws_is.cell(r_idx, c).value))
            elif kind == "pct":
                row_v.append(fmt_pct(ws_is.cell(r_idx, c).value))
            elif kind == "eps":
                row_v.append(fmt_curr(ws_is.cell(r_idx, c).value, 2))
        is_tbl_rows.append(row_v)
    add_styled_table(
        doc, is_hdrs, is_tbl_rows,
        col_widths=[1.87, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57],
        highlight_rows={3, 12, 18, 19, 21},
        font_size=7.2,
        source_note="MCD_Financial_Model_2026-11-30.xlsx (Income Statement tab); FY23A–FY25A per Form 10-Ks, LTM Q3 per Q3 2026 10-Q, FY26E–FY30E [ASSUMPTION]."
    )

    add_section_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(
        doc,
        "Our Base Case 5-year projections (FY2026E–FY2030E) anchor directly on 9M 2026 actuals ($20,773M revenue, $9,887M EBIT, $2,401M CapEx) "
        "and management's November 4, 2026 Outlook (Q3 2026 Exhibit 99.2, p. 11):"
    )
    assump_bullets = [
        "**Revenue Growth (+4.3% FY25A–FY30E CAGR; $26,885M -> $33,161M):** Anchored by high-margin **Franchised Revenues (+5.3% CAGR to $21,467M, reaching 64.7% of total revenue by FY30E)** as U.S. comps stabilize via McValue (+3.6% FY26E -> +4.5%–5.0% FY27E–FY30E including 4%->5% royalty renewals), IOM compounds at +5.0%–6.2% on ~350 annual unit adds, and IDL grows +8.0%–9.5% on ~1,400+ annual capital-light openings. Company-Owned Sales grow modestly (+1.4% CAGR to $10,367M) reflecting steady refranchising (~20 units/yr), while Other Revenues (tech/ArchIQ cost recovery) expand +10.4% CAGR to $1,060M.",
        "**Margin Expansion (+500 bps GAAP EBIT Margin; 46.1% -> 51.1%):** Structural mix shift toward ~85%-margin franchised revenues, fixed real estate occupancy leverage (franchised occupancy declines from 15.8% to 15.0% of franchised revenue), ArchIQ / Restaurant > NEXT efficiencies trimming Company-op store costs from 85.4% to 83.5% of sales, and SG&A leverage (SG&A excl. D&A declines from 9.6% to 8.8% of revenue, matching guidance of ~2.2% of Systemwide sales) lift GAAP EBIT to $16,950M and GAAP EBITDA to $19,957M (60.2% margin) by FY30E.",
        "**Peak Unit-Development CapEx & FCF Inflection:** FY2026E CapEx is modeled at **$3,701M** (13.2% of revenue, matching management's exact $3.7B guidance) and $3,742M in FY2027E to deliver the 50,000-unit milestone by end-2028, before moderating toward 10.5% of revenue ($3,482M) in FY2030E. Levered Free Cash Flow expands +9.9% CAGR from $7,186M (FY25A) to **$11,529M (FY30E)**, driving FCF conversion from 83.3% (LTM) toward 95.8% by FY30E.",
        "**Capital Allocation, Negative Equity & Refinancing:** Dividends grow +4.5%/yr ($7.51 FY26E -> $8.95 FY30E; ~$5.3B–$6.0B/yr). Share repurchases scale from $2.3B (FY26E) to $3.8B (FY30E) under the $15B authorization, retiring ~46M net diluted shares through FY30E. Beginning-of-period effective interest rate edges up from 4.15% (FY26E) to 4.65% (FY30E) as maturing notes refinance at ~5.2%–5.6%, while Net Financial Debt / EBITDA de-levers cleanly from 2.52x (Q3 2026) to 2.13x (FY30E). Effective tax rate is held at 21.8%–22.0% (midpoint of 21%–23% guidance).",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    add_chart(doc, "chart_10_gross_and_ebit_margins.png", "Figure 10 — Gross Margin & GAAP Operating Margin Expansion Trajectory (FY22A–FY30E)", "Income Statement tab & FY23–FY25 Form 10-Ks [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_11_ebitda_and_margin.png", "Figure 11 — GAAP EBITDA ($M, SBC Expensed) & EBITDA Margin Progression (FY22A–FY30E)", "Income Statement tab & FY23–FY25 Form 10-Ks [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_12_fcf_capex_conversion.png", "Figure 12 — Cash Flow Engine: CFO, Peak $3.7B CapEx, Levered FCF & Conversion %", "Cash Flow Statement tab & FY23–FY25 Form 10-Ks [ASSUMPTION].", width_inches=5.8)
    add_chart(doc, "chart_13_eps_and_dividend_king.png", "Figure 13 — GAAP Diluted EPS Compounding (+7.9% CAGR) & 50-Year Dividend King Payout", "Income Statement tab & FY23–FY25 Form 10-Ks [ASSUMPTION].", width_inches=5.8)

    # Cash Flow & Balance Sheet Summary Table
    add_section_heading(doc, "3.3 Cash Flow, Balance Sheet & Leverage Profile", level=2)
    cfbs_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    cfbs_hdrs = ["Cash Flow & Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cfbs_rows = [
        ["Cash Provided by Operations (CFO)"] + [fmt_curr(ws_cf.cell(12, c).value) for c in cfbs_cols],
        ["Capital Expenditures"] + [fmt_curr(ws_cf.cell(16, c).value) for c in cfbs_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_curr(ws_cf.cell(30, c).value) for c in cfbs_cols],
        ["  FCF Conversion (% of Net Income)"] + [fmt_pct(ws_cf.cell(32, c).value) for c in cfbs_cols],
        ["Dividends Paid"] + [fmt_curr(ws_cf.cell(22, c).value) for c in cfbs_cols],
        ["Treasury Stock Repurchases"] + [fmt_curr(ws_cf.cell(21, c).value) for c in cfbs_cols],
        ["Cash & Equivalents (Ending)"] + [fmt_curr(ws_bs.cell(6, c).value) for c in cfbs_cols],
        ["Total Assets"] + [fmt_curr(ws_bs.cell(18, c).value) for c in cfbs_cols],
        ["Gross Financial Debt (Excl. Leases)"] + [fmt_curr(ws_bs.cell(43, c).value) for c in cfbs_cols],
        ["ASC 842 Lease Liabilities"] + [fmt_curr(ws_bs.cell(44, c).value) for c in cfbs_cols],
        ["Shareholders' Equity (Deficit)"] + [fmt_curr(ws_bs.cell(39, c).value) for c in cfbs_cols],
        ["Net Financial Debt / EBITDA (x)"] + [fmt_mult(ws_bs.cell(46, c).value) for c in cfbs_cols],
        ["Balance Sheet Check ($0.00)"] + [fmt_curr(ws_bs.cell(41, c).value, 2) for c in cfbs_cols],
    ]
    add_styled_table(
        doc, cfbs_hdrs, cfbs_rows,
        col_widths=[1.87, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57],
        highlight_rows={2, 8, 11, 12},
        font_size=7.2,
        source_note="MCD_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Sheet balances to $0.00 in all periods & scenarios."
    )
    add_chart(doc, "chart_15_capital_allocation_and_leverage.png", "Figure 15 — Capital Allocation Breakdown & De-Leveraging Trajectory", "Cash Flow Statement & Balance Sheet tabs [ASSUMPTION].", width_inches=5.85)
    add_chart(doc, "chart_16_debt_maturity_schedule.png", "Figure 16 — Long-Term Financial Debt Maturity Ladder (Incl. Nov 2026 $1.2B MTNs)", "FY2025 Form 10-K (p. 61) & Form 8-K filed 2026-11-17.", width_inches=5.6)

    # Section 3.4: Bear / Base / Bull Scenario Analysis
    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis (Dynamic Workbook 'Case' Switch)", level=2)
    add_body_p(
        doc,
        "Our model links all statements and DCF outputs dynamically to a single workbook-wide `Case` switch (`Scenarios!C4`: `1=Bear, 2=Base, 3=Bull`), "
        "passing $0.00 Balance Sheet and Cash Flow checks across all three cases. The table and fan chart below contrast financial trajectories across scenarios:"
    )
    sc_hdrs = ["Scenario Metric (FY2025A -> FY2030E)", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"]
    sc_rows = [
        ["Probability Weighting [ASSUMPTION]", "20%", "60%", "20%"],
        ["FY25A–FY30E Revenue CAGR (%)", "+1.6%", "+4.3%", "+6.0%"],
        ["FY2030E Consolidated Revenue ($M)", "$29,122", "$33,161", "$35,910"],
        ["FY2030E GAAP Operating Margin (%)", "46.8%", "51.1%", "53.1%"],
        ["FY2030E GAAP EBITDA ($M; SBC Exp.)", "$16,620", "$19,957", "$22,066"],
        ["FY2030E GAAP Diluted EPS ($)", "$12.88", "$17.49", "$20.69"],
        ["FY2030E Levered Free Cash Flow ($M)", "$8,858", "$11,529", "$13,248"],
        ["FY2030E Global Systemwide Restaurants", "53,435", "54,856", "56,286"],
        ["Perpetuity Terminal Growth (g) / Exit Mult.", "2.25% / 14.5x", "2.75% / 16.5x", "3.25% / 18.5x"],
        ["Implied Perpetuity DCF Value ($/sh)", "$201.21", "$294.11", "$381.49"],
        ["Implied Blended Target Value ($/sh)", "$236.00 (-16.5% | Sell)", "$313.00 (+10.7% | Hold)", "$380.00 (+34.5% | Buy)"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[2.50, 1.50, 1.50, 1.50],
        highlight_rows={2, 5, 10},
        font_size=8.2,
        source_note="MCD_Financial_Model_2026-11-30.xlsx verified across Cases 1, 2, and 3 via LibreOffice recalculation."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png", "Figure 14 — Bear / Base / Bull Scenario Operating Fan (Revenue & GAAP EBITDA, FY25A–FY30E)", "Scenarios tab toggled across Cases 1, 2, and 3 [ASSUMPTION].", width_inches=5.85)

    # =========================================================================
    # SECTION 4: COMPREHENSIVE VALUATION ANALYSIS (TASK 3 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Comprehensive Valuation Analysis", level=1)

    val_sections = parse_md_sections(VALUATION_MD.read_text(encoding="utf-8"))
    val_order = [
        ("1. Executive Valuation Summary", []),
        ("2. Capital Structure, Diluted Share Count & ASC 842 Accounting Treatment", []),
        ("3. WACC Build (`7.27%`)", []),
        ("4. Discounted Cash Flow (DCF) Valuation", [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($B & $/share)", "MCD_Financial_Model_2026-11-30.xlsx (DCF tab; EOY t=5.0)."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — Perpetuity DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g, $/share)", "MCD_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid C65:G69)."),
        ]),
        ("5. Comparable Company Analysis", [
            ("chart_31_peer_multiples_bar.png", "Figure 31 — Global QSR Peer Valuation Multiples: EV/LTM EBITDA & Forward P/E", "Comparable Companies tab; Yahoo Finance (2026-11-27)."),
        ]),
        ("6. Valuation Reconciliation, Football Field & Scenario Cross-Check", [
            ("chart_32_valuation_football_field.png", "Figure 32 — McDonald's (MCD) Institutional Valuation Football Field & 12-Month Target ($313.00)", "Valuation Summary tab; Current Price $282.62 (2026-11-27)."),
        ]),
        ("7. Key Upcoming Catalysts & What Changes Our Rating", []),
    ]
    for vtitle, vcharts in val_order:
        clean_vt = vtitle.replace("`", "")
        add_section_heading(doc, f"4.{clean_vt}", level=2)
        if vtitle in val_sections:
            render_md_lines(doc, val_sections[vtitle])
        for cfn, ccap, csrc in vcharts:
            add_chart(doc, cfn, ccap, csrc, width_inches=5.85)

    # =========================================================================
    # APPENDIX A: EXTENDED REVENUE MODEL & UNIT KPI TABLE
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Segment Revenue & Unit Expansion Schedule", level=1)
    rev_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    rev_hdrs = ["Revenue & Store KPI ($M / Units)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Franchised Rev — U.S."] + [fmt_curr(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Franchised Rev — IOM"] + [fmt_curr(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Franchised Rev — IDL"] + [fmt_curr(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Total Franchised Revenues"] + [fmt_curr(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Total Company-Owned Sales"] + [fmt_curr(ws_rev.cell(17, c).value) for c in rev_cols],
        ["Other Revenues (Tech / CPG)"] + [fmt_curr(ws_rev.cell(18, c).value) for c in rev_cols],
        ["Total Consolidated Revenues"] + [fmt_curr(ws_rev.cell(19, c).value) for c in rev_cols],
        ["U.S. Segment Total Rev"] + [fmt_curr(ws_rev.cell(25, c).value) for c in rev_cols],
        ["IOM Segment Total Rev"] + [fmt_curr(ws_rev.cell(26, c).value) for c in rev_cols],
        ["IDL & Corp Segment Total Rev"] + [fmt_curr(ws_rev.cell(27, c).value) for c in rev_cols],
        ["Global Systemwide Sales ($M)"] + [fmt_curr(ws_rev.cell(46, c).value) for c in rev_cols],
        ["U.S. Systemwide Restaurants"] + [f"{int(round(ws_rev.cell(35, c).value)):,}" for c in rev_cols],
        ["IOM Systemwide Restaurants"] + [f"{int(round(ws_rev.cell(36, c).value)):,}" for c in rev_cols],
        ["IDL Systemwide Restaurants"] + [f"{int(round(ws_rev.cell(37, c).value)):,}" for c in rev_cols],
        ["Total Global Restaurants"] + [f"{int(round(ws_rev.cell(38, c).value)):,}" for c in rev_cols],
        ["Franchised Mix (%)"] + [fmt_pct(ws_rev.cell(42, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[1.87, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57, 0.57],
        highlight_rows={3, 6, 10, 14},
        font_size=7.2,
        source_note="MCD_Financial_Model_2026-11-30.xlsx (Revenue Model tab). Segment Total - Stream Total reconciliation = $0.00 every period."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
    refs = [
        ("McDonald's Corp. Q3 FY2026 Form 10-Q (Period Ended September 30, 2026; Filed November 6, 2026)", "https://www.sec.gov/Archives/edgar/data/63908/000006390826000083/mcd-20260930.htm"),
        ("McDonald's Corp. Q3 FY2026 Earnings Release — Form 8-K Exhibit 99.1 (Filed November 4, 2026)", "https://www.sec.gov/Archives/edgar/data/63908/000006390826000080/exhibit991-9302026.htm"),
        ("McDonald's Corp. Q3 FY2026 Supplemental Financial Information — Exhibit 99.2 (Filed November 4, 2026)", "https://www.sec.gov/Archives/edgar/data/63908/000006390826000080/exhibit992-9302026.htm"),
        ("McDonald's Corp. Form 8-K ($1.2B 5.200% 2031 & 5.600% 2036 MTN Issuance; Filed November 17, 2026)", "https://www.sec.gov/Archives/edgar/data/63908/000110465926129050/tm2630018d1_8k.htm"),
        ("McDonald's Corp. FY2025 Annual Report on Form 10-K (Filed February 24, 2026)", "https://www.sec.gov/Archives/edgar/data/63908/000006390826000035/mcd-20251231.htm"),
        ("McDonald's Corp. 2026 Definitive Proxy Statement on Form DEF 14A (Filed April 7, 2026)", "https://www.sec.gov/Archives/edgar/data/63908/000119312526145548/mcd-20260407.htm"),
        ("McDonald's Corp. FY2024 Annual Report on Form 10-K (Filed February 25, 2025)", "https://www.sec.gov/Archives/edgar/data/63908/000006390825000012/mcd-20241231.htm"),
        ("McDonald's Corp. FY2023 Annual Report on Form 10-K (Filed February 22, 2024)", "https://www.sec.gov/Archives/edgar/data/63908/000006390824000072/mcd-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000063908; Retrieved November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000063908.json"),
        ("Yahoo Finance Market & Peer Multiples Feed (Market Close November 27, 2026)", "https://finance.yahoo.com/quote/MCD"),
    ]
    for idx_r, (rtext, rurl) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        r_n = p.add_run(f"{idx_r}. {rtext}: ")
        r_n.font.name = "Calibri"; r_n.font.size = Pt(8.5); r_n.font.color.rgb = DARK_RGB
        add_hyperlink(p, rurl, rurl)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status — Internal Review Only:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external client distribution, publication, or trade execution without independent human analyst verification and supervisory compliance sign-off.",
        "**No Investment Advice or Solicitation:** Nothing in this draft report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security. Any investment decision must be made independently considering specific portfolio objectives, liquidity constraints, and risk tolerances.",
        "**Methodology, Estimates & Data Provenance:** Historical GAAP financials are extracted directly from McDonald's Corporation SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified programmatically against SEC EDGAR XBRL Company Facts. Market prices, Treasury yields (^TNX), and peer multiples reflect Yahoo Finance closing data as of November 27, 2026. All forward projections (FY2026E–FY2030E), scenario parameters, WACC inputs, and TAM/SAM sizing are explicit analyst estimates tagged [ASSUMPTION] and are subject to substantial macroeconomic, operational, and competitive uncertainty.",
        "**GAAP vs. Non-GAAP & Accounting Conventions:** Stock-Based Compensation (SBC) is strictly expensed inside GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow. ASC 842 operating and finance lease liabilities ($14,715M at Q3 2026) are explicitly separated from financial debt ($39,820M) in Enterprise Value because lease rent is already expensed in Operating Income and UFCF. Equity investments in unconsolidated affiliates ($2,985M) are not subtracted from EV because affiliate equity earnings are recorded above Operating Income in Other operating (income) expense, net.",
        "**Rating Scale:** Ratings follow a standardized 12-month price-return threshold: **Buy** (>= +15.0%), **Hold** (-10.0% to +15.0%), and **Sell** (<= -10.0%).",
    ]
    for dtxt in disclosures:
        add_bullet_p(doc, dtxt, bullet_char="•", font_size=8.4, space_after=3.0)

    sign_hdrs = ["Role", "Status / Placeholder", "Date"]
    sign_rows = [
        ["Primary Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Compliance & Disclosures Sign-Off", "[COMPLIANCE REVIEW — PENDING]", "Pending"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, col_widths=[2.5, 3.3, 1.2], right_align_from=2, font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX initiation report to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
