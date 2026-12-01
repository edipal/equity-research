#!/usr/bin/env python3
"""
Assemble Institutional Initiation Report Draft (DOCX) for Prosus N.V.
(OTCMKTS: PROSY [5:1 USD ADR] | Euronext Amsterdam: PRX.AS)

Integrates:
  - Task 1: PROSY_Research_Document_2026-11-30.md (clean native Word styles, zero raw markdown)
  - Task 2 & 3: PROSY_Financial_Model_2026-11-30.xlsx (data_only=True cached formulas) & Valuation Analysis
  - Task 4: All 25 300-DPI PNG charts (sized <= 5.95" width, sequential captions & dated sources)
  - Mandatory Appendices: Extended Financials, Clickable Data Sources, Disclosures & Disclaimers

Staged strictly as: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).
Zero fabricated analyst identities; zero drive.google.com URLs.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
BASE_DIR = REPO_ROOT / "research" / "companies" / "PROSY"
MODEL_PATH = BASE_DIR / "models" / "PROSY_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = BASE_DIR / "reports" / "PROSY_Research_Document_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "PROSY_Initiation_Report_2026-11-30.docx"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x37, 0x56, 0x23)

HEX_NAVY = "1F4E79"
HEX_LTBLUE = "D9E1F2"
HEX_TOTAL = "BDD7EE"
HEX_ZEBRA = "F5F7FA"
HEX_DRAFT = "FFF2CC"


def set_cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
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
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def clean_md_inline(text: str) -> str:
    """Strip inline markdown code backticks cleanly while keeping readable text."""
    return text.replace("`", "")


def add_rich_paragraph(doc, text: str, size: float = 9.5, space_after: float = 4.5, space_before: float = 0.0,
                       italic: bool = False, color: RGBColor = RGB_DARK, bullet_prefix: str | None = None,
                       left_indent: float = 0.0) -> docx.text.paragraph.Paragraph:
    """Render **bold** and *italic* segments cleanly into native Word runs with ZERO raw markdown tokens."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    if bullet_prefix:
        rb = p.add_run(bullet_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.bold = True
        rb.font.color.rgb = RGB_NAVY

    text = clean_md_inline(text)
    # Parse **bold** tokens first, then *italic* tokens
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.italic = italic
            r.font.name = "Calibri"
            r.font.size = Pt(size)
            r.font.color.rgb = color
        else:
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(size)
                    r.font.color.rgb = color
                else:
                    r = p.add_run(sp)
                    r.italic = italic
                    r.font.name = "Calibri"
                    r.font.size = Pt(size)
                    r.font.color.rgb = color
    return p


def add_h1(doc, text: str) -> None:
    p = doc.add_heading(clean_md_inline(text), level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    # Bottom navy border on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)


def add_h2(doc, text: str) -> None:
    p = doc.add_heading(clean_md_inline(text), level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = RGB_BLUE


def add_h3(doc, text: str) -> None:
    p = doc.add_heading(clean_md_inline(text), level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = RGB_MUTED


def add_styled_table(doc, headers: list[str], rows: list[list[str]], title: str | None = None,
                     source: str | None = None, bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None, right_from: int = 1,
                     font_size: float = 8.2) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.bold = True
        tr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for ci, htxt in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md_inline(str(htxt)))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for ri, rdata in enumerate(rows):
        row = tbl.rows[ri + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = ri in highlight_rows
        is_b = ri in bold_rows or is_hl
        bg = HEX_TOTAL if is_hl else (HEX_ZEBRA if ri % 2 == 1 else None)
        for ci, val in enumerate(rdata):
            cell = row.cells[ci]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            raw_s = clean_md_inline(str(val))
            parts = re.split(r"(\*\*[^*]+\*\*)", raw_s)
            for part in parts:
                if not part:
                    continue
                if part.startswith("**") and part.endswith("**"):
                    r = p.add_run(part[2:-2])
                    r.bold = True
                else:
                    r = p.add_run(part.replace("**", ""))
                    r.bold = is_b
                r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.italic = True; sr.font.color.rgb = RGB_MUTED


def fmt_m(v) -> str:
    if v is None:
        return "-"
    if isinstance(v, str):
        return v
    return f"({abs(v):,.0f})" if v < -0.5 else (f"{v:,.0f}" if abs(v) >= 0.5 else "-")


def fmt_pct(v, dec: int = 1) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"{v*100:.{dec}f}%"


def fmt_usd(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"${v:,.2f}"


def fmt_eur(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"€{v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "-")
    return f"{v:.1f}x"


def parse_task1_sections(md_text: str) -> dict[str, str]:
    """Split PROSY_Research_Document_2026-11-30.md by '## N. ' headers."""
    sections: dict[str, str] = {}
    parts = re.split(r"(?m)^## (\d+\. .+)$", md_text)
    for i in range(1, len(parts), 2):
        sections[parts[i].strip()] = parts[i + 1].strip()
    return sections


def render_md_block(doc, md_body: str) -> None:
    """Convert markdown prose, ###/#### headings, bullet lists, and pipe tables cleanly into Word elements."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_h3(doc, line[5:].strip())
            i += 1
        elif line.startswith("### "):
            add_h2(doc, line[4:].strip())
            i += 1
        elif line.startswith("|"):
            # Parse markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                for tl in tbl_lines[2:]:
                    row_c = [c.strip() for c in tl.strip("|").split("|")]
                    if len(row_c) == len(headers):
                        body_rows.append(row_c)
                if body_rows:
                    add_styled_table(doc, headers, body_rows, right_from=len(headers), font_size=7.8)
        elif line.startswith("* ") or line.startswith("- "):
            add_rich_paragraph(doc, line[2:].strip(), size=9.2, space_after=3.5, bullet_prefix="• ", left_indent=0.18)
            i += 1
        elif re.match(r"^\d+\.\s+", line):
            m = re.match(r"^(\d+\.)\s+(.*)$", line)
            add_rich_paragraph(doc, m.group(2), size=9.2, space_after=3.5, bullet_prefix=f"{m.group(1)} ", left_indent=0.18)
            i += 1
        else:
            add_rich_paragraph(doc, line, size=9.5, space_after=4.5)
            i += 1


def assemble_docx() -> Path:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_scen = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_sotp = wb["SOTP NAV"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    task1_secs = parse_task1_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = Document()
    # Configure margins (0.75" left/right -> 7.0" printable width; 0.70" top/bottom for dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("PROSUS N.V. (PROSY / PRX.AS) — INITIATING COVERAGE | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = RGB_MUTED

        # Running Footer with PAGE / NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")
        for r in fp.runs:
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = RGB_MUTED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Headline values pulled directly from Excel (data_only=True)
    rating = str(ws_val["C6"].value)                     # Buy
    cur_adr = float(ws_val["C7"].value)                  # $6.85
    cur_eur = float(ws_val["D7"].value)                  # €31.325
    tgt_adr = float(ws_val["C9"].value)                  # $8.70
    tgt_eur = float(ws_val["D9"].value)                  # €39.60
    tgt_raw = float(ws_val["C8"].value)                  # $8.68
    ret_adr = float(ws_val["C10"].value)                 # +27.0%
    ret_eur = float(ws_val["D10"].value)                 # +26.4%
    mcap_m = float(ws_val["C14"].value)                  # $70,966m
    ev_m = float(ws_val["C15"].value)                    # $75,803m
    wacc_v = float(ws_wacc["C30"].value)                 # 9.79%
    tg_v = float(ws_dcf["C9"].value)                     # 3.00%
    spot_disc = float(ws_sotp["C63"].value)              # 42.7%
    nav_adr = float(ws_sotp["D59"].value)                # $11.96
    nav_eur = float(ws_sotp["D60"].value)                # €54.49
    tenc_m = float(ws_sotp["G13"].value)                 # $91,611m
    dcf_ev_m = float(ws_dcf["C48"].value)                # $25,882m
    stub_m = float(ws_sotp["C68"].value)                 # -$21,570m

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR-SHEET
    # ==========================================================================
    # Prominent Draft Banner
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    set_cell_shading(dc, HEX_DRAFT)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    dr.font.name = "Calibri"; dr.font.size = Pt(8.5); dr.bold = True; dr.font.color.rgb = RGB_RED

    # Navy Masthead Banner
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = mast_tbl.rows[0].cells
    set_cell_shading(mc0, HEX_NAVY); set_cell_shading(mc1, HEX_NAVY)
    set_cell_margins(mc0, top=70, bottom=70, left=100, right=60)
    set_cell_margins(mc1, top=70, bottom=70, left=60, right=100)
    mp0 = mc0.paragraphs[0]; mp0.paragraph_format.space_after = Pt(1)
    mr0 = mp0.add_run("INITIATING COVERAGE\n")
    mr0.font.name = "Calibri"; mr0.font.size = Pt(9.5); mr0.bold = True; mr0.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    mr1 = mp0.add_run("Prosus N.V.")
    mr1.font.name = "Calibri"; mr1.font.size = Pt(19.0); mr1.bold = True; mr1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    mr2 = mp0.add_run("\nOTCMKTS: PROSY (5:1 USD ADR)  |  Euronext Amsterdam: PRX.AS")
    mr2.font.name = "Calibri"; mr2.font.size = Pt(9.0); mr2.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    mp1 = mc1.paragraphs[0]; mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; mp1.paragraph_format.space_after = Pt(1)
    rr0 = mp1.add_run(f"RATING: {rating.upper()}\n")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(15.0); rr0.bold = True; rr0.font.color.rgb = RGBColor(0xA9, 0xD1, 0x8E)
    rr1 = mp1.add_run(f"12M Target: {fmt_usd(tgt_adr)} (PRX.AS {fmt_eur(tgt_eur)})\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(10.5); rr1.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr2 = mp1.add_run(f"Implied Upside: {ret_adr*100:+.1f}%  |  Report Date: November 30, 2026")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(8.8); rr2.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    # Subtitle & Market Snapshot Grid
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(4); p_sub.paragraph_format.space_after = Pt(4)
    r_sub = p_sub.add_run("Buying Tencent at a 22.5% Discount & Getting a $25.9B AI-First E-Commerce Empire for Free — Initiate at Buy ($8.70 / €39.60)")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(11.0); r_sub.bold = True; r_sub.font.color.rgb = RGB_NAVY

    # Compact 4-column Key Market Metrics Box
    snap_rows = [
        ["Current Price (Nov 27, 2026)", f"{fmt_usd(cur_adr)} / {fmt_eur(cur_eur)}", "Market Cap / Current EV", f"${mcap_m:,.0f}m / ${ev_m:,.0f}m"],
        ["12M Price Target (Rounded)", f"{fmt_usd(tgt_adr)} / {fmt_eur(tgt_eur)}", "52-Week Range (PROSY / PRX.AS)", "$6.33–$12.97 / €29.05–€55.76"],
        ["Implied 12M Return", f"{ret_adr*100:+.1f}% (ADR) / {ret_eur*100:+.1f}% (EUR)", "Diluted Shares (5:1 ADR / N Ord)", "10,360.0m / 2,072.0m (20 Nov 26)"],
        ["Spot Intrinsic NAV / Discount", f"{fmt_usd(nav_adr)} ({fmt_eur(nav_eur)}) / {spot_disc*100:.1f}%", "WACC / Terminal g / EUR-USD", f"{wacc_v*100:.2f}% / {tg_v*100:.2f}% / 1.0972"],
        ["Bear / Base / Bull Targets", "$5.96 / $8.70 / $12.43 (PROSY)", "Reporting Basis / FY End", "IFRS-EU (USD) / March 31"],
    ]
    add_styled_table(doc, ["Valuation Metric", "Value", "Market & Model Anchor", "Value"], snap_rows,
                     bold_rows={1, 2}, right_from=1, font_size=8.0)

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Extreme Structural Disconnect (-$21.6B Implied E-Commerce Stub):** At $6.85/ADR ($71.0B market cap), Prosus trades $20.6B BELOW the standalone mark-to-market value of its 22.5% Tencent stake ($91.6B at HK$352.00) and at a 42.7% discount to our $123.9B DCF-anchored SOTP NAV ($11.96/ADR; €54.49/PRX.AS), implying a -$21.6B stub valuation for its entire consolidated e-commerce portfolio and $12.1B of non-Tencent listed/unlisted investments.",
        "**Self-Compounding $5.0B/Yr Open-Ended Buyback Engine (+3.5% Annual NAV Accretion):** Prosus has returned $49B and retired 34% of free float (+17pp cumulative NAV/sh accretion) since June 2022. With ~$2.08B cash imminent from tendering 16.8% of Delivery Hero to Uber and $1.40B+ annual Tencent dividends, Prosus can sustain $4.5B–$5.0B/yr of NAV-accretive buybacks (~50% non-Tencent funded in FY27E).",
        "**Consolidated E-Commerce Inflection Beyond FY27E Trough ($2.03B IFRS EBIT by FY31E):** H1 FY27 Group aEBITDA ($393M) absorbed $344M of deliberate defensive/turnaround spend at iFood ($278M vs. 99Food/Keeta) and JET. Underneath, OLX hit a 51.4% aEBITDA margin ($300M H1 FY27), JET returned to +1.0% YoY order growth in Oct 2026 (ending 55 months of decline), Despegar originates 27% of Brazil B2C revenue via iFood, and PayU Credit turned profitable.",
        "**Conservative Base Target ($8.70 / €39.60, +27.0%) With >6:1 Bull/Bear Skew:** Our Base Case holds Tencent flat at depressed spot (HK$352, 10.5x fwd P/E), strictly expenses SBC in IFRS EBIT & DCF UFCF (9.79% WACC, 3.00% g), and retains a conservative 30.0% permanent HoldCo discount. Bear Case ($5.96, -13.0%) vs. Bull Case ($12.43, +81.5%) delivers a >6:1 asymmetric payoff.",
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, b, size=8.6, space_after=2.5, bullet_prefix="■ ", left_indent=0.14)

    # Figure 1 on Page 1 (sized cleanly so all 8 rows of Table 1 fit on Page 1!)
    add_chart(doc, "chart_01_stock_performance_benchmark.png",
              "Figure 1: Prosus ADR (PROSY) 2-Year Indexed Performance vs. Tencent (0700.HK), S&P 500 & Euro Stoxx 50",
              "yfinance daily closing prices through November 27, 2026.", width_in=4.05)

    # Page 1 Financial Summary Table (FY24A–FY29E)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY24A, FY25A, FY26A, FY27E, FY28E, FY29E
    p1_hdrs = ["Summary Financials (IFRS, US$'m)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E"]
    p1_fin_rows = [
        ["Consolidated Revenue (Cont. Ops)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + ["NM"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols[1:]],
        ["Non-IFRS Group aEBITDA (APM)"] + [fmt_m(ws_is.cell(46, c).value) for c in p1_cols],
        ["IFRS Operating Profit / EBIT (After SBC)"] + [fmt_m(ws_is.cell(18, c).value) for c in p1_cols],
        ["Profit Attributable (Incl. Tencent)"] + [fmt_m(ws_is.cell(33, c).value) for c in p1_cols],
        ["IFRS Diluted EPS / PROSY ADR (US$)"] + [fmt_usd(ws_is.cell(40, c).value) for c in p1_cols],
        ["Non-IFRS Adjusted EPS / ADR (US$)"] + [fmt_usd(ws_is.cell(50, c).value) for c in p1_cols],
        ["Consolidated IFRS FCF (Incl. Tencent Div)"] + [fmt_m(ws_cf.cell(42, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_fin_rows, title="Table 1: Consolidated Financial Summary (IFRS-EU, US$'m except per-ADR)",
                     source="Prosus FY25/FY26 Annual Reports, HY27 Interim Statements, PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
                     bold_rows={0, 3, 5, 7}, highlight_rows={0}, right_from=1, font_size=7.4)

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Dynamic Table of Contents (automatically populated on Word / LibreOffice PDF rendering):")
    r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.5); r_tn.italic = True; r_tn.font.color.rgb = RGB_MUTED
    p_toc = doc.add_paragraph()
    add_field(p_toc.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
    doc.add_page_break()

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & KEY RISKS
    # ==========================================================================
    add_h1(doc, "1. INVESTMENT THESIS, CATALYSTS & RISK ASSESSMENT")
    add_rich_paragraph(doc,
        "We initiate coverage of **Prosus N.V. (OTCMKTS: PROSY [5:1 USD ADR] | Euronext Amsterdam: PRX.AS)** with a **Buy** rating and a **12-month target price of $8.70 per PROSY ADR (€39.60 per PRX.AS ordinary share)**, representing **+27.0% upside** (+26.4% in EUR) from the November 27, 2026 close of **$6.85 (€31.325)**, excluding an ~0.8% annual cash dividend yield. Prosus combines Europe's largest listed consumer internet operating portfolio with a cornerstone **22.5% equity-accounted stake in Tencent Holdings (0700.HK)**, yet trades at a **42.7% discount to DCF-anchored Net Asset Value ($11.96/ADR; €54.49/PRX.AS)** — pricing its entire profitable e-commerce ecosystem at an implied **-$21.6 billion**."
    )

    add_h2(doc, "1.1 Four Falsifiable Pillars of Our Buy Rating")
    pillars = [
        "**Pillar 1 — Asymmetric Structural Mispricing Requiring Zero Tencent Re-Rating:** Tencent (2,039.5m shares worth $91,611m at HK$352.00) already accounts for 129% of Prosus's $70,966m market capitalization after pulling back 44% from its 52-week high to just 10.5x forward P/E despite accelerating 3Q26 ads (+19% YoY) and Cloud (+35% YoY). Holding Tencent completely flat at HK$352.00 and retaining a conservative 30.0% permanent HoldCo discount still yields $8.70/ADR (+27.0%).",
        "**Pillar 2 — Self-Funding Open-Ended Share Repurchase Compounder (+3.5%/Yr NAV Accretion):** Since June 2022, Prosus has returned $49bn and retired 34% of its free float, creating +17pp of incremental NAV/share accretion. Management's committed $5.0bn FY2027E buyback (~$2.5bn executed in H1 FY27 + $749m Oct–Nov) is increasingly funded ex-Tencent via the pending ~$2.08bn Uber tender of Delivery Hero (16.8% stake) and $1.40bn+ annual Tencent cash dividends.",
        "**Pillar 3 — Consolidated E-Commerce Inflection Beyond H1 FY27 Reinvestment Trough:** Consolidated continuing revenue surged 57.3% in FY2026 to $9,705m and 58.6% YoY in H1 FY27 to $5,747m (LTM $11,829m). While $344m of defensive/turnaround spend at iFood and JET compressed H1 FY27 Group aEBITDA to $393m, underlying momentum is unmistakable: OLX achieved a 51.4% aEBITDA margin ($300m in H1 FY27), JET returned to +1.0% YoY order growth in October 2026 (ending 55 months of contraction), Despegar now originates 27% of Brazil B2C revenue via iFood (up from 5%), and PayU Credit swung to profitability (+36% organic growth).",
        "**Pillar 4 — Proprietary AI Stack (LCM & Toqan) Driving Measurable Unit Economics:** Prosus's domain-specific Large Commerce Model (20T tokens/month at ~40x lower inference cost than generic LLMs) and Toqan agentic workspace (deployed to 40,000+ staff and 95,000+ restaurants/dealers) already generated $67m in 6-month iFood cost savings and lifted Despegar's SOFIA AI travel bookings from 1.2% to 8.3% of B2C gross bookings.",
    ]
    for pl in pillars:
        add_rich_paragraph(doc, pl, size=9.3, space_after=4.0, bullet_prefix="■ ", left_indent=0.16)

    add_chart(doc, "chart_05_sotp_gav_composition.png",
              "Figure 5: Prosus Structural Valuation Disconnect & Gross Asset Value Composition ($129.6B GAV)",
              "Prosus IR NAV Disclosure (Nov 20, 2026), yfinance (Nov 27, 2026), PROSY_Financial_Model_2026-11-30.xlsx.", width_in=5.9)

    add_h2(doc, "1.2 Upcoming Dated Catalysts (Next 12–18 Months)")
    cat_rows = [
        ["Q4 2026 – Q1 2027", "Delivery Hero 16.8% Tender to Uber Closes", "High (+)", "~$2.08B cash proceeds funds >40% of FY27E $5B buyback ex-Tencent"],
        ["March 2027", "Tencent (0700.HK) FY2026 Annual Results", "High (+/-)", "70.7% of GAV; dividend growth (+13% in FY26) & AI/Cloud execution"],
        ["H1 2027", "Caju Acquisition Close (Brazil) & Delivery Pricing", "Medium (+)", "Scales iFood Pago corporate benefits; watch 99Food/Keeta voucher pullback"],
        ["June 2027", "Prosus FY2027 Full-Year Results (Ended Mar 31)", "High (+/-)", "Proof point on iFood H2 margin recovery, JET orders & ex-Tencent FCF"],
        ["FY2027 – FY2028", "India Portfolio IPOs (Rapido/Vastu) & RBI UPI MDR", "Medium (+)", "Crystallizes $1.5B+ unlisted India NAV & boosts PayU core take rates"],
    ]
    add_styled_table(doc, ["Target Window", "Catalyst Event", "Impact", "Valuation Significance"], cat_rows,
                     title="Table 2: Coverage Catalyst Calendar (12–18 Month Horizon)",
                     source="Prosus HY27 Interim Financial Statements (Note 18), Company Announcements, Analyst Estimates [ASSUMPTION].",
                     right_from=4, font_size=8.0)

    add_h2(doc, "1.3 Balanced Risk Assessment & Disconfirming Evidence")
    add_rich_paragraph(doc,
        "An objective institutional thesis must track disconfirming evidence as rigorously as confirming proof points. We highlight **12 material investment risks** across Company-Specific, Industry/Market, Financial, and Macroeconomic/Geopolitical categories (detailed below from our Task 1 primary research):"
    )
    if "9. RISK ASSESSMENT" in task1_secs:
        render_md_block(doc, task1_secs["9. RISK ASSESSMENT"])

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS MODEL, ECOSYSTEMS, INDUSTRY & COMPETITION")

    t1_order = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Monetization Engine", None),
        ("2. COMPANY HISTORY", "2.2 Corporate History & Strategic Transformation", ("chart_06_historical_milestones_timeline.png", "Figure 6: Prosus N.V. Corporate & Strategic Evolution Timeline (2001–2026)", "Prosus Annual Reports (FY2020–FY2026), HY27 Interim Statements.")),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Executive Leadership & Governance Architecture", None),
        ("4. PRODUCTS & SERVICES", "2.4 Regional Operating Ecosystems, AI Stack & Tencent", ("chart_07_regional_ecosystem_scale.png", "Figure 7: Core Operating Subsidiaries — LTM H1 FY27A vs. FY2028E Scale & aEBITDA Margin Profile", "Prosus HY27 Note 5, PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Ecosystem Flywheels & Unit Economics", ("chart_17_ifood_jet_olx_inflection.png", "Figure 17: Ecosystem Execution Proof Points — OLX Margins, iFood×Despegar Cross-Sell & Defense Spend", "Prosus H1 FY2027 Interim Financial Statements & Presentation (Nov 25, 2026).")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Dynamics & Multi-Jurisdiction Regulation", ("chart_09_listed_portfolio_mtm.png", "Figure 9: Non-Tencent Listed & Unlisted Minority Portfolio Mark-to-Market ($12.15B Total)", "Prosus IR NAV Disclosure (Nov 20, 2026), yfinance (Nov 27, 2026).")),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", ("chart_16_competitive_positioning_matrix.png", "Figure 16: Global Operating Peer Positioning — Revenue Growth vs. EBITDA Margin (Bubble Size = EV)", "yfinance (Nov 27, 2026), Comparable Companies Tab.")),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Serviceable Market Opportunity (2030E TAM)", ("chart_15_ecosystem_tam_opportunity.png", "Figure 15: Bottom-Up Serviceable TAM Across Prosus's Three Regional Ecosystems ($680B by 2030E)", "Task 1 Research Document Section 8 bottom-up estimates [ASSUMPTION].")),
    ]
    for sec_key, heading_txt, chart_spec in t1_order:
        add_h2(doc, heading_txt)
        if sec_key in task1_secs:
            render_md_block(doc, task1_secs[sec_key])
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_in=5.9)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS")

    add_h2(doc, "3.1 Historical Financial Performance & Revenue Architecture (FY2024A–LTM H1 FY27A)")
    add_rich_paragraph(doc,
        "Prosus's consolidated continuing-operations P&L underwent a structural step-change in FY2026 and H1 FY2027 following US$7.1 billion of net cash deployed into controlling ecosystem acquisitions (**Despegar** closed May 2025; **Just Eat Takeaway.com** delisted November 2025; **La Centrale** acquired November 2025) alongside double-digit organic expansion at OLX, iFood, iyzico, and PayU. Consolidated revenue expanded **57.3% YoY to $9,705m in FY2026A** (from $5,467m in FY2024A and $6,170m in FY2025A) and accelerated **58.6% YoY in H1 FY2027A to $5,747m**, bringing LTM H1 FY27A consolidated revenue to **$11,829m**."
    )
    add_rich_paragraph(doc,
        "Crucially, investors must separate **audited IFRS operating profit** from **management Non-IFRS aEBITDA**. In FY2026A, Group Non-IFRS aEBITDA more than doubled from $484m to **$1,053m** ($1,267m Ecosystem aEBITDA less $214m central corporate costs), yet IFRS operating profit was **-$173m** due to: (i) $477m of non-cash EdTech impairments (`Stack Overflow` and `GoodHabitz`), (ii) $316m of acquisition-related PPA intangible amortization, and (iii) $173m of share-based compensation (SBC). In H1 FY2027A, IFRS EBIT stood at **-$133m** (LTM -$525m) as annualized PPA amortization reached ~$512m and Prosus deployed $344m of incremental defensive/growth investments in iFood and JET. **In our financial model and DCF, we strictly expense 100% of cash-settled and equity-settled SBC in IFRS EBIT and Unlevered Free Cash Flow — never adding SBC back.**"
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2: Consolidated Continuing Operations Revenue & YoY Growth Trajectory (FY2024A–FY2031E)",
              "Prosus FY25/FY26 Annual Reports, HY27 Interim Statements, PROSY Model [ASSUMPTION].", width_in=5.9)

    # Table 3: Revenue by Subsidiary & Geography (FY24A, FY25A, FY26A, LTM, FY27E..FY31E)
    cols_all = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    hdr_flow = ["Segment / Region (US$'m)", "FY24A", "FY25A", "FY26A", "LTM'27", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_rows = []
    for r in range(6, 15):
        rev_rows.append([str(ws_rev.cell(r, 2).value).split("(")[0].strip()] + [fmt_m(ws_rev.cell(r, c).value) for c in cols_all])
    rev_rows.append(["YoY Growth (%)"] + ["NM"] + [fmt_pct(ws_rev.cell(15, c).value) for c in cols_all[1:]])
    for r in range(24, 30):
        rev_rows.append([str(ws_rev.cell(r, 2).value).split("(")[0].strip()] + [fmt_m(ws_rev.cell(r, c).value) for c in cols_all])
    add_styled_table(doc, hdr_flow, rev_rows,
                     title="Table 3: Consolidated Revenue by Operating Subsidiary & Geographic Region (US$'m)",
                     source="Prosus FY25/FY26 AR Note 21, HY27 Notes 5 & 8, PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
                     bold_rows={8, 15}, highlight_rows={8}, right_from=1, font_size=7.3)

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3: Consolidated Revenue by Operating Subsidiary / Ecosystem (Stacked Area, FY2024A–FY2031E)",
              "Prosus FY26 AR Note 21, HY27 Note 5, Revenue Model Tab [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Consolidated Revenue by Geographic Region (Stacked Bar, FY2024A–FY2031E)",
              "Prosus FY25/FY26 AR Note 21, HY27 Note 8, Revenue Model Tab [ASSUMPTION].", width_in=5.9)

    add_h2(doc, "3.2 Five-Year Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    add_rich_paragraph(doc,
        "Our Base Case 5-year operating forecast (FY2027E–FY2031E) anchors FY2027E directly on H1 FY27A actuals ($5,747m revenue, $393m Group aEBITDA) plus H2 seasonal expansion (eMAG Black Friday/Q4 skew and initial iFood/JET normalization), projecting **10.1% 4-year consolidated revenue CAGR from $12,000m (FY27E) to $17,606m (FY31E)** [ASSUMPTION]:"
    )
    assump_bullets = [
        "**Revenue Mix & Segment Trajectories:** iFood (+14% FY28E–FY31E avg, scaling from $2,240m to $3,670m as Brazil food delivery rationalizes and iFood Pago/Caju expand), OLX + La Centrale (+12% avg, from $1,180m to $1,813m on Motors & value-based Real Estate pricing), Despegar (+14% avg, buoyed by iFood cross-sell and SOFIA AI), JET (+7% avg, from $3,360m to $4,274m following its Oct 2026 order-growth inflection), eMAG (+8% avg), iyzico (+18% avg), and PayU India (+16% avg on credit and ecosystem TPV).",
        "**Gross Margin & OpEx Leverage:** Consolidated gross margin expands +270bps from 45.8% (FY27E) to **48.5% (FY31E)** as high-margin classifieds, fintech, and OTA outgrow 1P retail at eMAG. Cash SG&A (ex-D&A and SBC) leverages by -680bps from 37.8% (FY27E trough including defensive spend) to **31.0% (FY31E)** via JET re-platforming, iFood voucher discipline, and Toqan AI productivity.",
        "**Strict SBC Expensing & PPA Roll-Off:** Total SBC (cash + equity-settled) is modeled at **2.1% of revenue** ($252m in FY27E -> $370m in FY31E) and deducted directly from IFRS EBIT and UFCF. Acquisition PPA intangible amortization rolls down naturally from -$485m (FY27E) to -$295m (FY31E), propelling **IFRS Operating Profit (EBIT) from -$41m (-0.3%) in FY27E to $2,029m (11.5% margin) in FY31E** and **Non-IFRS Group aEBITDA from $1,040m (8.7%) to $3,151m (17.9%)**.",
        "**Capital Intensity, Working Capital & Open-Ended Buybacks:** Asset-light CapEx averages **2.2% of revenue** (65% PP&E, 35% software). Negative marketplace working capital (75 days DPO vs. 19 days DSO) offsets PayU/iFood Pago credit-book absorption, lifting **Ex-Tencent Operating FCF from $223m (FY27E) to $2,103m (FY31E)** and **Total IFRS FCF (incl. Tencent dividends) from $1,623m to $3,870m**. Open-ended buybacks ($5.0bn FY27E, $4.5bn/yr FY28E–FY31E) shrink weighted-average N shares from 2,122m (LTM) to 1,732m by FY31E.",
    ]
    for ab in assump_bullets:
        add_rich_paragraph(doc, ab, size=9.2, space_after=3.8, bullet_prefix="• ", left_indent=0.16)

    # Table 4: Full Consolidated IFRS Income Statement
    is_row_map = [
        (6, "Consolidated Revenue"), (8, "Cost of Providing Services & Goods (COPS)"), (9, "Gross Profit"),
        (10, "  Gross Margin (%)"), (11, "Cash SG&A (ex-D&A & SBC)"), (12, "Depreciation of PP&E"),
        (13, "Software Amortisation"), (14, "PPA Acquisition Intangible Amortisation"),
        (15, "Share-Based Compensation (Strictly Expensed)"), (17, "Other Operating Gains/(Losses) - Net"),
        (18, "IFRS Operating Profit / (Loss) (EBIT)"), (19, "  IFRS EBIT Margin (%)"),
        (20, "Interest Income"), (21, "Interest Expense"), (23, "Share of Equity-Accounted Results (Tencent)"),
        (24, "Gains on Partial Disposal of Associates"), (26, "Profit Before Taxation (EBT)"),
        (27, "Income Tax Expense"), (33, "Profit Attributable to Equity Holders"),
        (40, "IFRS Diluted EPS per PROSY ADR (US$)"), (42, "Memo: IFRS EBITDA (Strictly After SBC)"),
        (46, "Memo: Non-IFRS Group aEBITDA (APM)"), (50, "Memo: Non-IFRS Adjusted EPS / ADR (US$)"),
    ]
    is_tbl_rows = []
    for r, lbl in is_row_map:
        if r in (10, 19):
            vals = [fmt_pct(ws_is.cell(r, c).value) for c in cols_all]
        elif r in (40, 50):
            vals = [fmt_usd(ws_is.cell(r, c).value) for c in cols_all]
        else:
            vals = [fmt_m(ws_is.cell(r, c).value) for c in cols_all]
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, ["IFRS Income Statement (US$'m)"] + hdr_flow[1:], is_tbl_rows,
                     title="Table 4: Consolidated IFRS Income Statement & Non-IFRS Reconciliation (FY2024A–FY2031E)",
                     source="Prosus FY25/FY26 AR (p.141), HY27 Interim Statements (p.11), PROSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
                     bold_rows={0, 2, 10, 16, 18, 19, 20, 21}, highlight_rows={10, 18}, right_from=1, font_size=7.2)

    add_chart(doc, "chart_08_segment_aebitda_evolution.png",
              "Figure 8: Consolidated Subsidiary & Group aEBITDA Trajectory (FY2025A–FY2031E)",
              "Prosus FY26 AR Note 21, HY27 Note 5, Revenue Model Tab [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_10_gross_margin_progression.png",
              "Figure 10: Consolidated Gross Profit & Gross Margin Expansion (FY2024A–FY2031E)",
              "Prosus FY25/FY26 Annual Reports, Income Statement Tab [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 11: Consolidated Margin Inflection — IFRS EBIT, IFRS EBITDA & Non-IFRS aEBITDA Margins",
              "Prosus Filings & Income Statement Tab (GAAP/IFRS & Non-IFRS Explicitly Separated) [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_13_sbc_and_opex_leverage.png",
              "Figure 13: Operating Cost Structure & SBC Discipline (% of Consolidated Revenue)",
              "Prosus Filings & Income Statement Tab (SBC Strictly Expensed) [ASSUMPTION].", width_in=5.85)

    add_h2(doc, "3.3 Cash Flow Generation, Capital Allocation & Balance Sheet Strength")
    add_rich_paragraph(doc,
        "Following $7.1bn of FY2026 M&A outlays and $7.4bn of share buybacks, Prosus shifted from a historical net-cash position (+$2.7bn at FY25A) to **$4,779m of consolidated net debt** as of September 30, 2026 ($13,105m consolidated cash & short-term investments vs. $17,884m ST+LT financial debt; ~$6.7bn pro-forma central net debt per Prosus's November 2026 NAV disclosure). Despite this shift, Prosus maintains a fortress investment-grade credit profile — **S&P BBB (Outlook revised to Positive in October 2026) / Moody's Baa2** — backed by an **11.1% gross LTV**, **3.9x interest coverage**, a **3.4% weighted-average bond coupon**, and **$10.1bn (58.6%) of bond principal maturing beyond 5 years out to 2050–2052**."
    )

    # Table 5: Cash Flow & Balance Sheet Summary
    cf_bs_rows = [
        ["Net Cash from Operating Activities (CFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in cols_all],
        ["  Of which: Tencent Cash Dividends Received"] + [fmt_m(ws_cf.cell(13, c).value) for c in cols_all],
        ["Total Capital Expenditures (PP&E + Software)"] + [fmt_m(-ws_cf.cell(41, c).value) for c in cols_all],
        ["Consolidated IFRS Free Cash Flow (Incl. Tencent Div)"] + [fmt_m(ws_cf.cell(42, c).value) for c in cols_all],
        ["Consolidated Operating FCF (Ex-Tencent Div)"] + [fmt_m(ws_cf.cell(43, c).value) for c in cols_all],
        ["Proceeds from Partial Disposals of Tencent"] + [fmt_m(ws_cf.cell(23, c).value) for c in cols_all],
        ["Open-Ended Share Repurchases (Own Shares)"] + [fmt_m(ws_cf.cell(27, c).value) for c in cols_all],
        ["Total Cash & Short-Term Investments (BS)"] + [fmt_m(ws_bs.cell(46, c).value) for c in cols_all],
        ["Total Financial Gross Debt (Excl. IFRS 16 Leases)"] + [fmt_m(ws_bs.cell(47, c).value) for c in cols_all],
        ["Consolidated Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(48, c).value) for c in cols_all],
        ["Total Shareholders' Equity (Incl. NCI)"] + [fmt_m(ws_bs.cell(41, c).value) for c in cols_all],
        ["Balance Sheet Check (Assets - L&E = 0.00)"] + [f"{ws_bs.cell(43, c).value:.2f}" for c in cols_all],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet (US$'m)"] + hdr_flow[1:], cf_bs_rows,
                     title="Table 5: Cash Flow, Free Cash Flow & Balance Sheet Highlights (FY2024A–FY2031E)",
                     source="Prosus FY25/FY26 AR, HY27 Interim Statements, Cash Flow & Balance Sheet Tabs [ASSUMPTION].",
                     bold_rows={0, 3, 4, 7, 9, 10, 11}, highlight_rows={3, 9, 11}, right_from=1, font_size=7.3)

    add_chart(doc, "chart_12_free_cash_flow_bridge.png",
              "Figure 12: Consolidated Free Cash Flow Inflection — Total IFRS FCF vs. Ex-Tencent Operating FCF",
              "Prosus FY25/FY26 AR CF, HY27 Interim CF, Cash Flow Statement Tab [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_18_buyback_nav_accretion.png",
              "Figure 18: Open-Ended Share Repurchase Program — Annual Outlays & Structural Share Count Contraction",
              "Prosus Buyback Disclosures ($49B returned, 34% float retired), PROSY Model [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_19_debt_maturity_ladder.png",
              "Figure 19: Investment-Grade Bond Maturity Ladder (FY2026 AR Note 30 — 58.6% Maturing >5 Years)",
              "Prosus FY2026 Annual Report Note 30 (p.180, $17,155m Principal Excl. Leases).", width_in=5.85)
    add_chart(doc, "chart_20_cash_and_net_debt_trajectory.png",
              "Figure 20: Consolidated Liquidity (Cash + ST Inv), Gross Debt & Net Debt Trajectory (FY2024A–FY2031E)",
              "Prosus FY25/FY26 AR, HY27 Balance Sheet (p.13), Balance Sheet Tab [ASSUMPTION].", width_in=5.85)

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_rich_paragraph(doc,
        "Our model operates from a **single workbook-wide Scenario selector (`Scenarios!Case`: 1=Bear, 2=Base, 3=Bull)** driving revenue growth, operating margins, SBC intensity, buyback pace, Tencent valuation, and HoldCo discount across all 10 tabs with exact `0.00` balance-sheet checks in every scenario [ASSUMPTION]:"
    )
    scen_tbl_rows = [
        ["Bear Case (25% Prob.)", "HK$300.00 (-15%)", "42.0%", "+2.0%", "$13,910", "$665", "$10,344", fmt_usd(ws_val["F33"].value), fmt_eur(ws_val["G33"].value), fmt_pct(ws_val["H33"].value)],
        ["Base Case (50% Prob.)", "HK$352.00 (Flat)", "30.0%", "+3.5%", fmt_m(ws_is["K6"].value), fmt_m(ws_is["K18"].value), fmt_m(dcf_ev_m), fmt_usd(ws_val["F34"].value), fmt_eur(ws_val["G34"].value), fmt_pct(ws_val["H34"].value)],
        ["Bull Case (25% Prob.)", "HK$440.00 (+25%)", "20.0%", "+4.5%", "$21,532", "$3,667", "$44,777", fmt_usd(ws_val["F35"].value), fmt_eur(ws_val["G35"].value), fmt_pct(ws_val["H35"].value)],
        ["Prob.-Weighted Expected", "HK$361.00", "30.5%", "+3.4%", "—", "—", "—", fmt_usd(ws_val["F36"].value), fmt_eur(ws_val["G36"].value), fmt_pct(ws_val["H36"].value)],
    ]
    add_styled_table(doc, ["Scenario", "Tencent 12M", "HoldCo Disc.", "Buyback Accr.", "FY31E Rev", "FY31E EBIT", "DCF EV", "PROSY ($)", "PRX.AS (€)", "Return"],
                     scen_tbl_rows, title="Table 6: Bear / Base / Bull Operating & Valuation Scenario Matrix (US$'m except per-share)",
                     source="PROSY_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs; Verified via 3-Case LibreOffice Audit) [ASSUMPTION].",
                     bold_rows={1, 3}, highlight_rows={3}, right_from=1, font_size=7.4)

    add_chart(doc, "chart_14_scenario_revenue_ebit.png",
              "Figure 14: Bear / Base / Bull Consolidated Operating Outcomes & Implied PROSY Target Prices (>6:1 Skew)",
              "PROSY_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs) [ASSUMPTION].", width_in=5.9)

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS (SOTP NAV, DCF, WACC, COMPS & RECONCILIATION)
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS — SOTP NAV, CONSOLIDATED DCF & GLOBAL COMPS")

    add_h2(doc, "4.1 Mark-to-Market Sum-of-the-Parts (SOTP) Net Asset Value")
    add_rich_paragraph(doc,
        "Because IFRS equity-method accounting excludes Prosus's 22.5% stake in Tencent ($91,611m) and minority associates from consolidated revenue and EBITDA, institutional valuation centers on a **Mark-to-Market Sum-of-the-Parts (SOTP) NAV** anchored on two independent valuations of the consolidated e-commerce portfolio: **(i) 60% Consolidated IFRS Operating DCF ($25,882m)** and **(ii) 40% Peer-Benchmarked Segment Comps SOTP ($26,396m)** — both reconciling closely to the **18-analyst sell-side consensus ($25,300m net of capitalized HoldCo corporate costs)**."
    )

    # Table 7: SOTP NAV Bridge
    sotp_rows = [
        ["Tencent Holdings (0700.HK — 2,039.5m sh @ HK$352.00)", fmt_m(ws_sotp["D49"].value), fmt_m(ws_sotp["E49"].value), "70.7%", "Held flat at Nov 27 spot in Base Case"],
        ["Other Listed Portfolio (DHER, 3690.HK, Meesho, Swiggy, etc.)", fmt_m(ws_sotp["D50"].value), fmt_m(ws_sotp["E50"].value), "5.2%", "Nov 27 MTM; DHER $2.08B tendered to Uber"],
        ["Unlisted Minority Associates & Ventures", fmt_m(ws_sotp["D51"].value), fmt_m(ws_sotp["E51"].value), "4.2%", "Includes Alan ($458m), Navi ($100m), Rapido, OLX Br"],
        ["Consolidated E-Commerce Portfolio (Net of HoldCo Costs)", fmt_m(ws_sotp["D52"].value), fmt_m(ws_sotp["E52"].value), "20.0%", "DCF EV $25.9B vs. Comps $26.4B vs. Cons. $25.3B"],
        ["Gross Asset Value (GAV)", fmt_m(ws_sotp["D53"].value), fmt_m(ws_sotp["E53"].value), "100.0%", "Spot GAV $129.7B"],
        ["Plus: Consolidated Cash & ST Investments (30 Sep 2026)", fmt_m(ws_sotp["D54"].value), fmt_m(ws_sotp["E54"].value), "—", "HY27 BS Cash $4,637m + ST Inv $8,468m"],
        ["Less: Consolidated Financial Gross Debt & NCI (30 Sep 2026)", fmt_m(ws_sotp["D55"].value + ws_sotp["D56"].value), fmt_m(ws_sotp["E55"].value + ws_sotp["E56"].value), "—", "Gross Debt -$17,884m (ex-leases) + NCI -$58m"],
        ["Less: Post-Sep 30 Pro-Forma Cash Outflow (Oct–Nov Deals/Buybacks)", fmt_m(ws_sotp["D57"].value), fmt_m(ws_sotp["E57"].value), "—", "-$749m buybacks +$299m Tenc -$458m Alan -$100m Navi +$81m KZ"],
        ["Intrinsic Pre-Discount Net Asset Value (US$'m)", fmt_m(ws_sotp["D58"].value), fmt_m(ws_sotp["E58"].value), "—", "Spot HoldCo Discount = 42.7%"],
        ["Pre-Discount Intrinsic NAV per PROSY ADR (10,360.0m ADRs)", fmt_usd(ws_sotp["D59"].value), fmt_usd(ws_sotp["E59"].value), "—", f"PRX.AS Ord. Equiv.: {fmt_eur(ws_sotp['D60'].value)} / {fmt_eur(ws_sotp['E60'].value)}"],
        ["12M Forward Pre-Discount NAV (+3.5% Buyback Accretion)", fmt_usd(ws_sotp["D62"].value), fmt_usd(ws_sotp["E62"].value), "—", "Annual NAV/sh compounding from $5B/yr buyback"],
        ["Implied 12M Fair Value per PROSY ADR (30.0% HoldCo Disc.)", fmt_usd(ws_sotp["D64"].value), fmt_usd(ws_sotp["E64"].value), "—", "Blended 60/40: $8.68 -> Rounded $8.70 (+27.0%)"],
        ["Implied 12M Fair Value per PRX.AS Ordinary Share (EUR)", fmt_eur(ws_sotp["D65"].value), fmt_eur(ws_sotp["E65"].value), "—", "Blended 60/40: €39.54 -> Rounded €39.60 (+26.4%)"],
    ]
    add_styled_table(doc, ["SOTP NAV Bridge Component (US$'m)", "DCF-SOTP (60%)", "Comps-SOTP (40%)", "% GAV", "Notes / Basis"],
                     sotp_rows, title="Table 7: Complete Mark-to-Market SOTP Net Asset Value Bridge (Nov 27, 2026)",
                     source="Prosus IR NAV (Nov 20, 2026), yfinance (Nov 27, 2026), PROSY_Financial_Model_2026-11-30.xlsx (SOTP NAV Tab).",
                     bold_rows={4, 8, 9, 10, 11, 12}, highlight_rows={8, 11, 12}, right_from=1, font_size=7.6)

    add_chart(doc, "chart_29_sotp_nav_waterfall.png",
              "Figure 22: Prosus SOTP Net Asset Value Bridge to 12M Target Price (US$ per PROSY ADR)",
              "PROSY_Financial_Model_2026-11-30.xlsx (SOTP NAV & DCF Tabs; 10,360.0m ADRs).", width_in=5.9)

    add_h2(doc, "4.2 Consolidated E-Commerce DCF & Gross-Capitalization WACC (9.79%)")
    add_rich_paragraph(doc,
        "We compute a **9.79% consolidated operating WACC** on a 3-tranche gross-capitalization basis (`E = $70,966m [79.87%]`, `D = $17,884m [20.13%]`, `P = $0 [0.00%]`; sum = 100.00%, NCI deducted in equity bridge): CAPM Cost of Equity of **11.26%** (`4.936%` live `^TNX` 10Y Treasury + `1.15x` peer-adjusted operating beta × `5.50%` global ERP) blended with **3.94%** after-tax marginal cost of debt (`5.25%` BBB+/Baa2 pre-tax rate × `(1 - 25.0%)`). Explicit 5-year UFCFs (`$415m -> $2,085m`, strictly after SBC) are discounted at mid-year (`t - 0.5`), and Perpetuity Terminal Value (`g = 3.00%`, strictly `<= 3.5%` and `< WACC`) is discounted consistently at mid-year `N - 0.5 = 4.5` years, yielding **$25,882m Consolidated Operating EV**."
    )
    add_rich_paragraph(doc,
        "**TV % of EV Diagnostic Disclosure (80.3%):** PV of Terminal Value ($20,783m) represents **80.3%** of Consolidated Operating EV ($25,882m), exceeding the 50%–70% mature-company benchmark because FY2027E UFCF ($415m) sits at an intentional defensive reinvestment trough before scaling 5x by FY2031E. Per institutional standards, we do NOT tune WACC or terminal growth to force TV/EV below 70%; instead, we validate via our **End-of-Year Exit Multiple Cross-Check** (`10.5x` FY31E IFRS EBITDA discounted strictly at `(1 + WACC)^5.0`), which produces **$22,949m Operating EV** and **$8.46/ADR (€38.54/PRX.AS)** — within 2.4% of our primary DCF-SOTP valuation ($8.66/ADR)."
    )

    # Table 8: 5-Year UFCF & DCF Summary
    ufcf_hdr = ["Consolidated E-Commerce DCF (US$'m)", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "5Y Sum / Val"]
    ufcf_rows = [
        ["Consolidated Operating Revenue"] + [fmt_m(ws_dcf.cell(17, c).value) for c in range(3, 8)] + [fmt_pct(ws_dcf["H17"].value) + " CAGR"],
        ["IFRS EBIT (Strictly After SBC)"] + [fmt_m(ws_dcf.cell(18, c).value) for c in range(3, 8)] + ["—"],
        ["Less: Unlevered Cash Taxes (25.0%)"] + [fmt_m(ws_dcf.cell(20, c).value) for c in range(3, 8)] + ["—"],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(21, c).value) for c in range(3, 8)] + ["—"],
        ["Plus: Total D&A (PP&E + Soft. + PPA)"] + [fmt_m(ws_dcf.cell(22, c).value) for c in range(3, 8)] + ["—"],
        ["Less: Total CapEx (PP&E + Software)"] + [fmt_m(ws_dcf.cell(24, c).value) for c in range(3, 8)] + ["—"],
        ["Plus/(Less): Change in Net Working Cap."] + [fmt_m(ws_dcf.cell(25, c).value) for c in range(3, 8)] + ["—"],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(26, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H26"].value)],
        ["Mid-Year Discount Factor (9.79% WACC)"] + [f"{ws_dcf.cell(29, c).value:.4f}" for c in range(3, 8)] + ["Mid-Yr t-0.5"],
        ["Present Value of Explicit UFCF"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H30"].value)],
        ["PV of Terminal Value (g = 3.00%, t = 4.5)", "—", "—", "—", "—", "80.3% of EV", fmt_m(ws_dcf["C40"].value)],
        ["Consolidated Operating DCF EV", "—", "—", "—", "—", "11.7x FY31E", fmt_m(ws_dcf["C48"].value)],
    ]
    add_styled_table(doc, ufcf_hdr, ufcf_rows,
                     title="Table 8: 5-Year Consolidated E-Commerce UFCF Projection & Enterprise Value Build (US$'m)",
                     source="PROSY_Financial_Model_2026-11-30.xlsx (DCF & WACC Tabs; SBC Strictly Expensed) [ASSUMPTION].",
                     bold_rows={3, 7, 9, 10, 11}, highlight_rows={7, 11}, right_from=1, font_size=7.6)

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 21: DCF 5×5 Sensitivity Heatmap — WACC × Terminal Growth (PROSY $/ADR, 30% HoldCo Disc.)",
              "PROSY_Financial_Model_2026-11-30.xlsx (DCF Tab, Live SUMPRODUCT Grid; Center = $8.66).", width_in=5.2)
    add_chart(doc, "chart_30_tencent_vs_discount_heatmap.png",
              "Figure 23: SOTP 5×5 Sensitivity Heatmap — Tencent Share Price (0700.HK) × Target HoldCo Discount (PROSY $/ADR)",
              "PROSY_Financial_Model_2026-11-30.xlsx (SOTP NAV Tab; Center = HK$352 / 30% Disc. = $8.66).", width_in=5.2)

    add_h2(doc, "4.3 Global Operating Peer Comparable Companies Analysis")
    add_rich_paragraph(doc,
        "Across **10 global consumer internet, food delivery, classifieds, OTA, and fintech peers** (all normalized to USD as of November 27, 2026), the peer group trades at a **median 3.8x EV/LTM Revenue, 17.2x EV/LTM EBITDA, and 17.8x Forward P/E**. At just **8.0x FY27E Non-IFRS Adjusted EPS** ($0.86/ADR), Prosus trades at a 55% discount to peer median forward P/E and even 24% below Tencent's own depressed 10.5x forward P/E. Meanwhile, our $25.9bn DCF valuation of the consolidated e-commerce stub equates to **1.9x FY28E Revenue and 15.7x FY28E aEBITDA** — comfortably below global vertical medians."
    )

    comp_hdr = ["Company", "Vertical", "Mkt Cap ($M)", "EV ($M)", "Rev Gr.", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 16)) + list(range(17, 22)) + [24, 25]:
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            str(ws_comp.cell(r, 2).value or "—"),
            fmt_m(ws_comp.cell(r, 3).value),
            fmt_m(ws_comp.cell(r, 6).value),
            fmt_pct(ws_comp.cell(r, 9).value),
            fmt_pct(ws_comp.cell(r, 10).value),
            fmt_x(ws_comp.cell(r, 11).value),
            fmt_x(ws_comp.cell(r, 12).value),
            fmt_x(ws_comp.cell(r, 13).value),
        ])
    add_styled_table(doc, comp_hdr, comp_rows,
                     title="Table 9: Global Comparable Companies & Mandatory Quartile Summary (Nov 27, 2026, USD)",
                     source="yfinance (Nov 27, 2026 close), PROSY_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab).",
                     bold_rows={10, 11, 12, 13, 14, 15, 16}, highlight_rows={12, 15, 16}, right_from=2, font_size=7.2)

    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 24: Global Peer Trading Multiples (EV/Revenue & Forward P/E) vs. Prosus Consolidated & E-Comm Stub",
              "yfinance (Nov 27, 2026), Comparable Companies Tab, PROSY Model.", width_in=5.9)

    add_h2(doc, "4.4 Valuation Reconciliation & 12-Month Target Price ($8.70 / €39.60)")
    val_rows = []
    for r in range(24, 30):
        val_rows.append([
            str(ws_val.cell(r, 2).value),
            fmt_usd(ws_val.cell(r, 3).value),
            fmt_usd(ws_val.cell(r, 4).value),
            fmt_usd(ws_val.cell(r, 5).value),
            fmt_pct(ws_val.cell(r, 6).value, 0),
            fmt_usd(ws_val.cell(r, 7).value),
            fmt_eur(ws_val.cell(r, 8).value),
        ])
    add_styled_table(doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd ($)", "PRX.AS (€)"],
                     val_rows, title="Table 10: Valuation Methodology Reconciliation & Standalone Target Price",
                     source="PROSY_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab; Rounded Headline Target = $8.70 / €39.60).",
                     bold_rows={0, 1, 2}, highlight_rows={2}, right_from=1, font_size=7.8)

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 25: Prosus N.V. Valuation Football Field (PROSY USD / ADR & PRX.AS EUR Parity vs. Spot & Target)",
              "PROSY_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab; Nov 27, 2026 Close).", width_in=5.9)

    # ==========================================================================
    # APPENDICES (MANDATORY: A. EXTENDED TABLES, B. DATA SOURCES, C. DISCLOSURES)
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: CONSOLIDATED E-COMMERCE SEGMENT SOTP & WACC SCHEDULE")

    seg_sotp_rows = []
    for r in range(35, 45):
        m_val = ws_sotp.cell(r, 5).value
        seg_sotp_rows.append([
            str(ws_sotp.cell(r, 2).value),
            fmt_m(ws_sotp.cell(r, 3).value),
            str(ws_sotp.cell(r, 4).value or "—"),
            f"{m_val:.2f}x" if isinstance(m_val, (int, float)) else "—",
            fmt_m(ws_sotp.cell(r, 6).value),
            fmt_m(ws_sotp.cell(r, 7).value),
            fmt_m(ws_sotp.cell(r, 8).value),
            fmt_m(ws_sotp.cell(r, 9).value),
        ])
    add_styled_table(doc, ["Consolidated Subsidiary", "FY28E ($M)", "Basis", "Mult.", "Consensus", "Comps EV", "Low EV", "High EV"],
                     seg_sotp_rows, title="Table A1: Consolidated E-Commerce Segment-Level Comps SOTP Valuation (US$'m)",
                     source="PROSY_Financial_Model_2026-11-30.xlsx (SOTP NAV Tab) & Prosus IR 18-Analyst Consensus [ASSUMPTION].",
                     bold_rows={9}, highlight_rows={9}, right_from=1, font_size=7.5)

    wacc_rows = []
    for r in [12, 13, 14, 15, 19, 20, 21, 22, 23, 24, 25, 27, 28, 29, 30]:
        v = ws_wacc.cell(r, 3).value
        u = str(ws_wacc.cell(r, 4).value or "")
        if r in (12, 13, 14, 15):
            vs = fmt_m(v)
        elif r == 21:
            vs = f"{v:.2f}x"
        else:
            vs = fmt_pct(v, 2)
        wacc_rows.append([str(ws_wacc.cell(r, 2).value), vs, u if r != 29 else f"Sum: {ws_wacc.cell(29,4).value*100:.2f}%", str(ws_wacc.cell(r, 5).value)])
    add_styled_table(doc, ["WACC Component", "Value", "Unit/Check", "Source / Basis"], wacc_rows,
                     title="Table A2: Gross-Capitalization WACC Build (3-Tranche E + D + P)",
                     source="PROSY_Financial_Model_2026-11-30.xlsx (WACC Tab; ^TNX = 4.936% as of Nov 27, 2026).",
                     bold_rows={3, 7, 10, 14}, highlight_rows={14}, right_from=1, font_size=7.5)

    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources_list = [
        ("Prosus N.V. H1 FY2027 Condensed Consolidated Interim Financial Statements (Six Months Ended 30 Sep 2026, Deloitte Reviewed, Nov 25, 2026)",
         "https://www.prosus.com/~/media/Files/P/prosus-corp-v2/results-reports-and-events-archive/latest-results/hy2027/hy2027-consolidated-financial-statements.pdf"),
        ("Prosus N.V. H1 FY2027 Results Presentation (Published Nov 25, 2026)",
         "https://www.prosus.com/~/media/Files/P/prosus-corp-v2/results-reports-and-events-archive/latest-results/hy2027/hy2027-results-presentation.pdf"),
        ("Prosus N.V. H1 FY2027 Earnings Release — Strong Ecosystem Execution Alongside Investment in Food (Nov 25, 2026)",
         "https://www.prosus.com/news-insights/2026/strong-ecosystem-execution-alongside-investment-in-food-adjusted-eps-up-12-percent"),
        ("Prosus N.V. FY2026 Annual Report (Year Ended 31 March 2026, Audited by Deloitte Accountants B.V., Jun 29, 2026)",
         "https://www.prosus.com/~/media/Files/P/prosus-corp-v2/results-reports-and-events-archive/annual-report/2026/fy2026-annual-report.pdf"),
        ("Prosus N.V. FY2025 Annual Report (Year Ended 31 March 2025, Jun 21, 2025)",
         "https://www.prosus.com/~/media/Files/P/prosus-corp-v2/results-reports-and-events-archive/annual-report/2025/fy2025-annual-report.pdf"),
        ("Prosus Official Net Asset Value (NAV) Consensus & Share Count Disclosure (Updated Nov 20, 2026)",
         "https://www.prosus.com/investors/investing-in-prosus/net-asset-value"),
        ("Prosus Open-Ended Share Repurchase Programme Disclosure (Accessed Nov 30, 2026)",
         "https://www.prosus.com/investors/share-information/share-buyback-programmes"),
        ("Prosus Acquisition & Disposal Releases: Despegar (May 2025), Just Eat Takeaway.com (Nov 2025) & Delivery Hero / Uber (2026)",
         "https://www.prosus.com/news-insights/2026/prosus-sells-4-point-5-percent-stake-in-delivery-hero-to-uber"),
        ("S&P Global Ratings — Prosus N.V. Outlook Revised to Positive; BBB Rating Affirmed (Oct 7, 2026)",
         "https://www.spglobal.com/ratings/en/regulatory/article/-/view/type/HTML/id/3639379"),
        ("Online Marketplaces — Prosus H1 FY27 OLX Real Estate Analysis (Nov 26, 2026)",
         "https://www.onlinemarketplaces.com/articles/prosus-h1-fy27-olx-real-estate-aebitda-up-37-to-56m-as-agency-pricing-shifts/"),
        ("Foodspark / BTG Pactual — Brazil Food Delivery Competitive Landscape (Nov 23, 2026)",
         "https://www.foodspark.io/food-delivery-companies-in-brazil/"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.18)
        r = p.add_run("• ")
        r.font.name = "Calibri"; r.font.size = Pt(8.8); r.bold = True; r.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_rich_paragraph(doc,
        "Market Prices, FX Rates & Peer Multiples: Live yfinance historical & closing feed anchored as of November 27, 2026 (PRX.AS, PROSY, 0700.HK, 3690.HK, DHER.DE, SWIGGY.NS, MEESHO.NS, IXIGO.NS, MELI, DASH, UBER, BKNG, AUTO.L, G24.DE, ADYEN.AS, GRAB, EURUSD=X, HKDUSD=X, INRUSD=X, GBPUSD=X, CNYUSD=X, ^TNX, ^GSPC, ^STOXX50E), archived locally in research/companies/PROSY/data/.",
        size=8.5, space_after=6.0, italic=True, color=RGB_MUTED
    )

    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external client distribution, publication, or solicitation, and requires independent supervisory and analyst sign-off prior to any distribution.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to engage in any investment transaction. Equity investing involves substantial risk of loss, including complete loss of principal, foreign-exchange volatility, and emerging-market geopolitical risk.",
        "**Methodology, [ASSUMPTION] & GAAP/Non-GAAP Policy:** Historical financials are sourced from Prosus N.V.'s audited IFRS-EU Annual Reports (FY2025, FY2026) and reviewed H1 FY2027 Interim Financial Statements. Forward projections, valuation multiples, WACC inputs, HoldCo discounts, and TAM figures are explicit analyst estimates tagged [ASSUMPTION]. Statutory IFRS metrics (with Stock-Based Compensation strictly expensed in EBIT and DCF UFCF) are explicitly separated from management Non-IFRS Alternative Performance Measures (aEBITDA, aEBIT, Adjusted Earnings).",
        "**Dual-Listing & FX Parity Disclosure:** Prosus N.V.'s primary listing is on Euronext Amsterdam (PRX.AS, EUR); OTCMKTS: PROSY is a Level 1 US ADR trading at an exact 5:1 ratio (5 PROSY ADRs = 1 PRX.AS N ordinary share). All USD/EUR conversions use the November 27, 2026 spot rate (EUR/USD = 1.097213); minor OTC closing-time differentials (~0.35%) exist between Euronext and US OTC closes.",
        "**Review & Sign-Off Block:** Prepared for Review By: **[ANALYST NAME — REVIEW REQUIRED]**  |  Supervisory Review: **[SUPERVISORY REVIEW — PENDING]**  |  Draft Date: **November 30, 2026**.",
    ]
    for d in disclaimers:
        add_rich_paragraph(doc, d, size=8.5, space_after=3.5, bullet_prefix="▪ ", left_indent=0.14, color=RGB_MUTED)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX}")
    return OUT_DOCX


if __name__ == "__main__":
    assemble_docx()
