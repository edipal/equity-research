#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage DOCX report for
Charles River Laboratories International, Inc. (NYSE: CRL) as of 2026-11-30.

Integrates:
  - Task 1 prose (CRL_Research_Document_2026-11-30.md) rendered in native Word styles (0 raw markdown tokens)
  - Tasks 2 & 3 live-cached Excel tables (CRL_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 4 300 DPI PNG charts (22 charts <= 6.0" width)
  - Mandatory Disclosures & Important Disclaimers + Clickable Data Sources Appendices
"""
from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CRL_DIR = REPO_ROOT / "research/companies/CRL"
DATA_DIR = CRL_DIR / "data"
MODEL_PATH = CRL_DIR / "models/CRL_Financial_Model_2026-11-30.xlsx"
RES_MD = CRL_DIR / "reports/CRL_Research_Document_2026-11-30.md"
VAL_MD = CRL_DIR / "reports/CRL_Valuation_Analysis_2026-11-30.md"
THESIS_MD = CRL_DIR / "thesis.md"
CHART_DIR = CRL_DIR / "reports/charts"
OUT_DOCX = CRL_DIR / "reports/CRL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ZEBRA_HEX = "F7F9FC"
TOT_HEX = "BDD7EE"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
DARK_RGB = RGBColor(0x1F, 0x1F, 0x1F)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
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


def set_table_borders(table, color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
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
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.extend([c, u, sz])
    new_run.append(r_pr)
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


def add_inline_formatted(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse **bold**, *italic*, and `code` inline tokens cleanly into native Word runs (0 raw markdown tokens)."""
    # Strip any markdown link syntax [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Tokenize **bold**, *italic*, `code`
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        bold = False
        italic = False
        if part.startswith("**") and part.endswith("**"):
            part = part[2:-2]
            bold = True
        elif part.startswith("*") and part.endswith("*"):
            part = part[1:-1]
            italic = True
        elif part.startswith("`") and part.endswith("`"):
            part = part[1:-1]
        # Clean stray backticks or asterisks
        part = part.replace("`", "").replace("**", "")
        r = p.add_run(part)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        r.bold = bold
        r.italic = italic


def add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading("", level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.color.rgb = NAVY_RGB
    r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
    r.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)


def add_para(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, glyph: str = "• ", font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    gr = p.add_run(glyph)
    gr.font.name = "Calibri"
    gr.font.size = Pt(font_size)
    gr.font.color.rgb = NAVY_RGB
    gr.bold = True
    add_inline_formatted(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB
    cr.bold = True

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1.5)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source.replace('`', '')}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB
    sr.italic = True


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *, bold_rows: set[int] | None = None, total_rows: set[int] | None = None, font_size: float = 8.2, caption: str | None = None, source: str | None = None) -> None:
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption.replace("`", ""))
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.color.rgb = NAVY_RGB
        cr.bold = True

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB
        r.bold = True

    # Data rows
    for i, row_vals in enumerate(rows):
        tr = tbl.rows[i + 1]
        tr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        bg = TOT_HEX if is_tot else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = tr.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB
            r.bold = is_bld

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source.replace('`', '')}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = GREY_RGB
        sr.italic = True


def render_md_section(doc: Document, md_text: str, *, heading_offset: int = 0, chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None) -> None:
    """Convert clean markdown prose, headings, bullets, and tables to native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Headings
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_heading_styled(doc, title, level=min(3, 3 + heading_offset))
            i += 1
            continue
        if ln.startswith("#### "):
            title = ln[5:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(title)
            r.font.name = "Calibri"
            r.font.size = Pt(10.0)
            r.font.color.rgb = NAVY_RGB
            r.bold = True
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip()
            add_heading_styled(doc, title, level=min(3, 2 + heading_offset))
            if title in chart_hooks:
                for fn, cap, src in chart_hooks[title]:
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Markdown tables
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if len(vals) == len(hdrs):
                    trows.append(vals)
                i += 1
            src_line = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src_line = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            tot_idx = {len(trows) - 1} if trows and any(k in trows[-1][0].lower() for k in ["total", "blended", "median", "charles river", "probability"]) else set()
            add_styled_table(doc, hdrs, trows, total_rows=tot_idx, font_size=8.0, source=src_line)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                add_bullet(doc, ln[2:].strip(), glyph="• ")
            else:
                m = re.match(r"^(\d+\.)\s+(.*)$", ln)
                add_bullet(doc, m.group(2).strip(), glyph=f"{m.group(1)} ")
            i += 1
            continue
        # Standalone italic source note
        if ln.startswith("*Source:") and ln.endswith("*"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(4)
            sr = sp.add_run(ln.strip("*"))
            sr.font.name = "Calibri"
            sr.font.size = Pt(8.0)
            sr.font.color.rgb = GREY_RGB
            sr.italic = True
            i += 1
            continue
        # Regular paragraph
        add_para(doc, ln)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_px(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{float(v):.1f}x"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text(encoding="utf-8"))
    res_text = RES_MD.read_text(encoding="utf-8")

    rev_ws = wb["Revenue Model"]
    is_ws = wb["Income Statement"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    wacc_ws = wb["WACC"]
    dcf_ws = wb["DCF"]
    comp_ws = wb["Comparable Companies"]
    val_ws = wb["Valuation Summary"]

    doc = Document()

    # Page setup: Letter with clean 0.75" margins -> 7.0" usable width (charts capped <= 5.95")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CHARLES RIVER LABORATORIES (NYSE: CRL) — INITIATING COVERAGE  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GREY_RGB

        # Running Footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = GREY_RGB
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = GREY_RGB
        add_field(fp.add_run(), "NUMPAGES")

        # First-page footer
        ffp = sec.first_page_footer.paragraphs[0]
        ffp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = ffp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Report Date: November 30, 2026")
        ffr.font.name = "Calibri"; ffr.font.size = Pt(7.8); ffr.font.color.rgb = RED_RGB; ffr.bold = True

    # Set default Normal style font
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE (Dense Institutional Layout)
    # =========================================================================
    # Top Draft Banner
    bp = doc.add_paragraph()
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(4)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.color.rgb = RED_RGB; br.bold = True

    # Masthead Banner Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c in mast.rows[0].cells:
        shade_cell(c, NAVY_HEX)
        set_cell_margins(c, top=70, bottom=70, left=90, right=90)
    p_left = mast.rows[0].cells[0].paragraphs[0]
    p_left.paragraph_format.space_after = Pt(1)
    r1 = p_left.add_run("INITIATING COVERAGE\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(10.0); r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE); r1.bold = True
    r2 = p_left.add_run("Charles River Laboratories International, Inc.")
    r2.font.name = "Calibri"; r2.font.size = Pt(15.0); r2.font.color.rgb = WHITE_RGB; r2.bold = True
    r3 = p_left.add_run("\nNYSE: CRL  |  Healthcare — Preclinical CRO & Life Sciences Tools  |  SEC CIK: 0001100682")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.5); r3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_right = mast.rows[0].cells[1].paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_right.paragraph_format.space_after = Pt(0)
    rr1 = p_right.add_run("RATING: SELL\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14.0); rr1.font.color.rgb = RGBColor(0xFF, 0x99, 0x99); rr1.bold = True
    rr2 = p_right.add_run("12M Target Price: $227.00 (-32.7%)\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(10.5); rr2.font.color.rgb = WHITE_RGB; rr2.bold = True
    rr3 = p_right.add_run("Close (2026-11-27): $337.39 | Report: 2026-11-30\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.0); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Key Snapshot Bar (6-col compact metrics box)
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2); sp0.paragraph_format.space_after = Pt(2)
    snap_tbl = doc.add_table(rows=2, cols=6)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl)
    s_hdrs = ["Market Cap (Dil.)", "Enterprise Value", "52-Week Range", "Gross-Cap WACC", "FY27E EV/EBITDA", "FY27E Non-GAAP P/E"]
    s_vals = ["$16,479.8M", "$18,774.2M", "$146.20 – $379.63", "10.27% (4.94% Rf)", "18.6x", "26.7x"]
    for j in range(6):
        c0 = snap_tbl.rows[0].cells[j]
        shade_cell(c0, SUB_HEX); set_cell_margins(c0, top=25, bottom=25, left=40, right=40)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
        r = p0.add_run(s_hdrs[j]); r.font.name = "Calibri"; r.font.size = Pt(7.8); r.bold = True; r.font.color.rgb = NAVY_RGB
        c1 = snap_tbl.rows[1].cells[j]
        set_cell_margins(c1, top=25, bottom=25, left=40, right=40)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(0)
        r = p1.add_run(s_vals[j]); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.bold = True; r.font.color.rgb = DARK_RGB

    # Headline Thesis Callout
    hp1 = doc.add_paragraph()
    hp1.paragraph_format.space_before = Pt(5); hp1.paragraph_format.space_after = Pt(3)
    hr_t = hp1.add_run("Genuine Turnaround Priced for Perfection After +131% Rally — Initiate at SELL ($227 Target)")
    hr_t.font.name = "Calibri"; hr_t.font.size = Pt(11.0); hr_t.font.color.rgb = NAVY_RGB; hr_t.bold = True

    p1_bullets = [
        "**Operational Inflection Confirmed, Portfolio Cleaned Up:** Following the May 2025 Elliott Management Cooperation Agreement, new CEO Birgit Girshick and CFO Glenn Coleman closed the divestitures of loss-making CDMO/Cell Solutions ($143M FY25 rev) and five European Discovery sites ($144M FY25 rev) in May 2026, lifting Q3 2026 consolidated Non-GAAP operating margin +330 bps YoY to 23.0% (Manufacturing Solutions surged +1,190 bps to 38.6%) and organic revenue growth to +4.7% YoY.",
        "**Preclinical Demand & NHP Supply De-Risked:** DSA delivered its fourth consecutive quarter of net book-to-bill >1.0x (1.09x in Q3 2026; bookings +32% YoY to $652M; $2.03B backlog), while formal closure of the DOJ/USFWS NHP investigation (Nov 2025) and the $507.3M K.F. (Cambodia) Ltd. acquisition (Jan 2026) vertically integrate captive NHP supply (+$0.25 FY26E / +$0.60 FY27E Non-GAAP EPS).",
        "**Valuation Stretched vs. 4.94% Rates & SBC-Expensed Intrinsic Cash Flows:** After rallying +130.8% off its May 19, 2026 trough ($146.20) to $337.39, CRL trades at 26.7x FY2027E Non-GAAP EPS and 18.6x FY2027E GAAP EBITDA—pricing in flawless delivery of Sept 2026 Investor Day targets (~24% FY30E Non-GAAP OM). At a 10.27% Gross-Cap WACC (`^TNX` 4.936%, Blume Beta 1.228, 5.0% ERP) with SBC strictly expensed, our blended target (50% DCF PGR $155.96 / 25% DCF Exit $291.27 / 25% Comps $306.40) yields **$227.00** (-32.7%).",
        "**Structural Overhangs & Balance Sheet Re-Leveraging:** The FDA's April 2025 NAMs Roadmap (and March 2026 guidance) creates a durable valuation ceiling on CRL's 81% *in vivo* DSA/RMS revenue base, while debt-financing the Nov 9, 2026 Frontage Bioanalysis acquisition ($470M cash + $75M earnout) lifts leverage toward ~2.8x–3.0x ahead of $1.5B in 2028–2031 Senior Notes refinancings.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, glyph="■ ", font_size=8.5)

    # Compact Figure 1 on Page 1
    add_chart(
        doc,
        "chart_01_stock_price_vs_sp500_xlv.png",
        "Figure 1: CRL 5-Year Share Price Performance vs. S&P 500, XLV, and $227.00 12-Month Target Price",
        "Yahoo Finance (closes through 2026-11-27); SEC Form 8-K filings; CRL Financial Model.",
        width_in=5.4,
    )

    # Page 1 Compact Financial Summary Table (FY23A–FY28E)
    p1_cols = [4, 5, 6, 8, 9, 10]
    p1_hdrs = ["Summary Financials ($M, ex-EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue"] + [fmt_m(is_ws.cell(6, c).value) for c in p1_cols],
        ["  YoY Reported Growth (%)"] + [fmt_pct(is_ws.cell(7, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(is_ws.cell(17, c).value) for c in p1_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(is_ws.cell(18, c).value) for c in p1_cols],
        ["Non-GAAP Operating Margin (%)"] + [fmt_pct(is_ws.cell(42, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(is_ws.cell(37, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(is_ws.cell(33, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($/sh)"] + [fmt_px(is_ws.cell(44, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(cf_ws.cell(21, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (@ $337.39)"] + [f"{18774.2 / float(is_ws.cell(37, c).value):.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        bold_rows={0, 5, 7, 8},
        font_size=7.8,
        caption="Table 1: Charles River Laboratories — Financial Summary (Base Case [ASSUMPTION])",
        source="FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q, CRL_Financial_Model_2026-11-30.xlsx (SBC strictly expensed).",
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_heading_styled(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4)
    toc_p.paragraph_format.space_after = Pt(6)
    add_field(toc_p.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
    add_para(doc, "Note: Page numbers update automatically upon rendering in LibreOffice / Microsoft Word. All forward financial estimates and valuation assumptions are tagged [ASSUMPTION] and linked directly to CRL_Financial_Model_2026-11-30.xlsx.", font_size=8.5)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # =========================================================================
    add_heading_styled(doc, "1. Investment Thesis & Key Risks", level=1)
    add_para(
        doc,
        "We initiate coverage on Charles River Laboratories International, Inc. (NYSE: CRL) with a **SELL** rating and a **12-month Price Target of $227.00**, representing **-32.7% downside** from the November 27, 2026 NYSE closing price of $337.39. Our institutional thesis separates business quality from equity valuation: Charles River is indisputably the global #1 franchise in outsourced preclinical safety assessment and microbial endotoxin quality control, and the 2025–2026 corporate transformation catalyzed by Elliott Investment Management has repaired prior capital-allocation mistakes. Yet following a **+130.8% six-month rally** off the May 19, 2026 trough ($146.20), the equity market is capitalizing CRL's cyclical preclinical recovery at Life Sciences Tools multiples (~26.7x FY2027E Non-GAAP EPS, ~18.6x FY2027E GAAP EBITDA) amidst a 4.94% 10-Year Treasury rate regime.",
    )
    add_chart(
        doc,
        "chart_02_1y_price_catalysts_52w.png",
        "Figure 2: CRL 1-Year Share Price Surge (+89.4% YoY; +130.8% Off May Trough) vs. $227.00 Target",
        "Yahoo Finance daily closes (2025-11-27 to 2026-11-27); CRL Financial Model.",
    )

    add_heading_styled(doc, "Four Core Pillars Supporting Our SELL Rating", level=2)
    add_bullet(doc, "**Pillar 1 — Intrinsic Cash Flow Valuation Dislocation (-32.7% Blended Downside):** With Stock-Based Compensation ($80.6M LTM) strictly expensed in GAAP EBIT and UFCF and a 10.27% Gross-Cap WACC (4.936% 10Y Treasury, 1.228 Blume Beta, 5.00% ERP, 6.40% pre-tax Kd), our Base Case DCF yields **$155.96/sh** under Perpetuity Growth (g = 3.00%, EOY) and **$291.27/sh** under Exit Multiple (17.0x FY2030E GAAP EBITDA), while our 10-peer CRO & Life Sciences Tools comps composite implies **$306.40/sh**. Weighting 50% / 25% / 25% produces a **$227.00** 12-month target—and even our Bull Case blended value (**$286.00/sh**) remains 15.2% below today's price.")
    add_bullet(doc, "**Pillar 2 — Turnaround & Investor Day Targets Are Fully Embedded in Market Expectations:** Management's September 24, 2026 Investor Day established 2027–2030 targets of 5%–7% organic revenue CAGR, ~24% Non-GAAP operating margin, and low-double-digit Non-GAAP EPS CAGR via >$300M in Create the Future™ savings. Our Base Case already models 5.9% 2027E–2030E revenue growth, 23.6% FY2030E Non-GAAP operating margin, and $17.95 FY2030E Non-GAAP EPS (+11.9% CAGR)—demonstrating that fair value lags $337.39 even under constructive operational execution.")
    add_bullet(doc, "**Pillar 3 — Structural FDA NAMs Multiple Ceiling:** The FDA's April 2025 Roadmap to Reducing Animal Testing in Preclinical Safety Studies (and March 2026 draft guidance) specifically targets monoclonal antibodies—the core growth engine of preclinical toxicology. While animal replacement will unfold gradually over 5–10 years rather than abruptly, CRL's 81% revenue exposure to DSA and RMS prevents a permanent multiple re-rating to pure-play Life Sciences Tools multiples (TMO 23.8x, DHR 22.2x, A 26.6x EV/EBITDA).")
    add_bullet(doc, "**Pillar 4 — Balance Sheet Re-Leveraging & M&A Execution Risk:** Gross financial debt expanded to $2,446.6M at Q3 2026 following the $507.3M K.F. Cambodia and $67.4M PathoQuest deals. Debt-funding the $470M Frontage Bioanalysis consortium take-private in 1H 2027 will elevate gross leverage toward ~2.8x–3.0x EBITDA just ahead of $1.5B in low-coupon Senior Notes maturities (3.75%–4.25% due 2028–2031) facing ~6.0%–6.5% refinancing yields.")

    add_heading_styled(doc, "Falsifiable Disconfirming Evidence & Upgrade Triggers", level=2)
    add_para(
        doc,
        "Analytical objectivity demands explicitly defining the conditions that would invalidate our SELL call: (1) a macro decline in 10-Year Treasury yields below 3.75%–4.00% (reducing WACC ~100 bps and reigniting biotech VC funding); (2) DSA net book-to-bill sustaining >1.20x with FY2027E organic revenue growth exceeding +7.5% and Non-GAAP operating margins reaching >=24.5% by FY2028E; (3) smooth 1H 2027 closing and >$0.40/sh FY2028E accretion from Frontage; or (4) a share-price pullback to $230–$250/sh (~14x–15x FY2027E EBITDA) restoring an attractive risk-adjusted entry point.",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim from Task 1 Research Document)
    # =========================================================================
    add_heading_styled(doc, "2. Company 101: Business, History, Management, Industry & Risks", level=1)
    # Extract sections 1 through 9 from Task 1 markdown (between '## 1. Company Overview' and '## 10. Data Sources')
    m_start = res_text.find("## 1. Company Overview")
    m_end = res_text.find("## 10. Data Sources")
    body_t1 = res_text[m_start:m_end].strip()

    t1_charts = {
        "1. Company Overview": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue by Operating Segment (DSA, RMS, Manufacturing Solutions), FY2022A–FY2030E [CORE]", "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION])."),
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography (U.S., Europe, Canada, APAC, Other), FY2022A–FY2030E [CORE]", "FY2023 & FY2025 Form 10-K Note 19; CRL Financial Model [ASSUMPTION]."),
        ],
        "4. Products & Services": [
            ("chart_06_segment_operating_margins.png", "Figure 6: Q3 2025A vs. Q3 2026A Segment Non-GAAP Operating Margin Inflection", "Q3 2026 Form 8-K Earnings Release Schedule 4 (filed 2026-11-04)."),
        ],
        "5. Customers & Go-to-Market": [
            ("chart_07_dsa_bookings_and_backlog.png", "Figure 7: DSA Net Book-to-Bill (>1.0x for 4 Straight Quarters) & Organic Growth Recovery", "CRL Form 8-K Releases (FY2025, Jan 2026, Q2 2026, Q3 2026)."),
        ],
    }
    render_md_section(doc, body_t1, heading_offset=0, chart_hooks=t1_charts)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    add_heading_styled(doc, "3.1 Historical Financial Performance & 2025–2026 Accounting Normalization", level=2)
    add_para(
        doc,
        "Analyzing Charles River's historical financials from FY2022A through LTM Q3 2026A requires disciplined separation between GAAP reported earnings and underlying recurring cash generation. Consolidated revenue peaked at **$4,129.4 million** in FY2023A before contracting -1.9% in FY2024A ($4,050.0M) and -0.9% in FY2025A ($4,015.4M) amid the multi-year biotech funding trough and Cambodian NHP supply disruption. While Non-GAAP operating margins proved resilient near **19.7%–19.9%** across FY2023A–FY2025A, GAAP Operating Income collapsed from **$651.0M (16.4%)** in FY2022A to **$227.3M (5.6%)** in FY2024A and just **$25.2M (0.6%)** in FY2025A (producing a GAAP Net Loss of **-$144.3M / -$2.91 diluted EPS**) due to **$591.0 million in cumulative non-cash goodwill and intangible impairments** ($215.0M CDMO goodwill in FY2024; $165.0M goodwill and $211.0M intangible impairments in FY2025) plus elevated acquisition intangible amortization ($179.1M in FY2025).",
    )
    add_para(
        doc,
        "In 9M 2026A (ended September 26, 2026), three major one-time items shaped GAAP results: (1) a **-$181.7 million pre-tax loss** in Other Expense, net upon divesting CDMO and Cell Solutions to GI Partners (May 6, 2026); (2) a **+$38.5 million pre-tax gain** in SG&A from the March 2026 Wilmington, MA real-estate sale-leaseback ($60.1M cash proceeds); and (3) a **+$245.6 million reversal** of pre-acquisition Cambodian uncertain tax reserves in Q3 2026 following newly enacted Cambodian tax legislation (+$201.1M income tax benefit and +$44.6M DSA SG&A benefit). Stripping away those one-time accounting noise items, Q3 2026 delivered a decisive operational inflection: organic revenue rose **+4.7% YoY** ($982.7M reported, -2.2% YoY due to -7.1% divestiture headwind), Non-GAAP operating margin surged **+330 bps YoY to 23.0%**, and Non-GAAP diluted EPS jumped **+27.2% YoY to $3.09**.",
    )
    add_chart(doc, "chart_05_revenue_growth_trajectory.png", "Figure 5: Consolidated Revenue ($M) & Reported YoY Growth Trajectory (FY2022A–FY2030E)", "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION]).")

    # Full Consolidated Income Statement Table (FY22A–FY30E)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    is_hdrs = ["Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_table_rows = [
        ["DSA Revenue"] + [fmt_m(rev_ws.cell(6, c).value) for c in ann_cols],
        ["RMS Revenue"] + [fmt_m(rev_ws.cell(9, c).value) for c in ann_cols],
        ["Manufacturing Solutions Revenue"] + [fmt_m(rev_ws.cell(12, c).value) for c in ann_cols],
        ["Total Consolidated Revenue"] + [fmt_m(is_ws.cell(6, c).value) for c in ann_cols],
        ["  YoY Growth (%)"] + ["—" if i == 0 else fmt_pct(is_ws.cell(7, c).value) for i, c in enumerate(ann_cols)],
        ["Gross Profit (ex-Intang. Amort)"] + [fmt_m(is_ws.cell(10, c).value) for c in ann_cols],
        ["  Gross Margin (%)"] + [fmt_pct(is_ws.cell(11, c).value) for c in ann_cols],
        ["SG&A (SBC Strictly Expensed)"] + [fmt_m(is_ws.cell(12, c).value) for c in ann_cols],
        ["Amortization of Intangibles"] + [fmt_m(is_ws.cell(14, c).value) for c in ann_cols],
        ["Goodwill & Intang. Impairments"] + [fmt_m(is_ws.cell(15, c).value) for c in ann_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(is_ws.cell(17, c).value) for c in ann_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(is_ws.cell(18, c).value) for c in ann_cols],
        ["Net Interest & Other, net"] + [fmt_m((is_ws.cell(19, c).value or 0) + (is_ws.cell(20, c).value or 0) + (is_ws.cell(21, c).value or 0)) for c in ann_cols],
        ["Income Tax Expense (Benefit)"] + [fmt_m(is_ws.cell(23, c).value) for c in ann_cols],
        ["GAAP Net Income Avail. to Common"] + [fmt_m(is_ws.cell(29, c).value) for c in ann_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_px(is_ws.cell(33, c).value) for c in ann_cols],
        ["Memo: GAAP EBITDA (SBC Exp.)"] + [fmt_m(is_ws.cell(37, c).value) for c in ann_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_pct(is_ws.cell(38, c).value) for c in ann_cols],
        ["Memo: Stock-Based Comp. (SBC)"] + [fmt_m(is_ws.cell(39, c).value) for c in ann_cols],
        ["Memo: Non-GAAP Operating Income"] + [fmt_m(is_ws.cell(41, c).value) for c in ann_cols],
        ["  Non-GAAP Operating Margin (%)"] + [fmt_pct(is_ws.cell(42, c).value) for c in ann_cols],
        ["Memo: Non-GAAP Diluted EPS ($/sh)"] + [fmt_px(is_ws.cell(44, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_table_rows,
        bold_rows={3, 5, 10, 14, 15, 16, 19, 21},
        total_rows={3, 10, 16, 21},
        font_size=7.4,
        caption="Table 2: Consolidated Income Statement & GAAP-to-Non-GAAP Reconciliation (FY2022A–FY2030E, Base Case)",
        source="FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; CRL_Financial_Model_2026-11-30.xlsx (`Income Statement` & `Revenue Model` tabs).",
    )

    add_heading_styled(doc, "3.2 Base Case Forecast Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_bullet(doc, "**Segment Revenue Trajectory (Standalone Ex-Unclosed Frontage):** FY2026E revenue of **$3,949.0M** (-1.7% reported; squarely inside management's -2.0% to -1.5% guidance) absorbs ~7 months of May 2026 divestiture removals. FY2027E grows **+3.4% reported** ($4,082.4M, ~+6.0% organic as 1H27 laps the final ~5 months of divested revenue), followed by **+6.3% / +6.0% / +5.4%** organic growth in FY2028E–FY2030E—reaching **$4,848.9M** (5.9% 2027E–2030E CAGR, midpoint of management's 5%–7% Investor Day target). Manufacturing Solutions leads post-CDMO growth (+7.0%–8.0% FY28E–FY30E), DSA grows +5.8%–6.8%, and RMS expands +2.8%–3.2%.")
    add_bullet(doc, "**Gross Margin & SG&A Operating Leverage (*Create the Future™*):** Cost of revenue (ex-amortization) improves **-390 bps** from 65.3% in FY2026E to 61.4% in FY2030E on full-year CDMO exit, captive K.F. Cambodia NHP sourcing, and DSA utilization leverage. SG&A (with SBC strictly expensed at 2.0%–2.1% of revenue) improves **-170 bps** from 17.8% in FY2026E to 16.1% in FY2030E as *Create the Future™* delivers >$300M in cumulative 2027–2030 savings. Combined with lower post-divestiture intangible amortization ($59.5M FY26E tapering to $43.0M FY30E), **GAAP Operating Margin expands +620 bps** from 15.4% in FY2026E to **21.6% in FY2030E**, while **Non-GAAP Operating Margin expands +240 bps** from 21.2% to **23.6%** (aligning conservatively just beneath management's ~24.0% 2030 Investor Day target).")
    add_bullet(doc, "**Cash Flow Conversion, Working Capital & Capital Allocation:** Normalized effective tax rate is modeled at 24.0% (FY2026E GAAP tax includes the -$201.1M Q3'26 Cambodia reserve reversal and -$35.7M divestiture tax benefit). CapEx averages **5.0%–5.2% of revenue** ($190M–$242M/yr) to fund bioanalysis/NAMs capacity and Apollo™ digital infrastructure. DSO gradually improves from 67.0 to 64.0 days and DIO from 44.0 to 41.0 days. Levered FCF expands from **$368.0M (9.3%)** in FY2026E to **$890.2M (18.4%)** by FY2030E, funding $150M/yr in standalone debt repayment ($2,379M FY26E → $1,779M FY30E) and $300M–$450M/yr in share repurchases (reducing diluted shares from 48.75M to 45.2M by FY2030E). Note: closing the $470M Frontage acquisition in 1H 2027 will temporarily lift gross debt by ~$470M and add ~$105M–$115M annual DSA revenue (neutral to 2027 Non-GAAP EPS, accretive thereafter).")

    add_chart(doc, "chart_08_gaap_vs_nongaap_margins.png", "Figure 8: GAAP vs. Non-GAAP Operating Margin Convergence (FY2022A–FY2030E)", "SEC Form 10-K/8-K; CRL Financial Model (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_09_ebitda_and_margin_expansion.png", "Figure 9: GAAP EBITDA ($M) & Margin Expansion — SBC Strictly Expensed (FY2022A–FY2030E)", "SEC Form 10-K; CRL Financial Model (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_10_gaap_vs_nongaap_eps.png", "Figure 10: GAAP vs. Non-GAAP Diluted EPS — FY2026E Anchored at $11.45 Guidance Midpoint", "SEC Form 10-K/8-K; CRL Financial Model (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_11_cfo_capex_fcf_conversion.png", "Figure 11: Operating Cash Flow, CapEx & Levered Free Cash Flow Conversion (FY2022A–FY2030E)", "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_12_working_capital_days.png", "Figure 12: Working Capital Efficiency — DSO, DIO, DPO & Cash Conversion Cycle", "SEC Form 10-K/10-Q Balance Sheets; CRL Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_cash_leverage_profile.png", "Figure 13: Gross Debt, Cash Balance & Net Debt / GAAP EBITDA (Standalone Ex-Frontage)", "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_14_capital_allocation_mix.png", "Figure 14: Historical & Projected Capital Allocation Mix (CapEx, M&A, Buybacks, Debt Repayment)", "SEC Form 10-K/10-Q; CRL Financial Model (Base Case [ASSUMPTION]).")

    add_heading_styled(doc, "3.3 Bear / Base / Bull Scenario Analysis", level=2)
    add_para(
        doc,
        "Our workbook integrates a single workbook-wide `Scenarios!Case` selector (`1=Bear, 2=Base, 3=Bull`) driving all operating, cash flow, balance sheet, and DCF outputs simultaneously (with Balance Sheet Check = `0.00` across all 10 periods in all three cases). In our **Bear Case ($163.00 blended target, -51.7%)**, biotech funding stalls and FDA NAMs adoption compresses DSA organic growth to 2.5%–3.0%, holding FY2030E Non-GAAP operating margin at 20.8% ($13.06 Non-GAAP EPS). In our **Bull Case ($286.00 blended target, -15.2%)**, accelerating biotech R&D and >$350M *Create the Future™* savings drive FY2030E revenue to $5,267.5M, Non-GAAP operating margin to 25.9%, and Non-GAAP EPS to $22.34—yet even under Bull Case fundamentals, blended fair value trails CRL's $337.39 market price.",
    )
    sc_hdrs = ["Scenario (Prob.)", "FY26–30 Rev CAGR", "FY30E Rev ($M)", "FY30E GAAP OM", "FY30E NG OM", "FY30E NG EPS", "DCF PGR", "DCF Exit", "Comps", "Blended Target"]
    sc_rows = [
        ["Bear Case (20%)", "+1.9%", "$4,227.4", "18.3%", "20.8%", "$13.06", "$98.81", "$184.75", "$267.66", "$163.00 (-51.7%)"],
        ["Base Case (60%)", "+5.3%", "$4,848.9", "21.6%", "23.6%", "$17.95", "$155.96", "$291.27", "$306.40", "$227.00 (-32.7%)"],
        ["Bull Case (20%)", "+7.3%", "$5,267.5", "24.3%", "25.9%", "$22.34", "$202.55", "$400.22", "$337.80", "$286.00 (-15.2%)"],
        ["Prob.-Weighted EV", "—", "—", "—", "—", "—", "$153.85", "$291.75", "$304.93", "$226.10 (-33.0%)"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        bold_rows={1, 3}, total_rows={3}, font_size=7.4,
        caption="Table 3: Bear / Base / Bull Scenario Operating & Valuation Comparison [ASSUMPTION]",
        source="CRL_Financial_Model_2026-11-30.xlsx (`Scenarios`, `DCF`, `Valuation Summary` tabs; verified across Case 1/2/3).",
    )
    add_chart(doc, "chart_15_scenario_revenue_comparison.png", "Figure 15: Bear / Base / Bull Consolidated Revenue Scenarios (FY2025A–FY2030E)", "CRL Financial Model (`Scenarios` tab [ASSUMPTION]).")
    add_chart(doc, "chart_16_scenario_nongaap_eps_comparison.png", "Figure 16: Bear / Base / Bull Non-GAAP Diluted EPS Scenarios (FY2025A–FY2030E)", "CRL Financial Model (`Scenarios` tab [ASSUMPTION]).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. Multi-Methodology Valuation Analysis", level=1)

    add_heading_styled(doc, "4.1 Gross-Capitalization WACC Build (10.27%)", level=2)
    add_para(
        doc,
        "We compute WACC strictly on a **Gross-Capitalization basis** (`Market Cap E + Gross Debt D + Preferred P = $18,926.4M`, excluding NCI from parent WACC and deducting $48.3M total NCI explicitly in the equity bridge). Anchored on the live **4.936%** 10-Year US Treasury yield (`^TNX` close November 27, 2026), a **1.2283** Blume-adjusted equity beta (derived from CRL's 59-month raw OLS beta of 1.3425 vs. S&P 500), and a **5.00%** institutional ERP, Cost of Equity equals **11.08%**. Applying a **6.40%** marginal pre-tax cost of debt (reflecting Ba2/BB+ spreads over 4.94% Treasuries and CRL's 5.8%–6.2% Senior Notes YTMs plus SOFR revolver) at a **25.0%** marginal tax rate yields **4.80%** after-tax debt cost and a **10.27% Gross-Cap WACC**.",
    )
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX Close 2026-11-27)", f"{wacc_ws['C6'].value*100:.3f}%", "Yahoo Finance ^TNX 2026-11-27"],
        ["Blume-Adjusted Equity Beta (Raw 5Y Monthly OLS: 1.3425x)", f"{wacc_ws['C8'].value:.4f}x", "(2/3)*1.3425 + (1/3)*1.00"],
        ["Equity Risk Premium (ERP)", f"{wacc_ws['C9'].value*100:.2f}%", "[ASSUMPTION] Institutional US ERP"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{wacc_ws['C10'].value*100:.2f}%", "87.07% Equity Weight ($16,479.8M)"],
        ["Pre-Tax Marginal Cost of Debt (Kd) / Marginal Tax Rate", f"{wacc_ws['C13'].value*100:.2f}% / 25.0%", "Ba2/BB+ notes YTM + SOFR revolver"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", f"{wacc_ws['C15'].value*100:.2f}%", "12.93% Debt Weight ($2,446.6M)"],
        ["Gross-Capitalization WACC (DCF_WACC)", f"{wacc_ws['C30'].value*100:.2f}%", "E + D + P = 100.00% ($18,926.4M)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
        bold_rows={3, 5, 6}, total_rows={6}, font_size=8.2,
        caption="Table 4: Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="CRL_Financial_Model_2026-11-30.xlsx (`WACC` tab); Yahoo Finance; Q3 2026 Form 10-Q Note 10.",
    )
    add_chart(doc, "chart_17_wacc_and_rate_regime.png", "Figure 17: 5-Year 10-Year Treasury Yield Regime (^TNX) and CRL Gross-Cap WACC Build (10.27%)", "Yahoo Finance ^TNX (2021–2026-11-27); CRL Financial Model `WACC` tab.")

    add_heading_styled(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivities", level=2)
    add_para(
        doc,
        "Using strict **End-of-Year (EOY) discounting (`t = 1..5`)** and keeping **Stock-Based Compensation strictly expensed** inside GAAP EBIT and UFCF, our 5-year explicit UFCF totals **$3,432.8 million** (**$2,514.1M PV** at 10.27% WACC). Under **Perpetuity Growth (`g = 3.00%`, 50% weight)**, undiscounted terminal value equals **$12,059.4M** (**$7,398.0M PV**, representing **74.6% of Implied EV**—disclosed transparently without tuning WACC or `g` to suppress the 50%–70% mature-company diagnostic benchmark), yielding **$9,912.1M Implied EV**, **$7,617.7M Implied Equity Value** (after deducting $2,446.6M gross debt and $48.3M total NCI and adding $200.4M unrestricted cash), and **$155.96/share** (48.845M TSM diluted shares). Under **Exit Multiple (`17.0x` FY2030E GAAP EBITDA of $1,343.1M, 25% weight)**, undiscounted terminal value equals **$22,833.4M** (**$14,007.5M PV**), yielding **$16,521.6M Implied EV**, **$14,227.1M Implied Equity Value**, and **$291.27/share**.",
    )
    ufcf_hdrs = ["DCF Unlevered FCF ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum"]
    ufcf_trows = [
        ["GAAP Operating Income (EBIT — SBC Exp.)"] + [fmt_m(dcf_ws.cell(29, c).value) for c in range(3, 9)],
        ["Less: Cash Taxes on EBIT (24.0% Norm.)"] + [fmt_m(dcf_ws.cell(30, c).value) for c in range(3, 9)],
        ["NOPAT"] + [fmt_m(dcf_ws.cell(31, c).value) for c in range(3, 9)],
        ["Plus: Total Depreciation & Amortization"] + [fmt_m(dcf_ws.cell(32, c).value) for c in range(3, 9)],
        ["Less: Capital Expenditures"] + [fmt_m(dcf_ws.cell(33, c).value) for c in range(3, 9)],
        ["Less/Plus: Change in Operating NWC"] + [fmt_m(dcf_ws.cell(34, c).value) for c in range(3, 9)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(dcf_ws.cell(35, c).value) for c in range(3, 9)],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(dcf_ws.cell(36, c).value) for c in range(3, 9)],
        ["Present Value of Explicit UFCF (@ 10.27%)"] + [fmt_m(dcf_ws.cell(39, c).value) for c in range(3, 9)],
    ]
    add_styled_table(
        doc, ufcf_hdrs, ufcf_trows,
        bold_rows={2, 6, 8}, total_rows={6, 8}, font_size=7.9,
        caption="Table 5: 5-Year Unlevered Free Cash Flow Schedule (EOY Discounting; SBC Strictly Expensed)",
        source="CRL_Financial_Model_2026-11-30.xlsx (`DCF` tab; Base Case [ASSUMPTION]).",
    )
    add_chart(doc, "chart_18_ufcf_and_pv_waterfall.png", "Figure 18: 5-Year Unlevered Free Cash Flow & Implied DCF Enterprise Value vs. Market EV", "CRL Financial Model (`DCF` tab; EOY discounting, SBC strictly expensed).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 19: DCF 5×5 Two-Way Sensitivity Heatmaps — WACC × Terminal g & WACC × Exit EV/EBITDA [CORE]", "CRL Financial Model (`DCF` tab live SUMPRODUCT sensitivity grids; Current Price $337.39).")

    add_heading_styled(doc, "4.3 Comparable Company Analysis (10 CRO & Life Sciences Tools Peers)", level=2)
    add_para(
        doc,
        "Across our 10-peer universe synchronized to the November 27, 2026 close, pure-play CRO and diagnostic peers (`IQV`, `LH`, `DGX`, `CERT`) trade at **14.7x–17.6x LTM EV/EBITDA** and **17.6x–22.0x Forward P/E**, whereas diversified Life Sciences Tools franchises (`TMO`, `DHR`, `A`, `RVTY`) command **21.1x–26.6x EV/EBITDA** and **23.9x–25.4x Forward P/E** (10-peer medians: **21.1x EV/EBITDA**, **24.2x Forward P/E**). Reflecting CRL's hybrid 60% preclinical CRO / 40% RMS & Microbial QC portfolio, we apply **18.5x FY2027E GAAP EBITDA** ($334.94/sh base; 17.3x–21.1x range) and **22.0x FY2027E Non-GAAP EPS** ($277.86/sh base; 19.7x–24.2x range), blending equally to **$306.40/share** ($279.32–$347.16 range).",
    )
    comp_hdrs = ["Company", "Ticker", "Price", "MCap ($M)", "EV ($M)", "LTM Rev", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in range(6, 22):
        nm = comp_ws.cell(r, 1).value
        tk = comp_ws.cell(r, 2).value or ""
        px = fmt_px(comp_ws.cell(r, 4).value) if comp_ws.cell(r, 4).value else ""
        mc = f"{comp_ws.cell(r, 5).value:,.0f}" if isinstance(comp_ws.cell(r, 5).value, (int, float)) else ""
        ev = f"{comp_ws.cell(r, 8).value:,.0f}" if isinstance(comp_ws.cell(r, 8).value, (int, float)) else ""
        rv = f"{comp_ws.cell(r, 9).value:,.0f}" if isinstance(comp_ws.cell(r, 9).value, (int, float)) else ""
        em = fmt_pct(comp_ws.cell(r, 11).value) if isinstance(comp_ws.cell(r, 11).value, (int, float)) else "NM"
        evr = fmt_x(comp_ws.cell(r, 12).value)
        eve = fmt_x(comp_ws.cell(r, 13).value)
        fpe = fmt_x(comp_ws.cell(r, 14).value)
        comp_rows.append([nm, tk, px, mc, ev, rv, em, evr, eve, fpe])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        bold_rows={10, 12, 15}, total_rows={12, 15}, font_size=7.3,
        caption="Table 6: Comparable Company Analysis — 10 CRO & Life Sciences Tools Peers (Market Close 2026-11-27)",
        source="Yahoo Finance Market Close 2026-11-27; CRL_Financial_Model_2026-11-30.xlsx (`Comparable Companies` tab). ICLR EV/EBITDA flagged NM (>35x).",
    )
    add_chart(doc, "chart_29_peer_ev_ebitda_comparison.png", "Figure 20: Peer EV / EBITDA Multiple Benchmarking — CRL vs. CRO & Life Sciences Tools Peers", "Yahoo Finance Market Close 2026-11-27; CRL Financial Model.")
    add_chart(doc, "chart_30_peer_pe_vs_ebitda_margin.png", "Figure 21: Forward P/E vs. EBITDA Margin Regression — CRL Relative Valuation Positioning", "Yahoo Finance Market Close 2026-11-27; CRL Financial Model.")

    add_heading_styled(doc, "4.4 Blended Valuation Summary & Football Field", level=2)
    val_hdrs = ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "Weighted Base", "High ($/sh)", "Implied Return"]
    val_rows = []
    for r in range(16, 20):
        val_rows.append([
            str(val_ws.cell(r, 1).value),
            fmt_pct(val_ws.cell(r, 2).value),
            fmt_px(val_ws.cell(r, 3).value),
            fmt_px(val_ws.cell(r, 4).value),
            fmt_px(val_ws.cell(r, 5).value),
            fmt_px(val_ws.cell(r, 6).value),
            f"{val_ws.cell(r, 7).value*100:+.1f}%",
        ])
    val_rows.append(["Published 12-Month Target Price (Rounded to $1)", "—", "—", "$227.00", "$227.00", "—", "-32.7% (SELL)"])
    add_styled_table(
        doc, val_hdrs, val_rows,
        bold_rows={3, 4}, total_rows={3, 4}, font_size=8.0,
        caption="Table 7: Multi-Methodology Valuation Reconciliation & 12-Month Target Price Derivation",
        source="CRL_Financial_Model_2026-11-30.xlsx (`Valuation Summary` tab; Market Close 2026-11-27 = $337.39).",
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22: Multi-Methodology Valuation Football Field — Target $227.00 vs. Current $337.39 [CORE]", "CRL Financial Model (`Valuation Summary`, `DCF`, `Comparable Companies` tabs; Close 2026-11-27).")

    # =========================================================================
    # SECTION 5: CATALYSTS & THESIS MONITORING
    # =========================================================================
    add_heading_styled(doc, "5. Key Catalysts & Thesis Monitoring Scorecard", level=1)
    cat_rows = [
        ["Feb 2027", "Q4 2026 Earnings & Initial FY2027 Guidance", "High", "FY27 organic growth (vs. 5–7% LT target), Non-GAAP OM & EPS guide"],
        ["1H 2027", "Frontage Bioanalysis ($470M) Acquisition Close", "High", "Tigermed/Frontage shareholder & Cayman Court approvals; revolver draw to ~2.8x–3.0x"],
        ["May 2027", "Q1 2027 Results & 1-Yr Girshick Tenure Check", "Med-High", "DSA net book-to-bill (>=1.05x?); K.F. Cambodia +$0.60/sh EPS realization"],
        ["2027–2028", "FDA Final NAMs Guidance Implementation (mAbs)", "Med-High", "Pace of routine animal toxicology waivers for monoclonal antibody INDs"],
        ["2027–2028", "2028 Senior Notes ($500M, 4.25%) Refinancing", "Medium", "Interest expense reset (~6.0%–6.5% Ba2/BB+ yield vs. 4.25% coupon)"],
    ]
    add_styled_table(
        doc, ["Expected Date", "Catalyst Event", "Impact", "Key Analytical Watch Items"], cat_rows,
        font_size=8.2,
        caption="Table 8: Upcoming Catalyst Calendar (Next 12–18 Months)",
        source="SEC Form 8-K filings (2026-09-24, 2026-11-04, 2026-11-09); Analyst Research [ASSUMPTION].",
    )

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BALANCE SHEET & CASH FLOW)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix A: Extended Financial Model Tables (Balance Sheet & Cash Flow)", level=1)

    bs_hdrs = ["Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    bs_trows = [
        ["Cash & Cash Equivalents"] + [fmt_m(bs_ws.cell(6, c).value) for c in bs_cols],
        ["Trade Receivables & Contract Assets"] + [fmt_m(bs_ws.cell(7, c).value) for c in bs_cols],
        ["Inventories"] + [fmt_m(bs_ws.cell(8, c).value) for c in bs_cols],
        ["Total Current Assets"] + [fmt_m(bs_ws.cell(10, c).value) for c in bs_cols],
        ["PP&E, net"] + [fmt_m(bs_ws.cell(11, c).value) for c in bs_cols],
        ["Goodwill"] + [fmt_m(bs_ws.cell(14, c).value) for c in bs_cols],
        ["Intangible Assets, net"] + [fmt_m(bs_ws.cell(15, c).value) for c in bs_cols],
        ["TOTAL ASSETS"] + [fmt_m(bs_ws.cell(18, c).value) for c in bs_cols],
        ["Total Current Liabilities"] + [fmt_m(bs_ws.cell(26, c).value) for c in bs_cols],
        ["Long-Term Debt & Finance Leases"] + [fmt_m(bs_ws.cell(27, c).value) for c in bs_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(bs_ws.cell(31, c).value) for c in bs_cols],
        ["Redeemable Noncontrolling Interests"] + [fmt_m(bs_ws.cell(32, c).value) for c in bs_cols],
        ["TOTAL EQUITY (incl. Perm. NCI)"] + [fmt_m(bs_ws.cell(39, c).value) for c in bs_cols],
        ["Balance Sheet Check (= 0.00)"] + [fmt_m(bs_ws.cell(41, c).value) for c in bs_cols],
        ["Memo: Total Gross Financial Debt"] + [fmt_m(bs_ws.cell(42, c).value) for c in bs_cols],
        ["Memo: Net Financial Debt"] + [fmt_m(bs_ws.cell(44, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_trows,
        bold_rows={3, 7, 10, 12, 13, 14}, total_rows={7, 13}, font_size=7.0,
        caption="Table A-1: Consolidated Balance Sheet Summary (FY2022A–FY2030E, Base Case)",
        source="FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; CRL_Financial_Model_2026-11-30.xlsx (`Balance Sheet` tab).",
    )

    cf_hdrs = ["Cash Flow Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_trows = [
        ["Consolidated Net Income (Loss)"] + [fmt_m(cf_ws.cell(6, c).value) for c in ann_cols],
        ["Depreciation & Amortization"] + [fmt_m(cf_ws.cell(7, c).value) for c in ann_cols],
        ["Stock-Based Compensation"] + [fmt_m(cf_ws.cell(8, c).value) for c in ann_cols],
        ["Impairments & Other Non-Cash"] + [fmt_m((cf_ws.cell(9, c).value or 0) + (cf_ws.cell(10, c).value or 0)) for c in ann_cols],
        ["Working Capital Changes"] + [fmt_m(cf_ws.cell(11, c).value) for c in ann_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(cf_ws.cell(12, c).value) for c in ann_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(cf_ws.cell(18, c).value) for c in ann_cols],
        ["Acquisitions / Divestitures, net"] + [fmt_m((cf_ws.cell(16, c).value or 0) + (cf_ws.cell(17, c).value or 0)) for c in ann_cols],
        ["Cash Flow from Investing (CFI)"] + [fmt_m(cf_ws.cell(20, c).value) for c in ann_cols],
        ["Net Debt Issued / (Repaid)"] + [fmt_m(cf_ws.cell(24, c).value) for c in ann_cols],
        ["Share Repurchases"] + [fmt_m(cf_ws.cell(25, c).value) for c in ann_cols],
        ["Cash Flow from Financing (CFF)"] + [fmt_m(cf_ws.cell(28, c).value) for c in ann_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(cf_ws.cell(21, c).value) for c in ann_cols],
        ["Ending Unrestricted Cash"] + [fmt_m(cf_ws.cell(32, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_trows,
        bold_rows={5, 8, 11, 12, 13}, total_rows={5, 12}, font_size=7.4,
        caption="Table A-2: Consolidated Cash Flow Statement Summary (FY2022A–FY2030E, Base Case)",
        source="FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; CRL_Financial_Model_2026-11-30.xlsx (`Cash Flow Statement` tab).",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    add_heading_styled(doc, "Appendix B: Data Sources & References", level=1)
    refs = [
        ("SEC EDGAR — Charles River Laboratories International, Inc. (CIK 0001100682) All Filings", "https://www.sec.gov/edgar/browse/?CIK=0001100682"),
        ("FY2025 Form 10-K (Ended Dec 27, 2025; filed Feb 18, 2026)", "https://www.sec.gov/Archives/edgar/data/1100682/000110068226000022/crl-20251227.htm"),
        ("Form 8-K — Q3 2026 Earnings Release & Updated 2026 Guidance (filed Nov 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1100682/000110068226000156/crl3q26earningsrelease.htm"),
        ("Form 8-K — Planned Divestitures of CDMO/Cell Solutions & Euro Discovery (filed Feb 25, 2026)", "https://www.sec.gov/Archives/edgar/data/1100682/000162828026011395/crl-20260225.htm"),
        ("Form 8-K — CEO Transition Plan: Birgit Girshick / James Foster (filed Jan 9, 2026)", "https://www.sec.gov/Archives/edgar/data/1100682/000162828026001603/crl-20260108.htm"),
        ("Form 8-K — Elliott Investment Management Cooperation Agreement (filed May 7, 2025)", "https://www.sec.gov/Archives/edgar/data/1100682/000095010325005798/dp228602_ex1001.htm"),
        ("Yahoo Finance — Live Market Quotes, 5Y Price History, ^TNX & Peer Multiples (Close Nov 27, 2026)", "https://finance.yahoo.com/quote/CRL/"),
        ("U.S. FDA — Roadmap to Reducing Animal Testing in Preclinical Safety Studies (Apr 2025 / Mar 2026)", "https://www.fda.gov/"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• ")
        r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.color.rgb = NAVY_RGB; r.bold = True
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_styled(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    add_para(
        doc,
        "**DRAFT STATUS NOTICE:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external distribution, client publication, or trade execution and requires independent verification and sign-off by a qualified human equity research analyst.",
        font_size=8.8,
    )
    add_para(
        doc,
        "**NO INVESTMENT ADVICE OR SOLICITATION:** This draft research report is prepared solely for internal informational and analytical review purposes. Nothing herein constitutes personalized investment advice, a recommendation or solicitation to buy, sell, or hold any security, or an offer of investment advisory or brokerage services. Investing in public equities involves substantial risk, including loss of principal. Past performance is not indicative of future results.",
        font_size=8.8,
    )
    add_para(
        doc,
        "**METHODOLOGY, ASSUMPTIONS & NON-GAAP DISCLOSURE:** All historical financial figures are sourced directly from Charles River Laboratories International, Inc.'s SEC EDGAR filings (Form 10-K, Form 10-Q, DEF 14A, Form 8-K) and verified via automated reconciliation against SEC XBRL CompanyFacts. All forward projections (FY2026E–FY2030E), cost-of-capital inputs, terminal growth rates, and valuation multiples represent explicit analyst estimates tagged [ASSUMPTION] and are subject to material uncertainty. GAAP and Non-GAAP financial metrics are presented and reconciled separately throughout; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow (zero SBC add-back). Market prices and 10-Year US Treasury yields reflect official market closes on November 27, 2026.",
        font_size=8.8,
    )
    add_para(
        doc,
        "**RATING SYSTEM:** Standardized 12-month total-return rating thresholds apply across coverage: **BUY** (>= +15.0% expected 12-month total return), **HOLD** (-10.0% to +15.0%), and **SELL** (<= -10.0%).",
        font_size=8.8,
    )

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    sh = ["Lead Analyst", "Supervisory / Compliance Review", "Review & Approval Date"]
    sv = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "[DATE]"]
    for j in range(3):
        c0 = sign_tbl.rows[0].cells[j]
        shade_cell(c0, SUB_HEX); set_cell_margins(c0, top=40, bottom=40, left=60, right=60)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
        r = p0.add_run(sh[j]); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.bold = True; r.font.color.rgb = NAVY_RGB
        c1 = sign_tbl.rows[1].cells[j]
        set_cell_margins(c1, top=45, bottom=45, left=60, right=60)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(0)
        r = p1.add_run(sv[j]); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.bold = True; r.font.color.rgb = DARK_RGB

    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report -> {OUT_DOCX}")


if __name__ == "__main__":
    build_docx()
