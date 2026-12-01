#!/usr/bin/env python3
"""Programmatically assemble NIKE, Inc. (NYSE: NKE) institutional Initiating Coverage report (.docx)."""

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
MODEL_PATH = REPO_ROOT / "research/companies/NKE/models/NKE_Financial_Model_2026-11-30.xlsx"
RES_MD = REPO_ROOT / "research/companies/NKE/reports/NKE_Research_Document_2026-11-30.md"
VAL_MD = REPO_ROOT / "research/companies/NKE/reports/NKE_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = REPO_ROOT / "research/companies/NKE/reports/charts"
OUT_DOCX = REPO_ROOT / "research/companies/NKE/reports/NKE_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE"):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    col = OxmlElement("w:color"); col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, col, u])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instr: str):
    fld_b = OxmlElement("w:fldChar"); fld_b.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {instr} "
    fld_s = OxmlElement("w:fldChar"); fld_s.set(qn("w:fldCharType"), "separate")
    fld_e = OxmlElement("w:fldChar"); fld_e.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_b, it, fld_s, fld_e])


def strip_md_tokens(text: str) -> str:
    """Ensure zero raw markdown symbols remain in plain text fallback."""
    t = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    t = t.replace("`", "")
    return t


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly into native Word runs with zero raw tokens."""
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos : m.start()])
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
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color


def add_heading_bar(doc: Document, title: str, level: int = 1):
    if level == 1:
        p = doc.add_heading(title, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = NAVY_RGB
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        p = doc.add_heading(title, level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"; r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    else:
        p = doc.add_heading(title, level=3)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        for r in p.runs:
            r.font.name = "Calibri"; r.font.size = Pt(10); r.font.bold = True; r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet(doc: Document, text: str, symbol: str = "•", font_size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(f"{symbol} ")
    rs.font.name = "Calibri"; rs.font.size = Pt(font_size); rs.font.bold = True; rs.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(7)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(caption)
    r_cap.font.name = "Calibri"; r_cap.font.size = Pt(9.5); r_cap.font.bold = True; r_cap.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(1)
    p_src.paragraph_format.space_after = Pt(6)
    r_src = p_src.add_run(f"Source: {strip_md_tokens(source)}")
    r_src.font.name = "Calibri"; r_src.font.size = Pt(8.0); r_src.font.italic = True; r_src.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    title: str | None = None,
    source: str | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(strip_md_tokens(title))
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.bold = True; rt.font.color.rgb = NAVY_RGB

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
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_tokens(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_bld = i in bold_rows or is_hi
        bg = MED_BLUE_HEX if is_hi else (GREY_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = strip_md_tokens(str(val)).replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bld
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {strip_md_tokens(source)}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = MUTED_RGB


def parse_md_section(md_text: str, section_prefix: str) -> str:
    """Extract a ## N. SECTION block from Task 1 markdown."""
    rx = re.compile(rf"^##\s+{re.escape(section_prefix)}.*$", re.M)
    m = rx.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+\d+\.", md_text[start:], re.M)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc: Document, block: str):
    """Convert markdown paragraphs, subheadings, bullets, and tables to native Word elements."""
    lines = block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_heading_bar(doc, ln[5:].strip(), level=3)
            i += 1
        elif ln.startswith("### "):
            add_heading_bar(doc, ln[4:].strip(), level=2)
            i += 1
        elif ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Markdown table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            # Check for trailing italic note/source line
            src_txt = None
            if i < len(lines) and lines[i].strip().startswith("*") and lines[i].strip().endswith("*"):
                src_txt = lines[i].strip().strip("*")
                i += 1
            bold_idx = {k for k, r in enumerate(t_rows) if any("**" in c for c in r)}
            hi_idx = {len(t_rows) - 1} if t_rows and ("Total" in t_rows[-1][0] or "NIKE, Inc." in t_rows[-1][0]) else set()
            add_styled_table(doc, hdrs, t_rows, source=src_txt, bold_rows=bold_idx, highlight_rows=hi_idx, font_size=7.8)
        elif re.match(r"^[-*]\s+", ln):
            add_bullet(doc, re.sub(r"^[-*]\s+", "", ln))
            i += 1
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), symbol="▪")
            i += 1
        else:
            add_body(doc, ln)
            i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v) -> str:
    return "—" if v is None or isinstance(v, str) else f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    return "—" if v is None or isinstance(v, str) else f"${float(v):.2f}"


def fmt_x(v) -> str:
    return "NM" if v is None or isinstance(v, str) else f"{float(v):.1f}x"


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_md = RES_MD.read_text(encoding="utf-8")

    # Pull headline metrics strictly from recalculated Excel
    spot = float(ws_dcf["C7"].value)            # 37.32
    pt_raw = float(ws_val["C7"].value)          # 38.31
    pt_rnd = float(ws_val["C8"].value)          # 38.00
    ret_px = float(ws_val["C9"].value)          # +1.8%
    div_yld = float(ws_val["C10"].value)        # 4.39%
    tot_ret = float(ws_val["C11"].value)        # +6.2%
    rating = str(ws_val["C5"].value)            # Hold
    mcap_b = float(ws_dcf["C11"].value) / 1000  # 55.4B
    ev_b = float(ws_dcf["C17"].value) / 1000    # 54.9B
    wacc_v = float(ws_wacc["B30"].value)        # 9.40%
    g_v = float(ws_dcf["C19"].value)            # 2.50%
    dcf_pgr = float(ws_dcf["B52"].value)        # 39.67
    dcf_em = float(ws_dcf["C52"].value)         # 44.20
    tv_pct = float(ws_dcf["B46"].value)         # 76.7%
    bear_px = float(ws_val["E26"].value)        # 23.96
    bull_px = float(ws_val["E28"].value)        # 51.18

    doc = Document()
    # Page setup: Letter, 0.65" margins for dense institutional feel (~7.2" usable width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("NIKE, Inc. (NYSE: NKE) | Initiating Coverage — Hold ($38.00 PT) | DRAFT FOR INTERNAL ANALYST REVIEW")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.italic = True; hr.font.color.rgb = MUTED_RGB

        # Running Footer with Draft Warning + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE INSTITUTIONAL TEARSHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.rows[0].cells[0]
    shade_cell(c0, "C00000")
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = WHITE_RGB

    c1 = b_tbl.rows[1].cells[0]
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, top=65, bottom=65, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE  |  NIKE, Inc. (NYSE: NKE)")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14); r1a.font.bold = True; r1a.font.color.rgb = WHITE_RGB
    r1b = p1.add_run("      November 30, 2026")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(10); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    sp_p = doc.add_paragraph(); sp_p.paragraph_format.space_before = Pt(2); sp_p.paragraph_format.space_after = Pt(2)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.90); right_c.width = Inches(4.30)
    for cell_w, w_in in [(left_c, 2.90), (right_c, 4.30)]:
        tcW = OxmlElement("w:tcW")
        tcW.set(qn("w:w"), str(int(w_in * 1440)))
        tcW.set(qn("w:type"), "dxa")
        cell_w._tc.get_or_add_tcPr().append(tcW)
    shade_cell(left_c, GREY_HEX)
    set_cell_margins(left_c, top=45, bottom=45, left=75, right=65)
    set_cell_margins(right_c, top=15, bottom=15, left=45, right=15)

    kv_lines = [
        ("Rating:", f"{rating.upper()} (Neutral / Wait-for-Proof)", True),
        ("Price (Nov 27, 2026):", f"${spot:.2f}", True),
        ("12M Price Target:", f"${pt_rnd:.2f} ({ret_px*100:+.1f}% Price)", True),
        ("Implied Total Return:", f"{tot_ret*100:+.1f}% (incl. {div_yld*100:.2f}% Yield)", True),
        ("Bear / Base / Bull:", f"${bear_px:.0f} / ${pt_rnd:.0f} / ${bull_px:.0f}", False),
        ("52-Week Range:", "$31.97 – $69.14", False),
        ("Market Cap / EV:", f"${mcap_b:.1f}B / ${ev_b:.1f}B", False),
        ("Diluted Shares (Q1 FY27):", "1,484.2M (Class A + B)", False),
        ("Fiscal Year-End:", "May 31 (Latest: Q1 FY2027)", False),
        ("Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False),
        ("Status / Date:", "DRAFT — Nov 30, 2026", False),
    ]
    for idx, (k, v, bld) in enumerate(kv_lines):
        p = left_c.paragraphs[0] if idx == 0 else left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0.5); p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.bold = bld
        rv.font.color.rgb = RED_RGB if idx == 0 else DARK_RGB

    pr = right_c.paragraphs[0]
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(1)
    rr_cap = pr.add_run("Figure 1 — NIKE, Inc. 24-Month Share Price vs. S&P 500 & XLY")
    rr_cap.font.name = "Calibri"; rr_cap.font.size = Pt(8.0); rr_cap.font.bold = True; rr_cap.font.color.rgb = NAVY_RGB
    pr_img = right_c.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(1); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.45))

    # Headline Thesis Bar
    bar2 = doc.add_table(rows=1, cols=1)
    bar2.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar2.rows[0].cells[0]
    shade_cell(bc, LT_BLUE_HEX)
    set_cell_margins(bc, top=32, bottom=32, left=75, right=75)
    bp = bc.paragraphs[0]; bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — HOLD ($38.00 PT) | ICONIC FRANCHISE RESETTING; VALUATION ALREADY PRICES IN MARGIN REBUILD")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.bold = True; br.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at Hold with a $38.00 12-Month Price Target (+1.8% price return; +6.2% total return incl. 4.39% yield).** Despite a -44.5% 12-month drawdown to $37.32 (~79% below its 2021 peak), NIKE trades at 18.4x FY2027E trough EV/EBITDA and 28.1x FY2027E Adjusted EPS ($1.33 vs. $1.15–$1.35 guide)—well above the 9-peer global sportswear median of 12.9x EV/EBITDA and 14.8x Forward P/E. Our blended valuation ($38.31 raw: 40% DCF PGR $39.67, 20% DCF Exit $44.20, 25% Comps EV/EBITDA $37.55, 15% Comps Fwd P/E $28.11) confirms substantial turnaround recovery is already priced in.",
        "**'Full Stride Ahead' & $2.5B PACE plan are directionally sound, but recovery is pushed to FY2029–FY2031.** CEO Elliott Hill and new CFO David Denton (appointed Aug 2026 from Pfizer/Lowe's) have ignited early North America wholesale momentum (+9% YoY in Q1 FY2027) and 9 straight quarters of Performance Running growth (+$1B added). Yet FY2027E–FY2028E remain contraction years (-7.2% FY27E, -0.5% FY28E [ASSUMPTION]) as NIKE shrinks legacy Classics (AF1, Dunk, AJ1) and absorbs ~$1.0B in FY27–FY31 PACE severance charges.",
        "**Greater China collapse and binary Section 301 Vietnam tariff exposure cap near-term re-rating.** Greater China revenue plunged -22% reported (-26% cc; EBIT -34% to $248M) in Q1 FY2027 against ANTA Sports and Li-Ning, while NIKE Brand Digital fell -13%. Simultaneously, 95% of FY2026 NIKE Brand footwear was sourced from Vietnam (52%), Indonesia (27%), and China (16%); November 25, 2026 USTR Section 301 proposals (20%–35% on Vietnam) pose a binary 200–300 bps gross margin threat.",
        "**Net-cash balance sheet defends the $1.64/sh dividend, but credit downgrades pause buybacks.** With $8,368M cash & short-term investments vs. $7,893M gross debt ($475M net cash as of Aug 31, 2026), NIKE can bridge FY2027 trough cash flows to fund its $2.44B/yr ($12B 5-year) dividend commitment. However, October 2026 credit actions (S&P cut to A; Moody's A2 Negative) keep buybacks paused through FY2028E. We await tariff clarity or a pullback below $31 before turning constructive.",
    ]
    for b in p1_bullets:
        p_b = add_bullet(doc, b, symbol="■", font_size=8.1)
        p_b.paragraph_format.space_after = Pt(2.2)

    # Page 1 Bottom Financial Summary Table (FY24A-FY28E)
    p1_cols = [4, 5, 6, 8, 9]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdr = ["Financial Summary ($M, GAAP except noted)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    ev_curr_m = float(ws_dcf["C17"].value)
    p1_rows = [
        ["Revenues ($M)"] + [fmt_m(ws_is.cell(4, c).value) for c in p1_cols],
        ["Revenue Growth (%)"] + [fmt_pct(ws_is.cell(5, c).value) for c in p1_cols],
        ["Gross Margin (%)"] + [fmt_pct(ws_is.cell(8, c).value) for c in p1_cols],
        ["GAAP Operating Income ($M)"] + [fmt_m(ws_is.cell(14, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(31, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(26, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS (ex-PACE, $)"] + [fmt_eps(ws_is.cell(37, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(31, c).value) for c in p1_cols],
        ["EV / EBITDA (x, at $37.32)"] + [fmt_x(ev_curr_m / float(ws_is.cell(31, c).value)) for c in p1_cols],
        ["P / Adj. EPS (x, at $37.32)"] + [fmt_x(spot / float(ws_is.cell(37, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        source="FY2024–FY2026 Form 10-K, Q1 FY2027 Form 10-Q; FY27E–FY28E Base Case draft model [ASSUMPTION].",
        bold_rows={0, 4, 5, 6}, highlight_rows={8, 9}, font_size=7.4
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Table of Contents page numbers populate automatically on PDF rendering / Word field update.", font_size=8.2)

    toc_summary = [
        ("Page 1", "Initiating Coverage Summary Tearsheet"),
        ("Section 1", "Investment Thesis, Turnaround Debate & Risk Assessment"),
        ("Section 2", "Company Overview (Company 101): Business, History, Management, Products, GTM & Industry"),
        ("Section 3", "Financial Analysis, Segment Architecture, Projection Assumptions & Scenarios"),
        ("Section 4", "Valuation Analysis: WACC, DCF, Global Sportswear Comps & Football Field"),
        ("Appendix A", "Extended 10-Year Financial Model Statements (IS, BS, CF)"),
        ("Appendix B", "Data Sources & References (Primary SEC Filings & Market Data)"),
        ("Appendix C", "Disclosures & Important Disclaimers (MANDATORY REVIEW NOTICE)"),
    ]
    add_styled_table(doc, ["Section", "Report Contents"], [[a, b] for a, b in toc_summary], font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_body(
        doc,
        "NIKE, Inc. (NYSE: NKE) sits at a pivotal multi-year inflection point following the largest equity drawdown in its public history (-79% from its November 2021 all-time high of ~$177 to $37.32 on November 27, 2026). After John Donahoe's Consumer Direct Acceleration (CDA) strategy alienated key wholesale partners, hollowed out performance running innovation, and flooded digital channels with promotional retro Classics (Air Force 1, Dunk, Air Jordan 1), returned CEO Elliott Hill (32-year NIKE veteran) and newly appointed CFO David Denton (former CFO of Pfizer, Lowe's, and CVS Health) have laid out a realistic, disciplined five-year rebuild under 'Full Stride Ahead' and the $2.5 billion PACE operational transformation (Form 8-K, November 17, 2026)."
    )
    add_body(
        doc,
        "Our Hold rating and $38.00 12-month Price Target reflect an objective, numbers-driven conclusion: while NIKE's global franchise floor is intact, the equity already prices in a meaningful multi-year margin recovery from FY2027E trough levels (18.4x FY2027E EV/EBITDA vs. 12.9x global peer median), leaving asymmetric downside if proposed U.S. Section 301 tariffs on Vietnam (52% of NIKE footwear) or Greater China's collapse (-26% cc in Q1 FY2027) delay stabilization beyond FY2029."
    )

    add_heading_bar(doc, "Four Core Pillars of Our Hold Thesis", level=2)
    add_bullet(doc, "**Pillar 1 — North America Wholesale & Performance Running Confirm Franchise Vitality:** NIKE's core athletic credibility is recovering where management intervened earliest. North America wholesale jumped +14.1% in FY2026 ($11,958M) and +9.0% YoY in Q1 FY2027 ($2,981M) following restored partnerships with Dick's Sporting Goods, Foot Locker, JD Sports, and Amazon. Performance Running (Pegasus, Vomero, Structure, Alphafly) has logged nine consecutive quarters of growth (+$1B added in five quarters), proving NIKE can still innovate when organized around sport.")
    add_bullet(doc, "**Pillar 2 — Credible $2.5B PACE Cost Rebuild, Haircut Below Management's 12%–14% Target:** Under CFO Dave Denton, PACE targets $2.5B in annualized run-rate savings by FY2031 on $1.3B in pre-tax restructuring costs ($0.3B in FY26, $0.3B in FY27). Our Base Case models GAAP operating margin rebounding from a 5.2% FY2027E trough (5.9% ex-PACE) to 11.5% by FY2031E [ASSUMPTION]—conservatively haircut 150 bps below the 13% midpoint of management's 12%–14% goal to reflect permanent tariff and competitive friction.")
    add_bullet(doc, "**Pillar 3 — Greater China & Section 301 Tariffs Create Asymmetric Near-Term Risk:** Greater China has deteriorated from $7,547M revenue and 31.3% EBIT margin in FY2022 to $5,847M (21.9% EBIT margin) in FY2026 and plunged -22% reported (-26% cc; EBIT -34%) in Q1 FY2027. Simultaneously, 95% of NIKE Brand footwear is manufactured in Vietnam (52%), Indonesia (27%), and China (16%); November 25, 2026 USTR Section 301 proposals (20%–35% on Vietnam) threaten 200–300 bps of gross margin erosion if enacted without bilateral relief.")
    add_bullet(doc, "**Pillar 4 — Net-Cash Balance Sheet Defends the 4.39% Dividend, but Credit Actions Cap Buybacks:** NIKE's $8,368M cash and short-term investments vs. $7,893M gross debt ($475M net cash as of Aug 31, 2026) supports its $1.64/sh ($2.44B/yr; $12B five-year) dividend commitment across FY2027 trough earnings. However, October 2026 downgrades (S&P cut to A; Moody's A2 Negative) keep share repurchases paused through FY2028E, removing a historic EPS tailwind.")

    add_chart(doc, "chart_14_scenarios_revenue_ebit.png", "Figure 2 — Bear / Base / Bull Scenario Trajectories: Revenue & GAAP Operating Margin (FY2026A–FY2031E)", "Scenarios & Income Statement tabs (`NKE_Financial_Model_2026-11-30.xlsx`) [ASSUMPTION].")

    add_heading_bar(doc, "Comprehensive Risk Assessment (12 Distinct Risks Across 4 Categories)", level=2)
    render_md_block(doc, parse_md_section(res_md, "9."))

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM TASK 1 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)

    add_heading_bar(doc, "2.1 Business Description & Global Scale", level=2)
    render_md_block(doc, parse_md_section(res_md, "1."))

    add_heading_bar(doc, "2.2 Corporate History & Strategic Evolution", level=2)
    render_md_block(doc, parse_md_section(res_md, "2."))

    add_heading_bar(doc, "2.3 Management Team & Dual-Class Corporate Governance", level=2)
    render_md_block(doc, parse_md_section(res_md, "3."))

    add_heading_bar(doc, "2.4 Products, Innovation Pipeline & Portfolio Rebalancing", level=2)
    render_md_block(doc, parse_md_section(res_md, "4."))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Revenue by Product Category (FY2022A–FY2031E)", "FY2024 & FY2026 Form 10-K (Note 14); Revenue Model tab [ASSUMPTION].")

    add_heading_bar(doc, "2.5 Customers, Go-to-Market Channels & Manufacturing Footprint", level=2)
    render_md_block(doc, parse_md_section(res_md, "5."))
    add_chart(doc, "chart_05_channel_mix_wholesale_vs_direct.png", "Figure 4 — Distribution Channel Pivot: Wholesale Rebuild vs. NIKE Direct Reset", "FY2024 & FY2026 Form 10-K (Note 14); Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_15_footwear_apparel_sourcing_concentration.png", "Figure 5 — FY2026 Global Footwear & Apparel Manufacturing Country Concentration", "NIKE, Inc. FY2026 Form 10-K (Item 1 — Manufacturing, p. 3, filed July 15, 2026).")

    add_heading_bar(doc, "2.6 Global Athletic Industry Overview & Competitive Landscape", level=2)
    render_md_block(doc, parse_md_section(res_md, "6."))
    render_md_block(doc, parse_md_section(res_md, "7."))
    add_chart(doc, "chart_19_competitive_margin_growth_matrix.png", "Figure 6 — Competitive Positioning Matrix: LTM Revenue Growth vs. Gross Margin", "Comparable Companies tab; Yahoo Finance & SEC filings as of Nov 27, 2026.")

    add_heading_bar(doc, "2.7 Market Opportunity (TAM) & 'Full Stride Ahead' Bridge", level=2)
    render_md_block(doc, parse_md_section(res_md, "8."))
    add_chart(doc, "chart_16_tam_and_full_stride_bridge.png", "Figure 7 — Global Athletic TAM ($330B Base) & FY27E–FY31E Revenue Rebuild Bridge", "NIKE Investor Day Form 8-K (Nov 17, 2026); Fortune Business Insights; Base Case model [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_heading_bar(doc, "3.1 Historical Performance & FY2027E–FY2031E Top-Line Architecture", level=2)
    add_body(
        doc,
        "NIKE's consolidated revenues peaked at $51,362M in FY2024 before contracting -9.8% to $46,309M in FY2025 and stabilizing at $46,398M (+0.2% reported; -2% currency-neutral) in FY2026. In Q1 FY2027 (ended August 31, 2026), revenues fell -4.3% YoY to $11,213M (LTM Q1 FY2027: $45,891M) as North America's +2.1% gain (+9% wholesale) was overwhelmed by Greater China (-22% reported / -26% cc), EMEA (-4.7%), and Converse (-28.1%). Consistent with management's October 1 and November 17, 2026 guidance (high-single-digit FY2027 revenue decline followed by moderating declines in FY2028 and a return to market growth in FY2029), our Base Case models consolidated revenue troughing at $43,050M (-7.2%) in FY2027E and $42,816M (-0.5%) in FY2028E before accelerating to $48,714M by FY2031E (+5.7B above FY2027E trough; +1.0% FY26A–FY31E CAGR) [ASSUMPTION]."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 8 — Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", "FY2024 & FY2026 Form 10-K; Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 9 — Reportable Segment Revenue by Geography & Converse (FY2022A–FY2031E)", "FY2024 & FY2026 Form 10-K (Note 15); Revenue Model tab [ASSUMPTION].")

    # Segment Revenue & EBIT Table (FY24A, FY25A, FY26A, LTM, FY27E, FY29E, FY31E)
    seg_cols = [4, 5, 6, 7, 8, 10, 12]
    seg_hdr = ["Reportable Segment ($M)", "FY2024A", "FY2025A", "FY2026A", "LTM Q1 27A", "FY2027E", "FY2029E", "FY2031E"]
    seg_rows = [
        ["North America Revenue"] + [fmt_m(ws_rev.cell(5, c).value) for c in seg_cols],
        ["EMEA Revenue"] + [fmt_m(ws_rev.cell(6, c).value) for c in seg_cols],
        ["Greater China Revenue"] + [fmt_m(ws_rev.cell(7, c).value) for c in seg_cols],
        ["APLA Revenue"] + [fmt_m(ws_rev.cell(8, c).value) for c in seg_cols],
        ["Converse Revenue"] + [fmt_m(ws_rev.cell(11, c).value) for c in seg_cols],
        ["Global Brand Div. & Corporate"] + [fmt_m((ws_rev.cell(9, c).value or 0) + (ws_rev.cell(12, c).value or 0)) for c in seg_cols],
        ["Total Consolidated Revenues"] + [fmt_m(ws_rev.cell(13, c).value) for c in seg_cols],
        ["North America EBIT"] + [fmt_m(ws_rev.cell(23, c).value) for c in seg_cols],
        ["EMEA EBIT"] + [fmt_m(ws_rev.cell(24, c).value) for c in seg_cols],
        ["Greater China EBIT"] + [fmt_m(ws_rev.cell(25, c).value) for c in seg_cols],
        ["APLA EBIT"] + [fmt_m(ws_rev.cell(26, c).value) for c in seg_cols],
        ["Converse EBIT"] + [fmt_m(ws_rev.cell(29, c).value) for c in seg_cols],
        ["Global Brand Div. & Corporate EBIT"] + [fmt_m((ws_rev.cell(27, c).value or 0) + (ws_rev.cell(30, c).value or 0)) for c in seg_cols],
        ["Total Consolidated Pre-Tax EBIT"] + [fmt_m(ws_rev.cell(31, c).value) for c in seg_cols],
    ]
    add_styled_table(
        doc, seg_hdr, seg_rows,
        title="Table 1 — Reportable Segment Revenues & Segment EBIT Reconciliation (FY2024A–FY2031E)",
        source="FY2026 Form 10-K (Note 15), Q1 FY2027 Form 10-Q; Revenue Model tab (0.00 reconciliation check) [ASSUMPTION].",
        bold_rows={6, 13}, highlight_rows={6, 13}, font_size=7.6
    )

    add_chart(doc, "chart_06_segment_ebit_margin_trends.png", "Figure 10 — Reportable Segment EBIT Margin Trajectories (FY2022A–FY2031E)", "FY2024 & FY2026 Form 10-K (Note 15); Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_07_greater_china_trajectory.png", "Figure 11 — Greater China Structural Reset: Revenue & Segment EBIT (FY2022A–FY2031E)", "FY2024 & FY2026 Form 10-K, Q1 FY2027 Form 10-Q; Revenue Model tab [ASSUMPTION].")

    add_heading_bar(doc, "3.2 Gross Margin, Tariff Accounting, PACE Savings & Profitability Pathway", level=2)
    add_body(
        doc,
        "Disentangling NIKE's FY2026 gross margin requires careful attention to the February 20, 2026 U.S. Supreme Court ruling invalidating IEEPA tariffs. In Q4 FY2026, NIKE recognized a $986M Cost of Sales recovery ($965M North America, $21M Converse), boosting Q4 gross margin by ~900 bps to 49.2% while largely offsetting IEEPA tariff charges incurred across Q1–Q3 FY2026 (full-year FY2026 GAAP GM: 42.9%; FY2026 Form 10-K, p. 30). Looking ahead, we model Base Case gross margin dipping -130 bps to 41.6% in FY2027E [ASSUMPTION] due to fixed-cost deleverage on -7.2% sales, Classics/China markdowns, and residual baseline tariffs, before expanding gradually to 44.6% by FY2031E—still 140 bps below NIKE's FY2022 peak (46.0%) to reflect structural Southeast Asia tariff exposure and higher wholesale mix."
    )
    add_body(
        doc,
        "On operating expenses, Demand Creation steps up to 11.0% of revenues in FY2027E ($4,721M, supporting the 2026 FIFA World Cup and Running/ACG launches) before moderating to 10.0% by FY2031E. Operating Overhead (which includes D&A, Stock-Based Compensation strictly expensed at ~1.6% of revenue, and $300M/$250M/$200M/$150M/$100M of pre-tax PACE restructuring charges across FY27E–FY31E) declines from 25.4% in FY2027E to 23.1% by FY2031E as PACE savings ramp in FY2029–FY2030. Consequently, GAAP Operating Margin rebounds from a 5.2% FY2027E trough (5.9% Adjusted ex-PACE, matching management's ~6% guide) to 11.5% by FY2031E (GAAP EBITDA margin 13.2%, GAAP EPS $3.15 / Adjusted EPS $3.21) [ASSUMPTION]."
    )
    add_chart(doc, "chart_08_gross_margin_trajectory.png", "Figure 12 — Consolidated Gross Margin Trough & Tariff-Adjusted Recovery (FY2022A–FY2031E)", "FY2024 & FY2026 Form 10-K; Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_sga_demand_creation_vs_overhead.png", "Figure 13 — SG&A Mix: Demand Creation Investment vs. PACE Overhead Leverage", "FY2024 & FY2026 Form 10-K; Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_10_ebit_and_ebitda_margins.png", "Figure 14 — GAAP Operating & EBITDA Margin Inflection vs. FY2031 Management Target", "FY2024 & FY2026 Form 10-K; Investor Day 8-K (Nov 17, 2026); Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_gaap_vs_adjusted.png", "Figure 15 — GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (ex-PACE)", "FY2024 & FY2026 Form 10-K; Q1 FY2027 8-K; Income Statement tab [ASSUMPTION].")

    add_heading_bar(doc, "3.3 Free Cash Flow, Working Capital, Balance Sheet & Dividend Coverage", level=2)
    add_body(
        doc,
        "FY2026 levered free cash flow fell to $2,184M (CFO $2,868M less CapEx $684M)—temporarily falling below cash dividends of $2,407M (0.91x coverage)—primarily because $684M of the $986M IEEPA tariff recovery sat in Accounts Receivable at May 31, 2026 (driving AR up +26% YoY to $5,931M). Because NIKE collected substantially all of that $684M receivable in Q1 FY2027 (Q1 AR inflow +$695M), Base Case FY2027E FCF rebounds to $3,134M (1.29x dividend coverage), expanding to $5,493M (2.16x coverage) by FY2031E as DIO improves from 105 days to 91 days (capturing COO Alagirisamy's two-week supply reduction target) [ASSUMPTION]. Crucially, in our Bear Case ($24 PT), FY2027E FCF drops to $1,843M (0.76x dividend coverage), demonstrating why management paused buybacks ($146M FY26; $0 Q1 FY27) following October 2026 S&P (A) and Moody's (A2 Negative) credit actions."
    )
    add_chart(doc, "chart_12_fcf_and_dividend_coverage.png", "Figure 16 — Levered Free Cash Flow vs. Annual Cash Dividends & Coverage Ratio", "FY2024 & FY2026 Form 10-K; Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_13_working_capital_cycle.png", "Figure 17 — Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle", "FY2024 & FY2026 Form 10-K; Balance Sheet & Scenarios tabs [ASSUMPTION].")
    add_chart(doc, "chart_17_debt_maturity_profile.png", "Figure 18 — Senior Unsecured Debt Maturity Schedule ($8.0B Face vs. $8.4B Liquidity)", "FY2026 Form 10-K (Note 6 — Long-Term Debt, p. 70); Q1 FY2027 Form 10-Q.")
    add_chart(doc, "chart_18_capital_allocation_shift.png", "Figure 19 — Capital Allocation Pivot: Buyback Pause Protects $12B 5-Year Dividend Plan", "FY2024 & FY2026 Form 10-K; Cash Flow Statement tab [ASSUMPTION].")

    # Scenario Comparison Table
    sc_hdr = ["Scenario Comparison (Bear / Base / Bull)", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    sc_rows = [
        ["Scenario Probability Weight", "25%", "50%", "25%"],
        ["FY2027E Consolidated Revenue ($M)", "$41,775 (-10.0%)", "$43,050 (-7.2%)", "$44,148 (-4.8%)"],
        ["FY2031E Consolidated Revenue ($M)", "$42,037", "$48,714", "$53,631"],
        ["5-Year Revenue CAGR (FY26A–FY31E)", "-2.0%", "+1.0%", "+2.9%"],
        ["FY2031E Gross Margin (%)", "41.8%", "44.6%", "46.2%"],
        ["FY2027E / FY2031E GAAP Operating Margin (%)", "4.2% / 8.0%", "5.2% / 11.5%", "6.0% / 13.5%"],
        ["FY2031E GAAP Diluted EPS ($)", "$1.81", "$3.15", "$4.29"],
        ["FY2027E Dividend Coverage Ratio (FCF / Div)", "0.76x (Deficit)", "1.29x (Covered)", "1.53x (Strong)"],
        ["Terminal Growth Rate (g) / Exit EV/EBITDA", "2.00% / 10.0x", "2.50% / 12.5x", "3.00% / 14.0x"],
        ["DCF Perpetuity Growth Implied Price ($)", "$23.18", "$39.67", "$54.31"],
        ["Blended 12-Month Target Value ($)", "$23.96 ($24)", "$38.31 ($38)", "$51.18 ($51)"],
        ["Implied Price Return vs. $37.32 Spot", "-35.7% (Sell)", "+1.8% (Hold)", "+36.7% (Buy)"],
    ]
    add_styled_table(
        doc, sc_hdr, sc_rows,
        title="Table 2 — Bear / Base / Bull Scenario Summary (Verified Across All 3 Workbook Case Toggles)",
        source="Scenarios & Valuation Summary tabs (`NKE_Financial_Model_2026-11-30.xlsx`) [ASSUMPTION].",
        bold_rows={10, 11}, highlight_rows={10}, font_size=8.0
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_heading_bar(doc, "4.1 Gross-Capitalization WACC Build (9.40%)", level=2)
    add_body(
        doc,
        "We derive a 9.40% Weighted Average Cost of Capital on a strict 3-tranche Gross-Capitalization basis (Equity Market Cap $55,390M [87.53%] + Total Gross Financial Debt $7,893M [12.47%] + Preferred Stock $0M [0.00%] = $63,283M Total Capitalization). ASC 842 operating lease liabilities ($3,179M as of August 31, 2026) are strictly excluded from both WACC debt weights and the enterprise-to-equity bridge because operating lease rent is fully expensed inside GAAP Operating Income and UFCF."
    )
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, Nov 27, 2026)", f"{float(ws_wacc['B5'].value)*100:.2f}%", "Yahoo Finance ^TNX (4.936%)"],
        ["Equity Beta (5Y Monthly vs. S&P 500)", f"{float(ws_wacc['B6'].value):.3f}x", "Yahoo Finance (Nov 27, 2026)"],
        ["Equity Risk Premium (ERP)", f"{float(ws_wacc['B7'].value)*100:.2f}%", "Institutional US implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{float(ws_wacc['B8'].value)*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Marginal Cost of Debt (Kd)", f"{float(ws_wacc['B11'].value)*100:.2f}%", "10Y UST + ~86 bps A/A2-Neg spread [ASSUMPTION]"],
        ["Marginal Corporate Tax Rate", f"{float(ws_wacc['B12'].value)*100:.2f}%", "Blended global statutory rate [ASSUMPTION]"],
        ["After-Tax Cost of Debt (Kd × (1 - t))", f"{float(ws_wacc['B13'].value)*100:.2f}%", "Tax-shielded debt cost"],
        ["Gross-Cap Weights (Equity / Gross Debt / Preferred)", f"{float(ws_wacc['B21'].value)*100:.1f}% / {float(ws_wacc['B22'].value)*100:.1f}% / 0.0%", "Sum = 100.00% (E=$55,390M; D=$7,893M)"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_v*100:.2f}%", "Single source linked by DCF tab"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
        title="Table 3 — Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="WACC tab (`NKE_Financial_Model_2026-11-30.xlsx`), Q1 FY2027 Form 10-Q, Yahoo Finance.",
        bold_rows={3, 6, 8}, highlight_rows={8}, font_size=8.0
    )

    add_heading_bar(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    add_body(
        doc,
        f"Our Base Case DCF links explicit 5-year Unlevered Free Cash Flow (FY2027E–FY2031E) directly to our integrated 3-statement model with Stock-Based Compensation strictly expensed as a real economic cost. Discounting mid-year UFCFs (t = 0.5..4.5) at 9.40% WACC generates $13,791M of explicit PV. Applying a 2.50% perpetuity terminal growth rate (strictly below WACC and <=3.5% nominal GDP) discounted consistently at mid-year (t = 4.5) yields $45,840M PV of Terminal Value ({tv_pct*100:.1f}% of $59,631M Enterprise Value). Terminal value exceeds the 50%–70% mature-company diagnostic benchmark strictly because NIKE's FY2027E–FY2028E turnaround trough depresses early-year cash flows; we retain unmanipulated WACC and g assumptions and cross-check via a 12.5x FY2031E Exit EV/EBITDA multiple (discounted strictly at end-of-year t = 5.0), which implies $44.20/share vs. ${dcf_pgr:.2f}/share on Perpetuity Growth."
    )

    # Explicit UFCF & Bridge Table
    dcf_hdr = ["DCF Unlevered Free Cash Flow ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    dcf_rows = [
        ["Revenues"] + [fmt_m(ws_dcf.cell(24, c).value) for c in range(3, 8)],
        ["GAAP Operating Income (EBIT, SBC Expensed)"] + [fmt_m(ws_dcf.cell(25, c).value) for c in range(3, 8)],
        ["Less: Cash Taxes on EBIT"] + [fmt_m(ws_dcf.cell(28, c).value) for c in range(3, 8)],
        ["NOPAT (EBIAT)"] + [fmt_m(ws_dcf.cell(29, c).value) for c in range(3, 8)],
        ["Plus: Depreciation & Amortization"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 8)],
        ["Less: Capital Expenditures"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(3, 8)],
        ["Less: Change in Net Working Capital (-ΔNWC)"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(3, 8)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(33, c).value) for c in range(3, 8)],
        ["Mid-Year Discount Factor (9.40% WACC)"] + [f"{float(ws_dcf.cell(36, c).value):.4f}" for c in range(3, 8)],
        ["Present Value of Explicit UFCF"] + [fmt_m(ws_dcf.cell(37, c).value) for c in range(3, 8)],
    ]
    add_styled_table(
        doc, dcf_hdr, dcf_rows,
        title="Table 4 — Base Case 5-Year Explicit UFCF Schedule (FY2027E–FY2031E)",
        source="DCF tab (`NKE_Financial_Model_2026-11-30.xlsx`) [ASSUMPTION].",
        bold_rows={3, 7, 9}, highlight_rows={7, 9}, font_size=8.0
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 20 — Base Case DCF Enterprise-to-Equity Value Bridge ($B)", "DCF tab (WACC 9.40%, g 2.50%, Q1 FY2027 BS bridge) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — Live-Formula 5×5 DCF Sensitivity Heatmap: WACC vs. Terminal Growth ($/share)", "DCF tab (`DCF!C58:G62` live SUMPRODUCT matrix) [ASSUMPTION].")

    # Sensitivity Table in DOCX
    s_hdr = ["WACC \\ Terminal g"] + [f"{float(ws_dcf.cell(57, c).value)*100:.2f}%" for c in range(3, 8)]
    s_rows = []
    for r in range(58, 63):
        s_rows.append([f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%"] + [f"${float(ws_dcf.cell(r, c).value):.2f}" for c in range(3, 8)])
    add_styled_table(
        doc, s_hdr, s_rows,
        title="Table 5 — DCF Implied Share Price Sensitivity Matrix (WACC vs. Terminal Growth Rate g)",
        source="DCF tab (`NKE_Financial_Model_2026-11-30.xlsx`). Center cell ($39.67) ties 0.00 to Base DCF.",
        bold_rows={2}, highlight_rows={2}, font_size=8.2
    )

    add_heading_bar(doc, "4.3 Comparable Company Analysis & Precedent M&A Cross-Check", level=2)
    add_body(
        doc,
        "We compare NIKE against 9 publicly traded global athletic footwear and sportswear peers normalized to USD Millions at November 27, 2026 spot FX. Skechers U.S.A. (SKX) is excluded from public trading comps following its ~$9.4B take-private acquisition by 3G Capital completed September 12, 2025 (used solely as a 0%-weighted Precedent M&A cross-check at ~11.0x LTM EBITDA), and PUMA SE (PUM.DE) is excluded due to negative LTM EBITDA (-€23M). Across the 9 peers, median LTM EV/EBITDA is 12.9x (25th–75th: 8.2x–13.8x) and median Forward P/E is 14.8x (25th–75th: 12.7x–19.1x). Applying peer multiples to NIKE's normalized recovery earnings (average FY2028E–FY2029E EBITDA of $4,288M and GAAP EPS of $1.90) yields $37.55/share on EV/EBITDA and $28.11/share on Forward P/E."
    )

    comp_hdr = ["Company (Ticker)", "Mkt Cap", "EV ($M)", "LTM Rev", "Rev Gr.", "GM %", "EBITDA %", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(5, 14)) + [15, 16, 17, 18, 19, 21]:
        lbl = str(ws_comp.cell(r, 1).value)
        is_stat = r in (15, 16, 17, 18, 19)
        comp_rows.append([
            lbl,
            "—" if is_stat else fmt_m(ws_comp.cell(r, 3).value),
            "—" if is_stat else fmt_m(ws_comp.cell(r, 6).value),
            "—" if is_stat else fmt_m(ws_comp.cell(r, 7).value),
            fmt_pct(ws_comp.cell(r, 8).value),
            fmt_pct(ws_comp.cell(r, 9).value),
            fmt_pct(ws_comp.cell(r, 11).value),
            f"{float(ws_comp.cell(r, 12).value):.2f}x",
            fmt_x(ws_comp.cell(r, 13).value),
            fmt_x(ws_comp.cell(r, 14).value),
        ])
    add_styled_table(
        doc, comp_hdr, comp_rows,
        title="Table 6 — Global Sportswear & Footwear Comparable Companies (USD Millions, Nov 27, 2026)",
        source="Comparable Companies tab (`NKE_Financial_Model_2026-11-30.xlsx`); Yahoo Finance & SEC filings.",
        bold_rows={9, 10, 11, 12, 13, 14}, highlight_rows={11, 14}, font_size=7.4
    )

    add_chart(doc, "chart_20_peer_ebitda_and_pe_multiples.png", "Figure 22 — Global Peer Valuation Multiples: EV/LTM EBITDA & Forward P/E", "Comparable Companies tab; Yahoo Finance as of Nov 27, 2026.")
    add_chart(doc, "chart_21_comps_growth_vs_ev_ebitda.png", "Figure 23 — Profitability vs. Valuation Multiple: LTM EBITDA Margin vs. EV/EBITDA", "Comparable Companies tab; Yahoo Finance as of Nov 27, 2026.")

    add_heading_bar(doc, "4.4 Valuation Summary, Football Field & Upcoming Catalysts", level=2)
    val_hdr = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted ($)"]
    val_rows = []
    for r in range(16, 22):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_eps(ws_val.cell(r, 2).value),
            fmt_eps(ws_val.cell(r, 3).value),
            fmt_eps(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_eps(ws_val.cell(r, 6).value),
        ])
    add_styled_table(
        doc, val_hdr, val_rows,
        title="Table 7 — Multi-Methodology Valuation Reconciliation & 12-Month Price Target ($38.00 Rounded)",
        source="Valuation Summary tab (`NKE_Financial_Model_2026-11-30.xlsx`). Rating: Hold (+1.8% Price / +6.2% Total Return).",
        bold_rows={5}, highlight_rows={5}, font_size=8.0
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 24 — NIKE, Inc. (NKE) Valuation Football Field vs. $37.32 Spot & $38.00 Target", "Valuation Summary tab (`NKE_Financial_Model_2026-11-30.xlsx`); Yahoo Finance (Nov 27, 2026).")

    add_body(doc, "**Key 12-Month Catalysts:** (1) Q2 FY2027 earnings release (late December 2026) — first full quarter under CFO Dave Denton testing holiday full-price Digital sell-through and NA wholesale continuity; (2) USTR Section 301 final tariff determinations on Vietnam and Indonesia (Q1–Q2 CY2027); (3) March 27, 2027 $1.0B senior note maturity management and Moody's A2 rating review; and (4) Q4 FY2027 results & initial FY2028 guidance (June 2027) testing whether top-line contraction moderates toward flat.")

    # =========================================================================
    # APPENDICES A, B & C (EXTENDED TABLES, HYPERLINKED SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A — EXTENDED 10-YEAR FINANCIAL MODEL STATEMENTS", level=1)

    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_hdr = ["Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_app_rows = [
        ["Revenues"] + [fmt_m(ws_is.cell(4, c).value) for c in ann_cols],
        ["Cost of sales"] + [fmt_m(ws_is.cell(6, c).value) for c in ann_cols],
        ["Gross profit"] + [fmt_m(ws_is.cell(7, c).value) for c in ann_cols],
        ["  Gross margin (%)"] + [fmt_pct(ws_is.cell(8, c).value) for c in ann_cols],
        ["Demand creation expense"] + [fmt_m(ws_is.cell(9, c).value) for c in ann_cols],
        ["Operating overhead expense"] + [fmt_m(ws_is.cell(11, c).value) for c in ann_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(14, c).value) for c in ann_cols],
        ["  Operating margin (%)"] + [fmt_pct(ws_is.cell(15, c).value) for c in ann_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(21, c).value) for c in ann_cols],
        ["Diluted EPS (GAAP, $)"] + [fmt_eps(ws_is.cell(26, c).value) for c in ann_cols],
        ["Adjusted Diluted EPS (ex-PACE)"] + [fmt_eps(ws_is.cell(37, c).value) for c in ann_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(31, c).value) for c in ann_cols],
        ["Stock-Based Comp (Memo)"] + [fmt_m(ws_is.cell(33, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdr, is_app_rows,
        title="Table A1 — Consolidated Income Statement (FY2022A–FY2031E, Base Case)",
        source="Income Statement tab (`NKE_Financial_Model_2026-11-30.xlsx`); SEC Forms 10-K.",
        bold_rows={0, 2, 6, 8, 9, 11}, highlight_rows={6, 8}, font_size=6.8
    )

    bs_hdr = ["Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_app_rows = [
        ["Cash & equivalents"] + [fmt_m(ws_bs.cell(5, c).value) for c in ann_cols],
        ["Short-term investments"] + [fmt_m(ws_bs.cell(6, c).value) for c in ann_cols],
        ["Accounts receivable, net"] + [fmt_m(ws_bs.cell(7, c).value) for c in ann_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in ann_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in ann_cols],
        ["PP&E, net"] + [fmt_m(ws_bs.cell(11, c).value) for c in ann_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(16, c).value) for c in ann_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(24, c).value) for c in ann_cols],
        ["Total Gross Debt (ex-Leases)"] + [fmt_m(ws_bs.cell(37, c).value) for c in ann_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(28, c).value) for c in ann_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(32, c).value) for c in ann_cols],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(39, c).value) for c in ann_cols],
        ["Balance Check (Must = 0)"] + [f"{float(ws_bs.cell(34, c).value or 0):.2f}" for c in ann_cols],
    ]
    add_styled_table(
        doc, bs_hdr, bs_app_rows,
        title="Table A2 — Consolidated Balance Sheet Summary (FY2022A–FY2031E, Base Case)",
        source="Balance Sheet tab (`NKE_Financial_Model_2026-11-30.xlsx`); SEC Forms 10-K.",
        bold_rows={4, 6, 8, 10, 12}, highlight_rows={6, 10}, font_size=6.8
    )

    cf_hdr = ["Cash Flow Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_app_rows = [
        ["Net income"] + [fmt_m(ws_cf.cell(5, c).value) for c in ann_cols],
        ["Depreciation & amortization"] + [fmt_m(ws_cf.cell(6, c).value) for c in ann_cols],
        ["Stock-based compensation"] + [fmt_m(ws_cf.cell(7, c).value) for c in ann_cols],
        ["Working capital & other non-cash"] + [fmt_m(sum(float(ws_cf.cell(r, c).value or 0) for r in (8, 9, 10, 11))) for c in ann_cols],
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(12, c).value) for c in ann_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(16, c).value) for c in ann_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(31, c).value) for c in ann_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(22, c).value) for c in ann_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(21, c).value) for c in ann_cols],
        ["Dividend Coverage (FCF / Div)"] + [f"{float(ws_cf.cell(34, c).value):.2f}x" for c in ann_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(27, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, cf_hdr, cf_app_rows,
        title="Table A3 — Consolidated Cash Flow & Free Cash Flow Summary (FY2022A–FY2031E, Base Case)",
        source="Cash Flow Statement tab (`NKE_Financial_Model_2026-11-30.xlsx`); SEC Forms 10-K.",
        bold_rows={4, 6, 9, 10}, highlight_rows={6, 10}, font_size=6.8
    )

    # Appendix B: Clickable Hyperlinked Data Sources
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX B — DATA SOURCES & REFERENCES", level=1)
    sources = [
        ("NIKE, Inc. FY2026 Form 10-K (Period Ended May 31, 2026; Filed July 15, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000084/nke-20260531.htm"),
        ("NIKE, Inc. Q1 FY2027 Form 10-Q (Period Ended August 31, 2026; Filed October 2, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000187/nke-20260831.htm"),
        ("NIKE, Inc. 2026 Definitive Proxy Statement (DEF 14A; Filed July 15, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000086/nke-20260715.htm"),
        ("NIKE, Inc. Form 8-K Exhibit 99.1 — Investor Day 2026 'Full Stride Ahead' & FY2031 Framework (Filed November 17, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000207/q2fy27exhibit991investorday.htm"),
        ("NIKE, Inc. Form 8-K Exhibit 99.1 — Q1 FY2027 Earnings Release & PACE Restructuring (Filed October 1, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000184/q1fy27exhibit991er.htm"),
        ("NIKE, Inc. Form 8-K Exhibit 99.1 — Q4 & FY2026 Earnings Release & IEEPA Tariff Recovery (Filed June 30, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000076/q4fy26exhibit991er.htm"),
        ("NIKE, Inc. Form 8-K Exhibit 99.1 — Planned CFO Transition: David M. Denton (Filed June 23, 2026)", "https://www.sec.gov/Archives/edgar/data/320187/000032018726000070/pressrelease062326.htm"),
        ("SEC EDGAR Company Filings Portal — NIKE, Inc. (CIK 0000320187)", "https://www.sec.gov/edgar/browse/?CIK=0000320187"),
        ("Skechers U.S.A. / 3G Capital Acquisition Completion Press Release (September 12, 2025)", "https://about.skechers.com/press-release/3g-capital-completes-acquisition-of-skechers"),
        ("Yahoo Finance Market Data & Global Peer Feeds (Prices, Beta, ^TNX 10Y Treasury, FX — As of November 27, 2026)", "https://finance.yahoo.com/quote/NKE/"),
    ]
    for title, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading_bar(doc, "APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    add_body(
        doc,
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been independently verified, approved, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions prior to full human analyst verification."
    )
    add_body(
        doc,
        "**Not Investment Advice:** This research draft is provided strictly for informational and internal analytical review purposes. Nothing contained herein constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult qualified financial advisors before making investment decisions."
    )
    add_body(
        doc,
        "**Data Sources, Assumptions & Accounting Methodology:** Historical financial statements, segment breakdowns, debt schedules, and governance disclosures are extracted directly from NIKE, Inc. SEC EDGAR filings (FY2022–FY2026 Form 10-Ks, Q1 FY2027 Form 10-Q, 2026 DEF 14A, and 2026 Forms 8-K). Market prices, peer multiples, risk-free rates, and FX rates reflect Yahoo Finance market close data as of November 27, 2026. All forward projections (FY2027E–FY2031E), scenario probabilities, WACC parameters, and target multiples represent illustrative analyst estimates tagged [ASSUMPTION] subject to human review. Stock-Based Compensation is strictly expensed in GAAP Operating Income and DCF Unlevered Free Cash Flow; GAAP and Non-GAAP metrics (Adjusted Operating Margin and Adjusted EPS excluding PACE restructuring charges) are explicitly separated and reconciled."
    )
    add_body(
        doc,
        "**Rating Scale Definition:** Standardized 12-month expected price return thresholds — Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%)."
    )

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Staging Date", "November 30, 2026 (Market Anchor: November 27, 2026)"],
        ["Document Status", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
    ]
    add_styled_table(doc, ["Review Field", "Status / Placeholder"], sign_rows, font_size=8.5, bold_rows={3})

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
