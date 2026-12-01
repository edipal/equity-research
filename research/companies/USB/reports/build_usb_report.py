#!/usr/bin/env python3
"""
Task 5: Assemble Institutional-Grade Initiating Coverage Report (.docx)
for U.S. Bancorp (NYSE: USB, CIK: 0000036104)
Report Date: 2026-11-30 | Market Close Anchor: 2026-11-30 ($58.68/sh)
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

REPO = Path("/home/antigravity/edipal/equity-research")
DATA = REPO / "research/companies/USB/data"
REPORTS = REPO / "research/companies/USB/reports"
CHARTS = REPORTS / "charts"
MODEL_PATH = REPO / "research/companies/USB/models/USB_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = REPORTS / "USB_Research_Document_2026-11-30.md"
OUT_DOCX = REPORTS / "USB_Initiation_Report_2026-11-30.docx"

HEX_NAVY = "1F4E79"
HEX_SUBHDR = "D9E1F2"
HEX_ZEBRA = "F5F7FA"
HEX_HIGHLIGHT = "BDD7EE"
HEX_BORDER = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x1E, 0x71, 0x45)
RGB_RED = RGBColor(0xB0, 0x00, 0x20)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color: str = HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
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
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instr_text: str):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {instr_text} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_styled_text(p, text: str, base_size: float = 9.5, base_color=RGB_DARK):
    """Parse **bold** and *italic* cleanly without leaving raw markdown tokens."""
    # Remove any backticks cleanly
    clean = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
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
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_h1(doc, title: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h2(doc, title: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.0)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h3(doc, title: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return p


def add_para(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_text(p, text, base_size=size)
    return p


def add_bullet(doc, lead: str, body: str, marker: str = "■ ", size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    rm = p.add_run(marker)
    rm.font.name = "Calibri"; rm.font.size = Pt(size); rm.font.bold = True; rm.font.color.rgb = RGB_NAVY
    if lead:
        rl = p.add_run(lead + " ")
        rl.font.name = "Calibri"; rl.font.size = Pt(size); rl.font.bold = True; rl.font.color.rgb = RGB_NAVY
    add_styled_text(p, body, base_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.italic = True; rs.font.color.rgb = RGB_MUTED


def add_data_table(doc, headers: list[str], rows: list[list[str]], *,
                   col_widths: list[float] | None = None,
                   bold_rows: set[int] | None = None,
                   highlight_rows: set[int] | None = None,
                   font_size: float = 8.0,
                   source: str | None = None):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_bold = i in bold_rows or is_hl
        bg = HEX_HIGHLIGHT if is_hl else (HEX_ZEBRA if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bold; r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = RGB_MUTED
    return tbl


def parse_research_sections(md_text: str) -> dict[str, list[str]]:
    """Split Task 1 Research Document into sections by ## N. HEADING."""
    sections = {}
    cur = None
    for ln in md_text.splitlines():
        m = re.match(r"^##\s+(\d+\.\s+.+)$", ln.strip())
        if m:
            cur = m.group(1).strip()
            sections[cur] = []
        elif cur is not None:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str]):
    """Convert clean markdown prose, subheadings, bullets, and tables to native Word objects (zero raw tokens)."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_h3(doc, ln[4:].strip())
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            hl_rows = set()
            while i < n and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**U.S. Bancorp**" in c or "**Peer Median**" in c for c in raw_cells):
                    hl_rows.add(len(trows))
                trows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells])
                i += 1
            add_data_table(doc, hdrs, trows, highlight_rows=hl_rows, font_size=7.4)
            continue
        # Bullet or numbered list
        m_b = re.match(r"^[-*]\s+\*\*([^*]+)\*\*\s*(.*)$", ln)
        if m_b:
            add_bullet(doc, m_b.group(1), m_b.group(2))
            i += 1
            continue
        m_b2 = re.match(r"^[-*]\s+(.+)$", ln)
        if m_b2:
            add_bullet(doc, "", m_b2.group(1), marker="• ")
            i += 1
            continue
        m_n = re.match(r"^(\d+\.)\s+\*\*([^*]+)\*\*\s*(.*)$", ln)
        if m_n:
            add_bullet(doc, f"{m_n.group(1)} {m_n.group(2)}", m_n.group(3), marker="")
            i += 1
            continue
        # Plain paragraph
        add_para(doc, ln)
        i += 1


def build_report():
    summ = json.loads((DATA / "model_summary.json").read_text())
    peers = json.loads((DATA / "peer_comps_final.json").read_text())
    per = summ["periods"]
    bb = summ["bear_bull"]
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    res_sections = parse_research_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    doc = Document()
    # Page setup: Letter, 0.75" margins (usable width = 7.0"; charts capped <= 6.0" per skill rule)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = False

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Running Header & Footer (Draft Banner + Dynamic Page X of Y)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("U.S. BANCORP (NYSE: USB) | INITIATING COVERAGE — DRAFT (2026-11-30)")
    hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = RGB_MUTED

    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = RGB_MUTED
    r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = RGB_MUTED
    add_field(r_pg, "PAGE")
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = RGB_MUTED
    r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = RGB_MUTED
    add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, "FFF2CC")
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.bold = True; br.font.color.rgb = RGB_RED

    # Header Banner + Rating Box (2 columns)
    h_tbl = doc.add_table(rows=1, cols=2)
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = h_tbl.rows[0].cells
    c_left.width = Inches(4.55); c_right.width = Inches(2.45)
    shade_cell(c_left, HEX_NAVY); shade_cell(c_right, HEX_SUBHDR)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=60, bottom=60, left=90, right=90)

    pl1 = c_left.paragraphs[0]
    pl1.paragraph_format.space_before = Pt(0); pl1.paragraph_format.space_after = Pt(2)
    r_ic = pl1.add_run("INITIATING COVERAGE   |   U.S. SUPER-REGIONAL BANKS")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(9.0); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pl2 = c_left.add_paragraph()
    pl2.paragraph_format.space_before = Pt(0); pl2.paragraph_format.space_after = Pt(2)
    r_co = pl2.add_run("U.S. Bancorp (NYSE: USB)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(18.0); r_co.font.bold = True; r_co.font.color.rgb = RGB_WHITE

    pl3 = c_left.add_paragraph()
    pl3.paragraph_format.space_before = Pt(0); pl3.paragraph_format.space_after = Pt(2)
    r_hl = pl3.add_run("Premier 44%-Fee Super-Regional Engine Priced at a Spread-Lender Multiple; Initiate BUY")
    r_hl.font.name = "Calibri"; r_hl.font.size = Pt(9.5); r_hl.font.italic = True; r_hl.font.color.rgb = RGB_WHITE

    pl4 = c_left.add_paragraph()
    pl4.paragraph_format.space_before = Pt(4); pl4.paragraph_format.space_after = Pt(0)
    r_an = pl4.add_run("Report Date: November 30, 2026  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
    r_an.font.name = "Calibri"; r_an.font.size = Pt(8.0); r_an.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Right Rating Box
    pr1 = c_right.paragraphs[0]; pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_before = Pt(0); pr1.paragraph_format.space_after = Pt(2)
    r_rat = pr1.add_run("RATING: BUY")
    r_rat.font.name = "Calibri"; r_rat.font.size = Pt(14.0); r_rat.font.bold = True; r_rat.font.color.rgb = RGB_GREEN

    kv_lines = [
        ("12-Month Price Target:", "$71.00 (Raw $70.83)"),
        ("Current Price (11/30/26):", "$58.68"),
        ("Implied 12M Upside:", "+21.0% (+24.8% Tot. Ret.)"),
        ("52-Week Range:", "$48.74 – $66.08"),
        ("Market Cap / Shares:", "$91.5B / 1,560.0M"),
        ("Q326 P/TBV / ROTCE:", "2.00x / 18.5%"),
        ("Annual Div. / Yield:", "$2.16 / 3.7% (FY27E: 3.8%)"),
    ]
    for k, v in kv_lines:
        pk = c_right.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(1.2)
        rk = pk.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.bold = True; rk.font.color.rgb = RGB_NAVY
        rv = pk.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.bold = ("Target" in k or "Upside" in k); rv.font.color.rgb = RGB_DARK

    # Page 1 Investment Bullets (4 crisp quantified bullets)
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(4); p_sp.paragraph_format.space_after = Pt(2)
    r_th = p_sp.add_run("INVESTMENT SUMMARY & KEY CALLS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(10.0); r_th.font.bold = True; r_th.font.color.rgb = RGB_NAVY

    add_bullet(doc, "Unmatched 44% Capital-Light Fee Moat Priced at a Discount:",
               "We initiate coverage on U.S. Bancorp (NYSE: USB) with a BUY rating and a $71.00 12-Month Target Price (+21.0% price upside; +24.8% total return incl. 3.8% FY27E dividend yield). Despite generating 18.5% Q3 2026 ROTCE (+450 bps above the 14.0% 11-bank peer median) and a top-quartile 55.9% efficiency ratio, USB trades at just 9.9x FY27E GAAP EPS ($5.92) and 2.00x Q3 2026 TBVPS ($29.34).", size=8.2)
    add_bullet(doc, "CEO Gunjan Kedia's Execution & BTIG Catalyst:",
               "Since succeeding Andy Cecere in April 2025 (Chair April 2026), CEO Kedia delivered all September 2024 Investor Day medium-term targets ahead of plan and closed the capital-light $1.0B BTIG acquisition on June 1, 2026 (-12 bps CET1). BTIG added $226M of Q3 2026 fee revenue (+69.3% YoY Capital Markets), generated 350+ two-way referrals in four months, and lifts FY26E revenue growth to +8.2% YoY (within 8%–9% guidance).", size=8.2)
    add_bullet(doc, "NIM Inflection, Credit Discipline & Capital Return Acceleration:",
               "Fixed-asset repricing lifted FTE NIM +9 bps YoY to 2.84% in 3Q26 (modeled to 2.90% in FY27E and 2.96% by FY29E). Credit remains pristine (0.51% NCO ratio, 0.32% NPAs, CRE Office down to ~0.9% of loans with ~9% ACL). With Standardized CET1 rebuilt to 10.8% (vs. 7.1% min; 2.6% SCB frozen to Oct 2027) and AOCI pulling steadily to par, we model $40.1B in cumulative FY27E–FY31E distributable equity cash flow (~44% of market cap).", size=8.2)
    add_bullet(doc, "100% Equity-Level Bank Valuation Converges Tightly Around $71/sh:",
               "Avoiding invalid industrial EV/EBITDA and corporate WACC, our equity-level framework (Ke = 9.95%, g = 2.75%) triangulates 40% Excess-Capital DDM ($70.74; Exit P/E cross-check $70.19), 30% Residual Income ($69.71), 15% Justified P/TBV vs. ROTCE ($77.80 at 2.28x FY27E TBVPS $34.09), and 15% Forward P/E ($66.34 at 11.2x), yielding $70.83 raw ($71.00 rounded; Prob-Weighted $70.42; Bear $44.99 / Bull $94.60).", size=8.2)

    # Figure 1 on Page 1 (compact 5.05" width so entire 12-row tear sheet table fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: U.S. Bancorp 3-Year Relative Performance & 12-Month Share Price vs. $71.00 Target",
              "Yahoo Finance Market Data (2026-11-30), Analyst Model Estimates [ASSUMPTION]", width_in=5.05)

    # Page 1 Financial Summary Table (FY23A-FY28E)
    p1_yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    p1_rows = [
        ["Total Net Revenue (FTE, $M)"] + [f"${per[y]['rev_fte']:,.0f}" for y in p1_yrs],
        ["Net Interest Margin (FTE, %)"] + [f"{per[y]['nim']*100:.2f}%" for y in p1_yrs],
        ["Noninterest Fee Mix (%)"] + [f"{per[y]['fee_mix']*100:.1f}%" for y in p1_yrs],
        ["Efficiency Ratio (GAAP, %)"] + [f"{per[y]['eff_ratio']*100:.1f}%" for y in p1_yrs],
        ["GAAP Net Income to Common ($M)"] + [f"${per[y]['ni_common']:,.0f}" for y in p1_yrs],
        ["GAAP Diluted EPS ($/sh)"] + [f"${per[y]['eps']:.2f}" for y in p1_yrs],
        ["Dividends Per Share ($/sh)"] + [f"${per[y]['dps']:.2f}" for y in p1_yrs],
        ["ROTCE (%)"] + [f"{per[y]['rotce']*100:.1f}%" for y in p1_yrs],
        ["TBVPS ($/sh)"] + [f"${per[y]['tbvps']:.2f}" for y in p1_yrs],
        ["CET1 (Cat III / Cat II incl. AOCI)"] + [f"{per[y]['cet1']*100:.1f}% / {per[y]['cat2_cet1']*100:.1f}%" for y in p1_yrs],
        ["Implied P/E (at $58.68 Spot)"] + [f"{58.68/per[y]['eps']:.1f}x" for y in p1_yrs],
        ["Implied P/TBV (at $58.68 Spot)"] + [f"{58.68/per[y]['tbvps']:.2f}x" for y in p1_yrs],
    ]
    p1_tbl = add_data_table(doc, ["Summary Financial & Valuation Metrics"] + p1_yrs, p1_rows,
                            col_widths=[2.26, 0.79, 0.79, 0.79, 0.79, 0.79, 0.79],
                            bold_rows={0, 4, 5, 7, 8}, highlight_rows={5, 7}, font_size=7.4,
                            source="USB FY2025 10-K/AR, Q3 2026 Form 10-Q, Analyst Estimates [ASSUMPTION] (SBC Strictly Expensed)")
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=42, right=42)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"; toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    add_para(doc, "Report Navigation Guide: Section 1 presents our 5-pillar BUY investment thesis, disconfirming evidence, and 10 institutional risk factors. Section 2 provides full Company 101 fundamentals (business model, 160-year history, Chair & CEO Gunjan Kedia leadership team, products, interconnected go-to-market, industry structure, 12-bank competitive landscape, and TAM). Section 3 details our integrated 10-tab Bank 3-Statement + Regulatory Capital Model (FY2023A–FY2031E) and Bear/Base/Bull scenarios. Section 4 presents our 100% equity-level bank valuation (Ke = 9.95%, Excess-Capital DDM, Residual Income, 11-bank Justified P/TBV vs. ROTCE regression, and Forward P/E), followed by Extended Model Schedules (Appendix A), Clickable Primary Data Sources (Appendix B), and Mandatory Draft Disclosures & Analyst Sign-Off (Appendix C).", size=9.0)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT")

    add_h2(doc, "1.1 Five-Pillar Investment Thesis (BUY | 12M Target: $71.00 | +21.0% Upside)")
    add_para(doc, "U.S. Bancorp (NYSE: USB) represents a rare institutional mispricing in U.S. large-cap banking: investors continue to value the nation's #1 super-regional universal bank at a conventional spread-lender multiple (9.9x FY2027E GAAP EPS of $5.92 and 2.00x Q3 2026 TBVPS of $29.34), effectively ignoring a 44% capital-light fee ecosystem—spanning Elavon Merchant Processing, Corporate Payments & Treasury Management, ~$13 trillion in Global Corporate Trust & Fund Services, and an expanded $2.5B-run-rate Global Capital Markets platform via BTIG—that consistently generates high-teens ROTCE (~18.5%–19.1%), roughly +450 to +510 bps above the 14.0% 11-bank peer median.")

    pillars = [
        ("Pillar 1 — Premier Capital-Light Fee Moat (>43%–45% Revenue Mix):",
         "In Q3 2026, total fee revenue surged +14.9% YoY (+7.6% ex-BTIG) to $3,545M (44.1% of FTE net revenue), led by Trust & Investment Management (+9.9% YoY to $802M across ~$13T AUC/A), Corporate Payments & Treasury Management (+12.3% YoY to $457M), Investment Products (+19.6% YoY), and Capital Markets (+69.3% YoY to $640M). We project Noninterest Income expanding from $11.89B (FY25A) to $13.23B (FY26E), $14.47B (FY27E), and $17.88B (FY31E, 45.3% fee mix)."),
        ("Pillar 2 — Fixed-Asset Repricing & NIM Inflection Toward ~3.00%:",
         "USB's FTE Net Interest Margin inflected decisively from its 2.70% FY24A trough to 2.75% (3Q25), 2.79% (2Q26), and 2.84% (3Q26) as maturing 2020–2022 securities and fixed-rate loans reprice +150 to +250 bps higher into a 4.92% 10-year Treasury curve while total deposit costs fell -17 bps YoY to 1.88%. Our Base Case models FTE NIM rising conservatively to 2.82% (FY26E), 2.90% (FY27E), and 2.96% steady-state (FY29E–FY31E), expanding FTE NII from $16.77B (FY25A) to $21.61B (FY31E)."),
        ("Pillar 3 — Sustained Positive Operating Leverage & High-Teens ROTCE:",
         "Under Chair & CEO Gunjan Kedia, USB delivered nine consecutive quarters of expense discipline through YE2025 and +240 bps YoY positive operating leverage in 3Q26 (+440 bps ex-BTIG), driving GAAP efficiency ratio down -130 bps YoY to 55.9% (54.8% ex-BTIG). Even while funding $2.5B+ annual technology/AI spend and full-year BTIG costs, we model efficiency holding tightly at 55.8%–56.5% through FY31E, supporting 18.5%–19.1% ROTCE over FY26E–FY29E."),
        ("Pillar 4 — BTIG Cross-Sell Flywheel & Payments Transformation:",
         "Closed June 1, 2026 for ~$725M initial consideration ($395M cash + 6.6M shares; -12 bps CET1 impact; up to $275M earnout), BTIG immediately added $226M of Q3 2026 fee revenue and generated 350+ two-way client referrals across 51,000 combined USB/BTIG corporate and institutional relationships in its first four months. Paired with Mark Runkel's Payments Transformation (Business Essentials SMB cards, Elavon ISV expansion, USBDC stablecoin pilot), USB has multi-year capital-light organic runway."),
        ("Pillar 5 — Post-Union Bank Capital Rebuild Complete -> $40B+ Capital Return Engine:",
         "USB rebuilt Standardized CET1 by +230 bps from 8.5% (1Q23) to 10.8% (3Q26), sitting +370 bps above its 7.1% regulatory minimum (4.5% base + 2.6% SCB frozen until Oct 1, 2027; 2026 DFAST implied 2.5% floor). As -$9.46B AOCI pulls steadily to par (~$1.1B/yr), pro forma Category II CET1 climbs from 9.1% (3Q26) past 9.6% (FY27E) and 10.2% (FY29E), supporting a 3.8% forward dividend yield ($2.22 FY27E DPS) and $22.7B of cumulative FY27E–FY31E share buybacks ($40.1B total distributable equity cash flow = 44% of market cap)."),
    ]
    for ld, bd in pillars:
        add_bullet(doc, ld, bd)

    add_h2(doc, "1.2 Disconfirming Evidence & Thesis-Break Triggers")
    add_para(doc, "Analytical objectivity requires monitoring specific conditions that would invalidate our BUY thesis: (1) A sustained 5Y–10Y Treasury yield spike >5.5% pushing Category II pro forma CET1 below 8.5% and halting FY2027 buybacks; (2) Deposit beta escalation stalling FTE NIM below 2.78% for two consecutive quarters; (3) Credit loss overshoot pushing total NCOs above 0.75% (vs. 0.51% in 3Q26) or credit card NCOs above 4.75%; (4) Efficiency ratio drifting back above 59%–60% due to BTIG margin drag or compliance costs; or (5) Risk governance disruption following the October 23, 2026 departure of CRO Jodi Richard.")

    # Include Section 9 Risk Assessment cleanly here
    add_h2(doc, "1.3 Comprehensive Risk Assessment (10 Risks Across Four Categories)")
    if "9. RISK ASSESSMENT" in res_sections:
        render_md_lines(doc, res_sections["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 RESEARCH + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101: BUSINESS MODEL, LEADERSHIP, INDUSTRY & COMPETITIVE MOAT")

    sec_order = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Scale Profile", None),
        ("2. COMPANY HISTORY", "2.2 Corporate Lineage & Strategic Transformation", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Executive Leadership & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Services & Revenue Engines",
         [("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Operating Revenue by Business Line Segment (Stacked Area, FY23A–FY31E)", "USB FY2025 AR Note 23, Q3 2026 10-Q, Analyst Model [ASSUMPTION]"),
          ("chart_07_capital_markets_btig_growth.png", "Figure 7: Global Capital Markets Secular Expansion & BTIG Acquisition Impact", "USB Nov 6, 2026 Investor Presentation (Form 8-K, Slides 6 & 8)"),
          ("chart_08_payments_transformation_trend.png", "Figure 8: Payments Transformation — Corporate Payments Acceleration & Segment Growth", "USB Q3 2026 Earnings Presentation Slide 8, Analyst Model [ASSUMPTION]")]),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Distribution & Interconnected Go-to-Market",
         [("chart_04_cre_geographic_footprint.png", "Figure 4: U.S. Geographic CRE Footprint & Property-Type Diversification", "USB FY2025 AR Table 11, Q3 2026 Presentation Slide 27"),
          ("chart_10_funding_mix_and_deposit_cost.png", "Figure 10: Deposit Franchise Stability & Funding Cost Trajectory (3Q25–3Q26)", "USB Q3 2026 Earnings Presentation Slide 12")]),
        ("6. INDUSTRY OVERVIEW", "2.6 U.S. Commercial Banking Industry Overview", None),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Economic Moat Assessment", None),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Addressable Market Opportunity (TAM)", None),
    ]
    for key, heading, charts_after in sec_order:
        add_h2(doc, heading)
        if key in res_sections:
            render_md_lines(doc, res_sections[key])
        if charts_after:
            for cf, cap, src in charts_after:
                add_chart(doc, cf, cap, src, width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, MODEL ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Inflection & FY2026E Guidance Alignment")
    add_para(doc, "U.S. Bancorp's financial trajectory from FY2023A through Q3 2026A captures a textbook post-merger turnaround. In FY2023A, merger integration expenses ($1,009M) and the FDIC special assessment ($734M) inflated GAAP Noninterest Expense to $18,873M (67.1% efficiency ratio) and depressed GAAP Diluted EPS to $3.27. Over FY2024A–FY2025A, management completed Union Bank synergy capture, stabilized operating costs ($17,188M in FY24A; $16,837M in FY25A), expanded Noninterest Income +12.0% cumulatively ($10.62B to $11.89B), and lifted GAAP Diluted EPS +41.3% to $4.62 (18.1% ROTCE). Momentum accelerated further in 9M 2026A: total FTE net revenue jumped +7.9% YoY to $22,970M (record $7,970M in Q3 2026), FTE NIM rose +9 bps YoY to 2.84%, and 9M26 GAAP Diluted EPS grew +15.8% YoY to $3.88 ($1.34 in Q3 2026; $1.41 adjusted ex-$101M Day-1 CECL small-business card acquisition provision).")
    add_para(doc, "Our FY2026E forecast anchors strictly on 9M 2026A actuals plus management's raised Q4/FY2026 guidance (Q3 2026 Presentation Slide 19): we project FY2026E FTE Net Revenue of $30,994M (+8.2% YoY vs. +8%–9% guidance), FTE NIM of 2.82%, Noninterest Expense of $17,751M (+5.4% YoY; +273 bps positive operating leverage vs. ~300 bps guidance; 57.3% efficiency ratio), Credit Provision of $2,318M (57 bps of average loans), and GAAP Diluted EPS of $5.28 (+14.3% YoY; 18.5% ROTCE) [ASSUMPTION].")

    add_chart(doc, "chart_02_total_revenue_trajectory.png",
              "Figure 2: Total Net Revenue (FTE) & Capital-Light Fee Mix Trajectory (FY23A–FY31E)",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)

    # Full Consolidated Bank Income Statement Table (FY23A-FY31E)
    add_h2(doc, "3.2 Consolidated Bank Income Statement Projections (FY2023A–FY2031E)")
    is_yrs = ["FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_hdrs = ["Income Statement ($M, except EPS)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Net Interest Income (GAAP)"] + [f"{per[y]['nii_gaap']:,.0f}" for y in is_yrs],
        ["Net Interest Income (FTE)"] + [f"{per[y]['nii_fte']:,.0f}" for y in is_yrs],
        ["Noninterest Income (GAAP)"] + [f"{per[y]['nonii']:,.0f}" for y in is_yrs],
        ["Total Net Revenue (FTE)"] + [f"{per[y]['rev_fte']:,.0f}" for y in is_yrs],
        ["Noninterest Expense (SBC Exp.)"] + [f"{per[y]['nie']:,.0f}" for y in is_yrs],
        ["Pre-Provision Net Revenue (PPNR)"] + [f"{per[y]['ppnr']:,.0f}" for y in is_yrs],
        ["Provision for Credit Losses"] + [f"{per[y]['prov']:,.0f}" for y in is_yrs],
        ["Net Income to U.S. Bancorp"] + [f"{per[y]['ni_usb']:,.0f}" for y in is_yrs],
        ["Net Income to Common (GAAP)"] + [f"{per[y]['ni_common']:,.0f}" for y in is_yrs],
        ["GAAP Diluted EPS ($/sh)"] + [f"${per[y]['eps']:.2f}" for y in is_yrs],
        ["Common DPS Declared ($/sh)"] + [f"${per[y]['dps']:.2f}" for y in is_yrs],
        ["Net Interest Margin (FTE, %)"] + [f"{per[y]['nim']*100:.2f}%" for y in is_yrs],
        ["Noninterest Fee Mix (%)"] + [f"{per[y]['fee_mix']*100:.1f}%" for y in is_yrs],
        ["Efficiency Ratio (GAAP, %)"] + [f"{per[y]['eff_ratio']*100:.1f}%" for y in is_yrs],
        ["ROAA (%)"] + [f"{per[y]['roaa']*100:.2f}%" for y in is_yrs],
        ["ROTCE (%)"] + [f"{per[y]['rotce']*100:.1f}%" for y in is_yrs],
    ]
    add_data_table(doc, is_hdrs, is_rows, bold_rows={3, 5, 8, 9, 13, 15}, highlight_rows={3, 8, 9, 15}, font_size=6.8,
                   source="USB_Financial_Model_2026-11-30.xlsx (Income Statement Tab); Historicals SEC 10-K/10-Q; Forecasts [ASSUMPTION]")

    add_chart(doc, "chart_05_nii_and_nim_trajectory.png",
              "Figure 5: Net Interest Income (FTE) & Net Interest Margin Inflection (FY23A–FY31E)",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_06_noninterest_fee_complex.png",
              "Figure 6: Four-Engine Noninterest Fee Complex Evolution (FY23A–FY31E)",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)

    add_h2(doc, "3.3 Explicit Base Case Projection Drivers & Operating Leverage")
    add_para(doc, "Our 5-year Base Case forecast (FY2027E–FY2031E [ASSUMPTION]) is calibrated strictly to U.S. Bancorp's Investor Day medium-term framework without aggressive margin heroics: (1) Average Loans grow +4.0%/yr (led by commercial C&I, small business, and prime cards), while Earning Assets grow +3.0%/yr as HTM securities runoff (-5%/yr) funds higher-yielding loan growth; (2) FTE NIM climbs steadily from 2.82% (FY26E) to 2.90% (FY27E), 2.94% (FY28E), and 2.96% steady-state (FY29E–FY31E); (3) Core ex-BTIG fee revenue compounds at +5.0%/yr (mid-single digits, led by Trust +6.3%, Corporate Payments +6.0%, and Capital Markets +6.8% plus two incremental quarters of BTIG in FY27E adding +$380M revenue / +$340M comp); (4) Noninterest Expense grows +4.4%/yr post-FY27E to sustain $2.5B+ tech/AI spend and Category II readiness, holding Efficiency Ratio steadily at 55.8%–56.5% (inside mid-to-high 50s target); (5) Provision normalizes at 56 bps of average loans (vs. 57 bps FY25A / 51 bps 3Q26 NCOs); and (6) SBC ($255M FY26E growing +4.5%/yr) remains strictly expensed inside Compensation & Benefits.")

    add_chart(doc, "chart_11_efficiency_and_operating_leverage.png",
              "Figure 11: Efficiency Ratio Compression & PPNR Expansion (FY23A–FY31E)",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_12_eps_and_ni_common_trajectory.png",
              "Figure 12: GAAP Net Income Applicable to Common & Diluted EPS Compounding (FY23A–FY31E)",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_13_profitability_rotce_roaa.png",
              "Figure 13: Profitability Inflection — ROTCE & ROAA vs. Investor Day Targets",
              "USB Q3 2026 Presentation Slide 20, Analyst Model [ASSUMPTION]", width_in=5.85)

    add_h2(doc, "3.4 Balance Sheet, Credit Quality, Regulatory Capital & Category II Readiness")
    add_para(doc, "Our Balance Sheet and Regulatory Capital schedules verify an exact 0.00 accounting balance check across every historical and forecast year in all three scenarios (Bear, Base, Bull). Credit risk remains tightly controlled: Allowance for Credit Losses stands at $8,165M (1.97% of period-end loans; 636% NPL coverage at 9/30/2026), CRE Office has been trimmed -42% since FY23A to ~$3.74B (~0.9% of total loans, ~9% ACL), and USB's $50B NDFI commercial portfolio carries an average internal rating of A with <1% criticized assets and only 1.9% BDC exposure.")
    add_para(doc, "On regulatory capital, Standardized CET1 reached 10.8% at September 30, 2026 (+370 bps above USB's 7.1% minimum). Under Category II pro forma accounting (eliminating the AOCI opt-out once 4Q average assets exceed $700B), CET1 including AOCI was 9.1% at 9/30/2026 (-$8.85B AOCI deduction). As legacy AFS/HTM bonds pull to par (~$1.1B/yr in Base Case), our model shows Category II pro forma CET1 rising to 9.27% (FY26E), 9.62% (FY27E), 9.94% (FY28E), and 10.24% (FY29E)—clearing the 10% pro forma hurdle comfortably while funding $3.6B–$5.3B/yr in excess-capital share repurchases (70%–75% total payout).")

    bs_yrs = ["FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_hdrs = ["Balance Sheet & Capital ($M)", "FY23A", "FY24A", "FY25A", "Q3 2026A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Total Assets"] + [f"{per[y]['assets']:,.0f}" for y in bs_yrs],
        ["Total Gross Loans"] + [f"{per[y]['loans_gross']:,.0f}" for y in bs_yrs],
        ["Total Deposits"] + [f"{per[y]['deposits']:,.0f}" for y in bs_yrs],
        ["Common Shareholders' Equity"] + [f"{per[y]['common_eq']:,.0f}" for y in bs_yrs],
        ["Tangible Common Equity (TCE)"] + [f"{per[y]['tce']:,.0f}" for y in bs_yrs],
        ["AOCI Gain / (Loss)"] + [f"{per[y]['aoci']:,.0f}" for y in bs_yrs],
        ["Standardized RWA"] + [f"{per[y]['rwa']:,.0f}" for y in bs_yrs],
        ["Book Value / Share (BVPS)"] + [f"${per[y]['bvps']:.2f}" for y in bs_yrs],
        ["Tangible Book / Share (TBVPS)"] + [f"${per[y]['tbvps']:.2f}" for y in bs_yrs],
        ["Cat III Standardized CET1 (%)"] + [f"{per[y]['cet1']*100:.2f}%" for y in bs_yrs],
        ["Cat II Pro Forma CET1 (w/ AOCI)"] + [f"{per[y]['cat2_cet1']*100:.2f}%" for y in bs_yrs],
        ["Total ACL ($M)"] + [f"{per[y]['acl']:,.0f}" for y in bs_yrs],
        ["Net Charge-Off Ratio (%)"] + [f"{per[y]['nco_ratio']*100:.2f}%" for y in bs_yrs],
        ["Common Dividends Paid ($M)"] + [f"{per[y]['common_divs']:,.0f}" for y in bs_yrs],
        ["Share Repurchases ($M)"] + [f"{per[y]['buybacks']:,.0f}" for y in bs_yrs],
    ]
    add_data_table(doc, bs_hdrs, bs_rows, bold_rows={0, 4, 8, 9, 10}, highlight_rows={4, 8, 9, 10}, font_size=6.7,
                   source="USB_Financial_Model_2026-11-30.xlsx (Balance Sheet, RegCapital & CF Tabs); Balance Check = 0.00 Every Period")

    add_chart(doc, "chart_09_balance_sheet_loans_deposits.png",
              "Figure 9: Balance Sheet Growth — Gross Loans, Deposits & Loan-to-Deposit Ratio",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_14_credit_quality_provisions_nco.png",
              "Figure 14: Credit Quality — Provisions, Net Charge-Off Ratio & ACL Coverage",
              "USB FY2025 AR Table 66, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_15_cre_office_and_ndfi_risk.png",
              "Figure 15: Focused Credit Watch — CRE Office Runoff & High-Grade $50B NDFI Portfolio",
              "USB FY2025 AR Table 11, Q3 2026 Earnings Presentation Slides 24 & 27", width_in=5.85)
    add_chart(doc, "chart_16_cet1_and_cat2_aoci_bridge.png",
              "Figure 16: Regulatory Capital Rebuild — Cat III CET1 vs. Cat II AOCI-Adjusted Trajectory",
              "USB FY2025 AR Table 84, Q3 2026 Presentation Slides 17 & 34, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_17_tbvps_and_bvps_compounding.png",
              "Figure 17: Tangible Book Value (TBVPS) & Book Value (BVPS) Compounding (FY23A–FY31E)",
              "USB FY2025 10-K, Q3 2026 10-Q, Analyst Model [ASSUMPTION]", width_in=5.85)
    add_chart(doc, "chart_18_capital_return_dividends_buybacks.png",
              "Figure 18: Capital Return Inflection — Dividends, Buybacks & Total Payout Ratio",
              "USB FY2025 10-K, Q3 2026 Presentation Slide 17, Analyst Model [ASSUMPTION]", width_in=5.85)

    add_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis (Single Workbook Case Selector)")
    add_para(doc, "Our workbook integrates a single validated Case selector (`1=Bear, 2=Base, 3=Bull`) that dynamically drives all 10 tabs while preserving an exact 0.00 Balance Sheet check across every case. Risk/reward is skewed ~2.6-to-1 favorable: Bear Case ($44.99, -23.3%) reflects a U.S. recession with 80 bps credit provisions, stalled 2.72% NIM, 11.0% CET1 floor, and 2.5% core fee growth; Bull Case ($94.60, +61.2%) models 3.10% NIM, 7.5% fee growth led by BTIG and Payments Transformation, 46 bps benign credit, 10.0% CET1 floor, and 21%+ ROTCE. Weighting Bear/Base/Bull at 20%/60%/20% yields a Probability-Weighted Expected Value of $70.42—within $0.41 of our $70.83 ($71.00 rounded) Blended Target Price [ASSUMPTION].")

    sc_rows = [
        ["Bear Case (Case = 1)", "20%", "2.77% / 2.72%", "80 bps", "58.9% / 63.3%", "$4.74", "$4.79", "15.7%", "11.00%", "$44.99", "-23.3%"],
        ["Base Case (Case = 2)", "60%", "2.90% / 2.96%", "56 bps", "56.5% / 55.8%", "$5.92", "$8.62", "19.1%", "10.50%", "$70.83", "+20.7%"],
        ["Bull Case (Case = 3)", "20%", "2.97% / 3.10%", "46 bps", "54.8% / 50.3%", "$6.65", "$12.12", "21.1%", "10.00%", "$94.60", "+61.2%"],
        ["Prob-Weighted Expected", "100%", "—", "—", "—", "$5.83", "$8.55", "18.8%", "—", "$70.42", "+20.0%"],
    ]
    add_data_table(doc, ["Scenario", "Prob.", "NIM 27E/31E", "Prov/Ln", "Eff 27E/31E", "FY27E EPS", "FY31E EPS", "FY27E ROTCE", "CET1 Flr", "Implied Val", "vs. Spot"],
                   sc_rows, bold_rows={1, 3}, highlight_rows={1, 3}, font_size=7.0,
                   source="USB_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs; BS Check = 0.00 in All 3 Cases)")

    add_chart(doc, "chart_19_scenario_comparison_bear_base_bull.png",
              "Figure 19: Bear / Base / Bull Scenario Valuation & Earnings Divergence [ASSUMPTION]",
              "USB_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs)", width_in=5.85)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (100% EQUITY-LEVEL BANK ARCHITECTURE)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS (100% EQUITY-LEVEL BANK ARCHITECTURE)")

    add_h2(doc, "4.1 Cost of Equity (Ke = 9.95%) & Intrinsic Valuation Models (70% Combined Weight)")
    add_para(doc, "Consistent with institutional bank valuation standards, we never apply industrial EV/EBITDA, Unlevered FCF, or corporate WACC to U.S. Bancorp. Instead, we discount common equity cash flows and excess equity returns strictly at USB's CAPM Cost of Equity (Ke = 9.95%), derived from the November 30, 2026 10-Year U.S. Treasury yield (^TNX = 4.923%), a Blume-adjusted 5-year monthly equity beta of 1.006 (raw 60-month regression beta vs. S&P 500 = 1.0085), and a 5.00% institutional U.S. Equity Risk Premium [ASSUMPTION].")
    add_para(doc, "Our two primary intrinsic equity models—Excess-Capital Equity DDM (40% weight) and Residual Income / Excess Return Model (30% weight)—converge remarkably tightly within $1.03/share:")
    add_bullet(doc, "Model 1 — Excess-Capital Equity DDM ($70.74/sh; 40% Weight):",
               "Discounts FY2027E–FY2031E Distributable Equity Cash Flows (GAAP Net Income to Common minus capital retained for RWA growth at the 10.50% Standardized CET1 floor = $40,072M cumulative; PV = $30,110M) plus Gordon Growth Terminal Value at g = 2.75% (undiscounted TV $125,759M; strict EOY t=5.0 PV = $78,258M, or 70.9% of total equity value—disclosed transparently and cross-checked rather than assumption-tuned) plus Initial FY26E Excess CET1 Capital (+$1,984M), totaling $110,352M ÷ 1,560.0M diluted shares = $70.74/sh. Our independent Exit P/E Terminal Value cross-check (11.2x FY31E NI Common $11,104M discounted at EOY t=5.0) yields $70.19/sh—confirming Gordon Growth perpetuity within 0.8%!")
    add_bullet(doc, "Model 2 — Residual Income / Excess Return on TCE ($69.71/sh; 30% Weight):",
               "Starts with FY26E Anchor Tangible Common Equity ($47,584M, or $30.60/sh) and adds the PV of 5-year explicit excess equity returns ($17,450M, reflecting +775 to +915 bps of annual ROTCE spread over 9.95% Ke) plus PV of continuing terminal residual income ($43,708M at g = 2.75%), totaling $108,742M ÷ 1,560.0M shares = $69.71/sh.")

    add_chart(doc, "chart_22_ddm_and_ri_value_bridge.png",
              "Figure 22: Intrinsic Equity Value Bridges — Excess-Capital DDM ($70.74) & Residual Income ($69.71)",
              "USB_Financial_Model_2026-11-30.xlsx (DCF Tab, Live Recalculated Formulas)", width_in=5.85)

    # 5x5 Sensitivity Matrix Table + Heatmap
    add_h2(doc, "4.2 Excess-Capital DDM Live 5×5 Sensitivity Analysis (Ke vs. Terminal Growth g)")
    g_hdrs = ["Cost of Equity (Ke) \\ Terminal g"] + [f"{g*100:.2f}%" for g in summ["sensitivity_g"]]
    sens_rows = []
    for i, ke_v in enumerate(summ["sensitivity_ke"]):
        lbl = f"{ke_v*100:.2f}%" + (" (Base)" if i == 2 else "")
        row_v = [lbl] + [f"${val:.2f}" for val in summ["sensitivity_grid"][i]]
        sens_rows.append(row_v)
    add_data_table(doc, g_hdrs, sens_rows, bold_rows={2}, highlight_rows={2}, font_size=8.2,
                   source="USB_Financial_Model_2026-11-30.xlsx (DCF Tab, Rows 58–63; Center Cell $70.74 = Base DDM; Zero What-If Data Tables)")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 23: Excess-Capital Equity DDM 5×5 Sensitivity Matrix (Ke vs. Terminal Growth g)",
              "USB_Financial_Model_2026-11-30.xlsx (DCF Tab Live Formulas)", width_in=5.65)

    # 4.3 Comparable Companies & Justified P/TBV Regression
    add_h2(doc, "4.3 Comparable U.S. Bank Analysis, Justified P/TBV Regression & Forward P/E (30% Weight)")
    add_para(doc, "We benchmark U.S. Bancorp against 11 premier U.S. Super-Regional and Money-Center peers (PNC, TFC, FITB, MTB, HBAN, RF, CFG, KEY, JPM, BAC, WFC) using audited Q3 2026 Form 10-Q SEC XBRL balance sheets/earnings and November 30, 2026 live market closes. Across all 11 peers, empirical OLS regression confirms a strong positive relationship between ROTCE and P/TBV (P/TBV = 0.03 + 11.98 × ROTCE; R² = 67.7%). Blending the OLS-implied multiple at USB's 19.0% forward ROTCE (2.31x) with the textbook Gordon Growth Justified P/TBV ((19.0% - 2.75%) / (9.95% - 2.75%) = 2.26x) produces a 2.28x Justified P/TBV multiple × $34.09 FY27E TBVPS = $77.80/sh (15% weight). On Forward P/E (15% weight), applying an 11.2x multiple (a modest +1.2x quality premium over the 10.0x peer median for +440 bps superior ROTCE and 44% fee mix) to FY27E GAAP EPS ($5.92) yields $66.34/sh.")

    cc = wb["Comparable Companies"]
    comp_hdrs = ["Bank", "Ticker", "Price", "MCap ($B)", "Assets ($B)", "TBVPS", "LTM ROTCE", "Eff. Ratio", "P/TBV", "P/B", "Fwd P/E", "Div Yld"]
    comp_rows = []
    for r in list(range(6, 17)) + list(range(18, 23)) + [24]:
        nm = str(cc.cell(r, 1).value).replace(" (Subject — Live Model)", " (Subject)")
        tk = str(cc.cell(r, 2).value)
        px = f"${cc.cell(r, 3).value:.2f}" if isinstance(cc.cell(r, 3).value, (int, float)) else "—"
        mc = f"${cc.cell(r, 4).value:.1f}" if isinstance(cc.cell(r, 4).value, (int, float)) else "—"
        ast = f"${cc.cell(r, 5).value:.1f}" if isinstance(cc.cell(r, 5).value, (int, float)) else "—"
        tbv = f"${cc.cell(r, 6).value:.2f}" if isinstance(cc.cell(r, 6).value, (int, float)) else "—"
        rot = f"{cc.cell(r, 8).value*100:.1f}%"
        ef = f"{cc.cell(r, 9).value*100:.1f}%"
        pt = f"{cc.cell(r, 10).value:.2f}x"
        pb = f"{cc.cell(r, 11).value:.2f}x"
        fpe = f"{cc.cell(r, 12).value:.1f}x"
        dy = f"{cc.cell(r, 13).value*100:.1f}%"
        comp_rows.append([nm, tk, px, mc, ast, tbv, rot, ef, pt, pb, fpe, dy])

    add_data_table(doc, comp_hdrs, comp_rows, bold_rows={13, 16}, highlight_rows={13, 16}, font_size=6.6,
                   source="Audited Q3 2026 SEC Form 10-Q XBRL Filings, Yahoo Finance & Consensus Market Close (2026-11-30); Comparable Companies Tab")

    add_chart(doc, "chart_20_peer_rotce_vs_ptbv_regression.png",
              "Figure 20: U.S. Bank Peer Cross-Sectional Regression — P/TBV vs. ROTCE (R² = 67.7%)",
              "SEC Q3 2026 Form 10-Q Filings & Market Close (2026-11-30), Comparable Companies Tab", width_in=5.85)
    add_chart(doc, "chart_21_peer_efficiency_and_fwd_pe.png",
              "Figure 21: Peer Operating Efficiency & Forward P/E Benchmarking (12 U.S. Banks)",
              "SEC Q3 2026 Form 10-Q Filings & Market Close (2026-11-30)", width_in=5.85)

    # 4.4 Valuation Summary & Football Field
    add_h2(doc, "4.4 Blended 12-Month Target Price ($71.00), Football Field & Catalysts")
    ff_rows = []
    for item in summ["football_field"]:
        wt_s = f"{item['weight']*100:.0f}%"
        wb_s = f"${item['base']*item['weight']:.2f}" if item["weight"] > 0 and item["weight"] < 1 else (f"${item['base']:.2f}" if item["weight"] == 1 else "$0.00")
        ff_rows.append([item["method"], f"${item['low']:.2f}", f"${item['base']:.2f}", f"${item['high']:.2f}", wt_s, wb_s])
    add_data_table(doc, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base"],
                   ff_rows, bold_rows={0, 1, 2, 3, 6}, highlight_rows={6}, font_size=7.8,
                   source="USB_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab); Rounded Headline 12M Target: $71.00 (+21.0% / BUY)")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 24: U.S. Bancorp (NYSE: USB) — Institutional Valuation Football Field",
              "USB_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab), Yahoo Finance (2026-11-30)", width_in=5.9)

    add_h3(doc, "Key Catalysts Over Next 12–18 Months")
    add_bullet(doc, "1. Q4 2026 Earnings & FY2027 Guidance (January 2027):",
               "Confirmation of +8%–9% FY26 revenue growth, ~300 bps positive operating leverage, and FY27E NIM expansion toward ~2.90%–2.95%.")
    add_bullet(doc, "2. Buyback Ramp & Dividend Growth (1H 2027):",
               "Stepping up quarterly repurchases from $250M (4Q26E) toward $800M–$1.0B/quarter ($3.6B annual Base Case) as Standardized CET1 holds near ~11.0% and Cat II CET1 climbs past 9.6%.")
    add_bullet(doc, "3. BTIG Revenue Synergy Realization (FY2027):",
               "Monetizing 350+ early referrals across USB's 47,000 corporate clients and BTIG's 4,000+ institutional clients to propel Capital Markets toward 10% of total revenue.")
    add_bullet(doc, "4. June 2027 CCAR Stress Test & Permanent CRO Appointment:",
               "Codifying USB's 2.5% floor-bound SCB effective October 2027 and appointing a permanent Chief Risk Officer.")

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL SCHEDULES
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED BANK MODEL SCHEDULES (CASH FLOW & LINE-OF-BUSINESS)")

    add_h2(doc, "A.1 Line-of-Business Revenue Mix (ASC 280 — Note 23, $M)")
    lob_rows = [
        ["Wealth, Corporate, Comm. & Inst. (WCIB)"] + [f"{per[y]['wcib_rev']:,.0f}" for y in is_yrs],
        ["Consumer & Business Banking (CBB)"] + [f"{per[y]['cbb_rev']:,.0f}" for y in is_yrs],
        ["Payment Services (Card/Corp/Elavon)"] + [f"{per[y]['pay_rev']:,.0f}" for y in is_yrs],
        ["Treasury & Corporate Support"] + [f"{per[y]['corp_rev']:,.0f}" for y in is_yrs],
        ["Consolidated Net Revenue (FTE)"] + [f"{per[y]['rev_fte']:,.0f}" for y in is_yrs],
    ]
    add_data_table(doc, ["Business Segment ($M)"] + is_hdrs[1:], lob_rows, bold_rows={4}, highlight_rows={4}, font_size=6.8,
                   source="USB FY2025 AR Note 23, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION] (Segment Recon Check = 0.00)")

    add_h2(doc, "A.2 Summary Cash Flow Statement (FY2023A–FY2031E, $M)")
    cf_ws = wb["Cash Flow Statement"]
    cf_hdrs = ["Cash Flow Line Item ($M)", "FY23A", "FY24A", "FY25A", "9M 2026A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    cf_row_defs = [
        (6, "Net Income Attributable to USB"),
        (7, "Provision for Credit Losses"),
        (11, "Cash Flow from Operations (CFO)"),
        (16, "Cash Flow from Investing (CFI)"),
        (20, "Common Share Repurchases"),
        (21, "Common Cash Dividends Paid"),
        (23, "Cash Flow from Financing (CFF)"),
        (26, "Ending Cash & Due from Banks"),
        (27, "Cash Tie-Out Check (CF - BS = 0)"),
    ]
    cf_rows = []
    for r_idx, lbl in cf_row_defs:
        cf_rows.append([lbl] + [f"{cf_ws.cell(r_idx, c).value:,.0f}" if r_idx != 27 else f"{cf_ws.cell(r_idx, c).value:.2f}" for c in range(2, 12)])
    add_data_table(doc, cf_hdrs, cf_rows, bold_rows={2, 3, 6, 7, 8}, highlight_rows={7, 8}, font_size=6.8,
                   source="USB_Financial_Model_2026-11-30.xlsx (Cash Flow Statement Tab; Ending Cash = BS Cash Exact)")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_h1(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES")
    sources_links = [
        ("U.S. Bancorp FY2025 Form 10-K (Period Ended Dec 31, 2025; filed Feb 23, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000003610426000011/usb-20251231.htm"),
        ("U.S. Bancorp FY2025 Annual Report Exhibit 13 (Financial Statements, Notes & MD&A; filed Feb 23, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000003610426000011/usb-20251231_d2.htm"),
        ("U.S. Bancorp Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; filed Nov 5, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000003610426000060/usb-20260930.htm"),
        ("U.S. Bancorp Q3 2026 Earnings Release, Supplement & Presentation (Form 8-K; filed Oct 15, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000003610426000054/a3q26earningsrelease.htm"),
        ("U.S. Bancorp 2026 Definitive Proxy Statement (Form DEF 14A; filed Mar 10, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000110465926025844/tm261379-1_def14a.htm"),
        ("BancAnalysts Association of Boston Presentation — Global Capital Markets & BTIG (Form 8-K; filed Nov 6, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000119312526455250/d172862dex991.htm"),
        ("2026 Dodd-Frank Act Stress Test (DFAST) & SCB Announcement (Form 8-K; filed Jun 24, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000003610426000035/exhibit991-ccar2026relea.htm"),
        ("BTIG Acquisition Announcement & Presentation (Form 8-K; filed Jan 13, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000119312526011142/d37749dex991.htm"),
        ("Chief Risk Officer Transition Disclosure (Form 8-K, Item 5.02; filed Oct 29, 2026)",
         "https://www.sec.gov/Archives/edgar/data/36104/000119312526444621/d294448d8k.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — U.S. Bancorp (CIK 0000036104) & 11 U.S. Peer Banks (Accessed Nov 30, 2026)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000036104.json"),
    ]
    for label, url in sources_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• "); r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_para(doc, "Market & Consensus Feeds: Yahoo Finance historical closing prices, 52-week ranges, 5-year monthly total-return regression beta (USB vs. ^GSPC), and 10-Year U.S. Treasury yield (^TNX = 4.923%) as of November 30, 2026; consensus Forward P/E benchmarks sourced from Yahoo Finance, GuruFocus, and StockAnalysis as of October–November 2026.", size=8.5)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_para(doc, "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This document is an internal equity research draft prepared for review and verification by a qualified human research analyst. It has NOT been approved for external publication, client distribution, or trade execution. Nothing herein constitutes personalized investment advice, an offer to buy or sell securities, or a solicitation of any financial transaction.", size=8.8)
    add_para(doc, "METHODOLOGY, ASSUMPTIONS & NON-GAAP RECONCILIATION: All historical financial data are extracted from primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, Form DEF 14A) and verified market feeds as of November 30, 2026. All forward projections, scenario parameters, CAPM equity risk premium, terminal growth rates, and valuation weights are explicit analyst estimates labeled [ASSUMPTION] throughout the workbook and narrative. GAAP and Non-GAAP metrics (including Fully Taxable-Equivalent [FTE] Net Interest Income, ROTCE, Tangible Book Value Per Share [TBVPS], and Category II pro forma CET1 including AOCI) are explicitly separated and reconciled in accordance with SEC Regulation G and U.S. Bancorp's Q3 2026 Earnings Release. Stock-Based Compensation is treated strictly as a real economic expense inside GAAP Noninterest Expense and GAAP Net Income Applicable to Common Shareholders. Industrial Enterprise Value (EV/EBITDA) and corporate WACC are intentionally excluded as invalid for regulated depository institutions.", size=8.8)
    add_para(doc, "STANDARDIZED RATING DEFINITIONS: BUY = 12-month expected price return >= +15.0%; HOLD = -10.0% to +15.0%; SELL = <= -10.0%. Ratings reflect fundamental risk/reward relative to intrinsic equity value and peer benchmarks and are subject to change without notice upon new filings or macroeconomic developments.", size=8.8)

    sign_rows = [
        ["Lead Covering Analyst:", "[ANALYST NAME — REVIEW REQUIRED]", "Supervisory Analyst Review:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Preparation Date:", "November 30, 2026", "Market Close Reference:", "November 30, 2026 ($58.68/sh)"],
        ["Model Verification Status:", "recalc_xlsx PASS (0 err) | validate_dcf PASS", "Coverage Integrity Gate:", "verify_coverage.py (3 Pillars)"],
    ]
    add_data_table(doc, ["Review Field", "Status / Attribution", "Review Field", "Status / Attribution"],
                   sign_rows, bold_rows={0, 1, 2}, font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional initiation report DOCX to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
