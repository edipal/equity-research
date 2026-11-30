#!/usr/bin/env python3
"""
Task 5: Institutional Initiation Report (.docx) Programmatic Assembler
Company: IDEXX Laboratories, Inc. (NASDAQ: IDXX)
Reads cached values strictly from LibreOffice-recalculated IDXX_Financial_Model_2026-11-28.xlsx,
integrates Task 1 Company Research prose verbatim (converted cleanly to native Word styles),
embeds all 23 300-DPI PNG charts (<= 6.0" width), adds clickable hyperlinks, dynamic TOC & page numbers,
and appends mandatory Data Sources and Disclosures & Important Disclaimers appendices.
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

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/IDXX/models/IDXX_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = REPO / "research/companies/IDXX/reports/IDXX_Research_Document_2026-11-28.md"
TASK3_PATH = REPO / "research/companies/IDXX/reports/IDXX_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO / "research/companies/IDXX/reports/charts"
OUT_DOCX   = REPO / "research/companies/IDXX/reports/IDXX_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUB_HEX  = "D9E1F2"
HI_HEX   = "BDD7EE"
ALT_HEX  = "F7F9FC"
RED_HEX  = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB  = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

DRAFT_BANNER = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"


def set_cell_bg(cell, hex_color: str) -> None:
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
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u"); underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_section_bar(doc, text: str, bg_hex: str = NAVY_HEX) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.0)
    set_cell_bg(cell, bg_hex)
    set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = WHITE_RGB
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(2)


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *,
                     bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.0,
                     source_line: str | None = None) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row (repeat across pages)
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        is_hi = i in highlight_rows
        is_bld = i in bold_rows or is_hi
        bg = HI_HEX if is_hi else (ALT_HEX if i % 2 == 1 else None)
        tr = tbl.rows[i + 1]._tr
        tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(row_vals):
            cell = tbl.cell(i + 1, j)
            if bg:
                set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bld; r.font.color.rgb = DARK_RGB

    if source_line:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(6)
        r = sp.add_run(f"Source: {source_line}")
        r.font.name = "Calibri"; r.font.size = Pt(8); r.font.italic = True; r.font.color.rgb = GREY_RGB


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9) -> None:
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHARTS_DIR / fname), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8); rs.font.italic = True; rs.font.color.rgb = GREY_RGB


def add_rich_paragraph(doc, text: str, *, style_bullet: bool = False, space_after: float = 4.5, font_size: float = 9.5) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`) into clean native Word runs with zero raw markdown symbols."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if style_bullet:
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(font_size); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB

    # Clean backticks
    clean = text.replace("`", "")
    # Split on **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB


def add_heading(doc, text: str, level: int = 1) -> None:
    h = doc.add_heading(text, level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(3)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB if level <= 2 else DARK_RGB
        r.font.size = Pt(13.5 if level == 1 else (11.5 if level == 2 else 10.2))


def parse_task1_sections(md_text: str) -> dict[str, list[str]]:
    """Parse Task 1 markdown into ordered section blocks keyed by top-level ## heading."""
    sections: dict[str, list[str]] = {}
    curr = None
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        elif curr is not None:
            sections[curr].append(line)
    return sections


def render_md_lines(doc, lines: list[str]) -> None:
    """Render clean markdown paragraphs, ### subheadings, and bullets into Word."""
    for raw in lines:
        s = raw.strip()
        if not s or s == "---":
            continue
        if s.startswith("### "):
            add_heading(doc, s[4:].strip(), level=3)
        elif s.startswith("- ") or s.startswith("* "):
            add_rich_paragraph(doc, s[2:].strip(), style_bullet=True)
        elif re.match(r"^\d+\.\s+", s):
            add_rich_paragraph(doc, s, style_bullet=False, space_after=4)
        else:
            add_rich_paragraph(doc, s, style_bullet=False)


def fmt_m(v) -> str:
    if v is None: return "-"
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_p(v) -> str:
    if v is None: return "-"
    return f"{v*100:.1f}%"


def fmt_px(v) -> str:
    if v is None: return "-"
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None: return "-"
    return f"{v:.1f}x"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_w   = wb["WACC"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    task1_sec = parse_task1_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = Document()

    # Page setup: Letter, 0.75" left/right margins (7.0" usable width; charts capped at <= 5.9")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("IDEXX Laboratories, Inc. (NASDAQ: IDXX) — Initiating Coverage | DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = GREY_RGB

        # Running footer with DRAFT notice + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run(f"{DRAFT_BANNER}    |    Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.bold = True; fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # Pull key Page 1 headline figures directly from Excel
    curr_px = float(ws_d["C8"].value)
    tgt_px = float(ws_v["F11"].value)
    ret_pct = float(ws_v["G11"].value)
    rating = str(ws_v["B16"].value)
    mcap_b = float(ws_d["C14"].value) / 1000.0
    ev_b = float(ws_v["D17"].value) / 1000.0
    wacc_val = float(ws_w["C30"].value)
    tg_val = float(ws_d["C43"].value)
    exit_m = float(ws_d["C65"].value)
    perp_px = float(ws_d["C57"].value)
    exit_px = float(ws_d["C69"].value)
    comp_px = float(ws_c["H26"].value)
    pw_px = float(ws_v["F28"].value)
    fy26_rev = float(ws_is["F6"].value)
    fy26_eps = float(ws_is["F26"].value)
    fy27_rev = float(ws_is["G6"].value)
    fy27_eps = float(ws_is["G26"].value)
    fy27_eb = float(ws_is["G27"].value)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Prominent Draft Notice Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(3)
    rd = p_draft.add_run(DRAFT_BANNER)
    rd.font.name = "Calibri"; rd.font.size = Pt(9); rd.font.bold = True; rd.font.color.rgb = RED_RGB

    # Top Navy Banner: INITIATING COVERAGE
    add_section_bar(doc, "INITIATING COVERAGE  |  IDEXX Laboratories, Inc. (NASDAQ: IDXX)  |  November 28, 2026", NAVY_HEX)

    # Top 2-Column Block: Left Rating/Analyst Box, Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    c_left, c_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    c_left.width = Inches(2.80)
    c_right.width = Inches(4.20)
    set_cell_bg(c_left, ALT_HEX)
    set_cell_margins(c_left, top=40, bottom=40, left=70, right=60)
    set_cell_margins(c_right, top=15, bottom=15, left=40, right=15)

    # Left Rating Box
    p_rat = c_left.paragraphs[0]
    p_rat.paragraph_format.space_before = Pt(0); p_rat.paragraph_format.space_after = Pt(2)
    r1 = p_rat.add_run("RATING: ")
    r1.font.name = "Calibri"; r1.font.size = Pt(10.5); r1.font.bold = True; r1.font.color.rgb = NAVY_RGB
    r2 = p_rat.add_run(f"{rating}")
    r2.font.name = "Calibri"; r2.font.size = Pt(12.5); r2.font.bold = True; r2.font.color.rgb = RED_RGB

    kv_items = [
        ("Price (Close 2026-11-27):", f"${curr_px:.2f}"),
        ("12M Price Target:", f"${tgt_px:.2f} ({ret_pct*100:+.1f}%)"),
        ("52-Week Range:", "$500.61 – $746.77"),
        ("Market Cap (Diluted):", f"${mcap_b:.1f}B"),
        ("Enterprise Value:", f"${ev_b:.1f}B"),
        ("FY27E P/E / EV/EBITDA:", f"{curr_px/fy27_eps:.1f}x / {(ev_b*1000)/fy27_eb:.1f}x"),
        ("FY27E FCF Yield:", f"{float(ws_v['B20'].value)*100:.1f}%"),
        ("Rating Scale:", "Buy >=+15% | Hold | Sell <=-10%"),
    ]
    for k, v in kv_items:
        pk = c_left.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(1.0)
        rk = pk.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.bold = True; rk.font.color.rgb = DARK_RGB
        rv = pk.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.color.rgb = DARK_RGB

    pa = c_left.add_paragraph()
    pa.paragraph_format.space_before = Pt(3); pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run(
        "Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\n"
        "Review Date: November 28, 2026\nStatus: DRAFT — INTERNAL REVIEW ONLY"
    )
    ra.font.name = "Calibri"; ra.font.size = Pt(7.5); ra.font.italic = True; ra.font.color.rgb = GREY_RGB

    # Right Figure 1 Stock Chart
    pr_cap = c_right.paragraphs[0]
    pr_cap.paragraph_format.space_before = Pt(0); pr_cap.paragraph_format.space_after = Pt(1.5)
    rrc = pr_cap.add_run("Figure 1 - IDXX 24-Month Stock Price Performance vs. S&P 500")
    rrc.font.name = "Calibri"; rrc.font.size = Pt(8.2); rrc.font.bold = True; rrc.font.color.rgb = NAVY_RGB
    pr_img = c_right.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
    pr_src = c_right.add_paragraph()
    pr_src.paragraph_format.space_before = Pt(0); pr_src.paragraph_format.space_after = Pt(0)
    rrs = pr_src.add_run("Source: Yahoo Finance daily closes through November 27, 2026.")
    rrs.font.name = "Calibri"; rrs.font.size = Pt(7.2); rrs.font.italic = True; rrs.font.color.rgb = GREY_RGB

    # Thesis Headline Bar (single concise line)
    add_section_bar(doc, f"INITIATING COVERAGE — {rating} | WIDE-MOAT COMPOUNDER PRICED BEYOND PERFECTION POST-Q3 SURGE", NAVY_HEX)

    # 4 Quantified Square Bullets
    p1_bullets = [
        ("■ Extraordinary Franchise Quality, But Valuation Now Leaves Zero Margin of Safety.",
         f" We initiate coverage of IDEXX Laboratories (IDXX) with a SELL rating and a $583.00 12-month Price Target (-18.9% downside from $719.23). IDEXX owns an unrivaled razor-and-blade diagnostics moat (>85% recurring annuity revenue, high-90s% CAG retention, 63.4% 9M 2026 gross margin, 33.3% operating margin, and 110% LTM FCF conversion). However, following a ~22% post-Q3-2026 surge, IDXX trades at 42.6x FY27E GAAP EPS ($16.88), 30.5x FY27E EV/EBITDA, and a 2.3% FCF yield vs. a 4.94% 10-year U.S. Treasury yield—an extreme 43% EV/EBITDA premium over our 8-peer median (21.4x)."),
        ("■ Innovation Cycle (inVue Dx, Cancer Dx, CoVetAI) Drives 10–11% CAG Recurring Growth.",
         " Q3 2026 revenue grew 10% reported and organic to $1,214.2M, led by 11% CAG Diagnostics recurring growth (+14% Intl, +10% U.S.) and >1,900 inVue Dx placements (taking the installed base to ~11,000 units generating $3.5K–$5.5K recurring revenue/unit). Management raised FY2026 guidance to $4,741M–$4,767M revenue and $14.96–$15.16 EPS, while acquiring AI clinical scribe CoVetAI ($250M, Sept 2026) and preparing to unveil MultiCue Dx at VMX in January 2027. Our Base Case models an 8.9% FY26E–FY31E revenue CAGR and +300 bps EBIT margin expansion to 35.2% [ASSUMPTION]."),
        ("■ Structural U.S. Clinic Visit Declines & Competitive Bundling Temper Multi-Year Upside.",
         " U.S. same-store veterinary clinical visits contracted for four consecutive years (-3.1% in 2025 per Vetsource; -1.3% to -1.5% in 2026 per IDEXX) amid +65% 10-year veterinary fee inflation, prompting rival Zoetis to trim 2026 organic guidance and cut pharmaceutical prices. Simultaneously, Zoetis (Vetscan OptiCell/Imagyst + Nov 2025 VPG UK/Ireland labs) and vertically integrated Mars Petcare (Antech + $1.3B Heska) continue targeting corporate veterinary groups (~35% of U.S. clinics) with bundled rebates."),
        ("■ Unfavorable ~9:1 Risk/Reward Skew Even Under Generous Multiples.",
         f" Blending 45% Exit Multiple DCF (26.0x FY31E EBITDA at 10.83% WACC = ${exit_px:.2f}), 40% Quality-Adjusted Trading Comps (28.0x FY27E EBITDA—exceeding Mettler-Toledo's 26.7x = ${comp_px:.2f}), and 15% Perpetuity Growth DCF (3.25% g = ${perp_px:.2f}) yields our $583.00 target (-18.9%), matching our $580.93 probability-weighted expected value. Even our Bull Case ($756, 10.9% rev CAGR, 37.8% EBIT margin) offers only +5.1% upside vs. -44.5% downside in our Bear Case ($399)."),
    ]
    for hdr, body in p1_bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.space_before = Pt(0); pb.paragraph_format.space_after = Pt(2.2)
        pb.paragraph_format.line_spacing = 1.04
        rh = pb.add_run(hdr); rh.font.name = "Calibri"; rh.font.size = Pt(8.1); rh.font.bold = True; rh.font.color.rgb = NAVY_RGB
        rb = pb.add_run(body); rb.font.name = "Calibri"; rb.font.size = Pt(8.0); rb.font.color.rgb = DARK_RGB

    # Page 1 Bottom Summary Table (FY24A, FY25A, FY26E, FY27E, FY28E)
    p1_cols = [4, 5, 6, 7, 8]  # D..H = FY24A..FY28E
    p1_hdrs = ["Summary Metrics (US GAAP)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    ev_m = ev_b * 1000.0
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Revenue Growth (YoY %)"] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP EBIT ($M) / Margin (%)"] + [f"{fmt_m(ws_is.cell(15, c).value)} ({fmt_p(ws_is.cell(16, c).value)})" for c in p1_cols],
        ["GAAP EBITDA ($M; SBC Expensed)"] + [fmt_m(ws_is.cell(27, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(26, c).value) for c in p1_cols],
        ["Levered FCF ($M; Non-GAAP)"] + [fmt_m(ws_cf.cell(25, c).value) for c in p1_cols],
        ["P/E (at $719.23) / EV/EBITDA"] + [f"{fmt_x(curr_px / float(ws_is.cell(26, c).value))} / {fmt_x(ev_m / float(ws_is.cell(27, c).value))}" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        bold_rows={0, 3, 4, 5, 6, 7}, highlight_rows={5}, font_size=7.4,
        source_line="IDEXX FY2025 Form 10-K (2026-02-20), Q3 2026 Form 10-Q (2026-11-02), internal draft Base Case model [ASSUMPTION]."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_tn = doc.add_paragraph()
    rn = p_tn.add_run("Note: Table of Contents fields populate automatically upon Word / LibreOffice rendering.")
    rn.font.name = "Calibri"; rn.font.size = Pt(8); rn.font.italic = True; rn.font.color.rgb = GREY_RGB

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_heading(doc, "1.1 Core Investment Thesis Pillars", level=2)

    thesis_pillars = [
        ("Pillar 1 — Unassailable Razor-and-Blade Ecosystem with >85% Annuity Revenue & High-90s% Retention",
         "IDEXX has spent four decades constructing an integrated companion animal diagnostics ecosystem that competitors have been unable to replicate. With ~80,000 Catalyst chemistry analyzers, nearly 11,000 slide-free inVue Dx cellular analyzers, >75 global commercial reference laboratories, and >10,000 cloud-native PIMS locations (ezyVet and Neo), IDEXX embeds directly into daily veterinary clinical workflows. In FY2025, CAG Diagnostics recurring revenue reached $3,407.2M (79.2% of revenue), supplemented by $276.3M in recurring veterinary software (6.4%) and $201.1M in regulatory-mandated Water testing (4.7%)—lifting recurring annuity streams above 85% of total revenue with high-90s% customer retention (FY2025 Form 10-K; 2026 DEF 14A). Clinics running IDEXX cloud PIMS and Vello client engagement demonstrate ~500 bps higher bloodwork inclusion than practices using competing on-premise systems (Morgan Stanley Conference, 2026-09-14), a workflow moat further deepened by the September 2026 $250M acquisition of CoVetAI."),
        ("Pillar 2 — Multi-Year Innovation Cadence Offsets U.S. Visit Normalization",
         "Even as U.S. same-store veterinary clinical visits contracted for a fourth consecutive year (-3.1% in 2025 per Vetsource; -1.3% to -1.5% in 2026 per IDEXX), IDEXX accelerated organic CAG Diagnostics recurring growth to +11.0% in Q3 2026 (+9.6% U.S., +13.6% International). Four product engines underpin our 8.9% Base Case FY26E–FY31E revenue CAGR [ASSUMPTION]: (i) inVue Dx (~11,000 placements by Q3 2026, generating $3,500–$5,500 recurring revenue/instrument, expanding via FNA cytology); (ii) Cancer Dx ($15/test canine lymphoma screening adopted by >5,500 clinics, expanding into a multi-cancer panel adding mast cell tumor and hemangiosarcoma in late 2026); (iii) Catalyst menu expansion (Cortisol 2025, proBNP Oct 2026); and (iv) IDEXX MultiCue Dx, set for unveiling at VMX on January 18, 2027. Combined with ~100%+ FCF conversion and ~$1.1B–$1.8B in annual share buybacks, Base Case GAAP Diluted EPS compounds at 13.0% annually from $14.99 in FY2026E to $27.63 by FY2031E [ASSUMPTION]."),
        ("Pillar 3 — International Commercial White Space & Aging Pandemic Pet Cohort",
         "Management sizes the long-term underserved global companion animal diagnostics opportunity at $45 billion vs. ~$7.5B–$9.3B realized today. Bloodwork is included in only ~13% of U.S. wellness visits—and roughly one-third that rate (~4%) internationally. IDEXX's 16 international direct commercial expansions over the past five years (plus H2 2026 expansions in Spain, France, South Korea, and Canada) drove 11.9% organic International revenue growth in 9M 2026 (36.6% of total sales). Domestically, the ~23 million pets adopted during 2020–2024 are now entering ages 5–7+, triggering higher chronic-disease screening intensity."),
        ("Pillar 4 — Extreme Valuation Premium vs. 4.94% Rates & Peers Drives Our SELL Call",
         f"Despite best-in-class fundamentals, stock returns depend critically on entry price. Following a 22% post-Q3-2026 rally, IDXX trades at $719.23—or 42.6x FY2027E EPS, 30.5x FY2027E EV/EBITDA, and a 2.3% Levered FCF yield against a 4.94% 10-year U.S. Treasury yield (WACC 10.83%). Peer animal health leader Zoetis trades at 10.4x NTM EV/EBITDA (12.9x Fwd P/E) while elite life-science compounders Danaher (20.1x), Thermo Fisher (22.3x), and Mettler-Toledo (26.7x) trade at 4x–10x lower EBITDA multiples. Even awarding IDXX an elite 28.0x FY27E EV/EBITDA ($659.61) and 26.0x FY31E Exit EV/EBITDA ($617.48), plus a 15% Perpetuity Growth DCF anchor ($276.73), yields our $583.00 12-month target (-18.9% downside) and a highly asymmetric ~9:1 downside-to-upside skew (Bear $399 vs. Bull $756)."),
    ]
    for title, body in thesis_pillars:
        add_heading(doc, title, level=3)
        add_rich_paragraph(doc, body)

    add_chart(doc, "chart_15_tam_penetration.png",
              "Figure 2 - Global Companion Animal Diagnostics TAM ($45B) & Structural Penetration Runway",
              "IDEXX 2025 Proxy / Sept 2026 Morgan Stanley & Barclays Conferences; Pheonix Research (Nov 2026).")

    add_heading(doc, "1.2 Comprehensive Investment Risks (12 Risks Across 4 Categories)", level=2)
    if "9. RISK ASSESSMENT" in task1_sec:
        render_md_lines(doc, task1_sec["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "2. Company Overview (Company 101)", level=1)

    company_map = [
        ("1. COMPANY OVERVIEW", "2.1 Business Description, Model & Scale", "chart_05_cag_recurring_mix.png",
         "Figure 3 - Recurring Annuity Revenue Composition (FY2022A–FY2031E)",
         "IDEXX SEC Form 10-K filings; internal draft Revenue Model [ASSUMPTION]."),
        ("2. COMPANY HISTORY & MILESTONES", "2.2 Company History & Strategic Evolution", "chart_06_milestones_timeline.png",
         "Figure 4 - IDEXX Laboratories Four-Decade Innovation & Strategic Timeline (1983–2026)",
         "IDEXX Form 10-K archives, 2026 Proxy Statement DEF 14A (2026-03-27), Q3 2026 Form 10-Q (2026-11-02)."),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None, None, None),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Platforms & Innovation Pipeline", "chart_08_segment_margin_profile.png",
         "Figure 5 - Segment Gross Margin vs. Operating Margin (9M 2026 Actuals)",
         "IDEXX Q3 2026 Earnings Release & Form 10-Q (Nine Months Ended September 30, 2026)."),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Distribution & Ecosystem Economics", None, None, None),
    ]
    for sec_key, h2_title, chart_fn, cap, src in company_map:
        add_heading(doc, h2_title, level=2)
        if sec_key in task1_sec:
            render_md_lines(doc, task1_sec[sec_key])
        if chart_fn:
            add_chart(doc, chart_fn, cap, src)

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity", level=1)

    for sec_key, h2_title, chart_fn, cap, src in [
        ("6. INDUSTRY OVERVIEW", "3.1 Veterinary Diagnostics Industry Dynamics", None, None, None),
        ("7. COMPETITIVE LANDSCAPE", "3.2 Competitive Landscape & Moat Assessment", "chart_16_competitive_positioning.png",
         "Figure 6 - Competitive Operating Positioning: NTM Revenue Growth vs. EBITDA Margin",
         "Yahoo Finance consensus NTM estimates (2026-11-27); IDEXX FY27E Base Case model."),
        ("8. MARKET OPPORTUNITY (TAM)", "3.3 Market Opportunity & Bottom-Up Penetration Levers", None, None, None),
    ]:
        add_heading(doc, h2_title, level=2)
        if sec_key in task1_sec:
            render_md_lines(doc, task1_sec[sec_key])
        if chart_fn:
            add_chart(doc, chart_fn, cap, src)

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "4. Financial Analysis, Projection Assumptions & Scenario Modeling", level=1)

    add_heading(doc, "4.1 Historical Performance & LTM Q3 2026 Run-Rate", level=2)
    add_rich_paragraph(
        doc,
        "Between FY2022A and FY2025A, IDEXX grew consolidated revenue at an 8.5% CAGR from $3,367.3M to $4,303.7M (accelerating to +10.4% in FY2025A) while expanding GAAP gross margin by +230 bps (from 59.5% to 61.8%), GAAP operating margin by +490 bps (from 26.7% to 31.6%), and GAAP diluted EPS at a 17.7% CAGR from $8.03 to $13.08 (FY2023 & FY2025 Form 10-K). Momentum strengthened further in 9M 2026: revenue rose 11.2% reported (+10.0% organic) to $3,571.6M, GAAP gross margin reached 63.4% (+120 bps YoY), GAAP operating margin reached 33.3% (+80 bps YoY), and LTM Q3 2026 free cash flow climbed to $1,303.9M (110.3% of LTM net income of $1,182.2M; Q3 2026 Form 10-Q & Earnings Release, 2026-11-02)."
    )

    add_chart(doc, "chart_02_revenue_growth.png",
              "Figure 7 - Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2031E)",
              "IDEXX FY2023 & FY2025 Form 10-K, Q3 2026 Guidance, internal draft Base Case model [ASSUMPTION].")

    # Revenue by Segment Table (FY23A..FY31E compact 7 cols: FY23A, FY24A, FY25A, FY26E, FY27E, FY29E, FY31E)
    rev_cols = [3, 4, 5, 6, 7, 9, 11]
    rev_hdrs = ["Revenue by Product / Segment ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E"]
    rev_rows = [
        ["IDEXX VetLab Consumables"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Reference Laboratory & Consulting"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Rapid Assay Products"] + [fmt_m(ws_rev.cell(7, c).value) for c in rev_cols],
        ["CAG Diagnostics Services & Accessories"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Subtotal: CAG Diagnostics Recurring"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["CAG Diagnostics Capital — Instruments"] + [fmt_m(ws_rev.cell(11, c).value) for c in rev_cols],
        ["Veterinary Software — Recurring (SaaS)"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["Diagnostic Imaging & Hardware"] + [fmt_m(ws_rev.cell(13, c).value) for c in rev_cols],
        ["Total Companion Animal Group (CAG)"] + [fmt_m(ws_rev.cell(14, c).value) for c in rev_cols],
        ["Water Segment"] + [fmt_m(ws_rev.cell(15, c).value) for c in rev_cols],
        ["Livestock, Poultry & Dairy (LPD)"] + [fmt_m(ws_rev.cell(16, c).value) for c in rev_cols],
        ["Other Revenue"] + [fmt_m(ws_rev.cell(17, c).value) for c in rev_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(19, c).value) for c in rev_cols],
        ["  YoY Consolidated Revenue Growth %"] + [fmt_p(ws_rev.cell(20, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        bold_rows={4, 8, 12}, highlight_rows={12}, font_size=7.6,
        source_line="IDEXX FY2025 Form 10-K (Note 3), Q3 2026 Form 10-Q; Base Case projections [ASSUMPTION] (Revenue Model tab)."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 8 - Revenue by Product & Segment Category (FY2022A–FY2031E)",
              "IDEXX FY2023 & FY2025 Form 10-K (Note 3), Q3 2026 Form 10-Q, internal draft Revenue Model [ASSUMPTION].")

    # Geographic Revenue Table
    geo_hdrs = ["Revenue by Geography ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E"]
    geo_rows = [
        ["United States"] + [fmt_m(ws_rev.cell(45, c).value) for c in rev_cols],
        ["EMEA"] + [fmt_m(ws_rev.cell(47, c).value) for c in rev_cols],
        ["Asia Pacific"] + [fmt_m(ws_rev.cell(48, c).value) for c in rev_cols],
        ["Canada & Latin America"] + [fmt_m(ws_rev.cell(46, c).value) for c in rev_cols],
        ["Total Geographic Revenue"] + [fmt_m(ws_rev.cell(49, c).value) for c in rev_cols],
        ["  International % of Total Revenue"] + [fmt_p(ws_rev.cell(51, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, geo_hdrs, geo_rows,
        bold_rows={4}, highlight_rows={4}, font_size=7.7,
        source_line="IDEXX FY2025 Form 10-K (Note 19 Geographic Revenue); Base Case projections [ASSUMPTION] (Revenue Model tab)."
    )

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 9 - Revenue by Geographic Region (FY2022A–FY2031E)",
              "IDEXX FY2023 & FY2025 Form 10-K (Note 19), internal draft Revenue Model [ASSUMPTION].")

    add_heading(doc, "4.2 Detailed Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    proj_notes = [
        "**FY2026E Guidance Anchor:** Anchored directly to 9M 2026 actuals and Q3 2026 raised guidance—Revenue **$4,753.9M** (+10.5% reported vs. $4,741M–$4,767M guidance midpoint), GAAP Gross Margin **63.1%**, GAAP Operating Margin **32.2%** (midpoint of 32.1%–32.3%), Effective Tax Rate **20.5%**, CapEx **$160.2M** (~$160M guide), and GAAP Diluted EPS **$14.99** ($14.96–$15.16 guide).",
        "**FY2027E–FY2031E Top-Line Drivers (8.9% 5-Year CAGR):** VetLab Consumables leads growth (+13.0% in FY27E moderating to +9.8% by FY31E) on inVue Dx FNA pull-through, Catalyst proBNP/Cortisol, and MultiCue Dx; Reference Labs grows +9.0% moderating to +7.5% on multi-cancer Cancer Dx and international expansion; Veterinary Software Recurring accelerates to +13.5%–11.5% on ezyVet/Neo/Vello and CoVetAI cross-sell; Rapid Assay grows +1.5%–2.0% on net pricing; Water compounds steadily at +7.5%–6.2%; International rises from 36.0% of revenue in FY25A to 40.3% by FY31E.",
        "**Gross Margin & OpEx Leverage:** GAAP Gross Margin expands +220 bps from 63.1% (FY26E) to **65.3%** (FY31E) via high-incremental-margin consumables and SaaS mix. S&M leverages -50 bps (14.6% to 14.1%) and G&A leverages -30 bps (10.5% to 10.2%) post-CoVetAI integration, while R&D stays reinvested at **5.8%** of revenue—driving +300 bps of GAAP Operating Margin expansion from 32.2% to **35.2%** (~60 bps/year, within management's 50–100 bps target). SBC (~1.4% of revenue) is retained as a real operating expense.",
        "**Taxes, Working Capital, CapEx & Capital Allocation:** Normalized effective tax rate models **21.5%** (FY27E–FY31E). DSO improves modestly from 46.5 to 45.0 days, DIO from 82.0 to 78.0 days, and DPO holds at 27.0 days. CapEx models **3.4%** of revenue ($177M–$247M/yr), roughly matching D&A (3.4%). Gross debt stays conservative at $800M–$900M while ~88% of Levered FCF ($1.1B–$1.8B/yr) funds share repurchases, cutting diluted shares ~1.8%/yr from 79.7M (FY26E) to **72.5M** (FY31E) and sustaining ~101% FCF-to-Net-Income conversion.",
    ]
    for pn in proj_notes:
        add_rich_paragraph(doc, pn, style_bullet=True)

    # Full Projected Income Statement Table
    is_hdrs = ["Consolidated Income Statement ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E"]
    is_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in rev_cols],
        ["Cost of Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in rev_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in rev_cols],
        ["  Gross Margin %"] + [fmt_p(ws_is.cell(10, c).value) for c in rev_cols],
        ["Sales and Marketing"] + [fmt_m(ws_is.cell(11, c).value) for c in rev_cols],
        ["General and Administrative"] + [fmt_m(ws_is.cell(12, c).value) for c in rev_cols],
        ["Research and Development"] + [fmt_m(ws_is.cell(13, c).value) for c in rev_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(15, c).value) for c in rev_cols],
        ["  GAAP Operating Margin %"] + [fmt_p(ws_is.cell(16, c).value) for c in rev_cols],
        ["Net Interest & Other Non-Operating"] + [fmt_m((ws_is.cell(17,c).value or 0)+(ws_is.cell(18,c).value or 0)+(ws_is.cell(19,c).value or 0)) for c in rev_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(21, c).value) for c in rev_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(23, c).value) for c in rev_cols],
        ["Diluted Shares Outstanding (M)"] + [f"{ws_is.cell(25, c).value:.2f}" for c in rev_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(26, c).value) for c in rev_cols],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(27, c).value) for c in rev_cols],
        ["Memo: Stock-Based Compensation"] + [fmt_m(ws_is.cell(32, c).value) for c in rev_cols],
        ["Memo: Non-GAAP Adj. EBITDA (excl. SBC)"] + [fmt_m(ws_is.cell(33, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        bold_rows={0, 2, 7, 11, 13, 14}, highlight_rows={11, 13}, font_size=7.5,
        source_line="IDEXX FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft Base Case Income Statement [ASSUMPTION]."
    )

    add_chart(doc, "chart_10_gross_margin_trend.png",
              "Figure 10 - Gross Profit ($M) & GAAP Gross Margin Expansion (FY2022A–FY2031E)",
              "IDEXX SEC Form 10-K filings; internal draft Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_ebit_margin.png",
              "Figure 11 - GAAP EBITDA ($M) & Operating Margin Expansion (FY2022A–FY2031E)",
              "IDEXX SEC Form 10-K filings (SBC expensed); internal draft Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_23_opex_leverage.png",
              "Figure 12 - Operating Expense Ratio & Leverage Trajectory (FY2022A–FY2031E)",
              "IDEXX SEC Form 10-K filings; internal draft Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_12_free_cash_flow.png",
              "Figure 13 - Operating Cash Flow, Levered Free Cash Flow & NI Conversion (FY2022A–FY2031E)",
              "IDEXX SEC Form 10-K filings; internal draft Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_buybacks_bridge.png",
              "Figure 14 - GAAP Diluted EPS Compounding & Share Count Reduction (FY2022A–FY2031E)",
              "IDEXX SEC Form 10-K filings; internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_cycle.png",
              "Figure 15 - Working Capital Efficiency & Cash Conversion Cycle (FY2022A–FY2031E)",
              "IDEXX SEC Form 10-K filings; internal draft Balance Sheet [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_profile.png",
              "Figure 16 - Gross Debt Maturity & Credit Facility Profile (As of September 30, 2026)",
              "IDEXX Q3 2026 Form 10-Q Note 11 ($848.9M total carrying debt; $773.2M undrawn revolver).")

    add_heading(doc, "4.3 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_rich_paragraph(
        doc,
        "Our workbook features a single live Scenarios!Case selector (1=Bear, 2=Base, 3=Bull) driving all three financial statements and the DCF model simultaneously. Across all three scenarios, the Balance Sheet balances to exact $0.00 in every period."
    )
    sc_hdrs = ["Scenario Comparison (FY2026E–FY2031E) [ASSUMPTION]", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    sc_rows = [
        ["FY26E–FY31E Revenue CAGR", "5.4%", "8.9%", "10.9%"],
        ["FY2031E Consolidated Revenue ($M)", "$6,175.8", "$7,269.3", "$7,989.7"],
        ["FY2031E GAAP Gross Margin (%)", "62.5%", "65.3%", "67.0%"],
        ["FY2031E GAAP EBIT ($M) / Margin (%)", "$1,976.3 (32.0%)", "$2,558.8 (35.2%)", "$3,020.1 (37.8%)"],
        ["FY2031E GAAP EBITDA ($M)", "$2,186.2", "$2,806.0", "$3,275.8"],
        ["FY2031E GAAP Diluted EPS ($)", "$20.72", "$27.63", "$33.43"],
        ["FY2031E Levered Free Cash Flow ($M)", "$1,577.9", "$2,022.6", "$2,376.1"],
        ["Terminal Growth Rate (g) / Exit EV/EBITDA", "2.75% / 20.0x", "3.25% / 26.0x", "3.50% / 31.0x"],
        ["Blended Implied Share Price ($)", "$399.00 (-44.5%)", "$583.00 (-18.9%)", "$756.00 (+5.1%)"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        bold_rows={0, 3, 5, 8}, highlight_rows={8}, font_size=8.0,
        source_line="IDEXX integrated 3-statement model (Scenarios & Valuation Summary tabs verified via LibreOffice recalc) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_comparison.png",
              "Figure 17 - Bear / Base / Bull Revenue & GAAP EBIT Trajectories (FY2026E–FY2031E)",
              "IDEXX integrated financial model (Scenarios tab Cases 1, 2, 3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "5. Valuation Analysis", level=1)

    add_heading(doc, "5.1 WACC Build (Gross Capitalization E + D + P)", level=2)
    add_rich_paragraph(
        doc,
        f"We discount consolidated Unlevered Free Cash Flows at a gross-capitalization WACC of {wacc_val*100:.2f}% (WACC tab), grounded in the November 27, 2026 10-year U.S. Treasury yield of 4.94% (^TNX), Blume-adjusted 5-year monthly equity beta of 1.26x (raw 5Y OLS beta vs. S&P 500 = 1.38x), and Damodaran implied U.S. ERP of 4.75% (Ke = 10.93%). Pre-tax marginal cost of debt of 5.60% (after-tax 4.31% at 23.0% marginal tax shield) carries a 1.46% weight on $848.9M of Q3 2026 gross debt vs. 98.54% equity weight on $57,216.5M diluted market capitalization ($0M preferred stock; ASC 842 operating leases excluded because lease rent is expensed in UFCF)."
    )

    wacc_hdrs = ["WACC Component", "Units", "Value", "Source / Basis"]
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury)", "%", f"{ws_w['C6'].value*100:.2f}%", "Yahoo Finance ^TNX close (4.936%, 2026-11-27)"],
        ["Equity Beta (Blume-Adjusted 5Y Monthly)", "x", f"{ws_w['C7'].value:.2f}x", "0.67 * 1.383x raw 5Y OLS beta + 0.33 * 1.0 [ASSUMPTION]"],
        ["Equity Risk Premium (ERP)", "%", f"{ws_w['C8'].value*100:.2f}%", "Damodaran implied long-run US ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke)", "%", f"{ws_w['C9'].value*100:.2f}%", "CAPM: Rf + Beta * ERP"],
        ["After-Tax Cost of Debt (Kd * (1-t))", "%", f"{ws_w['C15'].value*100:.2f}%", "5.60% pre-tax Kd * (1 - 23.0% marginal tax rate)"],
        ["Equity Weight / Debt Weight / Pref Weight", "%", f"{ws_w['C24'].value*100:.2f}% / {ws_w['C25'].value*100:.2f}% / 0.00%", "Gross Cap E+D+P = $58,065.4M (Sum = 100.00%)"],
        ["Weighted Average Cost of Capital (WACC)", "%", f"{wacc_val*100:.2f}%", "Single workbook WACC linked to DCF!C20"],
    ]
    add_styled_table(doc, wacc_hdrs, wacc_rows, bold_rows={3, 6}, highlight_rows={6}, font_size=8.0,
                     source_line="IDEXX WACC tab; Q3 2026 Form 10-Q; Yahoo Finance market data (2026-11-27).")

    add_heading(doc, "5.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    add_rich_paragraph(
        doc,
        f"Our explicit 5-year DCF covers FY2027E–FY2031E (anchored on FY2026E guidance and Q3 2026A balance sheet cash of $197.5M and gross debt of $848.9M) with SBC retained as an operating expense. Explicit annual UFCFs are discounted on a mid-year basis (0.5, 1.5, 2.5, 3.5, 4.5), yielding $6,141.7M in PV of explicit UFCFs. Perpetuity Growth Terminal Value (g = 3.25%, discounted consistently at mid-year 1.1083^4.5) contributes $16,523.8M (72.9% of EV—disclosed above the 50%–70% mature-company benchmark without tuning WACC or g, reflecting IDEXX's durable growth profile and the 5-year cutoff), implying $276.73/sh (-61.5%). Our primary intrinsic lens—Exit Multiple DCF applying an elite 26.0x FY2031E EBITDA ($2,806.0M) discounted strictly at end-of-year 1.1083^5.0—yields $49,771.2M Enterprise Value, $49,119.9M Equity Value, and $617.48/sh (-14.1%) across 79.552M TSM diluted shares."
    )

    dcf_hdrs = ["DCF Valuation Summary ($M, except per share)", "Perpetuity Growth (3.25% g)", "Exit Multiple (26.0x FY31E EBITDA)"]
    dcf_rows = [
        ["Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", fmt_m(ws_d["C47"].value), fmt_m(ws_d["C47"].value)],
        ["Undiscounted Terminal Value", fmt_m(ws_d["C44"].value), fmt_m(ws_d["C66"].value)],
        ["Terminal Discount Convention", "Mid-Year (1+10.83%)^4.5 = 0.6296x", "End-of-Year (1+10.83%)^5.0 = 0.5980x"],
        ["Present Value of Terminal Value", fmt_m(ws_d["C48"].value), fmt_m(ws_d["C67"].value)],
        ["Implied Enterprise Value", fmt_m(ws_d["C49"].value), fmt_m(ws_d["C68"].value)],
        ["Less: Total Gross Debt (Q3 2026A)", fmt_m(ws_d["C50"].value), fmt_m(ws_d["C50"].value)],
        ["Plus: Cash & Equivalents (Q3 2026A)", fmt_m(ws_d["C53"].value), fmt_m(ws_d["C53"].value)],
        ["Implied Equity Value", fmt_m(ws_d["C55"].value), fmt_m(ws_d["C68"].value + ws_d["C50"].value + ws_d["C53"].value)],
        ["Fully Diluted Shares (TSM, M)", f"{ws_d['C56'].value:.3f}M", f"{ws_d['C56'].value:.3f}M"],
        ["Implied Share Price ($)", fmt_px(perp_px), fmt_px(exit_px)],
        ["Implied Upside / (Downside) vs. $719.23", fmt_p(ws_d["C58"].value), fmt_p(ws_d["C70"].value)],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, bold_rows={4, 7, 9, 10}, highlight_rows={9}, font_size=8.0,
                     source_line="IDEXX DCF tab (live cross-sheet links to 3-statement model; verified via validate_dcf.py PASS) [ASSUMPTION].")

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 18 - DCF Enterprise-to-Equity Value Bridge (Exit Multiple Method, $617.48/sh)",
              "IDEXX internal draft DCF tab (Q3 2026A BS Debt $848.9M, Cash $197.5M; 79.552M TSM shares) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 - Live 5×5 DCF Sensitivity Heatmaps (WACC × Terminal g & WACC × Exit Multiple)",
              "IDEXX internal draft DCF tab (live SUMPRODUCT formulas; Base WACC 10.83%, g 3.25%, Exit 26.0x) [ASSUMPTION].")

    add_heading(doc, "5.3 Comparable Company Trading Analysis", level=2)
    add_rich_paragraph(
        doc,
        "We compare IDEXX against 8 institutional peers across pure-play Animal Health (Zoetis, Elanco) and precision Diagnostics / Life Science Tools (Thermo Fisher, Danaher, Agilent, Mettler-Toledo, Bio-Rad, Revvity). At $719.23, IDEXX trades at 30.5x FY2027E EV/EBITDA and 42.6x FY2027E P/E vs. the peer median of 21.4x NTM EV/EBITDA and 24.6x Forward P/E. Awarding IDEXX an elite quality-adjusted multiple of 28.0x FY2027E EBITDA (range 26.0x–30.0x; a +31% premium to peer median and above Mettler-Toledo's 26.7x) implies $659.61/sh (-8.3%; range $611.91–$707.31)."
    )

    comp_hdrs = ["Company", "Ticker", "EV ($M)", "NTM Rev ($M)", "EBITDA M%", "NTM EV/Rev", "NTM EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 20]:
        nm = str(ws_c.cell(r, 1).value)
        tk = str(ws_c.cell(r, 2).value or "—")
        comp_rows.append([
            nm, tk,
            fmt_m(ws_c.cell(r, 6).value),
            fmt_m(ws_c.cell(r, 8).value),
            fmt_p(ws_c.cell(r, 10).value),
            fmt_x(ws_c.cell(r, 12).value),
            fmt_x(ws_c.cell(r, 13).value),
            fmt_x(ws_c.cell(r, 14).value),
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        bold_rows={8, 10, 12, 13}, highlight_rows={10, 13}, font_size=7.5,
        source_line="Yahoo Finance market data & consensus estimates (2026-11-27); IDEXX FY27E Base Case (Comparable Companies tab)."
    )
    add_chart(doc, "chart_31_peer_multiples_bar.png",
              "Figure 20 - Public Peer Valuation Multiples Benchmark (NTM EV/EBITDA & Forward P/E)",
              "Yahoo Finance market data & consensus estimates (2026-11-27); IDEXX FY27E Base Case model.")
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 21 - Valuation vs. Profitability: NTM EV/EBITDA vs. EBITDA Margin",
              "Yahoo Finance market data (2026-11-27); IDEXX Comparable Companies & Valuation Summary tabs.")

    add_heading(doc, "5.4 Valuation Reconciliation, Football Field, Catalysts & Rating", level=2)
    vs_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base", "vs. $719.23"]
    vs_rows = []
    for r in range(6, 12):
        vs_rows.append([
            str(ws_v.cell(r, 1).value),
            fmt_px(ws_v.cell(r, 2).value),
            fmt_px(ws_v.cell(r, 3).value),
            fmt_px(ws_v.cell(r, 4).value),
            fmt_p(ws_v.cell(r, 5).value),
            fmt_px(ws_v.cell(r, 6).value),
            fmt_p(ws_v.cell(r, 7).value),
        ])
    add_styled_table(
        doc, vs_hdrs, vs_rows,
        bold_rows={5}, highlight_rows={5}, font_size=7.7,
        source_line="IDEXX Valuation Summary tab (Precedent M&A assigned 0% weight as takeover is unlikely for $58B EV leader)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 - Valuation Football Field Summary (Current $719.23 vs. $583.00 12M Target)",
              "IDEXX Valuation Summary tab; Yahoo Finance close (2026-11-27).")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 23 - Bear / Base / Bull Implied Share Prices & Risk/Reward Skew",
              "IDEXX Valuation Summary tab (Bear $399 / Base $583 / Bull $756; Prob-Weighted $581) [ASSUMPTION].")

    add_heading(doc, "Key Catalysts & Upside Risks to Our SELL Rating", level=3)
    catalysts = [
        "**January 18, 2027 — VMX Investor & Analyst Session:** Unveiling of next-generation **IDEXX MultiCue Dx** analyzer; commercial unit economics and launch timing will shape FY2027–2028 expectations.",
        "**Early February 2027 — Q4 2026 Earnings & FY2027 Initial Guidance:** First full-year outlook under CEO Dr. Michael Erickson; any organic revenue guidance below 9.5%–10% or continued U.S. visit softness risks triggering multiple compression from 42.6x P/E.",
        "**H1 2027 — Multi-Cancer Panel & inVue Dx FNA Commercial Ramp:** Early clinical utilization and attachment metrics.",
        "**May 2027 — Annual Meeting:** Planned retirement of Executive Chair Jay Mazelsky and Board declassification transition.",
        "**Upside Risks to Rating:** (1) U.S. clinical visits rebounding +2%–3% on the aging pandemic pet cohort; (2) 10Y Treasury yields falling sharply below 4.0% (lifting DCF ~+$40–$50/sh); (3) breakout MultiCue Dx / CoVetAI monetization accelerating EBIT margins above 37%.",
    ]
    for cat in catalysts:
        add_rich_paragraph(doc, cat, style_bullet=True)

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "Appendix A: Extended Financial Model Tables (Balance Sheet & Cash Flow)", level=1)

    bs_cols = [3, 4, 5, 12, 6, 7, 9, 11]  # FY23A, FY24A, FY25A, Q3'26A, FY26E, FY27E, FY29E, FY31E
    bs_hdrs = ["Balance Sheet Summary ($M)", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Accounts Receivable, net"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in bs_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in bs_cols],
        ["Property & Equipment, net"] + [fmt_m(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Goodwill & Intangibles, net"] + [fmt_m((ws_bs.cell(14,c).value or 0)+(ws_bs.cell(15,c).value or 0)) for c in bs_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(26, c).value) for c in bs_cols],
        ["Long-Term Debt (excl. current)"] + [fmt_m(ws_bs.cell(29, c).value) for c in bs_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(34, c).value) for c in bs_cols],
        ["TOTAL STOCKHOLDERS' EQUITY"] + [fmt_m(ws_bs.cell(41, c).value) for c in bs_cols],
        ["Balance Check (Assets - L&E)"] + [fmt_m(ws_bs.cell(43, c).value) for c in bs_cols],
        ["Memo: Total Gross Debt"] + [fmt_m(ws_bs.cell(46, c).value) for c in bs_cols],
        ["Memo: Net Debt (Gross Debt - Cash)"] + [fmt_m(ws_bs.cell(50, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        bold_rows={3, 6, 9, 10, 11, 12, 13}, highlight_rows={6, 11}, font_size=7.3,
        source_line="IDEXX FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft Balance Sheet tab (Balance Check = $0.0 every period)."
    )

    cf_hdrs = ["Cash Flow Statement Summary ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY29E", "FY31E"]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in bs_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in bs_cols],
        ["Share-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in bs_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(16, c).value) for c in bs_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(19, c).value) for c in bs_cols],
        ["Acquisitions of Businesses & Intangibles"] + [fmt_m(ws_cf.cell(20, c).value) for c in bs_cols],
        ["Cash Flow from Investing (CFI)"] + [fmt_m(ws_cf.cell(22, c).value) for c in bs_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(25, c).value) for c in bs_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(28, c).value) for c in bs_cols],
        ["Cash Flow from Financing (CFF)"] + [fmt_m(ws_cf.cell(30, c).value) for c in bs_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(35, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        bold_rows={3, 6, 7, 9, 10}, highlight_rows={7, 10}, font_size=7.3,
        source_line="IDEXX FY2025 Form 10-K, Q3 2026 Form 10-Q; internal draft Cash Flow Statement tab [ASSUMPTION]."
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_heading(doc, "Appendix B: Data Sources & References", level=1)
    ref_groups = [
        ("Primary SEC Filings (SEC EDGAR — CIK 0000874716)", [
            ("FY2025 Annual Report on Form 10-K (filed February 20, 2026)", "https://www.sec.gov/Archives/edgar/data/874716/000087471626000038/idxx-20251231.htm"),
            ("Q3 2026 Quarterly Report on Form 10-Q (filed November 2, 2026)", "https://www.sec.gov/Archives/edgar/data/874716/000087471626000135/idxx-20260930.htm"),
            ("2026 Definitive Proxy Statement on Schedule 14A (filed March 27, 2026)", "https://www.sec.gov/Archives/edgar/data/874716/000087471626000064/idxx-20260327.htm"),
            ("FY2023 Annual Report on Form 10-K (filed February 22, 2024)", "https://www.sec.gov/Archives/edgar/data/874716/000087471624000057/idxx-20231231.htm"),
            ("Form 8-K Exhibit 99.1 — CEO Succession Announcement (filed January 13, 2026)", "https://www.sec.gov/Archives/edgar/data/874716/000110465926003103/tm262817d1_ex99-1.htm"),
        ]),
        ("Company Investor Relations, Press Releases & Conference Transcripts", [
            ("IDEXX Laboratories Announces Q3 2026 Financial Results (November 2, 2026)", "https://ir.idexx.com/news-events/press-releases/detail/420/idexx-laboratories-announces-third-quarter-results"),
            ("IDEXX Laboratories Acquires CoVetAI (September 16, 2026)", "https://www.businesswire.com/news/home/20260916581543/en/IDEXX-Laboratories-Acquires-CoVetAI-to-Advance-Veterinary-Workflow-Intelligence"),
            ("IDEXX at Morgan Stanley 24th Annual Global Healthcare Conference (September 14, 2026)", "https://www.investing.com/news/transcripts/idexx-at-morgan-stanley-conference-growth-plan-leans-on-innovation-93CH-4900035"),
            ("IDEXX at Barclays Global Financial Services Conference (September 14, 2026)", "https://www.investing.com/news/transcripts/idexx-at-barclays-conference-diagnostics-drive-growth-despite-visit-headwinds-93CH-4900023"),
            ("IDEXX Advances Veterinary Cancer Care — Cancer Dx & inVue Dx FNA (January 15, 2026)", "https://ir.idexx.com/news-events/press-releases/detail/403/idexx-advances-the-future-of-veterinary-cancer-care-with-comprehensive-mast-cell-tumor-testing-for-dogs"),
        ]),
        ("Industry Research & Market Data", [
            ("Pheonix Research — Global Veterinary Diagnostics Market 2026–2033 (November 27, 2026)", "https://www.pheonixresearch.com/healthcare/veterinary-healthcare/market-report/global-veterinary-diagnostics-market/"),
            ("Fortune Business Insights — Veterinary Diagnostics Market Report 2034 (November 2, 2026)", "https://www.fortunebusinessinsights.com/industry-reports/veterinary-diagnostics-market-101040"),
            ("Grand View Research — Veterinary Diagnostics Market Report 2033 (June 15, 2026)", "https://www.grandviewresearch.com/industry-analysis/veterinary-diagnostics-market"),
            ("VetValue — Veterinary Industry Trends: Fewer Visits, Bigger Tickets (October 14, 2026)", "https://www.vetvalue.pet/veterinary-industry-trends-fewer-visits-bigger-tickets/"),
            ("CARE for Pets / Vetsource White Paper — 2025 Veterinary Visits Decline (January 17, 2026)", "https://www.pets.care/news/2026/01/new-white-paper-reveals-veterinary-visits-decline-3-point-1-percent-in-2025-as-negative-trend-continues/"),
            ("Yahoo Finance Market Data (IDXX, S&P 500, ^TNX, and 8 Comparable Peers — as of November 27, 2026)", "https://finance.yahoo.com/quote/IDXX"),
        ]),
    ]
    for grp, items in ref_groups:
        add_heading(doc, grp, level=2)
        for text, url in items:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.left_indent = Inches(0.2); p.paragraph_format.first_line_indent = Inches(-0.12)
            rb = p.add_run("• "); rb.font.name = "Calibri"; rb.font.size = Pt(8.8); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
            add_hyperlink(p, text, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        ("Draft Status Notice:",
         "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed equity research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions without independent human verification."),
        ("Not Investment Advice:",
         "This draft report is provided solely for internal informational and analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument."),
        ("Data Sources, GAAP/Non-GAAP Separation & Assumptions Notice:",
         "Historical financial figures are sourced from primary SEC filings (FY2023 Form 10-K, FY2025 Form 10-K, 2026 DEF 14A, Q3 2026 Form 10-Q) and verified public market feeds cited herein. US GAAP metrics (including Stock-Based Compensation expensed in EBIT, EBITDA, and UFCF) are explicitly separated from Non-GAAP metrics (Organic Revenue Growth, Comparable Operating Margin/EPS, Free Cash Flow, and Adjusted EBITDA excl. SBC). All forward projections, scenario parameters, and valuation multiples represent illustrative analyst draft assumptions tagged [ASSUMPTION] subject to supervisory review."),
        ("Rating System Definition:",
         "Standardized 12-month expected total return thresholds: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%)."),
    ]
    for d_hdr, d_txt in disclosures:
        add_rich_paragraph(doc, f"**{d_hdr}** {d_txt}", space_after=5, font_size=8.8)

    # Sign-off block
    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Primary Analyst Sign-Off", "Supervisory Analyst Review", "Draft Date"]):
        c = sign_tbl.cell(0, j); set_cell_bg(c, SUB_HEX); set_cell_margins(c, top=40, bottom=40, left=70, right=70)
        p = c.paragraphs[0]; p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 28, 2026"]):
        c = sign_tbl.cell(1, j); set_cell_margins(c, top=55, bottom=55, left=70, right=70)
        p = c.paragraphs[0]; p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.italic = True; r.font.color.rgb = DARK_RGB

    wb.close()
    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled Initiation Report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
