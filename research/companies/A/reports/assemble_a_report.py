#!/usr/bin/env python3
"""
Assemble the institutional Initiating Coverage Report DOCX for
Agilent Technologies, Inc. (NYSE: A) from model_snapshot.json,
verified SEC primary data, and all 20 300-DPI charts.

Output: research/companies/A/reports/A_Initiation_Report_2026-11-30.docx
Strict QA: Zero raw markdown tokens, Calibri typography, <= 6.0" chart widths,
dense institutional formatting, prominent DRAFT banner, and full Disclosures appendix.
"""

from __future__ import annotations

import json
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/A/data"
CHART_DIR = REPO_ROOT / "research/companies/A/reports/charts"
OUT_DOCX = REPO_ROOT / "research/companies/A/reports/A_Initiation_Report_2026-11-30.docx"

SNAP = json.load(open(DATA_DIR / "model_snapshot.json"))
H = SNAP["headline"]
W = SNAP["wacc"]
D = SNAP["dcf"]
P = SNAP["periods"]

NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F4F6F9"
AMBER_BG = "FEF3C7"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
SLATE_RGB = RGBColor(0x64, 0x74, 0x8B)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
CRIMSON_RGB = RGBColor(0xB9, 0x1C, 0x1C)


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1"):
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


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Agilent Technologies (NYSE: A)  |  Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8)
    r1.font.color.rgb = SLATE_RGB
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    p._p.append(fld)


def add_running_header(section):
    hdr = section.header
    p = hdr.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE: AGILENT TECHNOLOGIES, INC. (NYSE: A)  |  HOLD  |  TARGET: $164.00  |  NOVEMBER 30, 2026")
    r.font.name = "Calibri"
    r.font.size = Pt(7.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_section_heading(doc: Document, num: str, title: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, NAVY_HEX)
    set_cell_margins(cell, top=65, bottom=65, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(f"{num}.  {title.upper()}")
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = WHITE_RGB
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(2)
    sp.paragraph_format.keep_with_next = True


def add_sub_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_body(doc: Document, text: str, bold_prefix: str | None = None, space_after: float = 4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(9.5)
        rb.font.bold = True
        rb.font.color.rgb = DARK_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.color.rgb = DARK_RGB
    return p


def add_bullet(doc: Document, bold_lead: str, text: str, symbol: str = "■ "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.5)
    rs.font.color.rgb = NAVY_RGB
    rb = p.add_run(bold_lead)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.3)
    rb.font.bold = True
    rb.font.color.rgb = DARK_RGB
    rt = p.add_run(text)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.3)
    rt.font.color.rgb = DARK_RGB
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2, right_align_from: int = 1):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        bg = MBLUE_HEX if is_hi else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (j == 0 and str(val).startswith(("Total", "Blended", "Net Revenue", "Operating Income", "GAAP EBITDA", "Net Income", "Free Cash Flow", "Implied", "Peer Median", "Agilent")))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc: Document, fname: str, fig_num: int, caption: str, width_in: float = 5.95):
    img_path = CHART_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc1 = p_cap.add_run(f"Figure {fig_num}: ")
    rc1.font.name = "Calibri"
    rc1.font.size = Pt(8.5)
    rc1.font.bold = True
    rc1.font.color.rgb = NAVY_RGB
    rc2 = p_cap.add_run(caption)
    rc2.font.name = "Calibri"
    rc2.font.size = Pt(8.5)
    rc2.font.italic = True
    rc2.font.color.rgb = SLATE_RGB


def build_report():
    doc = Document()
    # Configure margins (0.75 in L/R, 0.65 in T/B -> 7.0 in content width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.different_first_page_header_footer = True
        add_running_header(sec)
        add_page_number_footer(sec)

    # Set default Normal style to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET
    # =========================================================================
    # Draft Warning Strip
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    draft_tbl.columns[0].width = Inches(7.0)
    dc = draft_tbl.cell(0, 0)
    set_cell_bg(dc, AMBER_BG)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  ANALYST: [ANALYST NAME — REVIEW REQUIRED]")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.font.bold = True
    dr.font.color.rgb = CRIMSON_RGB

    # Navy Masthead Banner
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mast.autofit = False
    mast.columns[0].width = Inches(4.8)
    mast.columns[1].width = Inches(2.2)
    c0, c1 = mast.cell(0, 0), mast.cell(0, 1)
    set_cell_bg(c0, NAVY_HEX)
    set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c0, top=80, bottom=80, left=120, right=80)
    set_cell_margins(c1, top=80, bottom=80, left=80, right=120)

    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE  |  LIFE SCIENCES TOOLS & DIAGNOSTICS\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(8.5); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Agilent Technologies, Inc. (NYSE: A)\n")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(16); r0b.font.bold = True; r0b.font.color.rgb = WHITE_RGB
    r0c = p0.add_run("Strong Operational Inflection Priced In After +67% Rally; Initiate at HOLD ($164 Target)")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(9.5); r0c.font.italic = True; r0c.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING:  HOLD\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14); r1a.font.bold = True; r1a.font.color.rgb = RGBColor(0xFE, 0xF0, 0x8A)
    r1b = p1.add_run("12M Target: $164.00 (-8.9%)\n")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(10.5); r1b.font.bold = True; r1b.font.color.rgb = WHITE_RGB
    r1c = p1.add_run("Price (2026-11-27): $180.05\nReport Date: November 30, 2026")
    r1c.font.name = "Calibri"; r1c.font.size = Pt(8.5); r1c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)

    # Key Market & Valuation Strip (Compact 4-col grid)
    add_styled_table(
        doc,
        ["Market & Share Data", "Value", "Valuation & Capitalization", "Value"],
        [
            ["Current Share Price (2026-11-27)", "$180.05", "Market Cap (TSM Diluted, 284.1M shs)", "$51,156.3M ($51.16B)"],
            ["12M Target Price (Rounded / Raw)", "$164.00 ($164.19)", "Enterprise Value (EV, Net Debt $1,803M)", "$52,830.3M ($52.83B)"],
            ["Implied Price / Total Return", "-8.9% / -8.3%", "FY27E Non-GAAP P/E / GAAP P/E", "26.6x / 31.3x"],
            ["52-Week Trading Range", "$107.98 – $188.99", "LTM (FY26P) / FY27E GAAP EV/EBITDA", "26.7x / 23.5x"],
            ["Scenario Targets (Bear / Base / Bull)", "$122 / $164 / $199", "WACC / Terminal g / Exit Multiple", "9.69% / 3.00% / 21.0x"],
        ],
        col_widths=[2.1, 1.35, 2.25, 1.3],
        font_size=8.0,
        right_align_from=1,
    )

    # 4 Quantified Square Bullets
    add_bullet(
        doc, "Q4 FY2026 Inflection Confirms Multi-Year Recovery: ",
        "Agilent closed FY2026P (ended Oct 31, 2026; Form 8-K filed 2026-11-23) with $7,551M revenue (+8.7% reported / +6.6% core), culminating in +8.3% Q4 core growth across LDG (+9% core), ACG (+6% core), and AMG (+13% core). FY2027 guidance ($8.00B–$8.15B revenue; $6.73–$6.86 Non-GAAP EPS) validates durable momentum."
    )
    add_bullet(
        doc, "Reorganized Portfolio & $1.9B Strategic M&A Deepen Recurring Quality: ",
        "Non-instrumentation recurring revenue reached ~65.2% of total sales (9M FY26), anchored by ACG ($3,102M, 33.1% Non-GAAP margin) and strengthened by Biocare Medical ($950M pathology deal, June 2026) and BIOVECTRA ($925M specialty CDMO, Sept 2024). Ignite Operating System initiatives expanded FY26P GAAP operating margin +130 bps to 22.6% (+70 bps ex-$44M tariff refunds)."
    )
    add_bullet(
        doc, "Valuation Stretched After +67% Rally in a 4.94% 10Y Treasury World: ",
        "Shares surged +66.7% from $107.98 (May 2026) to $180.05 (52W high $188.99 on Nov 24). At 26.7x LTM GAAP EV/EBITDA (+3.3x premium to the 23.4x peer median) and 26.6x FY27E Non-GAAP EPS, upside is capped. Our blended 55% DCF ($167.87 Exit Multiple / $95.54 Perpetuity) + 45% Peer Comps ($172.15 EV/EBITDA / $180.31 P/E) yields a $164.00 target (-8.9%)."
    )
    add_bullet(
        doc, "Unfavorable 3:1 Risk/Reward Skew Warrants Disciplined HOLD: ",
        "Downside to our Bear Case ($122, -32.2%, driven by China localization/tariffs, NIH funding pressure, or Biocare integration lag) far outweighs Bull Case upside ($199, +10.5%). We initiate at HOLD and await a pullback into the $140–$150 range before turning constructive."
    )

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_vs_sp500.png", 1, "Agilent Technologies (NYSE: A) 2-Year Share Price vs. Rebased S&P 500, 52-Week Range & $164 Target Price.", width_in=5.55)

    # Compact Financial Summary Table (Top of Page 2 followed immediately by Section 1 — zero whitespace gap!)
    fin_cols = ["FY2024A", "FY2025A", "FY2026P", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    add_styled_table(
        doc,
        ["Summary Financials ($M, exc. EPS)"] + fin_cols,
        [
            ["Net Revenue"] + [f"${SNAP['is']['revenue'][p]:,.0f}" for p in fin_cols],
            ["YoY Growth (%)"] + [f"{SNAP['is']['rev_growth'][p]*100:+.1f}%" for p in fin_cols],
            ["GAAP Gross Margin (%)"] + [f"{SNAP['is']['gross_margin'][p]*100:.1f}%" for p in fin_cols],
            ["GAAP Operating Income (EBIT)"] + [f"${SNAP['is']['ebit'][p]:,.0f}" for p in fin_cols],
            ["GAAP EBIT Margin (%)"] + [f"{SNAP['is']['ebit_margin'][p]*100:.1f}%" for p in fin_cols],
            ["GAAP EBITDA"] + [f"${SNAP['is']['ebitda'][p]:,.0f}" for p in fin_cols],
            ["GAAP Diluted EPS ($)"] + [f"${SNAP['is']['gaap_eps'][p]:.2f}" for p in fin_cols],
            ["Non-GAAP Diluted EPS ($ — Memo)"] + [f"${SNAP['is']['ng_eps'][p]:.2f}" for p in fin_cols],
            ["Free Cash Flow (FCF)"] + [f"${SNAP['cf']['fcf'][p]:,.0f}" for p in fin_cols],
        ],
        col_widths=[2.1] + [0.70]*7,
        highlight_rows={0, 6, 8},
        font_size=7.6,
        right_align_from=1,
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, RATING & CATALYST FRAMEWORK
    # =========================================================================
    add_section_heading(doc, "1", "Investment Thesis, Rating & Catalyst Framework")
    add_body(
        doc,
        "We initiate coverage of Agilent Technologies, Inc. (NYSE: A) with a HOLD rating and a 12-month price target of $164.00, implying -8.9% price return (-8.3% total return including the 0.6% dividend yield) from the November 27, 2026 close of $180.05. Our HOLD stance reflects a sharp dichotomy between Agilent's accelerating operational fundamentals — arguably the strongest in three years — and a fully valued stock price following a +66.7% six-month rally that leaves scant margin of safety in a 4.94% 10-Year US Treasury interest rate environment."
    )
    add_body(
        doc,
        "Over the past 24 months, CEO Padraig McDonnell (appointed May 2024) and CFO Adam Elinoff (appointed November 2025 from Amgen) have executed a textbook strategic repositioning. Agilent replaced its legacy division layout with three market-focused reportable segments — Life Sciences and Diagnostics Markets Group (LDG), Agilent CrossLab Group (ACG), and Applied Markets Group (AMG) — deployed its enterprise-wide Ignite Operating System to drive procurement, pricing, and OpEx efficiency, and invested $1.88B across BIOVECTRA ($925M, Sept 2024) and Biocare Medical ($950M, June 2026) to scale high-margin specialty CDMO and clinical immunohistochemistry (IHC) pathology. Coupled with the Infinity III LC instrument replacement cycle and legally mandated PFAS environmental testing, Agilent exited FY2026 with +8.3% Q4 core revenue growth and initiated FY2027 guidance of $8.00B–$8.15B revenue (+5.0% to +7.0% core) and $6.73–$6.86 Non-GAAP EPS."
    )
    add_body(
        doc,
        "Nevertheless, institutional valuation discipline prevents us from chasing shares at $180.05. At 26.7x LTM (FY26P) GAAP EV/EBITDA, Agilent trades at a +3.3x premium to our 8-company Life Sciences Tools peer median (23.4x) despite posting slightly lower LTM EBITDA margins (26.2% vs. 27.7% peer median). Furthermore, when Stock-Based Compensation ($135M in FY26P; $146M–$175M forecast) is properly treated as an economic expense and cash flows are discounted at Agilent's 9.69% gross-debt WACC, our Exit Multiple DCF (21.0x FY31E GAAP EBITDA) implies $167.87 and our Perpetuity Growth DCF (g = 3.00%) implies $95.54. Blending 55% intrinsic DCF and 45% peer multiples arrives at $164.19 ($164.00 rounded). We outline four thesis pillars, explicit disconfirming evidence, and upcoming catalysts below."
    )

    add_sub_heading(doc, "1.1 Four Core Thesis Pillars & Key Tracking Indicators")
    add_bullet(doc, "Pillar 1 — Biopharma Replacement Cycle & Infinity III LC Adoption: ", "Biopharma/pharma represents 36.1% of revenue and jumped +10.6% in 9M FY26. Track LDG core growth (>= +6.5% core / +9.5% reported in FY27E) and sustained book-to-bill > 1.0x.")
    add_bullet(doc, "Pillar 2 — ACG Recurring Compounding Powerhouse: ", "Generating $3,102M revenue (41.1% mix) at a 33.1% Non-GAAP operating margin, ACG provides downside protection through cycles. Track non-instrumentation recurring share climbing above 66% in FY27E.")
    add_bullet(doc, "Pillar 3 — Ignite Operating System Margin Expansion: ", "Stripping out $44M (+60 bps) of non-recurring FY26P tariff refunds, underlying Non-GAAP operating margin expanded +110 bps to 26.8% in FY26P. Management guides +70 bps ex-tariff expansion in FY27E (~27.5%); we model GAAP EBIT margin rising from 22.6% to 27.4% by FY31E.")
    add_bullet(doc, "Pillar 4 — M&A Integration & Fortress Balance Sheet Conversion: ", "Track Biocare Medical cross-sell into Dako clinical accounts, BIOVECTRA/NASD CDMO utilization, >=100% FCF/Net Income conversion in FY27E–FY31E, and retirement of $600M 4.20% 2027 Senior Notes in September 2027.")

    add_sub_heading(doc, "1.2 Upcoming Catalysts & Milestones Calendar")
    add_styled_table(
        doc,
        ["Expected Date", "Catalyst / Event", "Key Analytical Focus"],
        [
            ["Late Dec 2026", "FY2026 Form 10-K Filing", "Audited FY26 financials, final Biocare purchase price allocation, full-year China & end-market split."],
            ["Late Feb 2027", "Q1 FY2027 Earnings Release", "Execution vs. Q1 guide ($1.96B–$2.00B rev, $1.54–$1.57 Non-GAAP EPS); Infinity III & China orders."],
            ["Mar 2027", "Annual Shareholder Meeting", "Board declassification vote; governance updates under new Board Chair Dow R. Wilson."],
            ["Jun 2027", "Biocare 1-Year Anniversary", "Transition of $950M Biocare pathology franchise into core organic growth base; margin accretion check."],
            ["Sep 2027", "$600M 2027 Notes Maturity", "Cash retirement of 4.20% Senior Notes reducing gross debt to $3.05B and net leverage to ~0.35x."],
        ],
        col_widths=[1.2, 2.0, 3.8],
        font_size=8.2,
        right_align_from=3,
    )

    # =========================================================================
    # SECTION 2: COMPANY HERITAGE, LEADERSHIP & GOVERNANCE
    # =========================================================================
    add_section_heading(doc, "2", "Company Heritage, Executive Leadership & Corporate Governance")
    add_body(
        doc,
        "Spun out of Hewlett-Packard Company in November 1999 (NYSE: A), Agilent Technologies inherited HP's foundational analytical instrumentation portfolio and systematically transformed over 25 years into a pure-play life sciences, diagnostics, and applied chemical testing powerhouse. Key strategic milestones include the $1.5B acquisition of Varian (2010, expanding spectroscopy and consumables), the $2.2B acquisition of Dako A/S (2012, establishing global clinical IHC pathology and companion diagnostics leadership), the November 2014 spin-off of Keysight Technologies (divesting electronic measurement), the $1.17B acquisition of BioTek Instruments (2019, cell analysis), over $725M in organic CapEx building out the NASD therapeutic oligonucleotide CDMO trains in Colorado, the September 2024 acquisition of BIOVECTRA ($925M headline / $915M net assets acquired, adding biologics/HPAPI/LNP CDMO scale in Canada), the November 2024 market-focused segment reorganization under CEO Padraig McDonnell, and the June 24, 2026 acquisition of Biocare Medical ($950M net cash, broadening clinical/research IHC pathology)."
    )
    add_body(
        doc,
        "Agilent employs approximately 18,000+ people globally (rising slightly post-Biocare) with $2,782M in long-lived physical assets (FY25 Form 10-K Note 21) concentrated in the United States ($1,643M, 59.1%), Germany ($322M, 11.6% — Waldbronn LC manufacturing hub), Canada ($285M, 10.2% — BIOVECTRA CDMO), and Rest of World ($532M, 19.1% — Singapore, Shanghai, Penang, Denmark). Notably, Agilent's renegotiated Singapore tax holiday runs through 2030, underpinning its structurally low ~15%–16% effective tax rate."
    )

    add_sub_heading(doc, "2.1 Executive Leadership & Board Refreshment (2026 DEF 14A & Form 8-Ks)")
    add_styled_table(
        doc,
        ["Executive / Chair", "Title", "Tenure & Institutional Credentials"],
        [
            ["Padraig McDonnell (54)", "President & CEO", "CEO since May 2024 (26+ yr Agilent/HP veteran). Former COO, CCO & President of ACG (2020–2024). Architect of FY25 reorg & Ignite Operating System."],
            ["Adam S. Elinoff (48)", "SVP & CFO", "Appointed Nov 17, 2025 (replacing Interim CFO Rodney Gonsalves after Robert McMahon's July 2025 exit). 19-year Amgen finance leader (VP Finance/Treasurer, Regional CFO EMEA/LatAm/Canada)."],
            ["Simon May (54)", "SVP & Pres., LDG", "Joined May 2024 from Bio-Rad (EVP & President, Life Science Group, 2022–2024; 10 yrs at Bio-Rad) and 10 yrs prior at Thermo Fisher Scientific."],
            ["Angelica A. Riemann (55)", "SVP & Pres., ACG", "Appointed Feb 2024; previously led CrossLab Services (2021–2024) and Chemistries & Supplies (2019–2021). Oversees $3.1B recurring engine."],
            ["Mike Zhang (50)", "SVP & Pres., AMG", "Appointed Nov 2024; 24-yr Agilent veteran, former VP/GM Gas Phase Separations & GM of Shanghai manufacturing site (2016–2019)."],
            ["Dow R. Wilson", "Independent Board Chair", "Elected Chair Sept 4, 2026 (succeeding 23-yr director Koh Boon Hwee). Former Varian Medical Systems CEO. Joined by ex-Stryker CFO Glenn Boehnlein on Sept 4, 2026."],
        ],
        col_widths=[1.6, 1.4, 4.0],
        font_size=8.0,
        right_align_from=3,
    )
    add_body(
        doc,
        "Corporate governance is shareholder-aligned: long-term performance awards (LTPP) tie 3-year executive vesting directly to relative TSR and EPS (0%–200% payout), Board size is streamlining from 11 to 10 following Dr. George Scangos's retirement effective December 1, 2026 (Form 8-K filed 2026-11-20), and Agilent proposed a 3-year Board declassification amendment in its 2026 DEF 14A."
    )

    # =========================================================================
    # SECTION 3: BUSINESS MODEL & REORGANIZED SEGMENT DEEP-DIVE
    # =========================================================================
    add_section_heading(doc, "3", "Business Model & Three Reorganized Reportable Segments")
    add_body(
        doc,
        "Effective Q1 FY2025 (recast historically to FY2023 in FY2025 Form 10-K Note 21), Agilent consolidated its analytical and clinical portfolios around customer workflows across three reportable segments. This structure pairs capital-equipment innovation in LDG and AMG with high-margin recurring attach across ACG:"
    )
    add_styled_table(
        doc,
        ["Segment", "FY23A Rev", "FY24A Rev", "FY25A Rev", "FY26P Rev", "FY26P Mix", "FY26P Core Gr.", "FY26P Non-GAAP OpInc (Mgn)"],
        [
            ["Life Sciences & Diagnostics (LDG)", "$2,780M", "$2,466M", "$2,726M", "$3,000M", "39.7%", "+7% (+10% rep)", "$664M (22.1%, +240 bps)"],
            ["Agilent CrossLab Group (ACG)", "$2,656M", "$2,747M", "$2,908M", "$3,102M", "41.1%", "+5% (+7% rep)", "$1,028M (33.1%, +60 bps)"],
            ["Applied Markets Group (AMG)", "$1,397M", "$1,297M", "$1,314M", "$1,449M", "19.2%", "+9% (+10% rep)", "$376M (26.0%, +310 bps)"],
            ["Total Reportable Segments", "$6,833M", "$6,510M", "$6,948M", "$7,551M", "100.0%", "+6.6% (+8.7% rep)", "$2,068M (27.4%, +170 bps)"],
        ],
        col_widths=[1.85, 0.65, 0.65, 0.65, 0.65, 0.58, 0.87, 1.10],
        highlight_rows={3},
        font_size=7.6,
        right_align_from=1,
    )

    add_bullet(doc, "Life Sciences and Diagnostics Markets Group (LDG — $3,000M FY26P, 39.7% Mix): ", "Integrates LC/LC-MS analytical platforms (spearheaded by the AI-assisted Infinity III LC upgrade cycle), Dako clinical IHC/companion diagnostics, the newly acquired $950M Biocare Medical pathology franchise ($33M partial FY26P revenue; $23M in Q4 FY26), cell analysis (BioTek/Seahorse), genomics, and specialty biopharma CDMO (NASD oligonucleotides + BIOVECTRA biologics/HPAPI/LNP). LDG surged +12% reported (+9% core) in Q4 FY26 to $843M with a 25.9% Q4 operating margin.")
    add_bullet(doc, "Agilent CrossLab Group (ACG — $3,102M FY26P, 41.1% Mix): ", "Agilent's highest-margin cash engine (33.1% FY26P operating margin; 34.5% in Q4 FY26), encompassing chromatography columns, sample prep consumables, multi-vendor enterprise laboratory services, laboratory automation, and OpenLab software/informatics. ACG proved its resilience by growing +3.4% in FY2024 even during the biotech capex freeze, and generates nearly half of consolidated segment profit.")
    add_bullet(doc, "Applied Markets Group (AMG — $1,449M FY26P, 19.2% Mix): ", "Global #1 market leader in Gas Chromatography (8890 / Intuvo), GC-MS, ICP-MS/spectroscopy, and vacuum products serving chemicals, semiconductor/battery materials, food safety, and environmental PFAS testing. AMG delivered an impressive +13% core Q4 FY26 rebound ($398M, 29.4% Q4 operating margin) and +310 bps full-year margin expansion to 26.0%.")

    add_chart(doc, "chart_03_revenue_by_segment.png", 2, "Revenue by Reportable Segment Stacked Area (FY23A–FY31E, Base Case) — LDG & ACG Exceed $4.1B Each by FY31E.")
    add_chart(doc, "chart_07_segment_margins_fy23_26.png", 3, "Reportable Segment Non-GAAP Operating Margin Inflection Across All Three Segments (FY23A–FY26P).")

    # =========================================================================
    # SECTION 4: END-MARKET, RECURRING MIX & GEOGRAPHIC DISAGGREGATION
    # =========================================================================
    add_section_heading(doc, "4", "End-Market, Revenue-Type & Geographic Disaggregation")
    add_body(
        doc,
        "Agilent's revenue diversification across six end markets insulates earnings from single-vertical shocks. Crucially, Academia & Government accounts for just 7.8% of FY2025 revenue (7.1% in 9M FY2026) — far lower than academic-heavy peers Bruker or Bio-Rad — shielding Agilent from U.S. NIH budget constraints. Meanwhile, four core commercial verticals (Pharma/Biopharma, Chemicals/Advanced Materials, Diagnostics/Clinical, and Environmental/Forensics) all posted +8.1% to +11.8% YoY growth in 9M FY2026 (Q3 FY26 Form 10-Q Note 4)."
    )
    add_styled_table(
        doc,
        ["End Market", "FY23A", "FY24A", "FY25A", "FY25 Mix", "9M FY25", "9M FY26", "9M YoY"],
        [
            ["Pharmaceutical & Biopharmaceutical", "$2,433M", "$2,242M", "$2,507M", "36.1%", "$1,817M", "$2,010M", "+10.6%"],
            ["Chemicals & Advanced Materials", "$1,543M", "$1,495M", "$1,561M", "22.5%", "$1,147M", "$1,264M", "+10.2%"],
            ["Diagnostics & Clinical", "$966M", "$964M", "$1,029M", "14.8%", "$753M", "$842M", "+11.8%"],
            ["Environmental & Forensics", "$662M", "$650M", "$674M", "9.7%", "$494M", "$534M", "+8.1%"],
            ["Food", "$628M", "$592M", "$637M", "9.2%", "$472M", "$471M", "-0.2%"],
            ["Academia & Government", "$601M", "$567M", "$540M", "7.8%", "$404M", "$390M", "-3.5%"],
            ["Total Disaggregated Revenue", "$6,833M", "$6,510M", "$6,948M", "100.0%", "$5,087M", "$5,511M", "+8.3%"],
        ],
        col_widths=[2.35, 0.65, 0.65, 0.65, 0.65, 0.68, 0.68, 0.69],
        highlight_rows={6},
        font_size=7.9,
        right_align_from=1,
    )

    add_chart(doc, "chart_05_revenue_by_end_market.png", 4, "Six End Markets Disaggregation (FY25A Revenue Mix) & 9M FY26 Reported YoY Growth — Commercial Verticals Up +8% to +12%.")
    add_chart(doc, "chart_06_recurring_vs_instruments.png", 5, "Structural Shift Toward Recurring Non-Instrumentation Revenue (59.9% in FY23A to 65.2% in 9M FY26).")
    add_chart(doc, "chart_04_revenue_by_geography.png", 6, "Geographic Revenue Disaggregation (Americas 40.4%, APAC 31.9%, Europe 27.7%) & China Exposure Moderation (20.2% to 17.6%).")

    add_body(
        doc,
        "Geographically, China (including Hong Kong) moderated from 20.2% of revenue ($1,383M) in FY2023 to 17.6% ($1,224M) in FY2025 as Americas ($2,806M, 40.4%) and Europe ($1,923M, 27.7%) outpaced Asia Pacific ($2,219M, 31.9%). In 9M FY2026, Europe (+10.2%) and Americas (+8.5%) led growth while Asia Pacific recovered to +6.5% ($1,768M). Although Agilent's Shanghai manufacturing facility mitigates localized procurement headwinds, China remains a key geopolitical watchpoint."
    )

    # =========================================================================
    # SECTION 5: Q4 FY2026 FINANCIAL REVIEW & FY2027 OUTLOOK
    # =========================================================================
    add_section_heading(doc, "5", "Q4 FY2026 & Full-Year FY2026 Results Review and FY2027 Outlook")
    add_body(
        doc,
        "Agilent's November 23, 2026 Q4 Form 8-K demonstrated broad-based acceleration: Q4 FY2026 revenue of $2,040M beat expectations (+9.6% reported / +8.3% core), lifting full-year FY2026P revenue +8.7% (+6.6% core) to $7,551M. Quarterly revenue expanded sequentially in every quarter of FY2026 ($1,798M → $1,835M → $1,878M → $2,040M). GAAP Gross Margin expanded +210 bps to 54.6%, driving GAAP Operating Income up +15.3% to $1,705M (22.6% margin, +130 bps YoY) and GAAP Diluted EPS up +12.7% to $5.15 ($1,457M Net Income)."
    )
    add_body(
        doc,
        "Quality-of-Earnings & Strict GAAP vs. Non-GAAP Separation: Both GAAP and Non-GAAP FY2026P operating income included a $44M (+60 bps; $24M in Q4) net benefit from tariff refunds ($37M / $0.13 per share after tax). Excluding this non-recurring benefit, underlying FY2026P GAAP operating margin was 22.0% (+70 bps YoY) and Non-GAAP operating margin was 26.8% (+110 bps YoY vs. 25.7% in FY25). Non-GAAP operating income of $2,068M (27.4% margin) excluded $363M of GAAP items ($124M Ignite transformation, $86M intangible amortization, $50M restructuring, $35M M&A integration, $68M other) while keeping Stock-Based Compensation ($135M) strictly expensed."
    )
    add_styled_table(
        doc,
        ["FY2027 Guidance vs. Base Model", "FY2026P Actual", "Mgmt FY2027 Guidance", "Analyst FY2027E Base", "Analytical Assessment"],
        [
            ["Net Revenue", "$7,551M (+8.7%)", "$8,000M–$8,150M (+6%–8% rep)", "$8,116.3M (+7.5% rep)", "Upper half of guide; ~$87M Biocare wrap + ~6.3% core."],
            ["Non-GAAP Operating Margin", "27.4% (26.8% ex-TR)", "~27.5% (+70 bps ex-TR)", "27.5% ($2,229.7M)", "Aligned with Ignite ramp; zero tariff refunds assumed."],
            ["GAAP Operating Margin", "22.6% (22.0% ex-TR)", "Not formally guided", "23.8% ($1,931.7M)", "+180 bps ex-TR expansion as restructuring moderates."],
            ["Non-GAAP Diluted EPS", "$6.34 ($6.21 ex-TR)", "$6.73–$6.86 (+8.5–10.5% ex-TR)", "$6.77", "Dead-center of guidance ($6.80 midpoint)."],
            ["GAAP Diluted EPS", "$5.15 ($5.02 ex-TR)", "Not formally guided", "$5.76 (+11.8% YoY)", "Incorporates ~$108M/yr intang. amort ($27M/qtr guide)."],
        ],
        col_widths=[1.55, 1.15, 1.50, 1.15, 1.65],
        font_size=7.7,
        right_align_from=1,
    )

    add_chart(doc, "chart_02_revenue_trajectory_10yr.png", 7, "10-Year Consolidated Revenue Trajectory & YoY Growth Rate (FY22A–FY31E, Base Case).")
    add_chart(doc, "chart_08_gross_operating_margin_expansion.png", 8, "10-Year Profitability Expansion: GAAP Gross, EBITDA, EBIT & Non-GAAP Operating Margins (FY22A–FY31E).")
    add_chart(doc, "chart_09_gaap_vs_nongaap_ebit_bridge.png", 9, "FY2026P GAAP-to-Non-GAAP Operating Income Bridge ($M) Highlighting $44M Tariff Refunds & Embedded SBC.")
    add_chart(doc, "chart_10_eps_trajectory_gaap_vs_nongaap.png", 10, "10-Year GAAP vs. Non-GAAP Diluted EPS Trajectory (FY22A–FY31E) Anchored to FY2027 Management Guidance.")

    # =========================================================================
    # SECTION 6: INDUSTRY LANDSCAPE, TAM & COMPETITIVE MOAT
    # =========================================================================
    add_section_heading(doc, "6", "Industry Landscape, TAM Sizing & Competitive Moat Assessment")
    add_body(
        doc,
        "Agilent addresses an estimated ~$85B–$95B serviceable addressable market [ASSUMPTION] spanning Chromatography & Mass Spectrometry (~$24B, 6%–7% CAGR), Lab Consumables, Services & Informatics (~$32B, 6%–8% CAGR), Clinical IHC Pathology & Companion Diagnostics (~$12B, 7%–9% CAGR), and Oligonucleotide & Specialty Biologics CDMO (~$18B+, 10%–14% CAGR). Four secular vectors support durable mid-to-high single-digit industry compounding through 2031: (1) the deferred biopharma analytical fleet replacement cycle (Infinity III LC), (2) legally binding US EPA (4 ppt) and EU PFAS drinking water testing mandates, (3) AI-assisted autonomous QC lab digitization addressing technician shortages, and (4) Western biopharma supply-chain reshoring favoring GMP CDMOs like NASD and BIOVECTRA."
    )
    add_body(
        doc,
        "Economic Moat Assessment — WIDE: Agilent's competitive moat rests on regulatory method lock-in (re-validating FDA/USP/EPA drug-master-file SOPs on competing LC/GC hardware imposes prohibitive time and compliance costs), massive installed-base attach via CrossLab's multi-vendor service footprint (~65% recurring mix), and deep proprietary IP across column chemistries, ion optics, and FDA-approved Dako/Biocare companion diagnostic assays. Key rivals include mega-cap integrators Thermo Fisher Scientific (TMO) and Danaher (DHR — SCIEX, Leica Biosystems, Phenomenex), pure-play LC/MS rival Waters (WAT — newly scaled via its BD Biosciences/Dx combination), Mettler-Toledo (MTD), Revvity (RVTY), Bruker (BRKR), Bio-Rad (BIO), and Illumina (ILMN)."
    )
    add_chart(doc, "chart_16_peer_ev_ebitda_vs_margin.png", 11, "Life Sciences Tools Peer Regression: EV / LTM EBITDA vs. LTM EBITDA Margin (Agilent Trades Above Trendline).")
    add_chart(doc, "chart_17_peer_valuation_multiples.png", 12, "Peer Valuation Multiples Benchmarking: EV / LTM EBITDA (26.7x vs. 23.4x Median) & NTM P/E (26.6x vs. 26.6x Median).")

    # =========================================================================
    # SECTION 7: FINANCIAL MODEL, CASH FLOW & CAPITAL ALLOCATION
    # =========================================================================
    add_section_heading(doc, "7", "Financial Projections, Cash Flow Generation & Balance Sheet")
    add_body(
        doc,
        "Our Base Case integrated 3-statement model (A_Financial_Model_2026-11-30.xlsx, 1,342 live formulas, zero balance sheet errors across all three scenarios) projects consolidated revenue growing at a +6.4% 5-year CAGR from $7,551M (FY26P) to $10,314M (FY31E). Segment CAGRs reflect LDG compounding +7.4% ($3,000M → $4,285M, led by FY27 Biocare wrap, Infinity III LC, and CDMO ramp), ACG compounding +6.1% ($3,102M → $4,171M), and AMG compounding +5.1% ($1,449M → $1,858M). Ignite procurement, pricing, and operating leverage expand GAAP Gross Margin +260 bps (54.6% → 57.2%) and GAAP EBIT Margin +480 bps (22.6% → 27.4%), driving GAAP Diluted EPS from $5.15 to $9.07 (+12.0% CAGR) and Non-GAAP EPS from $6.34 to $10.16 (+9.9% CAGR). We explicitly model a +150 bps GAAP effective tax rate step-up to 18.5% in FY31E following the 2030 expiration/renewal window of Agilent's Singapore tax holiday."
    )
    add_body(
        doc,
        "Cash Flow & Capital Allocation: With heavy NASD/BIOVECTRA facility expansion largely complete, CapEx moderates from 5.9% of revenue in FY25A and 4.7% ($354M) in FY26P toward 3.8% ($392M) by FY31E. Free Cash Flow accelerates from $1,297M (17.2% margin, 89% NI conversion) in FY26P to $1,770M in FY27E and $2,551M in FY31E (24.7% FCF margin, ~104% NI conversion). We model Agilent retiring its $600M 4.20% Senior Notes at September 2027 maturity from cash, refinancing remaining 2029–2034 tranches par-for-par ($3,050M stable gross debt), growing dividends +5%/yr ($1.07 → $1.30/sh), and deploying $3.5B in cumulative FY27E–FY31E share repurchases ($500M–$900M/yr) while transitioning to a net cash position by FY2028E. ROIC expands steadily from 15.4% (FY26P, post-Biocare goodwill) to 23.0% by FY31E — consistently exceeding WACC (9.69%) by +570 to +1,330 bps."
    )

    # Full 10-Year Model Table (FY22A-FY31E split cleanly across 10 columns or FY22A-FY26P & FY27E-FY31E)
    add_sub_heading(doc, "7.1 Integrated 10-Year Financial Model Summary (USD Millions, Except Per-Share Data)")
    short_hdrs = [p.replace("FY20", "FY") for p in P]
    add_styled_table(
        doc,
        ["Metric ($M)"] + short_hdrs,
        [
            ["Net Revenue"] + [f"{SNAP['is']['revenue'][p]:,.0f}" for p in P],
            ["  LDG Segment"] + [f"{SNAP['segments']['LDG'][p]:,.0f}" if isinstance(SNAP['segments']['LDG'][p], (int, float)) else "N/A" for p in P],
            ["  ACG Segment"] + [f"{SNAP['segments']['ACG'][p]:,.0f}" if isinstance(SNAP['segments']['ACG'][p], (int, float)) else "N/A" for p in P],
            ["  AMG Segment"] + [f"{SNAP['segments']['AMG'][p]:,.0f}" if isinstance(SNAP['segments']['AMG'][p], (int, float)) else "N/A" for p in P],
            ["Gross Profit (GAAP)"] + [f"{SNAP['is']['gross_profit'][p]:,.0f}" for p in P],
            ["  Gross Margin (%)"] + [f"{SNAP['is']['gross_margin'][p]*100:.1f}%" for p in P],
            ["Operating Income (EBIT)"] + [f"{SNAP['is']['ebit'][p]:,.0f}" for p in P],
            ["  EBIT Margin (%)"] + [f"{SNAP['is']['ebit_margin'][p]*100:.1f}%" for p in P],
            ["GAAP EBITDA"] + [f"{SNAP['is']['ebitda'][p]:,.0f}" for p in P],
            ["Net Income (GAAP)"] + [f"{SNAP['is']['net_income'][p]:,.0f}" for p in P],
            ["GAAP Diluted EPS ($)"] + [f"${SNAP['is']['gaap_eps'][p]:.2f}" for p in P],
            ["Non-GAAP EPS ($ Memo)"] + [f"${SNAP['is']['ng_eps'][p]:.2f}" for p in P],
            ["Operating Cash Flow"] + [f"{SNAP['cf']['cfo'][p]:,.0f}" for p in P],
            ["CapEx"] + [f"({abs(SNAP['cf']['capex'][p]):,.0f})" for p in P],
            ["Free Cash Flow (FCF)"] + [f"{SNAP['cf']['fcf'][p]:,.0f}" for p in P],
            ["Gross Debt"] + [f"{SNAP['bs']['total_debt'][p]:,.0f}" for p in P],
            ["Cash & Equivalents"] + [f"{SNAP['bs']['cash'][p]:,.0f}" for p in P],
            ["Net Debt / (Cash)"] + [f"{SNAP['bs']['net_debt'][p]:,.0f}" if SNAP['bs']['net_debt'][p] >= 0 else f"({abs(SNAP['bs']['net_debt'][p]):,.0f})" for p in P],
            ["ROIC (%)"] + [f"{SNAP['bs']['roic'][p]*100:.1f}%" for p in P],
        ],
        col_widths=[1.48] + [0.552]*10,
        highlight_rows={0, 6, 9, 14},
        font_size=6.8,
        right_align_from=1,
    )

    add_chart(doc, "chart_11_fcf_and_conversion.png", 13, "Operating Cash Flow, CapEx, Free Cash Flow & Net Income Conversion Trajectory (FY22A–FY31E).")
    add_chart(doc, "chart_12_capital_allocation_waterfall.png", 14, "5-Year Historical Capital Allocation ($8.6B Deployed Across Buybacks, BIOVECTRA/Biocare M&A, CapEx & Dividends).")
    add_chart(doc, "chart_13_balance_sheet_leverage_profile.png", 15, "Gross Debt, Cash & Net Leverage Profile — Rapid De-Leveraging to Net Cash by FY2028E.")
    add_chart(doc, "chart_14_debt_maturity_schedule.png", 16, "Senior Unsecured Notes Maturity Tower ($3,650M Principal, 3.42% Weighted Avg Coupon, Including June 2026 2032 Notes).")
    add_chart(doc, "chart_15_roic_vs_wacc_spread.png", 17, "ROIC & ROE vs. WACC (9.69%) — Expanding Positive Economic Value Spread Through FY2031E.")

    # =========================================================================
    # SECTION 8: VALUATION ANALYSIS (WACC, DCF, SENSITIVITIES, COMPS & SCENARIOS)
    # =========================================================================
    add_section_heading(doc, "8", "Valuation Analysis: WACC, DCF, Peer Multiples & Scenarios")
    add_body(
        doc,
        "We value Agilent using an institutional four-pillar framework blending 55% Intrinsic DCF (45% Exit Multiple DCF + 10% Perpetuity Growth DCF) and 45% Relative Trading Comps (25% EV/FY27E GAAP EBITDA + 20% FY27E Non-GAAP P/E). All equity bridges use TSM fully diluted shares of 284.12M (281.849M basic at Oct 31, 2026 + 2.040M unvested RSUs/LTPP + 0.234M net ITM options from 0.914M @ $134.00 strike), Gross Debt of $3,650.0M (operating leases excluded as rent is expensed in EBIT), Cash of $1,847.0M, and Long-Term Equity Investments of $129.0M."
    )

    add_sub_heading(doc, "8.1 WACC Build (Gross-Capitalization Weights = 9.69%)")
    add_styled_table(
        doc,
        ["WACC Component", "Value", "Source / Methodology"],
        [
            ["Risk-Free Rate (Rf)", "4.94%", "US 10Y Treasury Yield (^TNX) close 4.936% on 2026-11-27"],
            ["Equity Beta (β)", "1.14", "Blume-adjusted from 5Y monthly OLS vs. S&P 500 (1.205 raw; Yahoo 1.24; peer median 1.12)"],
            ["Equity Risk Premium (ERP)", "4.50%", "Institutional US implied ERP benchmark (Damodaran 4.3%–4.8% range)"],
            ["Cost of Equity (Ke = Rf + β × ERP)", "10.07%", "4.94% + 1.14 × 4.50%"],
            ["Pre-Tax Marginal Cost of Debt (Kd)", "5.45%", "US 10Y UST (4.94%) + ~51 bps BBB+/Baa1 IG spread (2032 Notes priced at 4.90%)"],
            ["After-Tax Cost of Debt (21.0% US Tax Shield)", "4.31%", "5.45% × (1 - 21.0%)"],
            ["Gross Capitalization Weights (E / D / P)", "93.34% / 6.66% / 0.00%", "Market Cap $51,156.3M / Gross Debt $3,650.0M / Preferred $0.0M (Sum = 100.0%)"],
            ["Weighted Average Cost of Capital (WACC)", "9.69%", "93.34% × 10.07% + 6.66% × 4.31%"],
        ],
        col_widths=[2.35, 1.35, 3.30],
        highlight_rows={7},
        font_size=8.0,
        right_align_from=1,
    )

    add_sub_heading(doc, "8.2 DCF Valuation Bridge & Terminal Value Diagnostic (EOY Discounting, t = 5.0)")
    add_body(
        doc,
        "Explicit FY2027E–FY2031E UFCFs (with Stock-Based Compensation strictly expensed) sum to $7,214.0M on a present-value basis at 9.69% WACC under End-of-Year discounting (t = 1.0 to 5.0; Terminal Value at t = 5.0). Under our primary Exit Multiple DCF (21.0x FY31E GAAP EBITDA of $3,187.0M — a conservative 2.4x discount to the current 23.4x peer median), implied EV is $49,368.7M and implied share price is $167.87 (-6.8%). Under our Perpetuity Growth DCF (g = 3.00%), implied EV is $28,818.4M and implied share price is $95.54 (-46.9%, implying just 10.8x terminal FY31E EBITDA). Diagnostic Disclosure: Terminal Value represents 75.0% of EV in the Perpetuity Growth DCF (above the 50%–70% mature-company benchmark) and 85.4% in Exit Multiple DCF. We intentionally retain our fundamental 9.69% WACC and 3.00% terminal growth without tuning; the stark discount in 5-year Gordon Growth highlights how a 4.94% 10Y Treasury compresses perpetuity multiples to ~15x FCF, validating our 45% Exit Multiple / 10% Perpetuity weighting."
    )
    add_styled_table(
        doc,
        ["DCF Bridge Component ($M, exc. $/sh)", "Perpetuity Growth (g = 3.00%)", "Exit Multiple (21.0x FY31E EBITDA)"],
        [
            ["PV of Explicit UFCFs (FY2027E–FY2031E)", "$7,214.0", "$7,214.0"],
            ["Undiscounted Terminal Value (EOY t = 5.0)", "$34,300.5", "$66,927.4"],
            ["PV of Terminal Value (DF = 0.6299)", "$21,604.4", "$42,154.7"],
            ["Implied Enterprise Value (EV)", "$28,818.4 (TV = 75.0% of EV)", "$49,368.7 (TV = 85.4% of EV)"],
            ["Less: Total Gross Debt", "($3,650.0)", "($3,650.0)"],
            ["Plus: Cash ($1,847.0M) & LT Equity Inv. ($129.0M)", "$1,976.0", "$1,976.0"],
            ["Implied Equity Value", "$27,144.4", "$47,694.7"],
            ["Implied Share Price (÷ 284.12M TSM Shs)", "$95.54 (-46.9%)", "$167.87 (-6.8%)"],
        ],
        col_widths=[2.7, 2.15, 2.15],
        highlight_rows={3, 7},
        font_size=8.1,
        right_align_from=1,
    )

    add_chart(doc, "chart_18_dcf_ufcf_and_ev_bridge.png", 18, "DCF Exit Multiple Valuation Bridge (WACC 9.69%, 21.0x FY31E GAAP EBITDA, EOY t = 5.0) to $167.87/share.")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 19, "Dual 5x5 DCF Sensitivity Heatmaps: Exit Multiple (WACC vs. Exit EV/EBITDA) & Perpetuity Growth (WACC vs. Terminal g).")

    add_sub_heading(doc, "8.3 Comparable Company Benchmarking (8 Life Sciences Tools Peers, 2026-11-27)")
    comp_rows = []
    for pr in SNAP["comps"]["peers"]:
        comp_rows.append([
            f"{pr['name']} ({pr['ticker']})", f"${pr['price']:,.2f}", f"${pr['mcap']:,.0f}", f"${pr['ev']:,.0f}",
            f"{pr['gm']*100:.1f}%", f"{pr['ebitda_mgn']*100:.1f}%", f"{pr['ev_rev']:.1f}x", f"{pr['ev_ebitda']:.1f}x", f"{pr['ntm_pe']:.1f}x"
        ])
    med = SNAP["comps"]["median"]
    ag = SNAP["comps"]["agilent"]
    comp_rows.append(["Peer Median (Excludes Agilent)", "—", "—", "—", f"{med['gm']*100:.1f}%", f"{med['ebitda_mgn']*100:.1f}%", f"{med['ev_rev']:.1f}x", f"{med['ev_ebitda']:.1f}x", f"{med['ntm_pe']:.1f}x"])
    comp_rows.append(["Agilent Technologies (A — FY26P/27E)", "$180.05", "$51,156", "$52,830", "54.6%", "26.2%", f"{ag['ev_rev']:.1f}x", f"{ag['ev_ebitda']:.1f}x", f"{ag['ntm_pe']:.1f}x"])
    add_styled_table(
        doc,
        ["Company (Ticker)", "Price", "MCap ($M)", "EV ($M)", "GM%", "EBITDA%", "EV/Rev", "EV/EBITDA", "NTM P/E"],
        comp_rows,
        col_widths=[1.85, 0.65, 0.72, 0.72, 0.56, 0.64, 0.58, 0.68, 0.60],
        highlight_rows={8, 9},
        font_size=7.4,
        right_align_from=1,
    )

    add_sub_heading(doc, "8.4 Blended Target Price Weighting, Football Field & Bear / Base / Bull Scenarios")
    add_styled_table(
        doc,
        ["Valuation Methodology", "Parameters", "Low", "Midpoint", "High", "Weight", "Weighted"],
        [
            ["DCF — Exit Multiple Method", "WACC 9.69%, 21.0x FY31E EBITDA", "$139.61", "$167.87", "$196.13", "45%", "$75.54"],
            ["DCF — Perpetuity Growth Method", "WACC 9.69%, g = 3.00% (EOY t=5.0)", "$89.90", "$95.54", "$102.08", "10%", "$9.55"],
            ["Comps — EV / FY27E GAAP EBITDA", "22.5x Applied (20.0x–25.5x Range)", "$152.36", "$172.15", "$195.89", "25%", "$43.04"],
            ["Comps — FY27E Non-GAAP P/E", "26.6x Peer Median (24.6x–32.0x IQR)", "$166.44", "$180.31", "$216.68", "20%", "$36.06"],
            ["Blended 12-Month Target Price", "55% Intrinsic DCF / 45% Comps", "$143.18", "$164.19", "$190.76", "100%", "$164.00*"],
        ],
        col_widths=[1.90, 1.85, 0.65, 0.68, 0.65, 0.57, 0.70],
        highlight_rows={4},
        font_size=7.7,
        right_align_from=2,
    )
    add_styled_table(
        doc,
        ["Scenario (Prob.)", "FY27E Rev", "FY31E Rev", "FY31E EBIT %", "Exit Mult / g", "Target Price", "Implied Return"],
        [
            ["Bear Case (25%)", "$7,891M", "$8,835M", "21.5%", "17.5x / 2.50%", "$122.00", "-32.2%"],
            ["Base Case (50% — Active)", "$8,116M", "$10,314M", "27.4%", "21.0x / 3.00%", "$164.00", "-8.9%"],
            ["Bull Case (25%)", "$8,290M", "$11,323M", "30.5%", "24.0x / 3.25%", "$199.00", "+10.5%"],
            ["Probability-Weighted EV", "$8,103M", "$10,196M", "26.7%", "25% / 50% / 25%", "$162.25", "-9.9%"],
        ],
        col_widths=[1.65, 0.85, 0.85, 0.90, 1.00, 0.88, 0.87],
        highlight_rows={1, 3},
        font_size=8.0,
        right_align_from=1,
    )
    add_chart(doc, "chart_32_valuation_football_field.png", 20, "Valuation Football Field Across All Methodologies & Scenarios vs. Current ($180.05) and Target ($164.00) Prices.")

    # =========================================================================
    # SECTION 9: INVESTMENT RISKS & DISCONFIRMING EVIDENCE
    # =========================================================================
    add_section_heading(doc, "9", "Key Investment Risks & Disconfirming Evidence")
    risks = [
        ("1. China Geopolitical, Localization & Tariff Escalation (17.6% of Revenue): ", "Renewed U.S.–China retaliatory tariffs (FY26P included $44M of non-recurring tariff refunds), domestic procurement mandates favoring local analytical vendors, or delayed stimulus disbursement could shave 150–250 bps off annual growth."),
        ("2. Valuation Multiple Compression in Higher-Rate Regime: ", "At 26.6x NTM P/E and 26.7x LTM GAAP EV/EBITDA against a 4.94% 10Y Treasury, any quarterly execution hiccup could trigger swift derating toward 19x–21x (Bear Case $122, -32.2%)."),
        ("3. Biocare Medical ($950M) & BIOVECTRA ($925M) M&A Integration Risk: ", "Deploying ~$1.9B across two acquisitions in 22 months elevates goodwill and intangibles to $5,906M (41.1% of total assets at Oct 31, 2026); integration slippage or commercial attrition would dilute ROIC."),
        ("4. Intensifying LC/MS & Pathology Competition: ", "Waters (reinforced by BD Biosciences/Dx), Thermo Fisher, and Danaher (SCIEX/Leica) compete directly against Infinity III LC and Dako/Biocare, risking pricing compression."),
        ("5. Biopharma Capital Spending Cyclicality: ", "A renewed pullback in biotech equity/VC funding or pharma R&D prioritization under drug-pricing pressures would slow high-ticket LDG instrumentation."),
        ("6. U.S. NIH & Academic Budget Constraints (7.8% of Revenue): ", "9M FY26 Academia & Government declined -3.5%; steeper federal grant cuts could create a persistent drag despite low relative exposure."),
        ("7. PFAS Regulatory Enforcement Delays: ", "Litigation or federal/state deferrals of drinking-water PFAS testing deadlines would temper AMG's high-margin environmental momentum."),
        ("8. CDMO Program Concentration (NASD & BIOVECTRA): ", "GMP oligonucleotide and specialty biologics utilization depends on clinical progression and commercial launches of a concentrated sponsor roster."),
        ("9. Ignite Transformation Execution Fatigue: ", "Simultaneous ERP/PLM modernization ($124M FY26P transformation spend) and footprint consolidation carry disruption risk if cost-cutting impairs R&D or field service quality."),
        ("10. Post-2030 Effective Tax Rate Step-Up: ", "Agilent's renegotiated Singapore tax holiday runs through 2030 (FY25 10-K); expiration or OECD Pillar Two implementation could push GAAP ETR above 18.5%–20.0%."),
    ]
    for lead, desc in risks:
        add_bullet(doc, lead, desc)

    add_sub_heading(doc, "9.1 Upgrade & Downgrade Triggers (What Would Change Our View)")
    add_body(doc, "Upgrade to BUY: (i) Share pullback into the $140–$150 range with fundamentals intact (>= +15% upside); (ii) Core revenue sustaining >= +8%–10% with >= +100 bps/yr ex-tariff operating margin expansion lifting FY28E Non-GAAP EPS above $8.00; or (iii) US 10Y Treasury yields declining below 4.0%, expanding intrinsic DCF value.", bold_prefix="Upside / Upgrade Triggers: ")
    add_body(doc, "Downgrade to SELL: (i) Core growth decelerating below +4% due to China or biopharma capex shocks; (ii) Underlying ex-tariff operating margin stalling below 26.5% Non-GAAP / 22.0% GAAP; (iii) Biocare or BIOVECTRA impairment/margin dilution; or (iv) Shares rallying above $195+ without upward earnings revisions.", bold_prefix="Downside / Downgrade Triggers: ")

    # =========================================================================
    # APPENDIX A & B: SOURCES & IMPORTANT DISCLOSURES
    # =========================================================================
    add_section_heading(doc, "A", "Appendix A — Primary Data Sources & Filing References")
    sources_list = [
        "Agilent Technologies FY2025 Form 10-K (FY ended Oct 31, 2025; filed 2025-12-22), SEC EDGAR CIK 0001090872: https://www.sec.gov/Archives/edgar/data/1090872/000109087225000087/a-20251031.htm",
        "Agilent Technologies Q4 FY2026 Form 8-K Exhibit 99.1 (Preliminary FY2026 actuals & FY2027 guidance; filed 2026-11-23): https://www.sec.gov/Archives/edgar/data/1090872/000109087226000082/exhibit991-q426pressrelease.htm",
        "Agilent Technologies Q3 FY2026 Form 10-Q (Period ended Jul 31, 2026; Biocare acquisition & 9M disaggregation; filed 2026-09-01): https://www.sec.gov/Archives/edgar/data/1090872/000109087226000064/a-20260731.htm",
        "Agilent Technologies Form 8-K — $600M 4.900% Senior Notes due 2032 (filed 2026-06-25): https://www.sec.gov/Archives/edgar/data/1090872/000119312526282845/d75293d8k.htm",
        "Agilent Technologies 2026 Definitive Proxy Statement (DEF 14A, filed 2026-02-06): https://www.sec.gov/Archives/edgar/data/1090872/000119312526040286/a-20260203.htm",
        "Agilent Technologies Board Governance Form 8-K Filings (Dow R. Wilson Chair & Glenn Boehnlein appointment, filed 2026-09-08; Dr. George Scangos retirement, filed 2026-11-20).",
        "Market & Peer Comps Data: Yahoo Finance live pull as of 2026-11-27 NYSE close (A, TMO, DHR, WAT, MTD, RVTY, BRKR, BIO, ILMN, ^TNX, ^GSPC).",
        "Integrated Financial Model: research/companies/A/models/A_Financial_Model_2026-11-30.xlsx (9 tabs, 1,342 live Excel formulas, verified via LibreOffice recalc_xlsx.py, validate_dcf.py, and verify_coverage.py).",
    ]
    for s in sources_list:
        add_bullet(doc, "", s, symbol="• ")

    add_section_heading(doc, "B", "Appendix B — Disclosures & Important Disclaimers")
    add_body(
        doc,
        "DRAFT STATUS — NOT FOR EXTERNAL DISTRIBUTION: This document is a preliminary research draft staged strictly for internal analyst review ([ANALYST NAME — REVIEW REQUIRED]). It does NOT constitute personalized investment advice, a solicitation, or an offer to buy or sell any security. All forward-looking financial projections, scenario assumptions, discount rates, and valuation multiples represent analytical estimates subject to material revision upon filing of Agilent Technologies, Inc.'s audited FY2026 Form 10-K (expected late December 2026) and subsequent SEC disclosures."
    )
    add_body(
        doc,
        "RATING SCALE & METHODOLOGY DISCLOSURE: Standardized 12-month rating thresholds are: BUY (implied price return >= +15.0%), HOLD (implied price return between -10.0% and +15.0%), and SELL (implied price return <= -10.0%). Historical FY2022A–FY2025A financials are sourced directly from audited SEC EDGAR Form 10-K XBRL filings; FY2026P figures reflect preliminary unaudited results furnished via Form 8-K on November 23, 2026. GAAP and Non-GAAP figures are explicitly separated and reconciled throughout this report; Stock-Based Compensation is kept strictly expensed in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow."
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional Initiation Report DOCX to {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
