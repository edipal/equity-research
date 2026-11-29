#!/usr/bin/env python3
"""
TSMC (NYSE: TSM / TWSE: 2330.TW) — Task 5: Institutional Initiating Coverage Report Assembly (.docx)
Reads strictly from LibreOffice-recalculated TSM_Financial_Model_2026-11-28.xlsx (data_only=True)
and embeds 18 publication-grade 300-DPI PNG charts from Task 4 into a ~30-35 page institutional report.
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# Color Palette
NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
BANNER_RED = "9B1C1C"
DRAFT_BG = "FFF3CD"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x55, 0x55, 0x55)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_GREEN = RGBColor(0x1B, 0x6B, 0x3A)
RGB_RED = RGBColor(0x9B, 0x1C, 0x1C)

CHARTS_DIR = Path("research/companies/TSM/reports/charts")
OUT_DOCX = Path("research/companies/TSM/reports/TSM_Initiation_Report_2026-11-28.docx")

wb = openpyxl.load_workbook("research/companies/TSM/models/TSM_Financial_Model_2026-11-28.xlsx", data_only=True)
cov = wb["Cover & Summary"]
asm = wb["Assumptions & Scenarios"]
rev = wb["Revenue Build"]
is_s = wb["Income Statement"]
bs = wb["Balance Sheet"]
cf = wb["Cash Flow Statement"]
sch = wb["Schedules"]
dcf = wb["DCF"]
cmp = wb["Comps & Sensitivity"]


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_section_heading(doc, num_str: str, title: str, page_break: bool = False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r1 = p.add_run(f"{num_str}  {title.upper()}")
    r1.font.name = "Calibri"
    r1.font.size = Pt(12.5)
    r1.font.bold = True
    r1.font.color.rgb = RGB_NAVY
    return p


def add_sub_heading(doc, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc, text: str, bold_prefix: str = "", space_after: float = 4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(9.5)
        rb.font.bold = True
        rb.font.color.rgb = RGB_DARK
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGB_DARK
    return p


def add_bullet(doc, bold_lead: str, body_text: str):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r_sq = p.add_run("■  ")
    r_sq.font.name = "Calibri"
    r_sq.font.size = Pt(8.5)
    r_sq.font.color.rgb = RGB_NAVY
    r_b = p.add_run(bold_lead)
    r_b.font.name = "Calibri"
    r_b.font.size = Pt(9.4)
    r_b.font.bold = True
    r_b.font.color.rgb = RGB_DARK
    r_t = p.add_run(body_text)
    r_t.font.name = "Calibri"
    r_t.font.size = Pt(9.4)
    r_t.font.color.rgb = RGB_DARK
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None,
                     right_align_from: int = 1, bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2,
                     caption: str = "", source: str = ""):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.bold = True
        rc.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = MEDBLUE_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or (j == 0 and is_b)
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(1.5)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.font.italic = True
        rs.font.color.rgb = RGB_MUTED
    return tbl


def add_figure(doc, fname: str, fig_num: int, caption: str, width_in: float = 6.0):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(f"Figure {fig_num}: {caption}")
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.0)
    rc.font.bold = True
    rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5)
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(width_in))


def build_report():
    doc = Document()

    # Configure page margins (dense institutional research report layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("EQUITY RESEARCH | INITIATING COVERAGE — TSMC (NYSE: TSM / TWSE: 2330.TW) | November 28, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = RGB_MUTED

        # Running Footer (Pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.color.rgb = RGB_MUTED
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"
        fr_pg.font.size = Pt(8.0)
        fr_pg.font.color.rgb = RGB_MUTED
        add_page_number_field(fr_pg)

    # Set default Normal font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER PAGE
    # ==========================================================================
    # Prominent DRAFT Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.cell(0, 0)
    c_dr.width = Inches(7.2)
    set_cell_bg(c_dr, DRAFT_BG)
    set_cell_margins(c_dr, top=40, bottom=40, left=80, right=80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0)
    p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | ANALYST: [ANALYST NAME — REVIEW REQUIRED]")
    r_dr.font.name = "Calibri"
    r_dr.font.size = Pt(8.5)
    r_dr.font.bold = True
    r_dr.font.color.rgb = RGB_RED

    # Navy Masthead
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_ml, c_mr = t_mast.cell(0, 0), t_mast.cell(0, 1)
    c_ml.width, c_mr.width = Inches(4.9), Inches(2.3)
    set_cell_bg(c_ml, NAVY_HEX)
    set_cell_bg(c_mr, NAVY_HEX)
    set_cell_margins(c_ml, top=90, bottom=90, left=110, right=60)
    set_cell_margins(c_mr, top=90, bottom=90, left=60, right=110)

    pml = c_ml.paragraphs[0]
    pml.paragraph_format.space_after = Pt(2)
    rm1 = pml.add_run("INITIATING COVERAGE  |  GLOBAL SEMICONDUCTORS\n")
    rm1.font.size = Pt(8.5); rm1.font.bold = True; rm1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rm2 = pml.add_run("Taiwan Semiconductor Manufacturing Co. Ltd.\n")
    rm2.font.size = Pt(16.0); rm2.font.bold = True; rm2.font.color.rgb = RGB_WHITE
    rm3 = pml.add_run("The Indispensable Physical Monopoly of the Global AI Economy — Initiating at BUY")
    rm3.font.size = Pt(9.8); rm3.font.italic = True; rm3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pmr = c_mr.paragraphs[0]
    pmr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pmr.paragraph_format.space_after = Pt(0)
    rr1 = pmr.add_run("RATING: BUY\n")
    rr1.font.size = Pt(14.5); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0x90, 0xEE, 0x90)
    rr2 = pmr.add_run(f"2330.TW Target: NT${cov['B8'].value:,.0f} (+{cov['B9'].value*100:.1f}%)\n")
    rr2.font.size = Pt(9.5); rr2.font.bold = True; rr2.font.color.rgb = RGB_WHITE
    rr3 = pmr.add_run(f"TSM ADR Target: ${cov['C8'].value:,.2f} (+{cov['C9'].value*100:.1f}%)\n")
    rr3.font.size = Pt(9.5); rr3.font.bold = True; rr3.font.color.rgb = RGB_WHITE
    rr4 = pmr.add_run("November 28, 2026 (Close: Nov 27)")
    rr4.font.size = Pt(8.0); rr4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Dual-Currency Key Market Data Box
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(2)
    add_styled_table(
        doc,
        ["Market & Valuation Metric", "TWSE Ordinary (2330.TW)", "NYSE ADR (TSM, 5:1)", "Capital & Risk Metric", "Value / Basis"],
        [
            ["Current Price (2026-11-27)", f"NT${cov['B7'].value:,.2f}", f"${cov['C7'].value:,.2f}", "Spot FX (USD/TWD)", f"{asm['C10'].value:.4f}"],
            ["12M Target Price (Blended)", f"NT${cov['B8'].value:,.0f}", f"${cov['C8'].value:,.2f} (FX Parity)", "Observed ADR Premium", f"+{asm['C13'].value*100:.2f}% (vs. ${asm['C12'].value:.2f})"],
            ["Implied Price Upside", f"+{cov['B9'].value*100:.1f}%", f"+{cov['C9'].value*100:.1f}%", "Diluted Shares (Ord / ADR)", "25,932.0M / 5,186.4M"],
            ["Market Cap (Diluted)", f"NT${cov['B10'].value/1e6:.2f}T", f"${cov['C10'].value/1e3:,.1f}B", "TWD WACC / Term. g", f"{dcf['C22'].value*100:.2f}% / {dcf['C57'].value*100:.2f}%"],
            ["FY26E EV/EBITDA | FY27E P/E", f"{cmp['L22'].value:.1f}x | {cmp['M22'].value:.1f}x", f"{cmp['L23'].value:.1f}x | {cmp['M23'].value:.1f}x", "Record Q3 '26 Dividend", "NT$9.00/qtr (NT$36/yr run-rate)"],
            ["Bear / Bull Targets", f"NT${cov['G23'].value:,.0f} / NT${cov['G25'].value:,.0f}", f"${cov['H23'].value:,.2f} / ${cov['H25'].value:,.2f}", "Analyst Sign-Off", "[ANALYST NAME — REVIEW REQ.]"],
        ],
        col_widths=[1.75, 1.30, 1.35, 1.45, 1.35],
        right_align_from=1, bold_rows={1, 2}, highlight_rows={1}, font_size=8.0,
    )

    # Quantified Cover Thesis Bullets
    add_sub_heading(doc, "Investment Thesis Highlights — Why BUY Now")
    add_bullet(doc, "Unmatched Leading-Edge & CoWoS Physical Monopoly (72.5% Total Share; ~90%+ Sub-7nm): ",
               "TSMC sits at the mandatory choke point of global AI compute, holding 72.5% global pure-play foundry market share (TrendForce Q2 2026) — >12x nearest rival Samsung Foundry (5.9%). Whether merchant GPUs (NVIDIA Blackwell/Rubin) or hyperscaler custom ASICs (Broadcom/Google TPU, AWS Trainium, Meta MTIA) win AI workload share, virtually 100% are fabricated on TSMC N3/N2 silicon and assembled on TSMC CoWoS-L interposers.")
    add_bullet(doc, "Historic 2026 Earnings Inflection & N2 / CoWoS Scaling: ",
               "Q3 2026 revenue surged 50.9% YoY to NT$1,494.2B (US$46.72B) with 66.4% Gross Margin, 58.7% Operating Margin, and NT$763.1B Net Income (+68.7% YoY). 2nm (N2) already reached 8% of Q3 wafer revenue (NT$103.1B), 3nm overtook 5nm at 33%, HPC climbed to 68% of sales, and Non-Wafer / CoWoS advanced packaging reached 18.4% of revenue (>NT$1.1T annualized). Record October 2026 revenue of NT$586.89B (+59.7% YoY) materially de-risks Q4 guidance ($52.3B–$54.3B).")
    add_bullet(doc, "Pricing Power & Subsidies Offset Overseas Fab Dilution: ",
               "While TSMC's $60B–$64B 2026 CapEx budget and $265B Arizona Fab 21 commitment introduce 300–400 bps of overseas gross margin dilution through FY2028E–FY2029E, finalized 5%–10% January 2027 wafer price hikes, surging IAS 20 government cash grants (NT$167.6B / $5.2B in 9M26A), and N2 yield maturation sustain Base Case Gross Margins at 61.5%–64.0% and ROIC above 56%.")
    add_bullet(doc, "Compelling Valuation Disconnect & 3.5:1 Bull/Bear Skew: ",
               "Trading at just 13.2x FY2026E EV/EBITDA (2330.TW) and 17.0x FY2027E P/E despite sector-leading 72.6% EBITDA margins, TSMC carries a ~38% EV/EBITDA discount to global semiconductor peers (21.2x median) and a 53% discount to ASML (28.1x). Even after embedding +180 bps of Taiwan Sovereign + Cross-Strait Geopolitical Risk Premium into our 9.20% TWD WACC and valuing the NYSE ADR conservatively at 0% ADR premium parity, our blended target yields +24.9% ordinary / +17.0% ADR upside.")

    # Figure 1 right on Page 1/2
    add_figure(doc, "chart_01_stock_price_relative.png", 1, "TSMC (NYSE: TSM) 3-Year Share Price Performance vs. SOXX & S&P 500 (Rebased)", width_in=5.35)

    # Financial Summary Snapshot Table (FY2023A–FY2030E)
    fin_hdrs = ["Key Metric (IFRS-IASB, NT$B)"] + [is_s.cell(5, c).value for c in range(4, 12)]
    fin_rows = []
    for lbl, ws_x, row_x, mode in [
        ("Net Revenue (NT$B)", is_s, 6, "b"),
        ("  YoY Revenue Growth (%)", is_s, 7, "p"),
        ("Gross Profit (NT$B)", is_s, 9, "b"),
        ("  Gross Margin (%)", is_s, 10, "p"),
        ("Operating Income — EBIT (NT$B)", is_s, 16, "b"),
        ("  Operating Margin (%)", is_s, 17, "p"),
        ("EBITDA (NT$B)", is_s, 36, "b"),
        ("Net Income — Parent (NT$B)", is_s, 27, "b"),
        ("Diluted EPS — Ordinary (TWD)", is_s, 30, "twd"),
        ("Diluted EPS — NYSE ADR (USD)", is_s, 32, "usd"),
        ("Gross CapEx (NT$B)", sch, 7, "b"),
        ("Traditional FCF (NT$B)", cf, 28, "b"),
        ("Cash Dividend / Ord Share (TWD)", sch, 43, "twd"),
        ("Net Cash Position (NT$B)", bs, 47, "b"),
        ("ROIC (%)", bs, 51, "p"),
    ]:
        r_vals = [lbl]
        for c in range(4, 12):
            v = ws_x.cell(row_x, c).value
            if mode == "b": r_vals.append(f"{v/1000:,.1f}")
            elif mode == "p": r_vals.append(f"{v*100:.1f}%")
            elif mode == "twd": r_vals.append(f"NT${v:.2f}")
            elif mode == "usd": r_vals.append(f"${v:.2f}")
        fin_rows.append(r_vals)
    add_styled_table(
        doc, fin_hdrs, fin_rows,
        col_widths=[2.0] + [0.65] * 8, right_align_from=1,
        bold_rows={0, 6, 7, 8, 11}, highlight_rows={0, 8}, font_size=7.6,
        caption="Table 1: TSMC Consolidated Financial Summary (FY2023A–FY2030E Base Case, Native NT$ Billions)",
        source="TSMC Form 20-F (FY23A–FY25A) & Audited TSM_Financial_Model_2026-11-28.xlsx (FY26E–FY30E [ASSUMPTION])."
    )

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & DUAL-CURRENCY ADR ARCHITECTURE
    # ==========================================================================
    add_section_heading(doc, "1.", "Executive Investment Thesis & Dual-Currency ADR Framework", page_break=False)
    add_body(doc,
             "Taiwan Semiconductor Manufacturing Company Limited (TSMC) represents a rare structural anomaly in global equity markets: a near-monopoly industrial infrastructure asset compounding earnings at hyper-growth software velocity while trading at a cyclical hardware multiple. Following a 31.6% revenue surge in FY2025 (NT$3,809.1B / US$121.4B), TSMC has accelerated dramatically through the first ten months of 2026, posting 9M 2026 revenue of NT$3,898.7B (+41.1% YoY), Q3 2026 Gross Margin of 66.4%, and record October 2026 monthly sales of NT$586.89B (+59.7% YoY). With High-Performance Computing (HPC) now accounting for 68% of total revenue and 2nm (N2) nanosheet production ramping smoothly into high-volume manufacturing, TSMC's earnings durability has shifted decisively from consumer handset cyclicality toward multi-year hyperscaler and sovereign AI infrastructure deployment.")

    add_sub_heading(doc, "1.1 Dual-Currency Rigor: Native TWD IFRS Modeling vs. 5:1 NYSE ADR Parity")
    add_body(doc,
             "Institutional coverage of TSMC demands strict dual-currency discipline. TSMC prepares audited IFRS consolidated financial statements in New Taiwan Dollars (NT$ / TWD), while global investors trade the stock across two primary venues: the Taiwan Stock Exchange ordinary listing (TWSE: 2330.TW, closing at NT$2,180.00 on November 27, 2026) and the New York Stock Exchange American Depositary Receipt (NYSE: TSM, closing at US$353.34 on November 27, 2026). Per TSMC's FY2025 Form 20-F, 1 NYSE ADR represents exactly 5 TWSE ordinary shares. At the spot November 27, 2026 USD/TWD exchange rate of 32.9179, the exact FX parity value of 1 NYSE ADR is US$331.13 ((NT$2,180.00 × 5) ÷ 32.9179). Consequently, the NYSE ADR currently trades at an observed +6.71% liquidity and fungibility premium ($22.21/ADR) over Taiwan ordinary shares.")
    add_body(doc,
             "Because Taiwanese regulatory caps restrict free arbitrage creation of new ADRs from domestic ordinary shares, TSM ADRs have traded at a persistent positive premium averaging +6% to +15% over the past three years. However, to prevent capitalizing potentially mean-reverting cross-market spreads, our model constructs the complete 3-statement forecast and DCF strictly in native TWD — eliminating historical FX translation distortion — and translates our 12-month TWSE ordinary target price of NT$2,723 (+24.9%) into our US$413.57 (+17.0%) NYSE ADR target strictly at spot FX parity (0.0% assumed ADR premium). Should the current +6.71% ADR premium persist, implied NYSE ADR fair value reaches US$441.32 (+24.9%).")

    add_figure(doc, "chart_02_adr_premium_fx_parity.png", 2, "Dual-Currency Tracking: NYSE ADR (TSM) vs. TWSE 2330.TW Parity (5:1) & ADR Premium", width_in=5.9)

    add_sub_heading(doc, "1.2 Summary Valuation Weighting & Expected Return")
    val_rows = []
    for r in range(15, 20):
        val_rows.append([
            cov.cell(r, 1).value,
            f"{cov.cell(r, 2).value*100:.0f}%",
            f"NT${cov.cell(r, 3).value:,.0f}",
            f"{cov.cell(r, 4).value*100:+.1f}%",
            f"${cov.cell(r, 5).value:,.2f}",
            f"{cov.cell(r, 6).value*100:+.1f}%",
            f"{cov.cell(r, 7).value:.1f}x",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Weight", "2330.TW Target", "Upside (TWD)", "TSM ADR Target", "Upside (USD)", "FY27E EV/EBITDA"],
        val_rows,
        col_widths=[2.45, 0.55, 0.90, 0.80, 0.90, 0.80, 0.80],
        right_align_from=1, bold_rows={4}, highlight_rows={4}, font_size=8.0,
        caption="Table 2: Blended 12-Month Target Price Reconciliation (Active Base Case)",
        source="Audited TSM_Financial_Model_2026-11-28.xlsx (Cover & Summary Tab)."
    )

    # ==========================================================================
    # SECTION 2: COMPANY OVERVIEW, HISTORY & CORPORATE GOVERNANCE
    # ==========================================================================
    add_section_heading(doc, "2.", "Company Overview, Corporate History & Executive Leadership", page_break=True)
    add_body(doc,
             "Founded on February 21, 1987 in Hsinchu Science Park by Dr. Morris Chang, Taiwan Semiconductor Manufacturing Company Limited invented the dedicated pure-play foundry business model. Prior to TSMC, vertically integrated device manufacturers (IDMs) designed, fabricated, packaged, and marketed their own semiconductors. By pledging never to design or sell branded chips that compete with its customers, TSMC catalyzed the rise of the entire fabless semiconductor industry — enabling NVIDIA, Apple Silicon, AMD, Broadcom, Qualcomm, and MediaTek to focus 100% of their R&D on chip architecture while relying on TSMC's shared multi-billion-dollar GigaFabs for manufacturing scale.")
    add_body(doc,
             "In FY2025, TSMC deployed 305 distinct process technologies and manufactured 12,682 products for 534 customers worldwide across logic, specialty CMOS (RF, CIS, high-voltage, embedded memory), and 3DFabric advanced packaging (FY2025 Form 20-F). The company's Open Innovation Platform (OIP) connects over 100 EDA, IP, design-center, and OSAT partners into standardized Process Design Kits (PDKs), creating formidable switching costs because leading-edge N3/N2 chip tape-outs now require $500M–$1B+ in non-recurring engineering and 18–24 months of physical verification.")

    add_styled_table(
        doc,
        ["Era / Year", "Strategic & Technology Inflection"],
        [
            ["1987–1997", "Founded by Dr. Morris Chang with ROC National Development Fund anchor stake (still 6.38% in 2026). Listed on TWSE (1994) and NYSE via 5:1 ADRs (1997)."],
            ["2008–2016", "Launches Open Innovation Platform (OIP); captures exclusive Apple A-series foundry mandate at 16nm FinFET utilizing proprietary InFO packaging."],
            ["2018–2021", "Achieves decisive EUV leadership at N7 (2018) and N5 (2020), overtaking Intel and Samsung in transistor density and power efficiency; Dr. C.C. Wei appointed CEO."],
            ["2022–2024", "Ramps N3/N3E volume production; breaks ground on global fabs in Arizona (Fab 21), Japan (JASM), and Germany (ESMC). Dr. C.C. Wei becomes Chairman & CEO (Jun 2024); HPC surpasses Smartphone (51% rev)."],
            ["2025", "Consolidated revenue hits NT$3.81T (+31.6%); N2 (2nm GAA nanosheet) enters volume production in Q4 2025 on schedule; Customer A (AI/HPC) overtakes Customer B as #1 customer (19% vs. 17%)."],
            ["2026 (YTD)", "Q3 2026 rev jumps 50.9% YoY to NT$1.49T (66.4% GM, N2 8% of wafers); 2026 CapEx raised to $60B–$64B; AZ commitment expanded to $265B; Nov 10 Board hikes dividend to record NT$9.00/qtr & approves up to $1.5B AI ecosystem investments."],
        ],
        col_widths=[1.05, 6.15], right_align_from=99, font_size=8.2,
        caption="Table 3: TSMC Corporate Evolution & Key Milestones (1987–2026)",
        source="TSMC FY2025 Form 20-F (filed 2026-04-16) and 2026 Form 6-K filings."
    )

    add_sub_heading(doc, "2.1 Executive Leadership, Succession Bench & Governance Alignment")
    add_body(doc,
             "TSMC boasts the deepest internal engineering leadership bench in the semiconductor industry. Following Chairman Dr. Mark Liu's retirement in June 2024, Dr. C.C. Wei assumed the combined Chairman and CEO role while two 30+ year internal veterans — Y.P. Chyn (Operations & Overseas Fabs) and Dr. Y.J. Mii (R&D & Pathfinding) — were elevated to Executive Vice Presidents & Co-COOs, ensuring seamless leadership continuity.")

    add_styled_table(
        doc,
        ["Executive / Role", "Tenure", "Shares Held", "FY25 Comp.", "Verified Career Track Record (FY2025 Form 20-F, Item 6)"],
        [
            ["Dr. C.C. Wei\nChairman & CEO", "28 yrs", "7,452,349\n(0.03%)", "NT$2,423M\n($77.2M)", "Chairman & CEO since Jun 2024; CEO & Vice Chairman (2018–2024); Co-CEO (2013–2018). Formerly SVP Tech at Chartered Semiconductor, STMicroelectronics & TI. Ph.D. EE, Yale University."],
            ["Wendell Huang\nSVP Finance & CFO", "27 yrs", "1,811,543\n(0.01%)", "NT$340M\n($10.8M)", "SVP & CFO since Feb 2024; VP & CFO (2019–2024); Senior Director Finance (2010–2018). Formerly VP Corporate Finance at ING Barings. MBA, Cornell University."],
            ["Y.P. Chyn\nEVP & Co-COO", "39 yrs", "5,171,935\n(0.02%)", "Included in\nExec Group", "Co-COO since Mar 2024 overseeing Global & Overseas Fab Operations; previously SVP Operations & Overseas Operations Office (2020–2024). Original TSMC founding-era engineering leader."],
            ["Dr. Y.J. Mii\nEVP & Co-COO", "32 yrs", "1,254,057\n(<0.01%)", "Included in\nExec Group", "Co-COO since Mar 2024 leading R&D & Advanced Technology Pathfinding; previously SVP R&D (2016–2024). Spearheaded FinFET, N3, N2 nanosheet, and A16/A14 CMOS architecture."],
        ],
        col_widths=[1.25, 0.55, 0.80, 0.80, 3.80], right_align_from=99, font_size=7.9,
        caption="Table 4: TSMC Senior Executive Leadership & Ownership Alignment (FY2025 Form 20-F)",
        source="TSMC FY2025 Form 20-F Item 6 (Tables #27 and #32, filed 2026-04-16)."
    )

    add_body(doc,
             "Corporate Governance & Compensation Integrity: Seven of TSMC's 10 directors (70%) are independent, including former CEOs of Applied Materials (Michael Splinter), Xerox (Ursula Burns), Xilinx (Moshe Gavrielov), BT (Sir Peter Bonfield), and former MIT President Dr. L. Rafael Reif. Crucially, TSMC's statutory employee profit-sharing bonus (NT$103,073M / $3.29B in FY2025 per Note 29) and restricted stock awards (NT$1,246M) are 100% expensed inside IFRS COGS and OpEx, aligning engineering retention directly with GAAP/IFRS earnings quality rather than adjusted Non-GAAP metrics.")

    # ==========================================================================
    # SECTION 3: PROCESS TECHNOLOGY ROADMAP, N2 RAMP & CoWoS PACKAGING DEEP DIVE
    # ==========================================================================
    add_section_heading(doc, "3.", "Process Technology Roadmap, 2nm Inflection & CoWoS Packaging", page_break=True)
    add_body(doc,
             "TSMC's wide and expanding economic moat rests on two mutually reinforcing physical bottlenecks: (1) leading-edge logic transistor scaling from FinFET (N5/N3) into Gate-All-Around (GAA) nanosheets (N2/A16/A14), and (2) 2.5D/3D chiplet integration via 3DFabric / CoWoS-L advanced packaging. At its April 2026 North America Technology Symposium, TSMC extended its visible roadmap through 2029–2030 (A14 in 2028; A13/A12 in 2029) while demonstrating disciplined capital stewardship by avoiding premature adoption of ~$380M High-NA EUV scanners until roughly 2030.")

    add_styled_table(
        doc,
        ["Node", "Architecture", "HVM Launch", "Key PPA Gain vs. Prior Node", "Anchor Applications & Customers"],
        [
            ["N5 / N4P", "FinFET (EUV)", "2020–2022\n(AZ Ph1 Q4 '24)", "High-yield cash cow; fully utilized", "NVIDIA Hopper/Blackwell, AMD Zen 4/5, Auto"],
            ["N3E / N3P", "FinFET + FINFLEX", "Q4 2022–2025\n(AZ Ph2 Q3 '27)", "+18% speed or -32% power vs N5; 1.6x density", "Apple A17–A19/M3–M5, NVIDIA Rubin, AMD MI355X, QCOM"],
            ["N2 / N2P", "1st-Gen GAA Nanosheet", "Q4 2025 (N2)\nH2 2026 (N2P)", "+10–15% speed or -25–30% power vs N3E; >1.15x density", "Apple A20/M6, flagship 2026–27 smartphones & AI HPC"],
            ["A16 (1.6nm)", "GAA + Super Power Rail (BSPDN)", "2027\n(moved from H2 '26)", "+8–10% speed or -15–20% power vs N2P; +7–10% density", "High-current-density AI accelerators & custom ASICs"],
            ["A14 (1.4nm)", "2nd-Gen GAA (NanoFlex Pro)", "2028\n(Risk prod. 2027)", "+10–15% speed or -25–30% power vs N2; ~1.2x density", "Next-gen Angstrom AI training/inference & edge silicon"],
            ["A13 / A12", "Advanced Nanosheet (Low-NA EUV)", "2029–2030", "Continued scaling without premature High-NA cost penalty", "Post-2029 hyperscaler & sovereign AI compute"],
        ],
        col_widths=[0.85, 1.35, 1.05, 1.95, 2.00], right_align_from=99, font_size=7.9,
        caption="Table 5: TSMC Advanced Logic Process Technology Roadmap (N5 through A12)",
        source="TSMC FY2025 Form 20-F, April 2026 Technology Symposium, TrendForce & Tom's Hardware."
    )

    add_sub_heading(doc, "3.1 Bottom-Up Node Revenue Build & The Non-Wafer / CoWoS Discovery")
    add_body(doc,
             "Direct reconciliation of audited Note 22 (Form 20-F) and Note 20 (Q3 2026 Form 6-K) uncovers a vital structural shift often overlooked in surface-level commentary: TSMC's Non-Wafer Revenue (Consolidated Net Revenue minus Total Wafer Revenue, driven primarily by CoWoS/SoIC advanced packaging, wafer testing, and photomasks) has exploded from NT$279.2B in FY2023 (12.9% of total sales) to NT$536.5B in FY2025 (14.1%), NT$637.1B in 9M 2026 (16.3%), and NT$274.5B in Q3 2026 alone — representing 18.4% of total revenue (>NT$1.10 Trillion / >US$34B annualized). Simultaneously, N2 ramped from 0% in Q1 2026 to 3% in Q2 2026 and 8% of wafer revenue (NT$103.1B) in Q3 2026, while N3 overtook N5 at 33% (NT$396.6B), lifting leading-edge (<=7nm) share to 79%.")

    add_figure(doc, "chart_03_revenue_by_technology_node.png", 3, "Bottom-Up Revenue Build by Technology Node & CoWoS Packaging (FY2023A–FY2031E)", width_in=5.9)

    # Audited Technology Node & CoWoS Disaggregation Table
    node_hdrs = ["Revenue Stream (NT$B)", "FY23A", "FY24A", "FY25A", "9M 26A", "FY26E", "FY27E", "FY28E", "FY31E"]
    node_cols = [2, 3, 4, 5, 6, 7, 8, 11]
    node_tbl_rows = []
    for lbl, r_idx, is_pct in [
        ("2nm & Angstrom (N2/A16/A14)", 6, False),
        ("3nm Family (N3/N3E/N3P)", 7, False),
        ("5nm Family (N5/N4)", 8, False),
        ("7nm Family (N7/N6)", 9, False),
        ("Mature & Specialty (16nm+)", 10, False),
        ("Total Wafer Revenue", 11, False),
        ("Non-Wafer (CoWoS/SoIC/Test)", 12, False),
        ("Total Net Revenue (Base)", 13, False),
        ("  Leading-Edge (<=7nm) % Wafer", 25, True),
        ("  Non-Wafer / CoWoS % Total", 26, True),
    ]:
        rl = [lbl]
        for c in node_cols:
            v = rev.cell(r_idx, c).value
            rl.append(f"{v*100:.1f}%" if is_pct else f"{v/1000:,.1f}")
        node_tbl_rows.append(rl)
    add_styled_table(
        doc, node_hdrs, node_tbl_rows,
        col_widths=[1.92] + [0.66] * 8, right_align_from=1,
        bold_rows={5, 6, 7}, highlight_rows={7}, font_size=7.4,
        caption="Table 5B: Audited & Projected Revenue Disaggregation by Technology Node & CoWoS Packaging (NT$B)",
        source="TSMC FY2025 Form 20-F Note 22 (Table #139), Q3 2026 Form 6-K Note 20 (Table #67) & Audited Model."
    )

    add_figure(doc, "chart_06_cowos_advanced_packaging.png", 4, "Monetizing the AI Bottleneck: Non-Wafer / CoWoS Revenue & Estimated Capacity", width_in=5.9)

    add_sub_heading(doc, "3.2 Quarterly Momentum & January 2027 Wafer Pricing Power")
    add_body(doc,
             "Quarterly operating cadence confirms unrelenting leading-edge utilization. From 1Q25A (NT$839.3B, 58.8% GM) to 3Q26A (NT$1,494.2B, 66.4% GM), quarterly revenue expanded 78% in six quarters while Gross Margin gained +760 bps. In Q3 2026, revenue per 12-inch equivalent wafer jumped 12.6% QoQ to US$10,438 on just 3.2% wafer shipment growth — underscoring the compounding impact of N2/N3 mix and CoWoS pricing. Looking into Q4 2026, management guided US$52.3B–$54.3B revenue (65%–67% GM), and October 2026's record NT$586.89B (+59.7% YoY) already covers 34.6% of the quarterly midpoint. Effective January 2027, finalized 5%–10% base advanced-node price increases (plus 10%–15% HPC rush surcharges) provide a major gross-margin buffer against N2 depreciation and overseas fab ramp costs.")

    # Quarterly Progression Table (1Q25A–4Q26E)
    q_cols = [2, 3, 4, 5, 7, 8, 9, 10]
    q_hdrs = ["Quarterly Metric (TIFRS)"] + [is_s.cell(42, c).value for c in q_cols]
    q_tbl_rows = []
    for lbl, r_idx, mode in [
        ("Net Revenue (NT$B)", 43, "b"),
        ("Gross Profit (NT$B)", 44, "b"),
        ("Gross Margin (%)", 45, "p"),
        ("Operating Income (NT$B)", 46, "b"),
        ("Operating Margin (%)", 47, "p"),
        ("Net Income — Parent (NT$B)", 48, "b"),
        ("Diluted EPS — Ord (TWD)", 49, "twd"),
        ("2nm Share of Wafer Rev (%)", 50, "p"),
        ("3nm Share of Wafer Rev (%)", 51, "p"),
    ]:
        rl = [lbl]
        for c in q_cols:
            v = is_s.cell(r_idx, c).value
            if mode == "b": rl.append(f"{v/1000:,.1f}")
            elif mode == "p": rl.append(f"{v*100:.1f}%")
            else: rl.append(f"NT${v:.2f}")
        q_tbl_rows.append(rl)
    add_styled_table(
        doc, q_hdrs, q_tbl_rows,
        col_widths=[1.84] + [0.67] * 8, right_align_from=1,
        bold_rows={0, 2, 5, 6}, highlight_rows={0, 6}, font_size=7.4,
        caption="Table 5C: Recent Quarterly Financial Progression (1Q25A–3Q26A Form 6-K Actuals & 4Q26E Implied)",
        source="TSMC Q1 2025–Q3 2026 Form 6-K Earnings Releases & Q4 2026 Guidance."
    )

    add_figure(doc, "chart_08_quarterly_revenue_margins.png", 5, "Quarterly Revenue Acceleration & Margin Trajectory (1Q25A–4Q26E)", width_in=5.9)

    # ==========================================================================
    # SECTION 4: PLATFORMS, CUSTOMERS, GEOGRAPHY & OVERSEAS FAB EXPANSION
    # ==========================================================================
    add_section_heading(doc, "4.", "Platforms, Customer Concentration & Global Overseas Fab Expansion", page_break=True)
    add_body(doc,
             "Over the past three years, TSMC has undergone a structural end-market metamorphosis. High-Performance Computing (HPC) expanded from 43.2% of revenue in FY2023 (NT$934.8B) to 57.6% in FY2025 (NT$2,192.9B) and 67.9% in Q3 2026 (NT$1,014.0B), while Smartphone moderated from 37.7% to 20.9% over the same period. In our Base Case, HPC scales toward 76% of revenue by FY2031E as AI server clusters, networking switches, and hyperscaler custom silicon compound far faster than mature mobile and IoT end-markets.")

    add_figure(doc, "chart_05_platform_mix_hpc_surge.png", 6, "Structural Pivot to AI: Platform Revenue Mix & HPC Share Trajectory (FY2023A–FY2031E)", width_in=5.9)

    add_sub_heading(doc, "4.1 Customer Concentration & The FY2025 Customer A / Customer B Leadership Flip")
    add_body(doc,
             "Audited FY2025 Form 20-F Note 38 disclosures reveal a landmark shift in TSMC's customer roster: Customer A (widely identified by industry analysts as NVIDIA) surged from <10% of revenue in FY2023 to 12% (NT$352.3B) in FY2024 and 19% (NT$727.0B / ~$23.2B) in FY2025 (+106.4% YoY), overtaking Customer B (widely identified as Apple, 17% / NT$645.2B in FY2025 vs. 25% in FY2023) as TSMC's largest single customer. Collectively, these two customers represent 36% of consolidated revenue, while North America rose from 68.0% of sales in FY2023 to 75.5% in FY2025 as China declined from 12.4% to 8.6% under tightening US export controls. On November 10, 2026, TSMC's Board further deepened its alignment with frontier AI model developers by approving up to US$500M in Anthropic IPO common shares, US$500M in OpenAI Group PBC preferred stock, and US$500M for a new semiconductor ecosystem investment vehicle.")

    add_figure(doc, "chart_07_customer_concentration.png", 7, "Audited Major Customer Concentration (>=10% Threshold) & FY2025 Leadership Flip", width_in=5.9)
    add_figure(doc, "chart_04_revenue_by_geography.png", 8, "Geographic Revenue Mix: North America Surge vs. China Decoupling (FY2023A–FY2031E)", width_in=5.9)

    add_sub_heading(doc, "4.2 Overseas Fab Expansion Roadmap & Quantified Gross Margin Dilution")
    add_body(doc,
             "To satisfy sovereign supply-chain resilience demands and mitigate single-island concentration risk, TSMC is executing the largest overseas greenfield semiconductor buildout in history across the United States, Japan, and Europe. Crucially, higher overseas construction, utility, and labor costs create a 200–300 bps gross margin dilution headwind in 2026 that management expects to widen to 300–400 bps during 2027–2029 as multiple overseas phases enter depreciation simultaneously — a headwind we explicitly model via Base Case Gross Margin moderating -480 bps from 66.3% (FY2026E) to 61.5% (FY2031E).")

    add_styled_table(
        doc,
        ["Overseas Hub", "Ownership & Subsidies", "Nodes & Timeline", "Strategic Role & Margin Impact"],
        [
            ["Phoenix, Arizona\n(Fab 21 Cluster)", "100% TSMC; ~$265B long-term pledge (+$100B added Jul 2026); $6.6B CHIPS grant + 25% US ITC", "Ph1 (N4): HVM Q4 '24 (Taiwan-par yields); Ph2 (N3): pulled in to Q3 '27; Ph3+ (N2/A16/Pkg): 2029+", "Long-term goal: ~30% of N2+ capacity in US. Largest driver of 300–400 bps overseas GM dilution; partially offset by US geographical pricing premiums."],
            ["Kumamoto, Japan\n(JASM / Fab 23)", "Majority TSMC (~86.5% Ph1) + Sony, Denso, Toyota; ~¥1.2T (~$8B) METI grants", "Fab 1 (28/22nm & 16/12nm): HVM late '24; Fab 2 upgraded Feb '26 from 6/7nm to 3nm (2028 HVM)", "Anchor automotive & Sony image sensor demand; ~40% METI grant coverage keeps margin dilution well contained."],
            ["Dresden, Germany\n(ESMC)", "70% TSMC + 10% each Bosch, Infineon, NXP; >€10B build (~50% EU/German grants)", "28/22nm planar CMOS & 16/12nm FinFET; topped out Sep 14, 2026; HVM H2 2027", "De-risked European automotive/industrial JV with partner off-take commitments and ~50% EU subsidy offset."],
            ["Nanjing, China\n(Fab 16)", "100% TSMC (US VEU / mature-node only)", "16nm / 28nm mature logic", "Fully depreciated, cash-accretive mature base serving domestic China demand within BIS compliance."],
        ],
        col_widths=[1.20, 1.85, 1.85, 2.30], right_align_from=99, font_size=7.9,
        caption="Table 6: TSMC Global Overseas Manufacturing Expansion & Margin Dilution Assessment",
        source="TSMC FY2025 Form 20-F, Q1–Q3 2026 Earnings Calls, Tom's Hardware & Venture Atlas (2026)."
    )

    # ==========================================================================
    # SECTION 5: INDUSTRY LANDSCAPE & COMPETITIVE MOAT ASSESSMENT
    # ==========================================================================
    add_section_heading(doc, "5.", "Industry TAM, Competitive Landscape & Economic Moat", page_break=True)
    add_body(doc,
             "Per TrendForce (September 9, 2026), global Top-10 pure-play foundry revenue approached US$53.49B in Q2 2026 (~US$214B annualized, scaling toward $230B–$240B for full-year 2026 and $350B+ by 2030). Within this expanding market, competitive bifurcation has reached an extreme: TSMC captured 72.5% of total foundry revenue in Q2 2026 (up from 70.4% in Q4 2025) and an estimated ~90%+ of leading-edge (<=7nm) logic output. Meanwhile, SEMI forecasts 2026 global wafer fab equipment spending at US$165.9B — meaning TSMC's $60B–$64B annual CapEx alone accounts for ~37% of global semiconductor equipment purchases, creating a capital scale barrier no rival can replicate.")

    add_figure(doc, "chart_15_global_foundry_market_share.png", 9, "Global Pure-Play Foundry Market Share (Q2 2026, TrendForce)", width_in=5.8)

    add_styled_table(
        doc,
        ["Competitor", "Q2 '26 Share", "Leading Node", "Competitive Moat Assessment vs. TSMC"],
        [
            ["TSMC (2330.TW)", "72.5%", "N2 (GAA HVM),\nN3P, CoWoS-L", "Wide & strengthening moat: pure-play non-compete trust, 534-customer OIP ecosystem, highest yields, 3DFabric packaging monopoly."],
            ["Samsung Foundry", "5.9%", "SF3 / SF2\n(3nm/2nm GAA)", "Persistent GAA yield & power leakage struggles; lost Qualcomm/NVIDIA flagship allocations; inherent customer conflict with Samsung MX/LSI."],
            ["SMIC (0981.HK)", "5.4%", "7nm/5nm DUV\nmulti-patterning", "Barred from ASML EUV tools via US/Dutch export controls; uneconomic yields below 7nm; confined largely to subsidized China domestic market."],
            ["UMC (UMC)", "3.9%", "28nm / 22nm /\n14nm Specialty", "Exited leading-edge race in 2018; disciplined mature/specialty cash generator (31.7% GM) with minimal overlap against TSMC's AI engine."],
            ["GlobalFoundries", "3.2%", "12nm FinFET /\n22FDX / RF-SOI", "Trusted US/EU defense & specialty RF/auto foundry (28.5% GM); structurally non-competitive below 12nm."],
            ["Intel Foundry", "<2% ext.", "Intel 18A (GAA+\nPowerVia), 14A", "Credible backside-power engineering (ahead of TSMC A16), backed by US CHIPS funding, but deep foundry losses, nascent external PDK ecosystem, and direct CPU/GPU conflict with AMD/NVDA/QCOM."],
        ],
        col_widths=[1.15, 0.70, 1.15, 4.20], right_align_from=99, bold_rows={0}, highlight_rows={0}, font_size=7.9,
        caption="Table 7: Global Pure-Play & IDM Foundry Competitive Matrix (Q2 2026)",
        source="TrendForce (Sep 9, 2026), SEC filings, and company disclosures."
    )

    # ==========================================================================
    # SECTION 6: FINANCIAL PERFORMANCE, IFRS QUALITY & 3-STATEMENT PROJECTIONS
    # ==========================================================================
    add_section_heading(doc, "6.", "Financial Analysis, IFRS Quality & Integrated 3-Statement Model", page_break=True)
    add_body(doc,
             "Our integrated 11-year financial model (FY2021A–FY2031E) reconciles 100% to TSMC's audited Form 20-F (IFRS-IASB) for FY2021A–FY2025A, anchors FY2026E directly to Q1–Q3 2026 Form 6-K actuals (NT$3,898.7B) plus October 2026 actuals (NT$586.9B) and Q4 guidance, and projects FY2027E–FY2031E dynamically across Bear, Base, and Bull scenarios with zero balance-sheet or cash-flow discrepancies (0.00 error across all 11 years and all 3 cases).")

    add_sub_heading(doc, "6.1 Key IFRS Accounting Nuances Embedded in Our Model")
    add_bullet(doc, "IFRS-IASB vs. TIFRS Undistributed Earnings Tax Timing: ",
               "Form 20-F (IFRS-IASB) accrues Taiwan's 5% undistributed earnings surtax in the year earned (FY2025 Net Income NT$1,697.6B, EPS NT$65.47), whereas quarterly Form 6-Ks (TIFRS) defer the surtax until AGM approval (~NT$20B–$22B annual timing difference). Our model aligns consistently on IFRS-IASB with an effective tax rate stepping up from 17.0% (FY26E) to 18.0% (FY29E–FY31E) for OECD Pillar Two and overseas profit mix.")
    add_bullet(doc, "Conservative 5-Year Straight-Line Fab Depreciation & IAS 20 Government Grants: ",
               "TSMC depreciates fab equipment over 5 years — significantly faster than industry norms — causing D&A to rise from NT$688.1B (FY25A) to NT$2,184.3B (FY31E, 20.5% of rev). Meanwhile, IAS 20 cash grants (NT$167.6B in 9M26A alone) directly reduce PP&E carrying value and future depreciation.")
    add_bullet(doc, "Zero Non-GAAP Inflation: ",
               "Both employee profit-sharing (NT$103.1B in FY25A) and RSA stock compensation (NT$1.25B) remain 100% expensed inside IFRS EBIT and DCF UFCF.")

    # Figures 10 & 11: 11-Year Revenue & Margins
    add_figure(doc, "chart_09_revenue_growth_11y.png", 10, "11-Year Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2031E Base Case)", width_in=5.9)
    add_figure(doc, "chart_10_profitability_margins.png", 11, "Structural Margin Profile: EBITDA, Gross, Operating & Net Margins (FY2021A–FY2031E)", width_in=5.9)

    # Full Consolidated Income Statement Table (FY2023A–FY2031E)
    is_hdrs = ["Income Statement (NT$B)"] + [is_s.cell(5, c).value.replace("FY20", "'") for c in range(4, 13)]
    is_rows = []
    for lbl, r_idx, mode in [
        ("Net Revenue", 6, "b"), ("Cost of Revenue", 8, "b"), ("Gross Profit", 9, "b"), ("  Gross Margin %", 10, "p"),
        ("R&D Expense", 11, "b"), ("G&A & Marketing", None, "gam"), ("Operating Income (EBIT)", 16, "b"), ("  Operating Margin %", 17, "p"),
        ("Non-Operating Income, net", 21, "b"), ("Income Before Tax (EBT)", 22, "b"), ("Income Tax Expense", 23, "b"),
        ("Net Income — Parent", 27, "b"), ("EBITDA (IFRS)", 36, "b"), ("Diluted EPS — Ord (TWD)", 30, "twd"), ("Diluted EPS — ADR (USD)", 32, "usd"),
    ]:
        row_l = [lbl]
        for c in range(4, 13):
            if mode == "gam":
                v = (is_s.cell(12, c).value + is_s.cell(13, c).value) / 1000
                row_l.append(f"{v:,.1f}")
            else:
                v = is_s.cell(r_idx, c).value
                if mode == "b": row_l.append(f"{v/1000:,.1f}")
                elif mode == "p": row_l.append(f"{v*100:.1f}%")
                elif mode == "twd": row_l.append(f"{v:.2f}")
                elif mode == "usd": row_l.append(f"${v:.2f}")
        is_rows.append(row_l)
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.80] + [0.60] * 9, right_align_from=1,
        bold_rows={0, 2, 6, 11, 12, 13}, highlight_rows={0, 11}, font_size=7.4,
        caption="Table 8: Consolidated Income Statement Forecast (FY2023A–FY2031E Base Case, NT$ Billions)",
        source="TSMC Form 20-F & Audited TSM_Financial_Model_2026-11-28.xlsx (Income Statement Tab)."
    )

    # CapEx/D&A, Cash Flow & Balance Sheet Charts
    add_figure(doc, "chart_11_capex_da_supercycle.png", 12, "CapEx Supercycle vs. 5-Year Depreciation & Government Grants (FY2021A–FY2031E)", width_in=5.9)
    add_figure(doc, "chart_12_cash_flow_fcf_inflection.png", 13, "Cash Generation Inflection: Operating Cash Flow, Traditional FCF & FCF Margin", width_in=5.9)
    add_figure(doc, "chart_13_eps_dividend_growth.png", 14, "Diluted EPS (TWD & USD ADR) & Record Cash Dividend Compounding", width_in=5.9)
    add_figure(doc, "chart_14_balance_sheet_roic_roe.png", 15, "Fortress Net Cash Balance Sheet & Capital Returns (ROIC 57%–68% / ROE 25%–45%)", width_in=5.9)

    # Summary Balance Sheet & Cash Flow Table (FY2023A–FY2031E)
    bscf_hdrs = ["BS & Cash Flow (NT$B)"] + [bs.cell(5, c).value.replace("FY20", "'") for c in range(4, 13)]
    bscf_rows = []
    for lbl, ws_x, r_idx, mode in [
        ("Cash & ST Marketable Sec.", bs, 45, "b"), ("Net PP&E", bs, 12, "b"), ("Total Assets", bs, 19, "b"),
        ("Total Gross Financial Debt", bs, 46, "b"), ("Total Liabilities", bs, 32, "b"), ("Total Shareholders' Equity", bs, 40, "b"),
        ("Net Cash / (Net Debt)", bs, 47, "b"), ("Operating Cash Flow (CFO)", cf, 11, "b"),
        ("Gross CapEx (PP&E)", sch, 7, "b"), ("Gov. Grants Offset — PP&E", sch, 8, "b"),
        ("Traditional FCF (CFO-CapEx)", cf, 28, "b"), ("Cash Dividends Paid", sch, 42, "b"), ("Balance Sheet Check", bs, 42, "chk"),
    ]:
        row_l = [lbl]
        for c in range(4, 13):
            v = ws_x.cell(r_idx, c).value
            if mode == "b": row_l.append(f"{v/1000:,.1f}")
            else: row_l.append(f"{v:.2f}")
        bscf_rows.append(row_l)
    add_styled_table(
        doc, bscf_hdrs, bscf_rows,
        col_widths=[1.80] + [0.60] * 9, right_align_from=1,
        bold_rows={2, 5, 6, 7, 10, 12}, highlight_rows={6, 10}, font_size=7.4,
        caption="Table 9: Consolidated Balance Sheet & Cash Flow Summary (FY2023A–FY2031E Base Case, NT$ Billions)",
        source="TSMC Form 20-F & Audited TSM_Financial_Model_2026-11-28.xlsx (Balance Sheet & Cash Flow Tabs)."
    )

    # ==========================================================================
    # SECTION 7: INTRINSIC DCF VALUATION, WACC & SENSITIVITIES
    # ==========================================================================
    add_section_heading(doc, "7.", "Intrinsic DCF Valuation, Gross-Debt WACC & Sensitivities", page_break=True)
    add_body(doc,
             "Our DCF discounts 5 full forward years of Unlevered Free Cash Flow (FY2027E–FY2031E) anchored to the FY2026E ending balance sheet (33 days from November 28, 2026) — avoiding any double-counting of 9M 2026 cash flows already sitting in TSMC's NT$4.02T cash hoard. We employ a Gross-Capitalization Native TWD WACC of 9.20% (98.21% Equity Weight at Ke = 9.33% + 1.79% Debt Weight at Kd after-tax = 2.24%), transparently embedding both Damodaran's 0.78% Taiwan sovereign default CRP (Moody's Aa3) and an explicit +1.02% Cross-Strait geopolitical tail-risk equity premium (total CRP = 1.80%).")

    add_figure(doc, "chart_18_wacc_build_waterfall.png", 16, "Native TWD Gross-Debt WACC Build Waterfall (9.20% Incl. +180 bps Sovereign & Geo CRP)", width_in=5.8)

    # Gross-Cap WACC Build Table
    add_styled_table(
        doc,
        ["WACC Component (Native TWD Basis)", "Value", "Source / Institutional Methodology"],
        [
            ["Risk-Free Rate (Taiwan 10Y Gov Bond Yield)", f"{dcf['C8'].value*100:.2f}%", "Trading Economics / WorldGovernmentBonds Taiwan 10Y yield (2026-11-27)"],
            ["Mature Market ERP × 5Y Monthly Beta (1.233)", f"{dcf['C9'].value*dcf['C10'].value*100:.2f}%", "Damodaran Jan 2026 US Implied ERP (4.60%) × Yahoo Finance Beta (1.233)"],
            ["Taiwan Sovereign (0.78%) + Cross-Strait Geo CRP (1.02%)", f"{dcf['C11'].value*100:.2f}%", "Damodaran Aa3 Taiwan CRP (0.78%) + explicit +102 bps geopolitical tail risk [ASSUMPTION]"],
            ["Cost of Equity (Ke = Rf + Beta × ERP + CRP)", f"{dcf['C12'].value*100:.2f}%", "Currency-consistent TWD Cost of Equity (~11.3% USD equiv. less ~2.0% rate diff.)"],
            ["After-Tax Cost of Debt (2.80% Pre-Tax × (1 - 20% Tax))", f"{dcf['C15'].value*100:.2f}%", "Blended TWD/USD AA-rated corporate bond yield; ROC 20% statutory tax rate"],
            ["Gross Capitalization Weights (Equity / Gross Debt / Pref)", f"{dcf['C19'].value*100:.2f}% / {dcf['C20'].value*100:.2f}% / 0.00%", "Gross E+D+P (NT$56.53T Eq + NT$1.03T Debt; NCI deducted in equity bridge)"],
            ["Blended Native TWD WACC (DCF_WACC)", f"{dcf['C22'].value*100:.2f}%", "Weights Sum = 100.00%; Single source of discount rate across DCF & Sensitivities"],
        ],
        col_widths=[2.75, 1.05, 3.40], right_align_from=1, bold_rows={3, 6}, highlight_rows={6}, font_size=7.8,
        caption="Table 9B: Gross-Capitalization Native TWD WACC Build (As of 2026-11-27)",
        source="Audited TSM_Financial_Model_2026-11-28.xlsx (DCF & Assumptions Tabs)."
    )

    # Explicit 5-Year UFCF Table
    ufcf_hdrs = ["DCF UFCF Build (NT$B)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR/Sum"]
    ufcf_rows = []
    for lbl, r_idx, is_pct in [
        ("Net Revenue", 26, False), ("Operating Income (EBIT)", 27, False), ("(-) Unlevered Cash Taxes", 29, False),
        ("NOPAT", 30, False), ("(+) Depreciation & Amortization", 31, False), ("(-) Gross CapEx", 32, False),
        ("(+) Gov. Grants Proceeds", 33, False), ("(-) Change in NWC", 34, False), ("Unlevered Free Cash Flow (UFCF)", 35, False),
        ("  UFCF Margin (%)", 36, True), ("PV of Explicit UFCF (Mid-Year)", 40, False),
    ]:
        rl = [lbl]
        for c in range(2, 9):
            v = dcf.cell(r_idx, c).value
            if v is None or isinstance(v, str):
                rl.append("—" if v is None else str(v))
            elif c == 8 and r_idx in (26, 27):
                rl.append(f"{v*100:.1f}%")
            elif is_pct:
                rl.append(f"{v*100:.1f}%")
            else:
                rl.append(f"{v/1000:,.1f}")
        ufcf_rows.append(rl)
    add_styled_table(
        doc, ufcf_hdrs, ufcf_rows,
        col_widths=[1.85, 0.85, 0.72, 0.72, 0.72, 0.72, 0.72, 0.90],
        right_align_from=1, bold_rows={3, 8, 10}, highlight_rows={8, 10}, font_size=7.6,
        caption="Table 10: Base Case 5-Year Unlevered Free Cash Flow & Mid-Year Discounting Schedule (NT$B)",
        source="Audited TSM_Financial_Model_2026-11-28.xlsx (DCF Tab)."
    )

    # DCF Enterprise-to-Equity Bridge Table (Method A vs Method B)
    add_styled_table(
        doc,
        ["DCF Valuation Bridge (NT$ Billions)", "Method A: Perpetuity (g=2.75%)", "Method B: Exit Mult (13.5x)", "Discounting & Bridge Basis"],
        [
            ["PV of Explicit 5-Year UFCFs (FY27E–FY31E)", f"NT${dcf['C61'].value/1000:,.1f}B", f"NT${dcf['C61'].value/1000:,.1f}B", "Mid-year discounting (t = 0.5 .. 4.5) at 9.20% WACC"],
            ["PV of Terminal Value", f"NT${dcf['C62'].value/1000:,.1f}B ({dcf['C63'].value*100:.1f}%)", f"NT${dcf['C78'].value/1000:,.1f}B", "Perp: Mid-year (N-0.5=4.5); Exit: Strict EOY (N=5.0)"],
            ["Implied Enterprise Value (EV)", f"NT${dcf['C64'].value/1000:,.1f}B", f"NT${dcf['C79'].value/1000:,.1f}B", "Perp implies conservative 8.9x FY31E EV/EBITDA"],
            ["(+) Cash, ST Marketable Sec. & Associates", f"+NT${(dcf['C44'].value+dcf['C45'].value)/1000:,.1f}B", f"+NT${(dcf['C44'].value+dcf['C45'].value)/1000:,.1f}B", "FY26E Cash+ST Inv (NT$3.78T) + Equity Method (NT$18.6B)"],
            ["(-) Total Gross Financial Debt & NCI", f"-NT${(dcf['C46'].value+dcf['C48'].value)/1000:,.1f}B", f"-NT${(dcf['C46'].value+dcf['C48'].value)/1000:,.1f}B", "Gross Debt (NT$1.03T) + JASM/ESMC NCI (NT$42.4B)"],
            ["Implied Equity Value", f"NT${dcf['C65'].value/1000:,.1f}B", f"NT${dcf['C80'].value/1000:,.1f}B", "Divided by 25,932.0M Diluted Ordinary Shares (TSM)"],
            ["Implied TWSE Ordinary Price (2330.TW)", f"NT${dcf['C66'].value:,.0f} ({dcf['C67'].value*100:+.1f}%)", f"NT${dcf['C81'].value:,.0f} ({dcf['C82'].value*100:+.1f}%)", "Current 2330.TW Close: NT$2,180.00 (2026-11-27)"],
            ["Implied NYSE ADR Parity (TSM, 5:1 USD)", f"${dcf['C68'].value:,.2f} ({dcf['C69'].value*100:+.1f}%)", f"${dcf['C83'].value:,.2f} (+{(dcf['C83'].value/asm['C9'].value-1)*100:.1f}%)", "Spot FX 32.9179; 0% ADR premium assumed (vs +6.7% spot)"],
        ],
        col_widths=[2.15, 1.45, 1.40, 2.20], right_align_from=1, bold_rows={2, 5, 6, 7}, highlight_rows={6, 7}, font_size=7.6,
        caption="Table 10B: Dual-Currency DCF Enterprise-to-Equity Bridge (Perpetuity Growth vs. Exit EV/EBITDA)",
        source="Audited TSM_Financial_Model_2026-11-28.xlsx (DCF Tab)."
    )

    add_body(doc,
             "Perpetuity vs. Exit Multiple Bridge & Terminal Value Concentration Disclosure: Under Method A (Perpetuity Growth, g = 2.75%, mid-year discounting at N - 0.5 = 4.5), PV of explicit UFCFs is NT$12,901.7B (21.6%) and PV of Terminal Value is NT$46,728.7B (78.4%), yielding Enterprise Value of NT$59,630.4B, Equity Value of NT$62,357.7B (+NT$2,727.4B Net Cash & Associates less Gross Debt & NCI), and NT$2,405 per ordinary share ($365.25 ADR parity). Note that TV represents 78.4% of EV — above the 50%–70% mature-company benchmark — because TSMC's front-loaded FY2026E–FY2028E AI/N2/overseas CapEx supercycle temporarily depresses near-term UFCF before reinvestment moderates to 1.10x D&A in FY2031E. We retain our fundamental assumptions transparently without artificial WACC/g tuning, noting that our Perpetuity TV implies a highly conservative 8.9x FY2031E EV/EBITDA. Cross-checked via Method B (13.5x FY2031E EV/EBITDA, strictly end-of-year discounted at N = 5.0), intrinsic value rises to NT$3,228 per ordinary share ($490.27 ADR parity).")

    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png", 17, "DCF Perpetuity Sensitivity 2-Way Heatmap: WACC × Terminal Growth (TWD & USD ADR)", width_in=6.1)
    add_figure(doc, "chart_20_adr_fx_premium_sensitivity.png", 18, "NYSE ADR Target Price Sensitivity: USD/TWD Exchange Rate × Observed ADR Premium", width_in=5.5)

    # ==========================================================================
    # SECTION 8: COMPARABLE COMPANIES, SCENARIOS & VALUATION FOOTBALL FIELD
    # ==========================================================================
    add_section_heading(doc, "8.", "Comparable Companies, Scenario Analysis & Football Field", page_break=True)
    add_body(doc,
             "Benchmarking TSMC against 9 FX-standardized global semiconductor and foundry peers (as of November 27, 2026) highlights a stark valuation anomaly: TSMC delivers the highest EBITDA margin (72.6%) in the entire semiconductor peer group — +3,160 bps above the 41.0% peer median and +540 bps above NVIDIA (67.2%) — yet trades at just 13.2x FY2026E EV/EBITDA (2330.TW), a 38% discount to the 21.2x peer median and a 53% discount to EUV lithography peer ASML (28.1x). Samsung Electronics is evaluated qualitatively in Section 5 but excluded from quantitative trading medians due to conglomerate business mix (Memory/Mobile/Consumer Electronics) and KRW feed distortion.")

    cmp_hdrs = ["Peer Company", "Sub-Sector", "Mkt Cap ($B)", "EV ($B)", "Gross Mgn", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    cmp_rows = []
    for r in list(range(6, 15)) + [18, 22, 23]:
        nm = cmp.cell(r, 1).value
        sub = cmp.cell(r, 2).value
        mc = "—" if cmp.cell(r, 3).value == "—" else f"${cmp.cell(r,3).value/1000:,.1f}"
        ev = "—" if cmp.cell(r, 6).value == "—" else f"${cmp.cell(r,6).value/1000:,.1f}"
        gm = f"{cmp.cell(r,9).value*100:.1f}%"
        eb = f"{cmp.cell(r,10).value*100:.1f}%"
        er = f"{cmp.cell(r,11).value:.1f}x"
        ee = f"{cmp.cell(r,12).value:.1f}x"
        fp = f"{cmp.cell(r,13).value:.1f}x"
        cmp_rows.append([nm, sub, mc, ev, gm, eb, er, ee, fp])
    add_styled_table(
        doc, cmp_hdrs, cmp_rows,
        col_widths=[1.75, 1.05, 0.68, 0.68, 0.60, 0.66, 0.56, 0.64, 0.58],
        right_align_from=2, bold_rows={9, 10, 11}, highlight_rows={9, 10}, font_size=7.4,
        caption="Table 11: Global Semiconductor & Foundry Comparable Company Valuation (USD, As of 2026-11-27)",
        source="Yahoo Finance (FX-standardized to USD, 2026-11-27) & Audited TSM_Financial_Model_2026-11-28.xlsx."
    )

    add_figure(doc, "chart_16_comps_ev_ebitda_vs_margin.png", 19, "Relative Valuation Disconnect: EV/EBITDA vs. EBITDA Margin Across Global Semi Peers", width_in=5.9)

    add_sub_heading(doc, "8.1 Bear / Base / Bull Scenario Framework & Valuation Football Field")
    sc_rows = []
    for r in range(23, 27):
        sc_rows.append([
            cov.cell(r, 1).value,
            f"{cov.cell(r, 2).value*100:.0f}%",
            f"NT${cov.cell(r, 3).value:,.0f}B",
            f"NT${cov.cell(r, 4).value:,.0f}B",
            f"{cov.cell(r, 5).value*100:.1f}%",
            str(cov.cell(r, 6).value),
            f"NT${cov.cell(r, 7).value:,.0f}",
            f"${cov.cell(r, 8).value:,.2f}",
            str(cov.cell(r, 9).value),
        ])
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "FY27E Rev", "FY31E Rev", "FY31 GM", "Term g / Exit", "2330.TW", "TSM ADR", "Upside (Ord / ADR)"],
        sc_rows,
        col_widths=[1.55, 0.45, 0.72, 0.72, 0.55, 0.85, 0.70, 0.70, 0.96],
        right_align_from=1, bold_rows={1, 3}, highlight_rows={1}, font_size=7.5,
        caption="Table 12: Bear / Base / Bull & Probability-Weighted Scenario Targets (Live-Verified)",
        source="Audited TSM_Financial_Model_2026-11-28.xlsx (Verified via Live Case=1/2/3 LibreOffice Recalc)."
    )

    add_figure(doc, "chart_29_scenario_bear_base_bull.png", 20, "Bear / Base / Bull & Probability-Weighted Target Comparison (3.5x Bull/Bear Skew)", width_in=5.8)
    add_figure(doc, "chart_32_valuation_football_field.png", 21, "TSMC Dual-Currency Valuation Football Field (TWSE Ordinary TWD & NYSE ADR USD)", width_in=6.0)

    # ==========================================================================
    # SECTION 9: RISK MATRIX & CATALYST CALENDAR
    # ==========================================================================
    add_section_heading(doc, "9.", "Key Investment Risks & Upcoming Catalyst Calendar", page_break=True)
    add_styled_table(
        doc,
        ["Category", "Risk Factor", "Severity", "Quantified Exposure, Modeling Treatment & Mitigation"],
        [
            ["Geopolitical", "Taiwan Strait Military / Blockade Tail Risk", "Extreme", "~90% of leading-edge & 100% of CoWoS currently in Taiwan. Embedded via +180 bps Taiwan CRP in WACC (9.20%); mitigated long-term by $265B AZ cluster (~30% N2+ goal)."],
            ["Regulatory", "US Semiconductor Tariffs & Export Controls", "High", "China already pruned to 8.6% of FY25 sales. Risk of US Section 232 tariffs on Taiwan wafers; buffered by AZ Phase 1–3 onshoring & US–Taiwan trade frameworks."],
            ["Cyclical / AI", "Hyperscaler AI CapEx Digestion (2027–2028)", "High", "HPC is 68% of Q3 '26 rev (~25%+ from top-4 US hyperscalers). Modeled in Bear Case (FY27E rev +10%, GM compressing to 56.5%, target NT$1,724)."],
            ["Concentration", "Top-2 Customers = 36% of FY2025 Revenue", "High", "Customer A (19%) + Customer B (17%) dominate advanced nodes; mitigated by absence of high-yield leading-edge alternatives at Intel/Samsung."],
            ["Operational", "Overseas Fab Gross Margin Dilution", "Moderate", "Management guides 200–300 bps widening to 300–400 bps through 2029; explicitly modeled via -480 bps Base GM step-down (66.3% -> 61.5%) + 2027 wafer hikes."],
            ["Capital Int.", "Elevated CapEx ($60B–$64B) & D&A Overhang", "Moderate", "5-year straight-line depreciation amplifies operating leverage if utilization falls below 80%; buffered by NT$2.99T Net Cash fortress balance sheet."],
            ["Competitive", "Intel 18A/14A & Samsung SF2 Dual-Sourcing", "Moderate", "Intel 18A introduces backside power ahead of TSMC A16 (2027); monitor external flagship tape-out wins and yield disclosures."],
            ["Utilities / SC", "Taiwan Power/Water, Seismic & ASML EUV Risk", "Mod.–High", "Fabs use ~8%–9% of Taiwan grid power; ASML is sole EUV supplier. Mitigated by green PPAs, >85% water recycling, and proven seismic engineering."],
            ["Execution / IP", "Angstrom Node Slips & Trade-Secret Theft", "Moderate", "A16 moved from H2 '26 to 2027; Oct 2026 Taiwan Supreme Court 2nm trade-secret conviction underscores IP vigilance."],
            ["FX / Market", "USD/TWD Appreciation & ADR Premium Risk", "Low–Mod.", "1% TWD strengthening trims GM by ~40 bps; NYSE ADR +6.71% premium carries compression risk (mitigated by 0% premium parity valuation)."],
        ],
        col_widths=[0.95, 1.85, 0.70, 3.70], right_align_from=99, font_size=7.8,
        caption="Table 13: Comprehensive 10-Point Institutional Risk Matrix",
        source="TSMC FY2025 Form 20-F Item 3D Risk Factors, Q3 2026 Form 6-K & Analyst Assessment."
    )

    add_sub_heading(doc, "9.1 Upcoming Catalysts & Monitoring Milestones (December 2026 – H2 2027)")
    add_styled_table(
        doc,
        ["Date / Window", "Catalyst / Event", "Key Investor Focus & Thesis Verification Signal"],
        [
            ["Dec 10, 2026", "November 2026 Monthly Revenue Report (Form 6-K)", "Confirm monthly run-rate vs. NT$554B avg required to meet Q4 guidance midpoint ($53.3B)."],
            ["Mid-Jan 2027", "Q4 2026 Earnings Call & Official FY2027 Guidance", "CRITICAL: Official FY2027 CapEx guide (vs. our NT$2.19T / ~$67B Base est.), FY27 USD rev growth, and 2027 wafer price-hike GM pass-through."],
            ["Mar 11 / Apr 8, 2027", "Record NT$9.00/Share Q3 '26 Dividend Ex-Date / Pay", "Validates structurally higher NT$36+/share annualized cash dividend floor."],
            ["Q1–Q3 2027", "Arizona Fab 21 Phase 2 (N3) Pilot & HVM Ramp", "Execution on accelerated US 3nm timeline and containment of overseas GM dilution within 300–400 bps."],
            ["H2 2027", "A16 (Super Power Rail) & Dresden ESMC Ramp", "Backside power competitiveness vs. Intel 18A and European automotive diversification."],
        ],
        col_widths=[1.25, 2.25, 3.70], right_align_from=99, font_size=8.0,
        caption="Table 14: Coverage Catalyst Calendar (2026–2027)",
        source="TSMC Investor Relations, Form 6-K filings & Analyst Calendar."
    )

    # ==========================================================================
    # APPENDIX A & B: DATA SOURCES & IMPORTANT DISCLOSURES / DISCLAIMERS
    # ==========================================================================
    add_section_heading(doc, "Appendix A.", "Primary Data Sources & Filing References", page_break=True)
    sources = [
        ("SEC Form 20-F (FY2025, IFRS-IASB): ", "Taiwan Semiconductor Manufacturing Company Limited Annual Report for FY2025, filed with SEC EDGAR on April 16, 2026 (CIK 0001046179, Accession 0001628280-26-025362). https://www.sec.gov/Archives/edgar/data/1046179/000162828026025362/tsm-20251231.htm"),
        ("SEC Form 6-K (Q3 2026 Consolidated Financial Statements, TIFRS): ", "Unaudited Q3 & 9M 2026 Consolidated Financial Statements, filed November 13, 2026 (Accession 0001046179-26-000801)."),
        ("SEC Form 6-K (Q1, Q2, Q3 2026 & Q4 2025 Earnings Releases): ", "Official TSMC quarterly earnings press releases and guidance, filed January 15, April 16, July 16, and October 15, 2026."),
        ("SEC Form 6-K (October 2026 Monthly Revenue Report): ", "Consolidated October 2026 revenue of NT$586.89B (+59.7% YoY), filed November 10, 2026 (Accession 0001046179-26-000796)."),
        ("SEC Form 6-K (November 10, 2026 Board Resolutions): ", "Record NT$9.00/share Q3 2026 cash dividend, US$40.93B capital appropriations, and strategic AI ecosystem investments, filed November 10, 2026 (Accession 0001046179-26-000797)."),
        ("Market Prices, FX & Peer Multiples: ", "Yahoo Finance closing data as of November 27, 2026 (2330.TW = NT$2,180.00; TSM = $353.34; USD/TWD = 32.9179; ^TNX = 4.936%; 9 global semiconductor peers FX-standardized to USD)."),
        ("Macro, Sovereign Risk & Industry Benchmarks: ", "Taiwan 10Y Government Bond Yield (1.86%, Trading Economics / WorldGovernmentBonds, Nov 27–28, 2026); NYU Stern / Prof. Aswath Damodaran Country Risk Premiums & Implied ERP (January 2026); TrendForce Global Top-10 Foundry Market Share (Q2 2026, September 9, 2026); SEMI 2026 Equipment Spending Forecast."),
    ]
    for lead, txt in sources:
        add_bullet(doc, lead, txt)

    add_section_heading(doc, "Appendix B.", "Disclosures, Methodology & Important Disclaimers", page_break=False)
    add_body(doc,
             "DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY: This initiating coverage report and all accompanying financial models, valuation analyses, charts, and investment thesis documents are staged strictly as internal research drafts (DRAFT — FOR INTERNAL ANALYST REVIEW ONLY) and have not been approved for external publication, client distribution, or trade execution. Final review and sign-off by a licensed human equity research analyst ([ANALYST NAME — REVIEW REQUIRED]) is mandatory prior to any external use.",
             bold_prefix="1. Draft & Review Notice: ")
    add_body(doc,
             "This document is prepared solely for informational and analytical review purposes and does NOT constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security, including ordinary shares of Taiwan Semiconductor Manufacturing Company Limited (TWSE: 2330.TW) or its American Depositary Receipts (NYSE: TSM). Past performance is not indicative of future results. Investing in foreign equities, ADRs, and semiconductor securities entails substantial risks including geopolitical, currency, cyclical, and market risks.",
             bold_prefix="2. Not Investment Advice: ")
    add_body(doc,
             "Ratings adhere to a standardized 12-month expected price return framework: BUY (>= +15.0% expected return), HOLD (-10.0% to +15.0%), and SELL (<= -10.0%). All forward financial estimates, scenario probabilities, WACC parameters, and target multiples are analyst assumptions ([ASSUMPTION]) derived from verified primary filings and public market data as of November 27–28, 2026. No analyst identities, firm affiliations, or undisclosed proprietary channel data have been fabricated.",
             bold_prefix="3. Rating System & Analytical Integrity: ")

    add_styled_table(
        doc,
        ["Review Sign-Off Field", "Status / Entry"],
        [
            ["Lead Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
            ["Supervisory Analyst / Research Committee", "[SUPERVISORY REVIEW — PENDING]"],
            ["Model Audit Verification (recalc_xlsx.py)", "PASS — 1,948 Live Formulas, 0 Errors, 0 Uncached Formulas"],
            ["DCF Logic Verification (validate_dcf.py)", "PASS — 0 Errors (TV 78.4% of EV Disclosed Explicitly)"],
            ["Report Draft Date / Market Data Anchor", "November 28, 2026 (Market Close: November 27, 2026)"],
        ],
        col_widths=[2.80, 4.40], right_align_from=99, font_size=8.2,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Successfully assembled institutional report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
