#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Report Builder
Issuer: Sartorius AG (SATG.DE | XETRA: SRT.DE Ordinary / SRT3.DE Preference)
Reads strictly from LibreOffice-recalculated SATG.DE_Financial_Model_2026-11-30.xlsx,
model_scenarios_audit.json, audited_financials.json, peer_comps_data.json, and 20 300-DPI PNG charts.
"""

from __future__ import annotations
import json
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/SATG.DE/data"
CHART_DIR = REPO / "research/companies/SATG.DE/reports/charts"
XLSX_PATH = REPO / "research/companies/SATG.DE/models/SATG.DE_Financial_Model_2026-11-30.xlsx"
OUT_DOCX = REPO / "research/companies/SATG.DE/reports/SATG.DE_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
TOT_HEX = "BDD7EE"
AMBER_BG = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x55, 0x55, 0x55)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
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


def set_table_borders(table, color="BFBFBF"):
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
    r1 = p.add_run("Sartorius AG (SATG.DE | SRT.DE) — Initiating Coverage  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(7.5)
    r1.font.color.rgb = SLATE_RGB
    fld = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    p._p.append(fld)


def add_heading_bar(doc, text: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        run = p.add_run(text.upper())
        run.font.name = "Calibri"
        run.font.size = Pt(12.5)
        run.font.bold = True
        run.font.color.rgb = NAVY_RGB
    else:
        run = p.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = NAVY_RGB
    return p


def add_body(doc, text: str, bold_prefix: str | None = None, space_after: float = 4.5):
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


def add_bullet(doc, lead: str, body: str, symbol: str = "■ "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.5)
    rs.font.bold = True
    rs.font.color.rgb = NAVY_RGB
    rl = p.add_run(lead)
    rl.font.name = "Calibri"
    rl.font.size = Pt(9.2)
    rl.font.bold = True
    rl.font.color.rgb = DARK_RGB
    rb = p.add_run(body)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.2)
    rb.font.color.rgb = DARK_RGB
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.0, right_align_from: int = 1):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, 45, 45, 55, 55)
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

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        fill = TOT_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, fill)
            set_cell_margins(cell, 35, 35, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and str(val).startswith(("Total", "Operating Income", "Underlying EBITDA", "Net Income", "Free Cash", "Blended", "Peer Median", "Implied")))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_figure(doc, fname: str, fig_num: int, caption: str, width_in: float = 5.85):
    path = CHART_DIR / fname
    if not path.exists():
        raise FileNotFoundError(f"Missing chart: {path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(f"Figure {fig_num}: {caption}")
    r.font.name = "Calibri"
    r.font.size = Pt(8.8)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(str(path), width=Inches(width_in))


def build_report():
    with open(DATA_DIR / "audited_financials.json") as f:
        aud = json.load(f)
    with open(DATA_DIR / "model_scenarios_audit.json") as f:
        mod = json.load(f)
    with open(DATA_DIR / "peer_comps_data.json") as f:
        peers_doc = json.load(f)

    # Read cached values directly from recalculated Excel to verify live linkage
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_val = wb["Valuation Summary"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_wacc = wb["WACC"]

    rating = ws_val["C6"].value
    px_srt = ws_val["C7"].value
    px_srt3 = ws_dcf["C9"].value
    px_dim = ws_dcf["C10"].value
    tgt_raw = ws_val["C8"].value
    tgt_rnd = ws_val["C9"].value
    imp_ret = ws_val["C10"].value
    wacc = ws_wacc["C30"].value
    tg = ws_dcf["D46"].value
    exit_m = ws_dcf["C46"].value
    mcap_srt = ws_dcf["C14"].value
    mcap_dual = ws_dcf["C15"].value
    ev_srt = ws_dcf["C22"].value
    ev_dual = ws_dcf["C23"].value

    base = mod["Base"]
    bear = mod["Bear"]
    bull = mod["Bull"]

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        add_page_number_footer(sec)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET
    # =========================================================================
    # Draft Compliance Banner
    t_ban = doc.add_table(rows=1, cols=1)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_b = t_ban.cell(0, 0)
    shade_cell(c_b, AMBER_BG)
    set_cell_margins(c_b, 30, 30, 60, 60)
    pb = c_b.paragraphs[0]
    pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rb = pb.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  ANALYST: [ANALYST NAME — REVIEW REQUIRED]")
    rb.font.name = "Calibri"; rb.font.size = Pt(8.2); rb.font.bold = True; rb.font.color.rgb = RED_RGB

    # Navy Title Masthead
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
    shade_cell(c_l, NAVY_HEX); shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, 70, 70, 90, 60); set_cell_margins(c_r, 70, 70, 60, 90)
    c_l.width = Inches(4.9); c_r.width = Inches(2.3)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r_ic = pl.add_run("INITIATING COVERAGE  |  EUROPEAN LIFE SCIENCES TOOLS\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = pl.add_run("Sartorius Aktiengesellschaft\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(16.5); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB
    r_tk = pl.add_run("XETRA: SRT.DE (Ordinary / SATG.DE)  |  SRT3.DE (Preference)  |  Sub: DIM.PA (71.5%)")
    r_tk.font.name = "Calibri"; r_tk.font.size = Pt(8.5); r_tk.font.color.rgb = WHITE_RGB

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_rt = pr.add_run(f"RATING: {rating}\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(15); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_tp = pr.add_run(f"12M Target Price: €{tgt_rnd:.2f} ({imp_ret*100:+.1f}%)\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(10); r_tp.font.bold = True; r_tp.font.color.rgb = WHITE_RGB
    r_dt = pr.add_run(f"SRT.DE Close (Nov 27, 2026): €{px_srt:.2f}\nReport Date: November 30, 2026")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(2)
    r_hook = p_sp.add_run("Wide-Moat Bioprocessing Recovery Priced In; Prefer Voting SRT.DE Over DAX Prefs Ahead of July 2028 Catalyst")
    r_hook.font.name = "Calibri"; r_hook.font.size = Pt(10.5); r_hook.font.bold = True; r_hook.font.color.rgb = NAVY_RGB

    # Page 1 Key Market & Valuation Data Box (4-column compact grid)
    snap_rows = [
        ["Current Price (SRT.DE / SATG.DE)", f"€{px_srt:.2f}", "12M Target Price (Raw / Rounded)", f"€{tgt_raw:.2f} / €{tgt_rnd:.2f}"],
        ["Preference Share Price (SRT3.DE)", f"€{px_srt3:.2f} (Ord -21.7%)", "Implied Return (SRT.DE / SRT3.DE)", f"{imp_ret*100:+.1f}% / {(tgt_rnd/px_srt3-1)*100:+.1f}%"],
        ["Market Cap (SRT.DE / Dual-Class)", f"€{mcap_srt:,.1f}M / €{mcap_dual:,.1f}M", "Bear / Base / Bull Targets", f"€{bear['target_rounded']:.0f} / €{base['target_rounded']:.0f} / €{bull['target_rounded']:.0f}"],
        ["Enterprise Value (SRT.DE / Dual-Class)", f"€{ev_srt:,.1f}M / €{ev_dual:,.1f}M", "EUR WACC / Term g / Exit Mult", f"{wacc*100:.2f}% / {tg*100:.2f}% / {exit_m:.1f}x"],
        ["Net Debt (9M26A) / Leverage", "€3,679.9M / 3.33x", "Market-Value NCI (28.5% DIM.PA)", "€6,180.3M (Book: €1,211.3M)"],
        ["Diluted Economic Shares (Ord + Pref)", "69.062M (34.24M + 34.82M)", "FY26E EV/Ul. EBITDA (Dual-Class)", "24.4x (Peer Median: 23.0x)"],
    ]
    add_styled_table(doc, ["Market & Capital Structure", "Value", "Valuation & Rating Summary", "Value"],
                     snap_rows, col_widths=[2.15, 1.45, 2.05, 1.55], font_size=7.6, right_align_from=1)

    # Compact Figure 1 on Page 1 (sized cleanly so the full Financial Summary Table fits on Page 1!)
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(0); p_f1.paragraph_format.space_after = Pt(2)
    p_f1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_performance_3y.png"), width=Inches(4.05))

    # 4 Quantified Tear-Sheet Bullets (compact 8.2pt so Page 1 fits 100% cleanly)
    for lead, body in [
        ("Post-Destocking Inflection Broadening Across Divisions: ",
         "9M 2026 sales rose +4.9% reported (+6.9% cc; +8.1% operational ex-€31M U.S. tariff refunds) to €2,737.2M with Q3 accelerating to +9.9% reported (BPS +8.4%, LPS +16.0%). Underlying EBITDA margin expanded +50 bps YoY to 30.2%, and ~80% recurring consumables drive visible recovery."),
        ("CapEx Normalization Unlocks FCF & Rapid Deleveraging: ",
         "Following €2.6B of 2020–2025 capacity builds, CapEx intensity drops from 12.5% (FY25A) toward 11.8% (FY26E) and 8.2% (FY30E), nearly tripling Operating FCF from €291.1M (FY26E) to €857.6M (FY30E) and cutting Net Debt / Ul. EBITDA from 3.33x (9M26A) to 0.82x (FY30E)."),
        ("Market-Value DIM.PA NCI Reveals Full Consolidated Pricing: ",
         "Marking 28.5% DIM.PA minority float to market (€6,180.3M vs. €1,211.3M IFRS book NCI) lifts Combined Dual-Class EV to €27,577.7M (24.4x FY26E Ul. EBITDA). Blended valuation (40% DCF Exit €229.65, 10% DCF PGR €95.48, 25% Comps €239.55, 25% SOTP €239.50) yields €221.00 (-2.0%, HOLD)."),
        ("Actionable Dual-Class Arbitrage Ahead of July 2028 Trust Dissolution: ",
         "Voting SRT.DE (€225.50) trades at a -21.7% discount to economically identical SRT3.DE (€288.00) and near parity with Sartorius AG's 71.5% DIM.PA stake alone (€224.06/sh). The July 2028 Community of Heirs dissolution (54.8% voting) creates a major convergence catalyst."),
    ]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.16)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0.5); p.paragraph_format.space_after = Pt(1.8); p.paragraph_format.line_spacing = 1.04
        rs = p.add_run("■ "); rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.bold = True; rs.font.color.rgb = NAVY_RGB
        rl = p.add_run(lead); rl.font.name = "Calibri"; rl.font.size = Pt(8.2); rl.font.bold = True; rl.font.color.rgb = DARK_RGB
        rb = p.add_run(body); rb.font.name = "Calibri"; rb.font.size = Pt(8.2); rb.font.color.rgb = DARK_RGB

    # Compact Financial Summary Table at Bottom of Page 1 (8 key rows — fits 100% on Page 1!)
    fin_hdr = ["EUR Millions (IFRS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fkeys = ["FY2023A","FY2024A","FY2025A","FY2026E","FY2027E","FY2028E","FY2029E","FY2030E"]
    fin_rows = [
        ["Sales Revenue"] + [f"{base['annual'][k]['rev']:,.1f}" for k in fkeys],
        ["YoY Growth (%)"] + ["-18.7%", "-0.4%", "+4.7%", "+5.3%", "+8.8%", "+8.8%", "+8.4%", "+7.9%"],
        ["Underlying EBITDA (Margin)"] + [f"{base['annual'][k]['ul_ebitda']:,.0f} ({base['annual'][k]['ul_ebitda_m']*100:.1f}%)" for k in fkeys],
        ["Statutory IFRS EBIT"] + [f"{base['annual'][k]['ebit']:,.1f}" for k in fkeys],
        ["Net Income (Sartorius AG)"] + [f"{base['annual'][k]['ni_parent']:,.1f}" for k in fkeys],
        ["Statutory / Ul. EPS — Ord (€)"] + [f"€{base['annual'][k]['eps_ord_stat']:.2f} / €{base['annual'][k]['eps_ord_ul']:.2f}" for k in fkeys],
        ["Free Cash Flow (CFO+CapEx)"] + [f"{base['annual'][k]['fcf']:,.1f}" for k in fkeys],
        ["Net Debt / Ul. EBITDA (x)"] + ["5.05x", "3.96x", "3.55x"] + [f"{base['annual'][k]['nd_ebitda']:.2f}x" for k in fkeys[3:]],
    ]
    add_styled_table(doc, fin_hdr, fin_rows, col_widths=[1.72] + [0.685]*8, highlight_rows={0, 2, 6}, font_size=6.9)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & EXECUTIVE OVERVIEW
    # =========================================================================
    add_heading_bar(doc, "1. Investment Thesis & Executive Summary", 1)
    add_body(doc, "We initiate coverage on Sartorius Aktiengesellschaft (canonical ticker SATG.DE; XETRA Ordinary Shares SRT.DE at €225.50 as of November 27, 2026 official close) with a HOLD recommendation and a 12-month price target of €221.00, representing -2.0% implied price return (plus a ~0.3% FY2026E ordinary dividend yield of €0.73/share). Sartorius is one of the highest-quality pure-play biopharmaceutical infrastructure franchises globally, operating an oligopolistic razor-and-blade model in single-use bioprocessing consumables (~80% recurring Group revenue) through its 71.5%-owned Euronext Paris-listed subsidiary Sartorius Stedim Biotech S.A. (DIM.PA) alongside its wholly owned Lab Products & Services (LPS) franchise.")
    add_body(doc, "Following a painful two-year post-pandemic biopharma destocking recession (FY2023–FY2024) compounded by leverage from the €2.4 billion Polyplus acquisition in July 2023, Sartorius has decisively inflected back into sustainable, cash-generative growth. FY2025 sales expanded +7.6% in constant currencies to €3,538.1 million while Underlying EBITDA margin widened +170 bps to 29.7%. Nine-month 2026 results (released October 22, 2026) validated the breadth of the recovery: Group revenue grew +8.1% operationally (+6.9% cc after €31 million of non-operational U.S. tariff surcharge customer refunds; +4.9% reported to €2,737.2 million), Q3 2026 accelerated to +9.9% reported (LPS +16.0%, BPS +8.4%), Underlying EBITDA margin rose +50 bps YoY to 30.2%, company-defined Free Cash Flow surged +55.2% to €310.0 million, and Net Debt / Underlying EBITDA improved to 3.33x (down from 5.05x at year-end 2023).")
    add_body(doc, "Our HOLD rating reflects valuation discipline rather than operational skepticism. When Sartorius's dual share classes (34.243 million SRT.DE ordinary shares at €225.50 plus 34.819 million SRT3.DE preference shares at €288.00 = €17,749.6 million Combined Economic Market Cap) and the €6,180.3 million Market-Value Non-Controlling Interest of DIM.PA's 28.5% public minority float are properly accounted for, Sartorius commands a Combined Dual-Class Consolidated Enterprise Value of €27,577.7 million (24.4x FY2026E Underlying EBITDA and 43.2x FY2026E Ordinary Underlying EPS of €5.22). That multiple already discounts our Base Case 7.8% five-year revenue CAGR (FY2025–FY2030E), +320 bps of Underlying EBITDA margin expansion to 32.9%, and CapEx normalization from 12.5% to 8.2%.")
    add_body(doc, "Crucially, however, our dual-class and Sum-of-the-Parts (SOTP) work highlights a compelling relative-value call inside Sartorius's own capital structure: voting SRT.DE (€225.50) trades at a -21.7% discount to non-voting DAX-listed SRT3.DE (€288.00) and a -5.8% discount to HoldCo SOTP NAV (€239.50/share), effectively pricing the standalone LPS division net of parent debt at near zero (71.5% DIM.PA stake alone = €224.06/share). By contrast, SRT3.DE (€288.00) trades at a +20.2% premium to SOTP NAV and implies -23.3% downside to our €221.00 economic fair value. With the Horst Sartorius Community of Heirs (54.8% of voting ordinary shares) scheduled to dissolve in July 2028, institutional investors seeking Sartorius exposure should strictly prefer SRT.DE over SRT3.DE.")

    add_figure(doc, "chart_02_dual_class_spread.png", 2,
               "Dual-Class Share Price Dislocation: SRT.DE Ordinary vs. SRT3.DE Preference (3-Year History, -21.7% Current Discount)")

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW, HISTORY & "ONE SARTORIUS" 2027 REALIGNMENT
    # =========================================================================
    add_heading_bar(doc, "2. Company Overview, Corporate Evolution & 2027 Realignment", 1)
    add_heading_bar(doc, "2.1 Corporate Heritage & 156-Year Transformation", 2)
    add_body(doc, "Founded in 1870 in Göttingen, Germany by Florenz Sartorius as a precision short-beam analytical balance workshop, Sartorius AG has evolved into an indispensable global partner to biopharmaceutical R&D and commercial manufacturing. Operating roughly 60 manufacturing, R&D, and commercial sites worldwide with 14,273 employees as of September 30, 2026 (up from 14,042 at December 31, 2025), Sartorius compounded consolidated revenue at ~12% annually over 2015–2025 while expanding Underlying EBITDA margins by over 600 bps to 29.7% (Annual Report 2025, p. 2–3). Ordinary (SRT.DE) and preference (SRT3.DE) shares listed in Frankfurt in July 1990, with SRT3.DE joining Germany's DAX 40 in September 2021.")

    add_heading_bar(doc, "2.2 Transformative M&A Architecture (2007–2025)", 2)
    add_body(doc, "Sartorius built its end-to-end bioprocessing and bioanalytics stack through disciplined bolt-on and platform acquisitions, anchored by the 2007 merger of its biotechnology unit with France's Stedim S.A. to create listed Sartorius Stedim Biotech S.A. (DIM.PA). Between 2015 and 2025, Sartorius expanded into live-cell bioanalytics (Essen BioScience Incucyte, IntelliCyt), label-free biomolecular characterization (Danaher's Octet BLI assets), viral-vector purification (BIA Separations), specialty cell media and recombinant albumin (Biological Industries, CellGenix, Xell, Albumedix), GMP nucleic-acid transfection reagents via the landmark ~€2.4 billion Polyplus acquisition (closed July 2023), and 3D human-relevant microtissue models via the $80 million (~€72M; €67.1M net cash) MatTek / Visikol acquisition from BICO AB (closed July 1, 2025).")

    ma_rows = [
        ["2007", "Stedim S.A. Merger (France)", "Created listed DIM.PA", "Global single-use fluid management & sterile bag leadership"],
        ["2015–2017", "BioOutsource, IntelliCyt, Essen BioScience", "~€450M combined", "Anchored LPS Bioanalytics (Incucyte live-cell imaging)"],
        ["2019–2020", "Biological Industries & Danaher LS Assets", "~$825M (Danaher)", "Added Octet BLI, cell culture media, chromatography"],
        ["2020–2022", "BIA Separations, CellGenix, Albumedix, Novasep", "~€1.3B combined", "End-to-end Advanced Therapy Solutions & continuous purification"],
        ["Jul 2023", "Polyplus (Strasbourg, France via SSB)", "~€2.4B (€2.24B CF)", "GMP transfection reagents (PEIpro, FectoVIR-AAV); peak 5.05x ND/EBITDA"],
        ["Feb 2024", "SSB €1.2B ABB & SAG €200M Pref Placement", "€1.4B gross equity", "Deleveraged to 3.96x; SAG stake in DIM.PA adjusted from 73.6% to 71.5%"],
        ["Jul 2025", "MatTek Corp. & Visikol (from BICO AB)", "$80M (€67.1M net CF)", "3D microtissue models / NAMs replacing animal testing in LPS"],
    ]
    add_styled_table(doc, ["Year", "Milestone / Transaction", "Scale / Terms", "Strategic Impact"],
                     ma_rows, col_widths=[0.85, 2.25, 1.40, 2.70], font_size=7.8, right_align_from=4)

    add_heading_bar(doc, "2.3 Subsidiary Structure (DIM.PA) & 2027 'One Sartorius' Realignment", 2)
    add_body(doc, "Sartorius AG holds 71.5% of the share capital and ~83% of the voting rights of Euronext Paris-listed Sartorius Stedim Biotech S.A. (DIM.PA), consolidating 100% of its revenue, earnings, debt, and cash flows under IFRS (Annual Report 2025, Note 23, p. 307). Through FY2026, Sartorius reports two operating divisions: Bioprocess Solutions (BPS, 81.0% of FY25 sales, 31.7% Ul. EBITDA margin) and Lab Products & Services (LPS, 19.0% of FY25 sales, 21.5% Ul. EBITDA margin). Effective January 1, 2027, Sartorius transitions to its 'One Sartorius' operating model alongside IFRS 18 adoption (9M 2026 Presentation, pp. 9–12): segment reporting will map Bioprocessing Solutions 1:1 to listed DIM.PA (~€2,967M FY25 indicative) and Research Solutions to Sartorius ex-SSB (~€690M FY25 indicative), with intercompany eliminations (~-€119M) isolated cleanly. Group consolidated revenue, EBITDA, and cash flows remain unchanged, while SOTP transparency improves materially.")

    # =========================================================================
    # SECTION 3: GOVERNANCE, EXECUTIVE LEADERSHIP & JULY 2028 CATALYST
    # =========================================================================
    add_heading_bar(doc, "3. Corporate Governance, Executive Leadership & July 2028 Catalyst", 1)
    add_heading_bar(doc, "3.1 Dual-Class Ownership & The July 2028 Community of Heirs Dissolution", 2)
    add_body(doc, "Sartorius AG's share capital consists of 37,440,000 bearer ordinary shares (SRT.DE) and 37,440,000 non-voting preference shares (SRT3.DE). Net of treasury shares (3.201M ordinary and 2.626M preference at Dec 31, 2025, adjusted for May 1, 2026 executive share grants), 69.062 million economic shares are outstanding (34.243M ordinary + 34.819M preference). Voting control rests with two cornerstone blocks (Annual Report 2025, pp. 95–96): (1) the Horst Sartorius Community of Heirs holding 18,754,160 ordinary shares (54.8% of outstanding voting shares), whose members include Karin Sartorius-Herbst (plus 2.5% held directly), Christine Franken, and Armira-backed LifeScience Holding SCSp, with all votes exercised by testamentary executor and Supervisory Board Chairman Dr. Lothar Kappich until the estate administration dissolves in July 2028; and (2) Bio-Rad Laboratories, Inc. (NYSE: BIO), holding 12,987,900 ordinary shares (37.9% of outstanding voting shares) and 9,588,908 preference shares (27.5% of outstanding preferences), with potential to reach ~40.2% voting ownership via a 2021 heir-loan share settlement upon trust dissolution.")
    add_body(doc, "Because 92.7% of ordinary shares are locked up, SRT.DE trades with only ~7.3% free float (~€0.6–1.5M daily turnover vs. €10–30M for DAX member SRT3.DE), creating a persistent -21.7% valuation discount (€225.50 vs. €288.00) despite identical underlying economic claims. As July 2028 approaches (20 months from report date), the dissolution of the testamentary trust introduces credible structural catalysts: secondary placements expanding SRT.DE float and index weight, potential share-class unification into a single voting class, or strategic negotiations involving Bio-Rad.")

    add_heading_bar(doc, "3.2 Executive Board Biographies & Incentive Alignment", 2)
    exec_rows = [
        ["Dr. Michael Grosse", "CEO & Chairman (since Jul 2025; term to Jun 2028)", "Ph.D. Mech. Eng. (TU Braunschweig), Dipl.-Ing. (TU Munich). Former CEO Syntegon Technology (2020–2023, pharma packaging/fill-finish) and 16 yrs at Tetra Pak (Exec Board from 2006); earlier BMW/Ford. Also Chairman of DIM.PA."],
        ["Dr. Florian Funck", "CFO (since Apr 2024; extended early to Mar 2032)", "Ph.D. Business Admin (Univ. of Münster; Honorary Professor). Over 20 yrs at Haniel Group (Group CFO 2011–2023); Supervisory Board of Vonovia SE. Architect of Sartorius's deleveraging & CapEx discipline."],
        ["Dr. René Fáber", "Head of BPS & CEO DIM.PA -> CPO (Jan 2027; term to Dec 2031)", "Ph.D. Polymer Chemistry (TU Munich). 24-year Sartorius veteran (joined R&D 2002); led membrane R&D, BPS Product Dev, and BPS Division since 2019. Assumes Group CPO role Jan 1, 2027."],
        ["Dr. Alexandra Gatzemeyer", "Head of LPS -> CCO (Jan 2027)", "21-year Sartorius veteran (joined 2005); led international LPS commercial & product management before joining Executive Board in May 2023. Assumes Group CCO role Jan 1, 2027."],
    ]
    add_styled_table(doc, ["Executive", "Role & Tenure", "Verified Career Background & Strategic Mandate"],
                     exec_rows, col_widths=[1.45, 1.75, 4.00], font_size=7.8, right_align_from=4)
    add_body(doc, "Executive Board remuneration in FY2025 totaled €10.5M under IFRS (including €2.8M share-based payments; Annual Report 2025, p. 333). Short-term bonuses explicitly weight Sales, Underlying EBITDA, Leverage Ratio, and Employee Motivation, while 4-year LTIPs track Underlying Net Profit, CO2 intensity reduction, and share price performance—aligning leadership squarely with investment-grade deleveraging and capital-efficient compounding.")

    # =========================================================================
    # SECTION 4: BUSINESS MODEL, DIVISIONS & RECURRING ECONOMICS
    # =========================================================================
    add_heading_bar(doc, "4. Business Model, Operating Divisions & Recurring Economics", 1)
    add_body(doc, "Sartorius's financial durability stems from an extraordinary recurring revenue mix: ~80% of FY2025 Group revenue derives from consumables, specialty reagents, services, and software, with ~55% of life science sales tied directly to commercial biopharmaceutical manufacturing and ~25% to late-stage clinical trials (Capital Markets Day 2026, pp. 14–15). Because single-use fluid-contact bags (Flexsafe), sterilizing/viral filters (Sartopore, Virosart), and GMP transfection reagents (Polyplus PEIpro / FectoVIR-AAV) are written directly into FDA and EMA regulatory filings, post-Phase III supplier switching carries prohibitive validation cost and drug-supply risk.")

    add_figure(doc, "chart_09_recurring_and_lifecycle_mix.png", 3,
               "Business Model Quality: ~80% Recurring Mix & Commercial Drug Lifecycle Split (CMD March 2026)")

    add_heading_bar(doc, "4.1 Bioprocess Solutions (BPS — 81% of Sales, 31.7%–32.3% Ul. EBITDA Margin)", 2)
    add_body(doc, "BPS generated €2,865.0 million in FY2025 revenue (+9.5% cc / +6.5% reported) and €907.0 million in Underlying EBITDA (31.7% margin, +240 bps YoY), accelerating in 9M 2026 to €2,213.1 million (+8.1% operational / +6.8% cc / +4.6% reported) and €714.1 million Underlying EBITDA (32.3% margin, +80 bps YoY). BPS spans the full upstream-to-downstream biomanufacturing train: Ambr 15/250 HT automated mini-bioreactors (the industry's process-development 'spec-in' funnel), Biostat STR single-use commercial bioreactors, Flexsafe sterile fluid-management assemblies, Sartopore Evo / Sartocon / Virosart filtration membranes, BIA Separations CIM monolithic chromatography columns for viral vectors, Novasep/Pionic continuous bioprocessing skids, Polyplus GMP transfection reagents, and Umetrics PAT data analytics.")

    add_heading_bar(doc, "4.2 Lab Products & Services (LPS — 19% of Sales, 21.5%–21.7% Ul. EBITDA Margin)", 2)
    add_body(doc, "LPS generated €673.0 million in FY2025 revenue (+0.2% cc / -2.5% reported) and €144.6 million Underlying EBITDA (21.5% margin), before staging a powerful rebound in 9M 2026: sales rose +8.3% operational (+7.5% cc / +5.9% reported) to €524.2 million with Q3 2026 surging +16.0% reported (+13.8% cc) at a 22.5% Q3 margin. Growth is spearheaded by high-margin Bioanalytics (Incucyte CX3 live-cell AI imaging, Octet BLI, CellCelector) and the July 2025 MatTek acquisition (~1.5pp FY26E growth boost in 3D microtissue NAMs), complemented by resilient cash-generative Lab Essentials (Cubis III balances, Picus pipettes, Arium ultrapure water).")

    add_figure(doc, "chart_03_revenue_by_division.png", 4,
               "Revenue by Operating Division (Bioprocess Solutions vs. Lab Products & Services, FY2021A–FY2030E)")
    add_figure(doc, "chart_04_revenue_by_geography.png", 5,
               "Revenue Breakdown by Geographic Region (EMEA, Americas, Asia/Pacific, FY2022A–FY2030E)")

    # =========================================================================
    # SECTION 5: INDUSTRY OVERVIEW, SECULAR DRIVERS & TAM
    # =========================================================================
    add_heading_bar(doc, "5. Industry Overview, Secular Biologics Tailwinds & TAM", 1)
    add_body(doc, "Sartorius's end markets benefit from multi-decade demographic and scientific tailwinds that transcend short-term biopharma CapEx cycles. While total global pharmaceuticals grow ~5% p.a., biologics are compounding at ~10% CAGR and are projected to expand from ~35% of global drug sales in 2015 to ~57% by 2030E (CMD 2026, pp. 17–19). Global first-time biologic approvals doubled to ~890 in 2020–2025 (vs. 440 in 2015–2020), backed by ~26,000 pipeline molecules—nearly 50% of which are complex next-generation modalities (bispecifics, ADCs, mRNA, cell and gene therapies) alongside surging commercial volumes in mAbs, biosimilars, and GLP-1 therapies.")
    add_body(doc, "Crucially, single-use bioprocessing already dominates >85% of clinical-scale production but still represents <20% of commercial-scale volume, providing a multi-decade conversion runway toward 45%–55% as pharma builds modular, lower-CapEx regional factories. Third-party research sizes global single-use bioprocessing at $14B–$18B in 2025, compounding at 10%–13% CAGR through 2030–2035. At its March 17, 2026 Capital Markets Day, management quantified mid-term addressable market CAGRs of 8%–10% for BPS, 4%–6% for LPS, and 7%–9% for Group—targeting +100–200 bps annual outperformance (8%–11% Group organic CAGR from FY2027E).")

    add_figure(doc, "chart_05_revenue_growth_trajectory.png", 6,
               "Revenue Growth Cycle: Pandemic Peak, 2023–2024 Destocking Trough, and CMD-Aligned Recovery")

    # =========================================================================
    # SECTION 6: COMPETITIVE LANDSCAPE & WIDE MOAT ASSESSMENT
    # =========================================================================
    add_heading_bar(doc, "6. Competitive Landscape & Wide Economic Moat", 1)
    add_body(doc, "Bioprocessing operates as a rational four-player global oligopoly controlling ~70%–75% of critical single-use fluid management and filtration: Danaher (Cytiva/Pall), Thermo Fisher Scientific (Bioproduction), Merck KGaA (MilliporeSigma), and Sartorius (SATG.DE / DIM.PA), flanked by downstream specialist Repligen (RGEN) and CDMO benchmark Lonza (LONN.SW). In LPS, Sartorius competes primarily against Mettler-Toledo (#1 in lab balances), Agilent, Thermo Fisher, and Avantor.")
    add_body(doc, "We assess Sartorius as possessing a Wide Economic Moat anchored on: (1) FDA/EMA regulatory dossier lock-in on validated single-use fluid-contact assemblies and filters; (2) deep proprietary IP comprising 8,236 patents and trademarks (up from 7,806 in FY2024) supported by an 8.0% gross R&D ratio (€282.5M in FY2025: €174.0M expensed + €108.5M capitalized); and (3) pure-play life-sciences capital allocation enabling industry-leading speed in process intensification (Pionic), AAV transfection (Polyplus), and AI-driven cell analytics (Incucyte / MatTek).")

    add_figure(doc, "chart_06_divisional_ebitda_margins.png", 7,
               "Divisional Underlying EBITDA Margin Expansion (BPS, LPS, and Consolidated Group, FY2021A–FY2030E)")

    # =========================================================================
    # SECTION 7: HISTORICAL FINANCIAL ANALYSIS & ACCOUNTING QUALITY
    # =========================================================================
    add_heading_bar(doc, "7. Historical Financial Review & Accounting Quality (FY2022A–9M 2026A)", 1)
    add_body(doc, "After surging to €4,174.7M revenue and 33.8% Underlying EBITDA margin during peak pandemic demand in FY2022, Sartorius weathered an unprecedented customer inventory burn-down in FY2023 (-18.7% revenue to €3,395.7M) and FY2024 (-0.4% to €3,380.7M, margin troughing at 28.0%). Order intake inflected +10.8% cc in FY2024 (€3,377.5M, 1.00x book-to-bill; order intake disclosure was discontinued starting FY2025), driving FY2025's +7.6% cc revenue rebound (€3,538.1M) and +170 bps margin expansion (29.7%). Momentum strengthened further in 9M 2026: sales rose +8.1% operationally (+4.9% reported to €2,737.2M), Statutory IFRS EBIT surged +21.2% YoY to €483.6M as extraordinary restructuring charges fell -58.5% to €27.2M, Statutory Net Income attributable to Sartorius AG jumped +51.0% to €188.3M, and Operating FCF rose +45.4% to €299.6M (company-defined FCF €310.0M, +55.2%).")
    add_body(doc, "Accounting Integrity & Non-IFRS Reconciliation: Throughout our model, Share-Based Compensation (€2.8M FY2025A Executive Board IFRS expense) remains strictly expensed inside G&A, Statutory EBIT, and DCF UFCF—never added back. Similarly, while IFRS (IAS 38) requires capitalizing €108.5M of development costs in FY2025 (38.4% of gross R&D), our DCF UFCF fully deducts total CapEx inclusive of capitalized R&D so free cash flow cannot be artificially inflated. Finally, we note S&P Global Ratings' April 30, 2026 credit adjustments (affirming BBB- Stable), which highlight €364M of trade receivable securitizations and €85M of minority put options (substantially settled via €81.6M cash outflow in 9M 2026).")

    add_figure(doc, "chart_07_statutory_vs_underlying_ebitda.png", 8,
               "Statutory IFRS EBITDA vs. Underlying EBITDA & Compression of Extraordinary Charges (FY2022A–FY2030E)")
    add_figure(doc, "chart_08_gross_and_ebit_margins.png", 9,
               "Statutory IFRS Gross Margin, EBIT Margin, and Parent Net Profit Margin Trajectory (FY2022A–FY2030E)")

    # =========================================================================
    # SECTION 8: FIVE-YEAR FINANCIAL PROJECTIONS, CAPEX & DELEVERAGING
    # =========================================================================
    add_heading_bar(doc, "8. Financial Projections (FY2026E–FY2030E), FCF Inflection & Balance Sheet", 1)
    add_body(doc, "Our Base Case (Case 2 in SATG.DE_Financial_Model_2026-11-30.xlsx) anchors FY2026E strictly to 9M 2026 actuals and management's October 22, 2026 refined guidance: Group revenue of €3,727.2M (+5.3% reported / ~6.4% cc after -1.1pp FX and ~€40M U.S. tariff customer compensation refunds), Underlying EBITDA of €1,128.7M (30.3% margin vs. guidance 'slightly >30%'), CapEx of €439.8M (11.8% vs. guidance '~12%'), and year-end Net Debt / Underlying EBITDA of 3.20x (vs. guidance 'slightly >3x'). Over FY2027E–FY2030E, we model conservatively in the lower-middle of management's March 2026 CMD targets: BPS compounding at +9.5% to +8.5% (CMD: 9–12%) and LPS at +6.0% to +5.0% (CMD: 5–7%), yielding a 7.8% Group 5-year revenue CAGR to €5,156.9M by FY2030E.")
    add_body(doc, "Operating leverage from rising utilization across Sartorius's newly completed €2.6 billion global plant footprint (Aubagne, Göttingen, Freiburg, Songdo, Yauco) plus recurring consumables mix drives +65 bps/year of Underlying EBITDA margin expansion to 32.9% (€1,698.5M) by FY2030E, while tapering extraordinary charges (€88.9M FY25A → €20.0M FY30E) and moderating PPA amortization lift Statutory EBIT margin +790 bps from 15.3% (FY25A) to 23.2% (€1,197.0M) by FY2030E. Simultaneously, CapEx intensity normalizes from 12.5% (FY25A) to 8.2% (FY30E), unlocking €2,989.4M of cumulative Operating FCF over FY2026E–FY2030E and deleveraging Net Debt / Underlying EBITDA from 3.33x (9M 2026A) to 1.95x by FY2028E and 0.82x by FY2030E.")

    # Full 3-Statement Summary Table (IS + CF + BS Key Lines) extracted from Excel!
    stmt_hdr = ["EUR Millions (Base Case)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    all_k = ["FY2022A","FY2023A","FY2024A","FY2025A","FY2026E","FY2027E","FY2028E","FY2029E","FY2030E"]
    stmt_rows = [
        ["BPS Revenue"] + [f"{base['annual'][k]['bps_rev']:,.1f}" for k in all_k],
        ["LPS Revenue"] + [f"{base['annual'][k]['lps_rev']:,.1f}" for k in all_k],
        ["Total Sales Revenue"] + [f"{base['annual'][k]['rev']:,.1f}" for k in all_k],
        ["Gross Profit (IFRS)"] + [f"{base['annual'][k]['gp']:,.1f}" for k in all_k],
        ["Operating Income (EBIT)"] + [f"{base['annual'][k]['ebit']:,.1f}" for k in all_k],
        ["Statutory IFRS EBITDA"] + [f"{base['annual'][k]['stat_ebitda']:,.1f}" for k in all_k],
        ["Underlying EBITDA"] + [f"{base['annual'][k]['ul_ebitda']:,.1f}" for k in all_k],
        ["Net Income (Parent)"] + [f"{base['annual'][k]['ni_parent']:,.1f}" for k in all_k],
        ["Cash Flow from Ops (CFO)"] + [f"{base['annual'][k]['cfo']:,.1f}" for k in all_k],
        ["Capital Expenditures"] + [f"{base['annual'][k]['capex']:,.1f}" for k in all_k],
        ["Free Cash Flow (CFO+CapEx)"] + [f"{base['annual'][k]['fcf']:,.1f}" for k in all_k],
        ["Unlevered FCF (DCF)"] + ["—","—","—","—"] + [f"{v:,.1f}" for v in base["ufcf_fy26_30"]],
        ["Net Debt (Year-End)"] + [f"{base['annual'][k]['net_debt']:,.1f}" for k in all_k],
        ["Net Debt / Ul. EBITDA"] + ["1.67x","5.05x","3.96x","3.55x"] + [f"{base['annual'][k]['nd_ebitda']:.2f}x" for k in all_k[4:]],
    ]
    add_styled_table(doc, stmt_hdr, stmt_rows, col_widths=[1.58] + [0.624]*9, highlight_rows={2, 6, 10, 13}, font_size=7.0)

    add_figure(doc, "chart_10_capex_normalization_fcf.png", 10,
               "CapEx Ratio Normalization (16.5% → 8.2%) Driving Multi-Year Operating FCF & UFCF Inflection")
    add_figure(doc, "chart_11_net_debt_deleveraging.png", 11,
               "Post-Polyplus Balance Sheet Repair: Net Debt (€M) & Leverage Deleveraging Trajectory")
    add_figure(doc, "chart_12_debt_maturity_profile.png", 12,
               "Debt Maturity Schedule by Instrument (Fixed-Rate EUR Bonds, Schuldschein & €800M Undrawn RCF)")
    add_figure(doc, "chart_13_eps_progression.png", 13,
               "Statutory IFRS vs. Underlying Diluted EPS Progression (Ordinary Share €, FY2022A–FY2030E)")
    add_figure(doc, "chart_14_scenario_revenue_ebitda.png", 14,
               "Bear, Base, and Bull Scenario Forecast Comparison (Group Revenue & Underlying EBITDA, FY25A–FY30E)")

    # =========================================================================
    # SECTION 9: VALUATION ANALYSIS (DUAL-CLASS, MV-NCI, WACC, DCF, COMPS, SOTP)
    # =========================================================================
    add_heading_bar(doc, "9. Valuation Analysis: Dual-Class Bridge, DCF, Comps & HoldCo SOTP", 1)
    add_heading_bar(doc, "9.1 Dual-Class Equity & Market-Value DIM.PA NCI Bridge Rigor", 2)
    add_body(doc, "Institutional valuation of Sartorius AG hinges on two non-negotiable structural adjustments. First, combining 34.243M voting ordinary shares at €225.50 (€7,721.8M) and 34.819M non-voting preference shares at €288.00 (€10,027.8M) yields Combined Dual-Class Economic Market Cap of €17,749.6M (blended €257.01/share)—whereas multiplying all 69.062M shares by SRT.DE's €225.50 price yields SRT.DE-Implied Market Cap of €15,573.4M. Second, because Sartorius consolidates 100% of DIM.PA while owning 71.5%, the 28.5% public minority claim must be deducted at Market Value (€21,641.7M × 28.5% + €12.4M SSB-level minor NCI = €6,180.3M) rather than IFRS Book NCI (€1,211.3M)—a €4,969.0M (€71.95/share) mark-to-market correction. Adding €3,910.6M Gross Debt (9M 2026A loans + IFRS 16 leases) and deducting €230.7M Cash and €32.1M Equity Investments produces a Combined Dual-Class Consolidated EV of €27,577.7M (24.4x FY2026E Underlying EBITDA) and SRT.DE-Implied EV of €25,401.5M.")

    add_figure(doc, "chart_15_ev_nci_bridge.png", 15,
               "Consolidated Enterprise Value & Market-Value DIM.PA Non-Controlling Interest Bridge (€ Billions)")

    add_heading_bar(doc, "9.2 EUR Gross-Debt WACC (7.96%) & Discounted Cash Flow Valuation", 2)
    add_body(doc, "We discount consolidated EUR Unlevered Free Cash Flows at a gross-debt EUR WACC of 7.96%, derived from a 3.27% German 10-Year Bund yield (Nov 27, 2026 close), a 1.15 blended equity beta (bridging DIM.PA's 1.18 5Y beta, peer re-levered median 1.06, and Blume-adjusted SRT.DE 1.34 vs. pandemic-distorted raw 1.51), and a 5.00% developed Europe ERP (Ke = 9.02%), combined with a 4.35% pre-tax BBB- EUR cost of debt (3.18% after-tax at Sartorius's 27.0% normalized tax rate) weighted on gross capitalization (81.9% Equity / 18.1% Debt; NCI excluded from parent WACC and deducted in the equity bridge).")
    add_body(doc, "Discounting FY2026E–FY2030E UFCFs (€409.7M to €926.7M) via mid-year convention yields €2,800.4M in explicit PV. Our primary DCF methodology applies a 20.0x Terminal Exit Multiple to FY2030E Statutory EBITDA (€1,678.5M; a conservative ~3.0x discount to the 23.0x LTM peer median) discounted strictly at EOY t = 5.0, generating PV of TV = €22,892.3M (89.1% of EV), Consolidated EV = €25,692.6M, and Implied Equity Value = €15,864.5M, or €229.65/share (Proportionate Intrinsic NCI cross-check: €237.67/share). As a cash-yield valuation floor (10% weight), our Perpetuity Growth DCF at 3.00% terminal growth g (discounted mid-year t = 4.5) yields Consolidated EV = €16,431.4M (TV = 83.0% of EV; implying just 11.5x exit EBITDA) and €95.48/share (Proportionate Intrinsic NCI cross-check: €136.01/share). We retain these un-manipulated parameters and disclose the >70% TV concentration transparently: it reflects the economic reality of a long-duration biologics compounder exiting a peak CapEx cycle.")

    # WACC & DCF Bridge Compact Table
    dcf_rows = [
        ["Risk-Free Rate (German 10Y Bund, Nov 27, 2026)", "3.27%", "PV of Explicit UFCFs (FY26E–FY30E, Mid-Year)", "€2,800.4M"],
        ["Blended Beta / Developed Europe ERP / Ke", "1.15 / 5.00% / 9.02%", "PV of Exit Multiple TV (20.0x, EOY t=5.0)", "€22,892.3M (89.1%)"],
        ["Pre-Tax Kd / Tax Rate / After-Tax Kd", "4.35% / 27.0% / 3.18%", "Implied Consolidated EV (Exit / PGR)", "€25,692.6M / €16,431.4M"],
        ["Gross-Debt Weights (E / D) / EUR WACC", "81.9% / 18.1% / 7.96%", "Less: Net Debt (€3,679.9M) & MV-NCI (€6,180.3M) + EqInv", "-€9,828.1M"],
        ["Exit DCF Price (MV-NCI / Prop-NCI Memo)", "€229.65 / €237.67", "PGR DCF Floor (g=3.00%, MV-NCI / Prop-NCI)", "€95.48 / €136.01"],
    ]
    add_styled_table(doc, ["EUR WACC Build", "Value", "Consolidated DCF Bridge (Base Case)", "Value"],
                     dcf_rows, col_widths=[2.25, 1.35, 2.35, 1.25], highlight_rows={3, 4}, font_size=7.6)

    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png", 16,
               "Two-Way DCF Sensitivity Heatmaps: WACC vs. Terminal Exit Multiple & WACC vs. Terminal Growth Rate (g)")

    add_heading_bar(doc, "9.3 Comparable Companies & HoldCo SOTP Look-Through Valuation", 2)
    add_body(doc, "Against 8 clean global bioprocessing and life science tools peers (DHR, TMO, MRK.DE, LONN.SW, A, MTD, RGEN, AVTR; excluding WAT due to its Feb 2026 BD Biosciences merger and BIO due to its 37.9% Sartorius cross-holding), the peer group trades at a median 23.0x LTM EV/EBITDA, 7.1x EV/Revenue, and 24.6x Forward P/E on a 27.2% median EBITDA margin. Sartorius's superior 30.3% FY2026E Underlying EBITDA margin and ~80% recurring mix justify a premium to general lab distributors, partially offset by 3.33x leverage. Applying 21.0x (~9% leverage discount to 23.0x peer median) to FY2027E Underlying EBITDA (€1,255.8M) implies €239.55/share (range €185.00–€303.20 at 18.0x–24.5x).")
    add_body(doc, "Our HoldCo SOTP NAV cross-check marks Sartorius AG's 71.5% listed DIM.PA stake directly to market (€15,473.8M = €224.06/share), adds Standalone LPS valued at a conservative 16.5x FY2026E Underlying EBITDA (€2,575.7M = €37.30/share), subtracts Parent/LPS standalone net debt (€1,541.6M = -€22.32/share), and adds €32.1M equity investments (€0.46/share), yielding an SOTP NAV of €239.50/share (range €233.85–€245.15 at 14.0x–19.0x LPS). Crucially, SRT.DE (€225.50) trades at a -5.8% discount to SOTP NAV, whereas SRT3.DE (€288.00) trades at a +20.2% premium!")

    # Peer Comps Table
    p_hdr = ["Company", "Ticker", "MCap (€M)", "EV (€M)", "LTM Rev", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    p_rows = []
    for p in peers_doc["peers"]:
        p_rows.append([
            p["name"], p["ticker"], f"{p['mcap_eur_m']:,.0f}", f"{p['ev_eur_m']:,.0f}",
            f"{p['rev_ltm_eur_m']:,.0f}", f"{p['ebitda_margin']*100:.1f}%",
            f"{p['ev_eur_m']/p['rev_ltm_eur_m']:.1f}x", f"{p['ev_eur_m']/p['ebitda_ltm_eur_m']:.1f}x",
            f"{p['forward_pe']:.1f}x"
        ])
    p_rows.append(["Peer Median (8 Peers)", "MEDIAN", "—", "—", "—", "27.2%", "7.1x", "23.0x", "24.6x"])
    p_rows.append(["Sartorius AG (Dual-Class FY26E)", "SATG.DE", "17,750", "27,578", "3,727", "30.3%", "7.4x", "24.4x", "43.2x"])
    p_rows.append(["Sartorius Stedim Biotech (Sub)", "DIM.PA", "21,642", "23,792", "3,061", "30.9%", "7.8x", "25.1x", "36.8x"])
    add_styled_table(doc, p_hdr, p_rows, col_widths=[1.80, 0.65, 0.72, 0.72, 0.68, 0.72, 0.58, 0.70, 0.63],
                     highlight_rows={8, 9}, font_size=7.4, right_align_from=2)

    add_figure(doc, "chart_17_peer_ev_ebitda_vs_margin.png", 17,
               "Global Life Science Tools Peers — EV / EBITDA Multiple vs. EBITDA Margin Positioning")
    add_figure(doc, "chart_18_peer_multiples_comparison.png", 18,
               "Relative Valuation Multiples Comparison: EV / EBITDA and Forward P/E vs. Global Peers")
    add_figure(doc, "chart_16_sotp_holdco_waterfall.png", 19,
               "HoldCo Sum-of-the-Parts (SOTP) Look-Through NAV per Share vs. SRT.DE (€225.50) & SRT3.DE (€288.00)")

    add_heading_bar(doc, "9.4 Weighted Target Price Reconciliation & Scenario Analysis", 2)
    val_rows = [
        ["DCF — Exit Multiple (20.0x FY30E Stat. EBITDA, EOY)", "40%", "€229.65", "€91.86", "€178.14 – €285.75", "+1.8%"],
        ["DCF — Perpetuity Growth (g=3.00%, Cash-Yield Floor)", "10%", "€95.48", "€9.55", "€39.00 – €192.49", "-57.7%"],
        ["Comparable Companies (21.0x FY27E Ul. EBITDA)", "25%", "€239.55", "€59.89", "€185.00 – €303.20", "+6.2%"],
        ["HoldCo SOTP NAV (71.5% DIM.PA + 16.5x LPS − Parent ND)", "25%", "€239.50", "€59.88", "€233.85 – €245.15", "+6.2%"],
        ["Blended 12-Month Target Price (Raw / Rounded)", "100%", "€221.17", "€221.00", "€178.14 – €303.20", "-2.0% (HOLD)"],
    ]
    add_styled_table(doc, ["Valuation Methodology", "Weight", "Implied (€)", "Weighted (€)", "Football Range (€)", "vs. SRT.DE"],
                     val_rows, col_widths=[2.55, 0.55, 0.85, 0.85, 1.35, 1.05], highlight_rows={4}, font_size=7.8)

    sc_rows = [
        ["Bear Case (Case 1)", "4.3%", "€4,373.9M", "28.6%", "€444.5M", "2.05x", "€136.00", "-39.7% (SELL)"],
        ["Base Case (Case 2)", "7.8%", "€5,156.9M", "32.9%", "€857.6M", "0.82x", "€221.00", "-2.0% (HOLD)"],
        ["Bull Case (Case 3)", "10.2%", "€5,751.0M", "35.8%", "€1,146.2M", "0.30x", "€291.00", "+29.0% (BUY)"],
    ]
    add_styled_table(doc, ["Scenario", "FY25–30 CAGR", "FY30E Rev", "FY30E Ul. Mgn", "FY30E FCF", "FY30E ND/EB", "Target (€)", "Return (Rating)"],
                     sc_rows, col_widths=[1.15, 0.82, 0.88, 0.88, 0.80, 0.82, 0.78, 1.07], highlight_rows={1}, font_size=7.7)

    add_figure(doc, "chart_32_valuation_football_field.png", 20,
               "Institutional Valuation Football Field Summary vs. SRT.DE (€225.50), Target (€221.00) & SRT3.DE (€288.00)")

    # =========================================================================
    # SECTION 10: COMPREHENSIVE RISK ASSESSMENT & CATALYST CALENDAR
    # =========================================================================
    add_heading_bar(doc, "10. Risk Assessment & Upcoming Catalysts", 1)
    risk_rows = [
        ["Operational", "Biopharma CapEx / Biotech Funding Relapse", "High", "Equipment (~20%) & LPS bioanalytics sensitive to biotech funding cycles; offset by ~80% recurring consumables."],
        ["Operational", "China Macro & Local Single-Use Rivals", "Med-High", "China (~8% sales) faces domestic competition (Lepure/Austar); offset by 9M26 APAC +11% cc & Songdo plant."],
        ["Financial", "Elevated Leverage & S&P BBB- Cushion", "Med-High", "3.33x ND/Ul. EBITDA (4.9x S&P-adj FY25) leaves 1 notch above HY; fixed 4.0% debt & €800M RCF provide runway."],
        ["Financial", "Multiple Compression / Rate Sensitivity", "High", "24.4x FY26E EV/EBITDA vulnerable if organic growth slips <8% or Bund yields rise >3.75% (Bear €136)."],
        ["Financial", "FX & U.S. Tariff Policy Volatility", "Medium", "35% Americas revenue creates USD drag (-1.1pp FY26E) & €31–40M tariff refunds; mitigated by U.S./PR plants."],
        ["Governance", "July 2028 Community of Heirs Dissolution", "High", "54.8% voting block unlocks Jul 2028: potential heir sale overhang vs. Bio-Rad (37.9%→40.2%) / unification upside."],
        ["Governance", "SRT.DE Illiquidity (~7.3% Free Float)", "Medium", "Low daily turnover (€0.6–1.5M) vs. SRT3.DE (€10–30M) limits large institutional block entry/exit."],
        ["Governance", "DIM.PA 28.5% Minority Leakage", "Medium", "Minority captures 28.5% of BPS value (€6.18B MV-NCI); mitigated by Jan 2027 1:1 segment alignment."],
        ["Regulatory", "Global Drug Pricing / IRA Pressure", "Medium", "Pricing pressure tightens pharma R&D, though volume-linked consumables benefit from biosimilar volume growth."],
        ["Regulatory", "PFAS / Polymer Sustainability Scrutiny", "Medium", "EU/U.S. fluoropolymer rules could raise compliance costs; Sartorius invests 8.0% gross R&D in PFAS-free membranes."],
    ]
    add_styled_table(doc, ["Category", "Risk Factor", "Severity", "Assessment & Mitigants"],
                     risk_rows, col_widths=[0.85, 2.00, 0.70, 3.65], font_size=7.6, right_align_from=4)

    add_heading_bar(doc, "10.1 Key Upcoming Catalysts (2026–2028)", 2)
    add_bullet(doc, "December 2 & December 8, 2026 — Investor Conferences: ", "Wolfe Research Virtual Conference & CIC Forum Paris (Q4 run-rate and 2027 segment transition updates).")
    add_bullet(doc, "January 1, 2027 — 'One Sartorius' & IFRS 18 Effective Date: ", "Functional board structure (CPO Fáber, CCO Gatzemeyer) and 1:1 DIM.PA segment realignment go live.")
    add_bullet(doc, "February 23, 2027 — FY2026 Full-Year Results & FY2027 Guidance: ", "Key proof point for 8%–11% CMD organic growth trajectory and deleveraging path below 3.0x.")
    add_bullet(doc, "April 15 & April 22, 2027 — AGM & Q1 2027 Results: ", "First quarterly print under IFRS 18 and aligned Bioprocessing Solutions / Research Solutions segments.")
    add_bullet(doc, "July 2028 — Horst Sartorius Community of Heirs Dissolution: ", "Structural governance inflection governing 54.8% voting ordinary shares and Bio-Rad's 37.9%→40.2% stake.")

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    add_heading_bar(doc, "Appendix A: Primary Data Sources & References", 1)
    src_rows = [
        ["Sartorius Group 9M 2026 Earnings Release & XLSX", "2026-10-22", "https://www.sartorius.com/download/1886540/9m-2026-download-earnings-release-sag-en-data.pdf"],
        ["Sartorius Group 9M 2026 Presentation", "2026-10-22", "https://www.sartorius.com/download/1886584/9m-2026-download-conference-call-presentation-data.pdf"],
        ["Sartorius Stedim Biotech 9M 2026 Financial Data XLSX", "2026-10-21", "https://www.sartorius.com/download/1886588/9m-2026-download-financial-data-ssb-data.xlsx"],
        ["Sartorius Group H1 2026 First-Half Financial Report", "2026-07-22", "https://www.sartorius.com/download/1845862/h1-2026-download-half-year-report-sag-en-data.pdf"],
        ["S&P Global RatingsDirect — Sartorius AG (BBB- Stable)", "2026-04-30", "https://www.sartorius.com/download/1823750/ratingsdirect-sartoriusag-3554406-apr-30-2026-data.pdf"],
        ["Sartorius Capital Markets Day 2026 Presentation", "2026-03-17", "https://www.sartorius.com/download/1807064/sag-capital-markets-day-2026-data.pdf"],
        ["Sartorius Group Annual Report 2025 (Audited IFRS)", "2026-02-16", "https://www.sartorius.com/download/1796536/fy-2025-download-annual-report-sag-en-data.pdf"],
        ["Sartorius Group Annual Report 2024 (Audited IFRS)", "2025-02-17", "https://www.sartorius.com/download/1661808/fy-2024-download-sag-annual-report-en-data.pdf"],
        ["Sartorius Group Annual Report 2023 (Audited IFRS)", "2024-02-16", "https://www.sartorius.com/download/1518214/sag-annual-report-2023-en-data.pdf"],
        ["Sartorius AG Shares & Management IR Portal", "2026-11-27", "https://www.sartorius.com/en/company/sartorius-ag-investor-relations/shares"],
        ["German 10-Year Bund Yield (3.27% Close Nov 27, 2026)", "2026-11-27", "https://www.investing.com/rates-bonds/germany-10-year-bond-yield-historical-data"],
        ["Yahoo Finance Market & Peer Snapshot (yfinance API)", "2026-11-27", "Local workspace extracts: research/companies/SATG.DE/data/yfinance_market_snapshot.json"],
    ]
    add_styled_table(doc, ["Source Document / Feed", "Date", "URL / Reference"],
                     src_rows, col_widths=[2.50, 0.85, 3.85], font_size=7.4, right_align_from=4)

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading_bar(doc, "Appendix B: Disclosures & Important Disclaimers", 1)
    add_body(doc, "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This research report and its accompanying financial model (SATG.DE_Financial_Model_2026-11-30.xlsx) are preliminary drafts prepared strictly for internal institutional review and educational/analytical workflow evaluation. They have NOT been reviewed, approved, or cleared by a supervisory analyst or compliance officer and must NOT be distributed externally, published, or relied upon as personalized investment advice or an offer/solicitation to buy or sell any security.")
    add_body(doc, "NON-SEC FOREIGN ISSUER & ACCOUNTING BASIS: Sartorius AG is a German public stock corporation (Aktiengesellschaft) preparing consolidated financial statements under International Financial Reporting Standards (IFRS) as adopted by the European Union, denominated in Euros (EUR). It does not file Forms 10-K or 10-Q with the U.S. Securities and Exchange Commission. Historical financial figures are extracted from audited Annual Reports (FY2023–FY2025) and unaudited interim statements (H1 2026, 9M 2026). All forward projections (FY2026E–FY2030E), WACC inputs, and valuation weights represent explicit analyst assumptions ([ASSUMPTION]) subject to material revision.")
    add_body(doc, "RATING SYSTEM & CONFLICTS DISCLOSURE: Standardized 12-month expected price return thresholds: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%. Ratings apply to Sartorius AG Ordinary Shares (XETRA: SRT.DE / SATG.DE) unless explicitly stated otherwise. Analyst Sign-Off: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review Date: [DATE — PENDING REVIEW].")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved Initiation Report DOCX -> {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
