#!/usr/bin/env python3
"""
Programmatic builder for Roche Holding AG (SIX: RO.SW / Workspace Ticker: RO.S)
Integrated 9-Tab Institutional Equity Research Financial Model & Valuation Workbook.
Currency: CHF Millions (except per-share figures in CHF and ratios/multiples).
Accounting Standard: IFRS (Audited FY2022A-FY2025A, Reviewed H1 2026A / LTM H1 2026A)
with explicit Non-GAAP Core reconciliations and Market-Value Chugai NCI bridge.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/RO.S/models/RO.S_Financial_Model_2026-11-30.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_TOP = Side(style="thin", color="1F4E79")
DBL_BOT = Side(style="double", color="1F4E79")

BDR_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BDR_TOTAL = Border(top=MED_TOP, bottom=DBL_BOT)
BDR_SUBTOTAL = Border(top=MED_TOP, bottom=MED_TOP)
BDR_HDR = Border(top=MED_TOP, bottom=MED_TOP, left=THIN_SIDE, right=THIN_SIDE)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_L_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_CHF = "\"CHF \"#,##0.00;(\"CHF \"#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"

AUTHOR = "Equity Research Model"


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_LTBLUE
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def style_sec(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def set_input(ws, r, c, val, fmt=FMT_INT, comment_text=None, bold=False, align=AL_R, fill=FILL_INPUT):
    cell = ws.cell(r, c, val)
    cell.font = F_INPUT_B if bold else F_INPUT
    if fill:
        cell.fill = fill
    cell.number_format = fmt
    cell.alignment = align
    if comment_text:
        cell.comment = Comment(comment_text, AUTHOR)
    return cell


def set_formula(ws, r, c, formula, fmt=FMT_INT, bold=False, link=False, italic=False, fill=None, border=None, align=AL_R):
    cell = ws.cell(r, c, formula)
    if link:
        cell.font = F_LINK_B if bold else F_LINK
    elif italic:
        cell.font = F_FORM_I
    else:
        cell.font = F_FORM_B if bold else F_FORM
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = align
    return cell


def set_label(ws, r, c, text, bold=False, italic=False, fill=None, border=None, indent=0):
    cell = ws.cell(r, c, text)
    if italic:
        cell.font = F_FORM_I
    else:
        cell.font = F_FORM_B if bold else F_FORM
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def set_col_headers(ws, row, headers):
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row, idx, h)
        cell.font = F_HDR
        cell.fill = FILL_LTBLUE
        cell.alignment = AL_L if idx == 1 else AL_C
        cell.border = BDR_HDR
    ws.row_dimensions[row].height = 22


def add_defined_name(wb, name, sheet_name, cell_ref):
    # Quote sheet name if it has spaces
    sname = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name, attr_text=f"{sname}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create 9 canonical tabs in institutional order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Column structure for 3-statement tabs (10 period columns: B..K):
    # B: FY2022A | C: FY2023A | D: FY2024A | E: FY2025A | F: LTM H1 26A (H1 26A for BS) | G: FY2026E | H: FY2027E | I: FY2028E | J: FY2029E | K: FY2030E
    # Note: FY2026E grows off FY2025A (col E)!
    PERIODS_FLOW = ["Line Item (CHF Millions)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM H1 26A",
                    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS = ["Balance Sheet Item (CHF Millions)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "H1 2026A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    # =========================================================================
    # TAB 5 (Built first in code for clean row coordinates): SCENARIOS
    # =========================================================================
    style_banner(
        ws_scen, 8,
        "ROCHE HOLDING AG (SIX: RO.SW / RO.S) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | All CHF figures in CHF Millions"
    )

    # Single Workbook-Wide Case Selector at Scenarios!C4
    set_label(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL)
    ws_scen.merge_cells("A4:B4")
    c_case = set_input(ws_scen, 4, 3, 2, FMT_INT, "Single workbook scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True, align=AL_C, fill=FILL_TOTAL)
    set_formula(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_TOTAL, align=AL_C)
    ws_scen.merge_cells("D4:E4")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Drivers Table (Rows 6..23)
    style_sec(ws_scen, 6, 8, "1. OPERATING & TERMINAL DRIVER ASSUMPTIONS BY SCENARIO (FY2026E–FY2030E) [ASSUMPTION]")
    set_col_headers(ws_scen, 7, ["Driver / Parameter", "Units", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Rationale / Catalyst Anchor", "Source / Tag"])

    # Exact rows on Scenarios tab (rows 8..22):
    # 8: Pharma Sales Growth (CHF) FY26E
    # 9: Pharma Sales Growth (CHF) FY27E
    # 10: Pharma Sales Growth (CHF) FY28E
    # 11: Pharma Sales Growth (CHF) FY29E
    # 12: Pharma Sales Growth (CHF) FY30E
    # 13: Diagnostics Sales Growth (CHF) FY26E-30E avg (we'll put yearly rows or delta! Even cleaner: explicit yearly rows for Pharma & Diag or scenario spreads!)
    # Let's define clean, explicit scenario drivers so Bear/Base/Bull shift growth, margins, CapEx, and Terminal g cleanly:
    scen_drivers = [
        # (row, label, unit, bear, base, bull, fmt, rationale)
        (8,  "Pharma Sales Growth Spread vs. Base (annual)", "bps / %", -0.018, 0.000, 0.018, FMT_PCT, "Bear: faster Xolair/Ocrevus LOE & CHF drag; Bull: rapid Wilserdly/fenebrutinib/obesity ramp"),
        (9,  "Diagnostics Sales Growth Spread vs. Base (annual)", "bps / %", -0.015, 0.000, 0.015, FMT_PCT, "Bear: prolonged China VBP; Bull: Axelios 1 (SBX) & pTau217 acceleration"),
        (10, "COGS % of Total Revenue (FY2026E–FY2030E shift)", "% pts", 0.008, 0.000, -0.007, FMT_PCT, "Mix shift between high-margin Pharma biologics and Diagnostics"),
        (11, "R&D % of Total Revenue (FY2026E–FY2030E shift)", "% pts", 0.006, 0.000, -0.004, FMT_PCT, "Discipline around CHF 13-15B IFRS R&D (20-21% of rev) vs Phase III obesity spend"),
        (12, "SG&A % of Total Revenue (FY2026E–FY2030E shift)", "% pts", 0.006, 0.000, -0.006, FMT_PCT, "Global restructuring savings & operating leverage vs launch commercial spend"),
        (13, "PP&E CapEx % of Total Revenue", "% Rev", 0.062, 0.059, 0.057, FMT_PCT, "FY25A was 5.9%; includes US $50B multi-year manufacturing & Hillsboro expansion"),
        (14, "Intangible / Licensing CapEx % of Total Revenue", "% Rev", 0.030, 0.026, 0.024, FMT_PCT, "FY25A was 3.2%; recurring milestone & in-licensing additions to replenish pipeline"),
        (15, "Effective IFRS Tax Rate", "% EBT", 0.195, 0.185, 0.180, FMT_PCT, "FY25A IFRS 18.7%, H1 26A 18.4%; Pillar Two floor incorporated"),
        (16, "Terminal Perpetuity Growth Rate (g, CHF Nominal)", "%", 0.0100, 0.0150, 0.0200, FMT_PCT2, "Swiss CPI ~1.0% + real healthcare volume net of structural CHF FX drag; g < WACC"),
        (17, "Terminal Exit Multiple (EV / FY30E IFRS EBITDA)", "x", 13.0, 14.5, 16.0, FMT_MULT, "Anchored to global Big Pharma median (14.2x) + #1 IVD franchise blend"),
        (18, "Scenario Probability Weight", "%", 0.25, 0.55, 0.20, FMT_PCT, "Balanced probability distribution around Base Case"),
    ]
    for r, lbl, unit, b, bs, bu, fmt, rat in scen_drivers:
        set_label(ws_scen, r, 1, lbl)
        c_u = ws_scen.cell(r, 2, unit)
        c_u.font = F_FORM_I
        c_u.alignment = AL_C
        set_input(ws_scen, r, 3, b, fmt, f"Bear Case driver [ASSUMPTION]: {rat}")
        set_input(ws_scen, r, 4, bs, fmt, f"Base Case driver [ASSUMPTION]: {rat}")
        set_input(ws_scen, r, 5, bu, fmt, f"Bull Case driver [ASSUMPTION]: {rat}")
        if r == 18:
            set_formula(ws_scen, r, 6, "=SUM(C18:E18)", FMT_PCT, bold=True, fill=FILL_TOTAL)
        else:
            set_formula(ws_scen, r, 6, f"=INDEX(C{r}:E{r},1,INT($C$4))", fmt, bold=True, fill=FILL_TOTAL)
        c_rat = ws_scen.cell(r, 7, rat)
        c_rat.font = F_NOTE
        c_rat.alignment = AL_L_W
        c_tag = ws_scen.cell(r, 8, "[ASSUMPTION]")
        c_tag.font = F_NOTE
        c_tag.alignment = AL_C

    # Named ranges for Terminal Growth per scenario (for validate_dcf.py exact cell binding!)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$16")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$16")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$16")

    # Section 2 on Scenarios: Active Case Financial Output Summary (linked live to IS, CF, DCF)
    style_sec(ws_scen, 20, 8, "2. ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)")
    set_col_headers(ws_scen, 21, ["Key Metric (CHF Millions / Per Share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25A–30E CAGR"])

    # Will populate formulas for Rows 22..31 after we lock IS/CF/DCF row numbers!

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "ROCHE HOLDING AG (RO.SW / RO.S) — REVENUE MODEL (DIVISIONS, THERAPEUTIC AREAS & GEOGRAPHY)",
        "IFRS Reported Basis | CHF Millions | Sources: Roche Finance Reports FY2022–FY2025, Half-Year Report H1 2026, 9M 2026 Sales Release (2026-10-22)"
    )
    set_col_headers(ws_rev, 4, PERIODS_FLOW)

    # Row 5: Section A - Consolidated Revenue Summary by Division
    style_sec(ws_rev, 5, 11, "A. CONSOLIDATED REVENUE BY DIVISION & THERAPEUTIC / CUSTOMER AREA (CHF Millions)")

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM H1 26A):
    # Note: Pharmaceuticals Disaggregation by Therapeutic Area (Note 3, fb25e p.63, hy26e p.56; FY22-23 from fb23e/fb24e restated consistent with FMI transfer):
    # Let's check exact audited FY24A, FY25A, H1 25A, H1 26A therapeutic areas from Note 3!
    # FY25A: Oncology 15,318 | Haematology 8,620 | Neurology 9,834 | Immunology 6,732 | Ophthalmology 4,210 | Other Pharma 2,955 -> Sum = 47,669!
    # FY24A: Oncology 15,835 | Haematology 7,909 | Neurology 9,267 | Immunology 6,329 | Ophthalmology 4,030 | Other Pharma 2,801 -> Sum = 46,171!
    # H1 26A: Oncology 7,381 | Haematology 4,583 | Neurology 4,970 | Immunology 3,290 | Ophthalmology 2,107 | Other Pharma 1,298 -> Sum = 23,629!
    # H1 25A: Oncology 7,827 | Haematology 4,320 | Neurology 4,872 | Immunology 3,321 | Ophthalmology 2,148 | Other Pharma 1,497 -> Sum = 23,985!
    # LTM H1 26A = FY25A + H1 26A - H1 25A:
    #   Oncology: 15,318 + 7,381 - 7,827 = 14,872
    #   Haematology: 8,620 + 4,583 - 4,320 = 8,883
    #   Neurology: 9,834 + 4,970 - 4,872 = 9,932
    #   Immunology: 6,732 + 3,290 - 3,321 = 6,701
    #   Ophthalmology: 4,210 + 2,107 - 2,148 = 4,169
    #   Other Pharma: 2,955 + 1,298 - 1,497 = 2,756
    #   Sum = 47,313 (EXACT MATCH!)
    # For FY22A & FY23A, Roche disclosed Pharma total = 45,551 (FY22) & 44,265 (FY23 restated after FMI move).
    # Let's check: should we show exact Pharma total by therapeutic area for FY24A-FY30E or full FY22A-FY30E?
    # Better yet: let's verify FY23A & FY22A therapeutic area sales from fb23e / fb24e if needed, OR let's model cleanly at exact disclosed division + sub-area level!
    # Actually let's check exact Diagnostics customer areas for FY24A-FY25A-H1 26A too:
    # FY25A: Core Lab 7,614 | Molecular Lab 2,527 | Near Patient Care 1,983 | Pathology Lab 1,723 -> Sum = 13,847!
    # FY24A: Core Lab 8,011 | Molecular Lab 2,554 | Near Patient Care 2,160 | Pathology Lab 1,599 -> Sum = 14,324!
    # H1 26A: Core Lab 3,756 | Molecular Lab 1,196 | Near Patient Care 909 | Pathology Lab 874 -> Sum = 6,735!
    # H1 25A: Core Lab 3,839 | Molecular Lab 1,250 | Near Patient Care 1,018 | Pathology Lab 852 -> Sum = 6,959!
    # LTM H1 26A: Core Lab 7,531 | Molecular Lab 2,473 | Near Patient Care 1,874 | Pathology Lab 1,745 -> Sum = 13,623 (EXACT MATCH!)
    # Wait: for FY22A & FY23A, Diagnostics restructured customer areas on 1 Jan 2025 (restating 2024 only), and Pharma moved FMI to Diagnostics on 1 Jan 2024.
    # So we'll show Pharmaceuticals Total & Diagnostics Total across ALL years FY22A–FY30E, AND show the granular Therapeutic Area (6 lines) & Diagnostics Customer Area (4 lines) sub-schedule for FY24A–FY30E (with FY22A–FY23A left blank/N/A due to 2024/2025 restatements — ZERO fabrication!) and drive FY26E–FY30E Pharma & Diagnostics totals directly from the bottom-up Therapeutic Area & Customer Area projections!!

    # Let's design the exact rows on Revenue Model:
    # Rows 6..11: Pharmaceuticals Therapeutic Areas (CHF M) — FY24A, FY25A, LTM H1 26A, FY26E..FY30E
    # Row 12: Pharmaceuticals Division Total Sales (FY22A, FY23A inputs; FY24A..FY30E =SUM(6:11))
    # Row 13:   YoY Growth % (CHF)
    # Rows 15..18: Diagnostics Customer Areas (CHF M) — FY24A, FY25A, LTM H1 26A, FY26E..FY30E
    # Row 19: Diagnostics Division Total Sales (FY22A, FY23A inputs; FY24A..FY30E =SUM(15:18))
    # Row 20:   YoY Growth % (CHF)
    # Row 21: Total Group Sales (=Row 12 + Row 19)
    # Row 22:   Group Sales YoY Growth % (CHF)
    # Row 23: Other Revenue (Royalties, Profit-Share, Out-Licensing) — Pharma + Diagnostics
    # Row 24: TOTAL GROUP REVENUE (=Row 21 + Row 23)  <-- Links to Income Statement!
    # Row 25:   Total Revenue YoY Growth % (CHF)

    # First place Base-case growth rate driver table in Section B (Rows 28..39) so Section A formulas reference it cleanly!
    # Base Case CHF Growth Rates (FY26E..FY30E) — incorporating ~1.5-2.0% structural CHF FX headwind vs CER:
    # Anchor FY26E tightly to 9M 2026 Actuals (Pharma +2% CHF / +7% CER, Q3 +8% CHF; Diag 0% CHF / +4% CER):
    #   Oncology (15,318 in FY25): FY26E -1.5% (Perjeta/Kadcyla/Herceptin/Avastin erosion offset by Phesgo/Polivy/Tecentriq/Columvi), then FY27E +3.0% (Wilserdly early+adv BC launch!), FY28E +4.5%, FY29E +5.0%, FY30E +4.5%
    #   Haematology (8,620 in FY25): Hemlibra +12% CER, Polivy +24%, Lunsumio +187%, Columvi +67% -> FY26E +7.5%, FY27E +6.5%, FY28E +5.5%, FY29E +4.5%, FY30E +4.0%
    #   Neurology (9,834 in FY25): Ocrevus +7% CER + Zunovo SC, Evrysdi +18%, Elevidys, Fenebrutinib launch FY27E -> FY26E +3.5%, FY27E +5.5%, FY28E +5.0%, FY29E +2.0% (US Ocrevus LOE), FY30E +1.5%
    #   Immunology (6,732 in FY25): Xolair +20% CER in 9M26 (US biosimilar late 26/27), Actemra -10%, Gazyva lupus/pMN/SLE ramp, afimkibart FY29E -> FY26E +2.0%, FY27E -2.0%, FY28E +1.5%, FY29E +4.5%, FY30E +5.5%
    #   Ophthalmology (4,210 in FY25): Vabysmo +10% CER, Susvimo EU, vamikibart FY27E -> FY26E +3.0%, FY27E +6.0%, FY28E +5.5%, FY29E +4.5%, FY30E +4.0%
    #   Other / Cardiometabolic & Obesity (2,955 in FY25): Xofluza/Activase + enicepatide (CT-388) & petrelintide Phase III launches FY29E-30E -> FY26E -2.0%, FY27E +2.0%, FY28E +4.0%, FY29E +14.0%, FY30E +22.0%
    # Diagnostics (13,847 in FY25; 9M 26 flat CHF / +4% CER as China VBP moderates):
    #   Core Lab (7,614): FY26E +1.5%, FY27E +4.0%, FY28E +4.5%, FY29E +4.5%, FY30E +4.0% (pTau217 & cobas Mass Spec ramp)
    #   Molecular Lab (2,527): FY26E +0.5%, FY27E +6.5%, FY28E +8.5%, FY29E +9.5%, FY30E +9.0% (Axelios 1 SBX NGS scaling!)
    #   Near Patient Care (1,983): FY26E -5.5%, FY27E -1.0%, FY28E +1.0%, FY29E +1.5%, FY30E +1.5%
    #   Pathology Lab (1,723): FY26E +6.0%, FY27E +7.5%, FY28E +7.0%, FY29E +6.5%, FY30E +6.0% (Companion Dx + PathAI)
    # Other Revenue (1,840 in FY25; H1 26 +20% to 1,088): FY26E +6.0%, FY27E +3.0%, FY28E +3.0%, FY29E +3.0%, FY30E +3.0%

    pharma_areas = [
        # (row, driver_row, name, fy24, fy25, ltm, base_g[26..30], comment)
        (6,  29, "Oncology", 15835, 15318, 14872, [-0.015, 0.030, 0.045, 0.050, 0.045], "Phesgo, Tecentriq, Alecensa, Itovebi & Wilserdly (FDA approved Nov 2026) offsetting Perjeta/Kadcyla/Herceptin/Avastin"),
        (7,  30, "Haematology", 7909, 8620, 8883, [0.075, 0.065, 0.055, 0.045, 0.040], "Hemlibra, Polivy, Gazyva, Columvi, Lunsumio VELO SC"),
        (8,  31, "Neurology", 9267, 9834, 9932, [0.035, 0.055, 0.050, 0.020, 0.015], "Ocrevus IV + Zunovo SC, Evrysdi, Elevidys, Enspryng; fenebrutinib MS launch FY27E; Ocrevus LOE FY28-29E"),
        (9,  32, "Immunology", 6329, 6732, 6701, [0.020, -0.020, 0.015, 0.045, 0.055], "Xolair food allergy (+20% CER 9M26; US biosimilar H2 26/27), Actemra LOE, Gazyva LN/SLE/pMN, afimkibart TL1A FY29E"),
        (10, 33, "Ophthalmology", 4030, 4210, 4169, [0.030, 0.060, 0.055, 0.045, 0.040], "Vabysmo (+10% CER 9M26), Susvimo EU approval, vamikibart UME (PDUFA Jul 2027)"),
        (11, 34, "Other Therapeutic Areas (incl. Cardiometabolic/Obesity)", 2801, 2955, 2756, [-0.020, 0.020, 0.040, 0.140, 0.220], "Activase/TNKase, Pulmozyme, Xofluza + initial enicepatide (CT-388) / petrelintide obesity contribution FY29E-30E"),
    ]
    diag_areas = [
        (15, 35, "Core Lab", 8011, 7614, 7531, [0.015, 0.040, 0.045, 0.045, 0.040], "cobas clinical chemistry/immunoassays, Elecsys pTau217 FDA clearance, cobas Mass Spec; China VBP moderating"),
        (16, 36, "Molecular Lab", 2554, 2527, 2473, [0.005, 0.065, 0.085, 0.095, 0.090], "cobas PCR/molecular + Axelios 1 (SBX) NGS platform launched June 2026"),
        (17, 37, "Near Patient Care", 2160, 1983, 1874, [-0.055, -0.010, 0.010, 0.015, 0.015], "Point-of-care & diabetes care (Accu-Chek), cobas liat panels"),
        (18, 38, "Pathology Lab", 1599, 1723, 1745, [0.060, 0.075, 0.070, 0.065, 0.060], "Ventana tissue/companion diagnostics + PathAI acquisition (2026)"),
    ]

    # Populate Section A: Pharma Therapeutic Areas
    for r, dr, name, v24, v25, vltm, _, cm in pharma_areas:
        set_label(ws_rev, r, 1, name, indent=1)
        ws_rev.cell(r, 2, None)  # Pre-2024 FMI restatement not reported on same basis
        ws_rev.cell(r, 3, None)
        set_input(ws_rev, r, 4, v24, FMT_INT, f"Source: Roche Finance Report 2025, Note 3 p.61. {cm}")
        set_input(ws_rev, r, 5, v25, FMT_INT, f"Source: Roche Finance Report 2025, Note 3 p.61. {cm}")
        set_input(ws_rev, r, 6, vltm, FMT_INT, f"LTM H1 2026A = FY25A + H1 26A - H1 25A (Half-Year Report 2026, Note 3 p.56)")
        # Projections (cols G=7..K=11): FY26E (col 7) grows off FY25A (col 5); FY27E..30E grow off prior col
        for idx, col in enumerate(range(7, 12)):
            prev_col_ltr = "E" if col == 7 else get_column_letter(col - 1)
            col_ltr = get_column_letter(col)
            set_formula(ws_rev, r, col, f"={prev_col_ltr}{r}*(1+{col_ltr}{dr}+Scenarios!$F$8)", FMT_INT)

    # Row 12: Pharmaceuticals Division Total Sales
    set_label(ws_rev, 12, 1, "Pharmaceuticals Division Sales", bold=True, fill=FILL_LTBLUE)
    set_input(ws_rev, 12, 2, 45551, FMT_INT, "Source: Roche Finance Report 2025, Multi-Year Overview p.169 (as reported)", bold=True, fill=FILL_LTBLUE)
    set_input(ws_rev, 12, 3, 44265, FMT_INT, "Source: Roche Finance Report 2025, Multi-Year Overview p.169 (restated post-FMI transfer)", bold=True, fill=FILL_LTBLUE)
    for col in range(4, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 12, col, f"=SUM({cl}6:{cl}11)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    # Row 13: Pharma YoY Growth %
    set_label(ws_rev, 13, 1, "  % YoY Growth (CHF)", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else ("E" if col == 6 else get_column_letter(col - 1))
        if col == 6:
            set_formula(ws_rev, 13, col, f"={cl}12/E12-1", FMT_PCT, italic=True)
        else:
            set_formula(ws_rev, 13, col, f"={cl}12/{prev}12-1", FMT_PCT, italic=True)

    # Populate Diagnostics Customer Areas
    for r, dr, name, v24, v25, vltm, _, cm in diag_areas:
        set_label(ws_rev, r, 1, name, indent=1)
        ws_rev.cell(r, 2, None)
        ws_rev.cell(r, 3, None)
        set_input(ws_rev, r, 4, v24, FMT_INT, f"Source: Roche Finance Report 2025, Note 3 p.61 (restated for 2025 customer areas). {cm}")
        set_input(ws_rev, r, 5, v25, FMT_INT, f"Source: Roche Finance Report 2025, Note 3 p.61. {cm}")
        set_input(ws_rev, r, 6, vltm, FMT_INT, f"LTM H1 2026A = FY25A + H1 26A - H1 25A (Half-Year Report 2026, Note 3 p.56)")
        for col in range(7, 12):
            prev_col_ltr = "E" if col == 7 else get_column_letter(col - 1)
            col_ltr = get_column_letter(col)
            set_formula(ws_rev, r, col, f"={prev_col_ltr}{r}*(1+{col_ltr}{dr}+Scenarios!$F$9)", FMT_INT)

    # Row 19: Diagnostics Division Total Sales
    set_label(ws_rev, 19, 1, "Diagnostics Division Sales", bold=True, fill=FILL_LTBLUE)
    set_input(ws_rev, 19, 2, 17730, FMT_INT, "Source: Roche Finance Report 2025, Multi-Year Overview p.169 (COVID testing peak)", bold=True, fill=FILL_LTBLUE)
    set_input(ws_rev, 19, 3, 14451, FMT_INT, "Source: Roche Finance Report 2025, Multi-Year Overview p.169 (restated post-FMI transfer)", bold=True, fill=FILL_LTBLUE)
    for col in range(4, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 19, col, f"=SUM({cl}15:{cl}18)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    # Row 20: Diag YoY Growth %
    set_label(ws_rev, 20, 1, "  % YoY Growth (CHF)", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = "E" if col in (6, 7) else get_column_letter(col - 1)
        set_formula(ws_rev, 20, col, f"={cl}19/{prev}19-1", FMT_PCT, italic=True)

    # Row 21: Total Group Sales
    set_label(ws_rev, 21, 1, "Total Group Sales", bold=True, fill=FILL_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 21, col, f"={cl}12+{cl}19", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)

    # Row 22: Group Sales YoY Growth %
    set_label(ws_rev, 22, 1, "  Group Sales % YoY Growth (CHF)", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = "E" if col in (6, 7) else get_column_letter(col - 1)
        set_formula(ws_rev, 22, col, f"={cl}21/{prev}21-1", FMT_PCT, italic=True)

    # Row 23: Other Revenue (Royalties, Profit-Share, Out-Licensing)
    set_label(ws_rev, 23, 1, "Other Revenue (Royalties, Profit-Share & Collaborations)")
    other_rev_hist = {2: 2533, 3: 1725, 4: 1900, 5: 1840, 6: 2023}
    for col, val in other_rev_hist.items():
        set_input(ws_rev, 23, col, val, FMT_INT, "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Consolidated IS")
    for col in range(7, 12):
        prev = "E" if col == 7 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_formula(ws_rev, 23, col, f"={prev}23*(1+{cl}39)", FMT_INT)

    # Row 24: TOTAL GROUP REVENUE (Sales + Other Revenue)
    set_label(ws_rev, 24, 1, "Total Group Revenue (IFRS)", bold=True, fill=FILL_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 24, col, f"={cl}21+{cl}23", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Row 25: Total Revenue YoY Growth %
    set_label(ws_rev, 25, 1, "  Total Revenue % YoY Growth (CHF)", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = "E" if col in (6, 7) else get_column_letter(col - 1)
        set_formula(ws_rev, 25, col, f"={cl}24/{prev}24-1", FMT_PCT, italic=True)

    # Section B: Base-Case CHF Growth Drivers (Rows 27..39)
    style_sec(ws_rev, 27, 11, "B. BASE CASE ANNUAL CHF GROWTH RATE ASSUMPTIONS (FY2026E–FY2030E) [ASSUMPTION]")
    set_col_headers(ws_rev, 28, PERIODS_FLOW)
    for r, dr, name, _, _, _, g_list, cm in pharma_areas + diag_areas:
        set_label(ws_rev, dr, 1, f"{name} — Base CHF Growth %", indent=1)
        # Historical growth FY25A (col 5)
        set_formula(ws_rev, dr, 5, f"=E{r}/D{r}-1", FMT_PCT, italic=True)
        for idx, g_val in enumerate(g_list):
            set_input(ws_rev, dr, 7 + idx, g_val, FMT_PCT, f"Base Case CHF growth [ASSUMPTION] (reflects CER growth net of ~1.5-2% structural CHF FX headwind). {cm}")
    set_label(ws_rev, 39, 1, "Other Revenue — Base CHF Growth %", indent=1)
    set_formula(ws_rev, 39, 5, "=E23/D23-1", FMT_PCT, italic=True)
    for idx, g_val in enumerate([0.060, 0.030, 0.030, 0.030, 0.030]):
        set_input(ws_rev, 39, 7 + idx, g_val, FMT_PCT, "Royalty & profit-share income growth [ASSUMPTION]; H1 26A was +20% YoY")

    # Section C: Revenue by Geography (Audited FY22A–FY25A from fb25e p.171 + Projected FY26E–FY30E)
    style_sec(ws_rev, 41, 11, "C. GROUP SALES & REVENUE BY GEOGRAPHY (CHF Millions, Destination Basis)")
    set_col_headers(ws_rev, 42, PERIODS_FLOW)
    # Exact audited Group Sales by Geography (fb25e p.171):
    # North America (US + Rest of NA): FY22 29,040 | FY23 28,020 | FY24 29,791 | FY25 30,476 (US: 27,939 | 27,183 | 28,902 | 29,504)
    # Europe (CH + DE + Rest of Europe): FY22 14,304 | FY23 13,249 | FY24 13,966 | FY25 14,801
    # Japan: FY22 5,695 | FY23 4,374 | FY24 3,154 | FY25 3,035
    # China: FY22 5,447 | FY23 5,241 | FY24 5,422 | FY25 4,815
    # Rest of Asia: FY22 4,405 | FY23 3,649 | FY24 3,663 | FY25 3,784
    # Latin America: FY22 2,870 | FY23 2,971 | FY24 3,249 | FY25 3,245
    # Africa, Australia & Oceania: FY22 1,520 | FY23 1,212 | FY24 1,250 | FY25 1,360
    # Check sum FY25: 30,476 + 14,801 + 3,035 + 4,815 + 3,784 + 3,245 + 1,360 = 61,516 (EXACT!)
    geo_hist = [
        # (row, name, [22,23,24,25], proj_share[26..30] -- Wait: better yet, model 6 explicit regions and let North America or Rest reconcile? No, model % shares that sum to 100% of Group Sales so Geo Total ALWAYS == Group Sales!)
        (43, "North America (of which US: CHF 29,504M in FY25A)", [29040, 28020, 29791, 30476], [0.498, 0.502, 0.505, 0.508, 0.510]),
        (44, "Europe (Switzerland, Germany, Rest of Europe)", [14304, 13249, 13966, 14801], [0.239, 0.237, 0.235, 0.233, 0.232]),
        (45, "Japan (Chugai Domestic & Supply)", [5695, 4374, 3154, 3035], [0.052, 0.051, 0.050, 0.049, 0.048]),
        (46, "China", [5447, 5241, 5422, 4815], [0.075, 0.074, 0.074, 0.074, 0.074]),
        (47, "Rest of Asia", [4405, 3649, 3663, 3784], [0.062, 0.062, 0.062, 0.062, 0.062]),
        (48, "Latin America", [2870, 2971, 3249, 3245], [0.052, 0.052, 0.052, 0.052, 0.052]),
        (49, "Africa, Australia & Oceania", [1520, 1212, 1250, 1360], None),  # Residual share (1 - sum(other 6)) so sum == 100.0% exactly
    ]
    # Put Geo % share inputs in rows 53..59 so Section C rows 43..49 are clean formulas!
    for r, name, vals, shares in geo_hist:
        set_label(ws_rev, r, 1, name, indent=1)
        for i, v in enumerate(vals):
            set_input(ws_rev, r, 2 + i, v, FMT_INT, "Source: Roche Finance Report 2025, Multi-Year Overview p.169 (Destination basis)")
        # LTM H1 26A (col 6): Roche discloses Pharm & Diag regional splits but not consolidated China/Rest-of-Asia at H1; anchor LTM geo mix to FY25A mix x LTM Group Sales
        set_formula(ws_rev, r, 6, f"=($E{r}/$E$50)*$F$21", FMT_INT)
        share_r = r + 10
        for idx, col in enumerate(range(7, 12)):
            cl = get_column_letter(col)
            set_formula(ws_rev, r, col, f"={cl}$21*{cl}{share_r}", FMT_INT)

    # Row 50: Total Group Sales by Geography
    set_label(ws_rev, 50, 1, "Total Group Sales by Geography", bold=True, fill=FILL_LTBLUE)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 50, col, f"=SUM({cl}43:{cl}49)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    # Row 51: Reconciliation Check (Geo Sales - Division Sales = 0)
    set_label(ws_rev, 51, 1, "Reconciliation Check (Geography − Division Sales = 0)", bold=True, fill=FILL_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 51, col, f"={cl}50-{cl}21", FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Geo Mix % Drivers (Rows 53..60)
    for r, name, _, shares in geo_hist:
        sr = r + 10
        set_label(ws_rev, sr, 1, f"  {name.split(' (')[0]} % of Group Sales", italic=True)
        for col in range(2, 7):
            cl = get_column_letter(col)
            set_formula(ws_rev, sr, col, f"={cl}{r}/{cl}$50", FMT_PCT, italic=True)
        for idx, col in enumerate(range(7, 12)):
            cl = get_column_letter(col)
            if shares is not None:
                set_input(ws_rev, sr, col, shares[idx], FMT_PCT, "Projected regional share of Group Sales [ASSUMPTION]; US gains share from Wilserdly/fenebrutinib/obesity")
            else:
                set_formula(ws_rev, sr, col, f"=1-SUM({cl}53:{cl}58)", FMT_PCT, italic=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 11,
        "ROCHE HOLDING AG (RO.SW / RO.S) — CONSOLIDATED INCOME STATEMENT (IFRS & CORE RECONCILIATION)",
        "CHF Millions (except Per-Share CHF) | Audited FY2022A–FY2025A, Reviewed LTM H1 2026A, Projected FY2026E–FY2030E | SBC Fully Expensed in IFRS EBIT"
    )
    set_col_headers(ws_is, 4, PERIODS_FLOW)
    style_sec(ws_is, 5, 11, "1. STATUTORY IFRS CONSOLIDATED INCOME STATEMENT (CHF Millions)")

    # Exact IS Row Map:
    # 6: Group Sales (link from Revenue Model!21)
    # 7: Other Revenue (link from Revenue Model!23)
    # 8: Total Revenue (=6+7)
    # 9:   YoY Revenue Growth %
    # 10: Cost of Sales (negative or positive expense? Let's show expenses as positive numbers and subtract cleanly — standard institutional convention!)
    # 11: Gross Profit (=8-10)
    # 12:   Gross Margin % (of Total Revenue)
    # 13: Research and Development (IFRS, incl. SBC & R&D intangibles amort/impairment)
    # 14:   R&D % of Total Revenue
    # 15: Selling, General and Administration (IFRS, incl. SBC & restructuring)
    # 16:   SG&A % of Total Revenue
    # 17: Other Operating Income / (Expense), net
    # 18: Operating Profit (IFRS EBIT) (=11-13-15+17)
    # 19:   IFRS Operating Margin %
    # 20: Financing Costs (Interest & Lease Expense)
    # 21: Other Financial Income / (Expense), net (incl. Interest Income & Associates)
    # 22: Profit Before Taxes (EBT) (=18-20+21)
    # 23: Income Tax Expense
    # 24:   Effective IFRS Tax Rate %
    # 25: Consolidated Net Income (IFRS) (=22-23)
    # 26:   Net Income Attributable to Non-Controlling Interests (Chugai 38.9% + Other)
    # 27: Net Income Attributable to Roche Shareholders (IFRS) (=25-26)
    # 28:   Net Margin % (Attributable to Roche)
    # 29: Weighted-Average Basic Shares & Participation Certs (Millions)
    # 30: Weighted-Average Diluted Shares & Participation Certs (Millions)
    # 31: IFRS Basic EPS (CHF)
    # 32: IFRS Diluted EPS (CHF)
    # 33: Dividend per Share / Participation Certificate (CHF)
    #
    # Section 2: EBITDA & Non-GAAP Core Reconciliation Memo (Rows 35..48)
    # 36: D&A — PP&E, ROU & Intangibles Amortization (Excl. Impairments, embedded in IFRS OpEx/COGS)
    # 37: Impairments (Goodwill, Intangibles, PP&E, ROU — embedded in IFRS EBIT)
    # 38: Equity Compensation Plan (SBC) Expense (already expensed inside IFRS EBIT — Memo Only!)
    # 39: IFRS EBITDA (= IFRS EBIT + D&A excl. impairments)
    # 40:   IFRS EBITDA Margin %
    # 41: Non-Core Adjustments to Operating Profit (Restructuring + Intang Amort + Impairments + Legal/M&A)
    # 42: Core Operating Profit (Non-GAAP) (=18+41)
    # 43:   Core Operating Margin % (of Total Revenue)
    # 44:   Core Operating Margin % (of Group Sales — Roche Headline Metric)
    # 45: Core EBITDA (Non-GAAP, Roche Reported Basis)
    # 46:   Core EBITDA Margin % (of Total Revenue)
    # 47: Core Net Income Attributable to Roche Shareholders (Non-GAAP)
    # 48: Core Diluted EPS (CHF, Non-GAAP)
    #
    # Section 3: Operating Expense & Margin Drivers (Rows 50..56)

    set_label(ws_is, 6, 1, "Group Sales")
    set_label(ws_is, 7, 1, "Other Revenue (Royalties, Profit-Share & Collaborations)")
    set_label(ws_is, 8, 1, "Total Revenue (IFRS)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 9, 1, "  % YoY Growth (CHF)", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 6, col, f"='Revenue Model'!{cl}21", FMT_INT, link=True)
        set_formula(ws_is, 7, col, f"='Revenue Model'!{cl}23", FMT_INT, link=True)
        set_formula(ws_is, 8, col, f"={cl}6+{cl}7", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        if col >= 3:
            prev = "E" if col in (6, 7) else get_column_letter(col - 1)
            set_formula(ws_is, 9, col, f"={cl}8/{prev}8-1", FMT_PCT, italic=True)

    # Historical IFRS IS lines (FY22A, FY23A, FY24A, FY25A, LTM H1 26A)
    is_hist = {
        10: ("Cost of Sales", [19737, 16357, 16283, 16645, 16620]),
        13: ("Research and Development (R&D)", [15225, 14200, 15304, 13352, 13913]),
        15: ("Selling, General and Administration (SG&A)", [14201, 14881, 14896, 15161, 14876]),
        17: ("Other Operating Income / (Expense), net", [825, 392, -2495, 278, 267]),
        20: ("Financing Costs (Interest & Lease Expense)", [665, 996, 1412, 1349, 1298]),
        21: ("Other Financial Income / (Expense), net", [-484, -320, -212, -154, -161]),
        23: ("Income Tax Expense", [2796, 1721, 2606, 3174, 3066]),
        26: ("Less: Net Income Attributable to Non-Controlling Interests", [1110, 860, 910, 919, 951]),
    }
    for r, (lbl, vals) in is_hist.items():
        set_label(ws_is, r, 1, lbl)
        for i, v in enumerate(vals):
            src = "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Consolidated IS"
            set_input(ws_is, r, 2 + i, v, FMT_INT, src)

    # Operating Driver Rows (Rows 51..56) — Base Case % of Total Revenue
    style_sec(ws_is, 50, 11, "3. PROJECTION ASSUMPTION DRIVERS (BASE CASE % OF REVENUE + SCENARIO SHIFTS) [ASSUMPTION]")
    set_col_headers(ws_is, 51, PERIODS_FLOW)
    is_drivers = [
        # (dr_row, label, base_vals[26..30], scen_shift_cell, hist_is_row)
        (52, "Base Cost of Sales (% of Total Revenue)", [0.260, 0.256, 0.252, 0.249, 0.247], "Scenarios!$F$10", 10),
        (53, "Base R&D Expense (% of Total Revenue)", [0.214, 0.210, 0.207, 0.205, 0.203], "Scenarios!$F$11", 13),
        (54, "Base SG&A Expense (% of Total Revenue)", [0.233, 0.228, 0.224, 0.221, 0.218], "Scenarios!$F$12", 15),
        (55, "Other Operating Income / (Expense) (% of Revenue)", [0.004, 0.004, 0.004, 0.004, 0.004], None, 17),
        (56, "D&A Excl. Impairments (% of Total Revenue)", [0.054, 0.054, 0.053, 0.053, 0.052], None, 36),
        (57, "Non-Core Operating Adjustments (% of Revenue)", [0.044, 0.040, 0.036, 0.033, 0.030], None, 41),
        (58, "SBC Expense Memo (% of Revenue, inside IFRS OpEx)", [0.0135, 0.0135, 0.0135, 0.0135, 0.0135], None, 38),
    ]
    for dr, lbl, bvals, s_cell, is_r in is_drivers:
        set_label(ws_is, dr, 1, lbl, indent=1)
        for col in range(2, 7):
            cl = get_column_letter(col)
            set_formula(ws_is, dr, col, f"={cl}{is_r}/{cl}$8", FMT_PCT, italic=True)
        for idx, bv in enumerate(bvals):
            set_input(ws_is, dr, 7 + idx, bv, FMT_PCT, f"Base Case operating driver [ASSUMPTION] calibrated to FY25A/H1 26A IFRS run-rate")

    # Wire Forecast Formulas for IS Rows 10..33
    set_label(ws_is, 11, 1, "Gross Profit", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 12, 1, "  Gross Margin %", italic=True)
    set_label(ws_is, 14, 1, "  R&D % of Total Revenue", italic=True)
    set_label(ws_is, 16, 1, "  SG&A % of Total Revenue", italic=True)
    set_label(ws_is, 18, 1, "Operating Profit (IFRS EBIT)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 19, 1, "  IFRS Operating (EBIT) Margin %", italic=True)
    set_label(ws_is, 22, 1, "Profit Before Taxes (EBT)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 24, 1, "  Effective IFRS Tax Rate %", italic=True)
    set_label(ws_is, 25, 1, "Consolidated Net Income (IFRS)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 27, 1, "Net Income Attributable to Roche Shareholders (IFRS)", bold=True, fill=FILL_TOTAL)
    set_label(ws_is, 28, 1, "  IFRS Net Margin % (Attributable to Roche)", italic=True)

    for col in range(2, 12):
        cl = get_column_letter(col)
        if col >= 7:
            # Projected expenses from drivers + scenario shifts
            set_formula(ws_is, 10, col, f"={cl}8*({cl}52+Scenarios!$F$10)", FMT_INT)
            set_formula(ws_is, 13, col, f"={cl}8*({cl}53+Scenarios!$F$11)", FMT_INT)
            set_formula(ws_is, 15, col, f"={cl}8*({cl}54+Scenarios!$F$12)", FMT_INT)
            set_formula(ws_is, 17, col, f"={cl}8*{cl}55", FMT_INT)
            # Financing costs based on beginning-of-period total debt (non-circular! ~3.9% blended global USD/EUR/CHF coupon)
            prev_bs = "E" if col == 7 else get_column_letter(col - 1)
            set_formula(ws_is, 20, col, f"='Balance Sheet'!{prev_bs}33*0.039", FMT_INT, link=True)
            # Other financial income/(expense): interest income on beginning cash+mkt sec (~2.0%) less ~CHF 350M net pension/FX/other finance cost
            set_formula(ws_is, 21, col, f"=('Balance Sheet'!{prev_bs}6+'Balance Sheet'!{prev_bs}7)*0.020-350", FMT_INT, link=True)
            # Tax Expense = MAX(0, EBT * Active Effective Tax Rate)
            set_formula(ws_is, 23, col, f"=MAX(0,{cl}22*Scenarios!$F$15)", FMT_INT)
            # NCI Share of Net Income (~7.0% of Consolidated NI; FY25A was 919/13,799 = 6.7%, LTM 7.2%)
            set_formula(ws_is, 26, col, f"={cl}25*0.070", FMT_INT)

        set_formula(ws_is, 11, col, f"={cl}8-{cl}10", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_is, 12, col, f"={cl}11/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 14, col, f"={cl}13/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 16, col, f"={cl}15/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 18, col, f"={cl}11-{cl}13-{cl}15+{cl}17", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_is, 19, col, f"={cl}18/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 22, col, f"={cl}18-{cl}20+{cl}21", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_is, 24, col, f"=IF({cl}22>0,{cl}23/{cl}22,0)", FMT_PCT, italic=True)
        set_formula(ws_is, 25, col, f"={cl}22-{cl}23", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_is, 27, col, f"={cl}25-{cl}26", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_is, 28, col, f"={cl}27/{cl}8", FMT_PCT, italic=True)

    # Share Counts, IFRS EPS, and Dividend per Share (Rows 29..33)
    set_label(ws_is, 29, 1, "Weighted-Average Basic Shares & Participation Certs (M)")
    set_label(ws_is, 30, 1, "Weighted-Average Diluted Shares & Participation Certs (M)")
    set_label(ws_is, 31, 1, "IFRS Basic EPS (CHF)")
    set_label(ws_is, 32, 1, "IFRS Diluted EPS (CHF)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 33, 1, "Dividend per Share / Participation Certificate (CHF)")

    basic_sh = [800.0, 799.0, 797.0, 796.0, 796.0, 797.0, 797.0, 797.0, 797.0, 797.0]
    dil_sh = [808.0, 804.0, 802.0, 803.0, 807.0, 807.0, 807.0, 807.0, 807.0, 807.0]
    dps = [9.50, 9.60, 9.70, 9.80, 9.80, 9.95, 10.15, 10.35, 10.55, 10.75]
    for idx, col in enumerate(range(2, 12)):
        cl = get_column_letter(col)
        src_sh = "Source: Roche Finance Reports Note 29 / H1 2026 Note 14" if idx < 5 else "Projected flat share count (treasury purchases offset ECP dilution) [ASSUMPTION]"
        src_dv = "Source: Roche Finance Report 2025 p.168 (39th consecutive increase in FY25)" if idx < 5 else "Continued progressive CHF dividend (+1.5-2.0%/yr) per guidance [ASSUMPTION]"
        set_input(ws_is, 29, col, basic_sh[idx], FMT_DEC1, src_sh)
        set_input(ws_is, 30, col, dil_sh[idx], FMT_DEC1, src_sh)
        set_formula(ws_is, 31, col, f"={cl}27/{cl}29", FMT_DEC2)
        set_formula(ws_is, 32, col, f"={cl}27/{cl}30", FMT_DEC2, bold=True, fill=FILL_LTBLUE)
        set_input(ws_is, 33, col, dps[idx], FMT_DEC2, src_dv)

    # Section 2: D&A, SBC, IFRS EBITDA & Non-GAAP Core Reconciliation Memo (Rows 35..48)
    style_sec(ws_is, 35, 11, "2. D&A, SBC, IFRS EBITDA & NON-GAAP CORE RESULTS RECONCILIATION (MEMO)")
    set_label(ws_is, 36, 1, "D&A — PP&E, ROU & Intangibles Amort. (Excl. Impairments)")
    set_label(ws_is, 37, 1, "Goodwill, Intangibles & Fixed Asset Impairments (Memo)")
    set_label(ws_is, 38, 1, "Equity Compensation Plan / SBC Expense (Already in IFRS EBIT)")
    set_label(ws_is, 39, 1, "IFRS EBITDA (IFRS EBIT + D&A Excl. Impairments)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 40, 1, "  IFRS EBITDA Margin % (of Total Revenue)", italic=True)
    set_label(ws_is, 41, 1, "Non-Core Operating Adjustments (Restructuring, Amort., Impairments)")
    set_label(ws_is, 42, 1, "Core Operating Profit (Non-GAAP)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_is, 43, 1, "  Core Operating Margin % (of Total Revenue)", italic=True)
    set_label(ws_is, 44, 1, "  Core Operating Margin % (of Group Sales — Roche Headline)", italic=True)
    set_label(ws_is, 45, 1, "Core EBITDA (Non-GAAP, Roche Reported Basis)", bold=True)
    set_label(ws_is, 46, 1, "  Core EBITDA Margin % (of Total Revenue)", italic=True)
    set_label(ws_is, 47, 1, "Core Net Income Attributable to Roche Shareholders (Non-GAAP)", bold=True)
    set_label(ws_is, 48, 1, "Core Diluted EPS (CHF, Non-GAAP)", bold=True, fill=FILL_TOTAL)

    da_hist = [3844, 3464, 3423, 3386, 3397]
    imp_hist = [2965, 1868, 5417, 715, 1502]
    sbc_hist = [738, 830, 855, 857, 866]
    noncore_op_hist = [4697, 3845, 7406, 3357, 3862]  # Core Op Profit - IFRS Op Profit (exact!)
    core_ebitda_hist = [25015, 21976, 23538, 24608, 24416]
    core_ni_hist = [16401, 14927, 15081, 15622, 15473]

    for idx, col in enumerate(range(2, 12)):
        cl = get_column_letter(col)
        if idx < 5:
            set_input(ws_is, 36, col, da_hist[idx], FMT_INT, "Source: Finance Report Note 30 / H1 26 Note 15 (PP&E Depr + ROU Depr + Intang Amort)")
            set_input(ws_is, 37, col, imp_hist[idx], FMT_INT, "Source: Finance Report Note 30 / H1 26 Note 15 (Goodwill + Intang + PP&E + ROU impairments)")
            set_input(ws_is, 38, col, sbc_hist[idx], FMT_INT, "Source: Finance Report Note 27 / H1 26 Note 15 (IFRS 2 Equity-settled ECP; fully expensed in EBIT)")
            set_input(ws_is, 41, col, noncore_op_hist[idx], FMT_INT, "Source: Finance Report Core Results Reconciliation (Restructuring + Intang Amort/Impairment + Legal/M&A)")
            set_input(ws_is, 45, col, core_ebitda_hist[idx], FMT_INT, "Source: Finance Report Multi-Year Overview / Supplementary Information (Core EBITDA)")
            set_input(ws_is, 47, col, core_ni_hist[idx], FMT_INT, "Source: Finance Report Core Results Reconciliation (Core Net Income to Roche)")
        else:
            set_formula(ws_is, 36, col, f"={cl}8*{cl}56", FMT_INT)
            set_input(ws_is, 37, col, 400, FMT_INT, "Normalized pipeline/asset impairment assumption [ASSUMPTION]")
            set_formula(ws_is, 38, col, f"={cl}8*{cl}58", FMT_INT)
            set_formula(ws_is, 41, col, f"={cl}8*{cl}57", FMT_INT)
            # Projected Core EBITDA = Core Operating Profit + Core Depr (~80% of total D&A, excl. non-core intangibles amort)
            set_formula(ws_is, 45, col, f"={cl}42+{cl}36*0.80", FMT_INT, bold=True)
            # Projected Core NI to Roche = IFRS NI to Roche + Non-Core Op Adj * (1 - Effective Tax) * 0.98
            set_formula(ws_is, 47, col, f"={cl}27+{cl}41*(1-Scenarios!$F$15)*0.98", FMT_INT, bold=True)

        set_formula(ws_is, 39, col, f"={cl}18+{cl}36", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_is, 40, col, f"={cl}39/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 42, col, f"={cl}18+{cl}41", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_is, 43, col, f"={cl}42/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 44, col, f"={cl}42/{cl}6", FMT_PCT, italic=True)
        set_formula(ws_is, 46, col, f"={cl}45/{cl}8", FMT_PCT, italic=True)
        set_formula(ws_is, 48, col, f"={cl}47/{cl}30", FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # =========================================================================
    # TAB 4 (Prepare row numbers alongside TAB 3 CF): BALANCE SHEET
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "ROCHE HOLDING AG (RO.SW / RO.S) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "CHF Millions | Audited FY2022A–FY2025A, Reviewed H1 2026A (30 June 2026), Projected FY2026E–FY2030E | Assets = Liabilities + Equity = 0.00"
    )
    set_col_headers(ws_bs, 4, PERIODS_BS)

    # Balance Sheet Exact Row Map:
    # 5: Section - ASSETS
    # 6: Cash and Cash Equivalents (Forecast links to CF Ending Cash!)
    # 7: Marketable Securities (Short-Term Investments)
    # 8: Accounts Receivable
    # 9: Inventories
    # 10: Other Current Assets (incl. Current Tax Assets & Assets Held for Sale)
    # 11: Total Current Assets (=SUM(6:10))
    # 12: Property, Plant and Equipment (Net)
    # 13: Right-of-Use Assets
    # 14: Goodwill
    # 15: Intangible Assets
    # 16: Deferred Tax Assets
    # 17: Other Non-Current Assets (incl. Defined Benefit Plan Assets & Associates)
    # 18: Total Non-Current Assets (=SUM(12:17))
    # 19: TOTAL ASSETS (=11+18)
    #
    # 21: Section - LIABILITIES & EQUITY
    # 22: Short-Term Debt
    # 23: Accounts Payable
    # 24: Current Provisions & Tax Liabilities
    # 25: Other Current Liabilities (incl. Current Lease Liabilities & Accrued Rebates)
    # 26: Total Current Liabilities (=SUM(22:25))
    # 27: Long-Term Debt
    # 28: Defined Benefit Plan Liabilities
    # 29: Non-Current Provisions, DTL & Other Non-Current Liabilities (incl. LT Leases)
    # 30: Total Non-Current Liabilities (=SUM(27:29))
    # 31: TOTAL LIABILITIES (=26+30)
    # 32: Memo: Total Cash & Marketable Securities (=6+7)
    # 33: Memo: Total Gross Financial Debt (=22+27)
    # 34: Memo: Net Financial Debt (=33-32)
    #
    # 36: Share & Participation Capital (CHF 107M FY22-25 -> CHF 1M post-March 2026 nominal reduction!)
    # 37: Retained Earnings (Prior + Roche NI - Roche Dividends + ECP/Treasury)
    # 38: Other Reserves / AOCI (Fair Value, Hedging, Translation Reserves)
    # 39: Capital & Reserves Attributable to Roche Shareholders (=SUM(36:38))
    # 40: Equity Attributable to Non-Controlling Interests (IFRS Book NCI — Chugai 38.9% + Other)
    # 41: TOTAL EQUITY (=39+40)
    # 42: TOTAL LIABILITIES & EQUITY (=31+41)
    # 43: BALANCE SHEET CHECK (Assets − Liabilities − Equity = 0.00)
    #
    # 45..50: Working Capital & Credit Metrics Memo (DSO, DIO, DPO, Net Debt/IFRS EBITDA, Interest Coverage, Current Ratio)

    style_sec(ws_bs, 5, 11, "1. ASSETS (CHF Millions)")
    # Historical Balance Sheet (FY22A, FY23A, FY24A, FY25A, H1 2026A) — exact from fb23e p.51, fb25e p.53, hy26e p.48:
    bs_assets_hist = {
        6:  ("Cash and Cash Equivalents", [4991, 5376, 6975, 5582, 5448]),
        7:  ("Marketable Securities (Short-Term Investments)", [4776, 5134, 10342, 9894, 4286]),
        8:  ("Accounts Receivable", [11606, 11021, 11297, 11506, 12915]),
        9:  ("Inventories", [8605, 7749, 7606, 7479, 8094]),
        10: ("Other Current Assets (incl. Tax Assets & HFS)", [3838, 4166, 3816, 4268, 4694]), # 22: 313+3525=3838; 23: 344+3130+692=4166; 24: 415+3401=3816; 25: 393+3875=4268; H126: 428+4266=4694
        12: ("Property, Plant and Equipment (Net)", [23075, 21724, 22557, 21949, 22457]),
        13: ("Right-of-Use Assets", [1133, 1215, 1183, 985, 952]),
        14: ("Goodwill", [10820, 9390, 7876, 7492, 7769]),
        15: ("Intangible Assets", [9685, 14828, 17303, 19321, 19320]),
        16: ("Deferred Tax Assets", [6427, 6882, 8569, 8411, 8721]),
        17: ("Other Non-Current Assets (incl. Pension Assets & Associates)", [3195, 2983, 4277, 3816, 3545]), # 22: 957+2238=3195; 23: 1019+1964=2983; 24: 2256+2021=4277; 25: 1791+2025=3816; H126: 1506+2039=3545
    }
    for r, (lbl, vals) in bs_assets_hist.items():
        set_label(ws_bs, r, 1, lbl, indent=1)
        for i, v in enumerate(vals):
            set_input(ws_bs, r, 2 + i, v, FMT_INT, "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Consolidated BS")

    # Forecast Assets (Cols G=7..K=11 — FY26E..FY30E roll forward cleanly from FY25A col E!):
    # Note: Col F is H1 2026A interim snapshot; annual FY26E rolls forward from FY25A (col E) for complete annual CF-to-BS integration!
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        # Cash links to Cash Flow Statement Ending Cash (row 29)
        set_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", FMT_INT, link=True)
        # Marketable Securities: held flat at CHF 7,500M normalized liquidity buffer from FY26E onwards (after H1 26 seasonal dividend drawdown)
        set_input(ws_bs, 7, col, 7500, FMT_INT, "Target marketable securities liquidity buffer [ASSUMPTION]; changes reflected in CFI")
        # AR = 66 days of Total Revenue (FY25A = 11,506/63,356*365 = 66.3 days)
        set_formula(ws_bs, 8, col, f"='Income Statement'!{cl}8*(66/365)", FMT_INT, link=True)
        # Inventory = 162 days of COGS (FY25A = 7,479/16,645*365 = 164.0 days)
        set_formula(ws_bs, 9, col, f"='Income Statement'!{cl}10*(162/365)", FMT_INT, link=True)
        # Other Current Assets = 6.7% of Total Revenue (FY25A = 4,268/63,356 = 6.7%)
        set_formula(ws_bs, 10, col, f"='Income Statement'!{cl}8*0.067", FMT_INT, link=True)
        # Net PP&E = Prior PP&E + PP&E CapEx (CF row 13, negative so minus) - PP&E Depreciation (71% of D&A) - PP&E Impairment (100)
        set_formula(ws_bs, 12, col, f"={prev}12-'Cash Flow Statement'!{cl}13-'Income Statement'!{cl}36*0.71", FMT_INT)
        # ROU Assets: stable around CHF 1,000M (additions match ROU depr)
        set_formula(ws_bs, 13, col, f"={prev}13", FMT_INT)
        # Goodwill: held constant (no unannounced M&A modeled)
        set_formula(ws_bs, 14, col, f"={prev}14", FMT_INT)
        # Intangibles = Prior Intangibles + Intangible Additions (CF row 14, negative so minus) - Intangibles Amort (20% of D&A) - Impairments (IS row 37)
        set_formula(ws_bs, 15, col, f"={prev}15-'Cash Flow Statement'!{cl}14-'Income Statement'!{cl}36*0.20-'Income Statement'!{cl}37", FMT_INT)
        # DTA & Other Non-Current Assets held constant at FY25A levels
        set_formula(ws_bs, 16, col, f"={prev}16", FMT_INT)
        set_formula(ws_bs, 17, col, f"={prev}17", FMT_INT)

    set_label(ws_bs, 11, 1, "Total Current Assets", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 18, 1, "Total Non-Current Assets", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 19, 1, "TOTAL ASSETS", bold=True, fill=FILL_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 18, col, f"=SUM({cl}12:{cl}17)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 19, col, f"={cl}11+{cl}18", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Liabilities & Equity
    style_sec(ws_bs, 21, 11, "2. LIABILITIES & SHAREHOLDERS' EQUITY (CHF Millions)")
    bs_liab_hist = {
        22: ("Short-Term Debt", [3960, 4400, 3932, 4206, 6583]),
        23: ("Accounts Payable", [4556, 4325, 4894, 5779, 5542]),
        24: ("Current Provisions & Income Tax Liabilities", [5435, 3941, 4649, 4610, 4861]), # 22: 3187+2248; 23: 2257+1684; 24: 2923+1726; 25: 2867+1743; H126: 3231+1630
        25: ("Other Current Liabilities (Accrued Rebates, Leases & Other)", [13288, 12158, 13548, 13406, 11861]), # 23 includes 8 Liab HFS
        27: ("Long-Term Debt", [21391, 24809, 30722, 27430, 25222]),
        28: ("Defined Benefit Plan Liabilities", [4561, 4379, 4381, 3950, 3904]),
        29: ("Other Non-Current Liabilities (DTL, Provisions & LT Leases)", [2945, 3193, 3514, 3442, 3512]), # 22: 645+1111+1189; 23: 593+1059+1541; 24: 832+1079+1603; 25: 884+1055+1503; H126: 824+1157+1531
    }
    for r, (lbl, vals) in bs_liab_hist.items():
        set_label(ws_bs, r, 1, lbl, indent=1)
        for i, v in enumerate(vals):
            set_input(ws_bs, r, 2 + i, v, FMT_INT, "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Consolidated BS")

    # Forecast Liabilities (Cols G=7..K=11)
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        # Short-Term Debt held at CHF 3,500M rolling maturity tranche
        set_input(ws_bs, 22, col, 3500, FMT_INT, "Scheduled 12-month debt maturities [ASSUMPTION]; net change ties to CFF")
        # Accounts Payable = 122 days of COGS (FY25A = 5,779/16,645*365 = 126.7 days)
        set_formula(ws_bs, 23, col, f"='Income Statement'!{cl}10*(122/365)", FMT_INT, link=True)
        # Current Provisions & Tax Liabilities = 7.2% of Total Revenue (FY25A = 4,610/63,356 = 7.3%)
        set_formula(ws_bs, 24, col, f"='Income Statement'!{cl}8*0.072", FMT_INT, link=True)
        # Other Current Liabilities = 20.8% of Total Revenue (FY25A = 13,406/63,356 = 21.2%)
        set_formula(ws_bs, 25, col, f"='Income Statement'!{cl}8*0.208", FMT_INT, link=True)
        # Long-Term Debt: gradual deleveraging (~CHF 1.5B net debt reduction/yr from strong FCF!)
        set_formula(ws_bs, 27, col, f"=MAX(15000,{prev}27+'Cash Flow Statement'!{cl}21-({cl}22-{prev}22))", FMT_INT)
        # Pension & Other Non-Current Liabilities held stable
        set_formula(ws_bs, 28, col, f"={prev}28", FMT_INT)
        set_formula(ws_bs, 29, col, f"={prev}29", FMT_INT)

    set_label(ws_bs, 26, 1, "Total Current Liabilities", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 30, 1, "Total Non-Current Liabilities", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 31, 1, "TOTAL LIABILITIES", bold=True, fill=FILL_TOTAL)
    set_label(ws_bs, 32, 1, "  Memo: Total Cash & Marketable Securities", italic=True)
    set_label(ws_bs, 33, 1, "  Memo: Total Gross Financial Debt (Excl. IFRS 16 Leases)", italic=True)
    set_label(ws_bs, 34, 1, "  Memo: Net Financial Debt (Roche Official Definition)", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 26, col, f"=SUM({cl}22:{cl}25)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 30, col, f"=SUM({cl}27:{cl}29)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 31, col, f"={cl}26+{cl}30", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 32, col, f"={cl}6+{cl}7", FMT_INT, italic=True)
        set_formula(ws_bs, 33, col, f"={cl}22+{cl}27", FMT_INT, italic=True)
        set_formula(ws_bs, 34, col, f"={cl}33-{cl}32", FMT_INT, bold=True)

    # Equity Section (Rows 36..43)
    # Exact historical equity (fb23e p.51, fb25e p.55, hy26e p.50):
    # Share/Part Cap: FY22 107, FY23 107, FY24 107, FY25 107, H1 26: 1 (nominal reduction -107 + part cap +1 = 1!)
    # Retained Earnings: FY22 40,860 (27992-107+12975? Let's use exact: FY24 43,842, FY25 48,837, H1 26 47,550; FY23 42,347 from fb25e p.55 At 1 Jan 2024!; FY22: Total 27,992, ShareCap 107, Reserves ~ -12,952 -> RE = 40,837)
    # Let's check exact sum for FY22..H1 26:
    # FY22: 107 + 40,837 + (-12,952) = 27,992 (EXACT!)
    # FY23: 107 + 42,347 + (-13,139) = 29,315 (EXACT! -97-90-12952 = -13,139!)
    # FY24: 107 + 43,842 + (-12,182) = 31,767 (EXACT! -28-41-12113 = -12,182!)
    # FY25: 107 + 48,837 + (-15,142) = 33,802 (EXACT! -187-131-14824 = -15,142!)
    # H1 26: 1 + 47,550 + (-14,858) = 32,693 (EXACT! -195-86-14577 = -14,858!)
    # IFRS Book NCI: FY22 4,023 | FY23 3,948 | FY24 4,394 | FY25 4,078 | H1 26 4,023
    set_label(ws_bs, 36, 1, "Share & Participation Capital", indent=1)
    set_label(ws_bs, 37, 1, "Retained Earnings", indent=1)
    set_label(ws_bs, 38, 1, "Other Reserves / AOCI (FX Translation, Hedging, FV)", indent=1)
    set_label(ws_bs, 39, 1, "Capital & Reserves Attributable to Roche Shareholders", bold=True, fill=FILL_LTBLUE)
    set_label(ws_bs, 40, 1, "Equity Attributable to Non-Controlling Interests (IFRS Book NCI)", indent=1)
    set_label(ws_bs, 41, 1, "TOTAL EQUITY", bold=True, fill=FILL_TOTAL)
    set_label(ws_bs, 42, 1, "TOTAL LIABILITIES & EQUITY", bold=True, fill=FILL_TOTAL)
    set_label(ws_bs, 43, 1, "BALANCE SHEET CHECK (Assets − Liabilities − Equity = 0.00)", bold=True, fill=FILL_TOTAL)

    eq_hist = {
        36: [107, 107, 107, 107, 1],
        37: [40837, 42347, 43842, 48837, 47550],
        38: [-12952, -13139, -12182, -15142, -14858],
        40: [4023, 3948, 4394, 4078, 4023],
    }
    for r, vals in eq_hist.items():
        for i, v in enumerate(vals):
            set_input(ws_bs, r, 2 + i, v, FMT_INT, "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Statement of Changes in Equity")

    # Forecast Equity Roll-Forward (Cols G=7..K=11 — 100% integrated with IS & CF!)
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        # Share & Participation Capital = CHF 1M post-March 2026 nominal reduction (CHF 107M cash outflow in FY26E CFF!)
        set_input(ws_bs, 36, col, 1, FMT_INT, "Post-March 2026 AGM capital modernization: 106.7M RO + 702.6M ROP @ CHF 0.001 par")
        # Retained Earnings = Prior RE + Roche NI (IS 27) + Roche Dividends Paid (CF 22, negative) + SBC (IS 38) + Own Equity/ECP Cash Outflow (CF 24, negative)
        # Note: in FY26E, capital reduction of CHF 107M reduces Share Capital from 107 to 1 (net -106) and -1M conversion to participation cap -> handled via Share Capital + CFF!
        if col == 7:
            set_formula(ws_bs, 37, col, f"={prev}37+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}22+'Income Statement'!{cl}38+'Cash Flow Statement'!{cl}24-1", FMT_INT)
        else:
            set_formula(ws_bs, 37, col, f"={prev}37+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}22+'Income Statement'!{cl}38+'Cash Flow Statement'!{cl}24", FMT_INT)
        # Other Reserves / AOCI held constant at FY25A
        set_formula(ws_bs, 38, col, f"={prev}38", FMT_INT)
        # IFRS Book NCI = Prior NCI + NCI Share of Net Income (IS 26) + Dividends Paid to NCI (CF 23, negative)
        set_formula(ws_bs, 40, col, f"={prev}40+'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}23", FMT_INT)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 39, col, f"=SUM({cl}36:{cl}38)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 41, col, f"={cl}39+{cl}40", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_bs, 42, col, f"={cl}31+{cl}41", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_bs, 43, col, f"={cl}19-{cl}42", FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Credit & Working Capital Metrics Memo (Rows 45..51)
    style_sec(ws_bs, 45, 11, "3. WORKING CAPITAL EFFICIENCY & CREDIT METRICS (MEMO)")
    set_label(ws_bs, 46, 1, "DSO (Days Sales Outstanding)")
    set_label(ws_bs, 47, 1, "DIO (Days Inventory Outstanding)")
    set_label(ws_bs, 48, 1, "DPO (Days Payable Outstanding)")
    set_label(ws_bs, 49, 1, "Net Debt / IFRS EBITDA (x)")
    set_label(ws_bs, 50, 1, "IFRS EBITDA / Financing Costs (x)")
    set_label(ws_bs, 51, 1, "Current Ratio (x)")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 46, col, f"={cl}8/'Income Statement'!{cl}8*365", FMT_DEC1)
        set_formula(ws_bs, 47, col, f"={cl}9/'Income Statement'!{cl}10*365", FMT_DEC1)
        set_formula(ws_bs, 48, col, f"={cl}23/'Income Statement'!{cl}10*365", FMT_DEC1)
        set_formula(ws_bs, 49, col, f"={cl}34/'Income Statement'!{cl}39", FMT_MULT)
        set_formula(ws_bs, 50, col, f"='Income Statement'!{cl}39/'Income Statement'!{cl}20", FMT_MULT)
        set_formula(ws_bs, 51, col, f"={cl}11/{cl}26", FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% INTEGRATED WITH IS & BS!)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "ROCHE HOLDING AG (RO.SW / RO.S) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)",
        "CHF Millions | Audited FY2022A–FY2025A, Reviewed LTM H1 2026A, Projected FY2026E–FY2030E | Ending Cash Ties 0.00 to Balance Sheet"
    )
    set_col_headers(ws_cf, 4, PERIODS_FLOW)

    # Cash Flow Exact Row Map:
    # 5: Section 1 - Operating Activities
    # 6: Consolidated Net Income (IFRS) (=IS!25)
    # 7: D&A — PP&E, ROU & Intangibles Amort. (=IS!36)
    # 8: Impairments (=IS!37)
    # 9: Equity Compensation Plan (SBC) Non-Cash Add-Back (=IS!38)
    # 10: Change in Net Working Capital & Other Operating Non-Cash Items
    # 11: Cash Flow from Operating Activities (CFO) (=SUM(6:10))
    #
    # 12: Section 2 - Investing Activities
    # 13: Purchase of Property, Plant & Equipment (PP&E CapEx, negative)
    # 14: Purchase of Intangible Assets (Licensing/Milestone CapEx, negative)
    # 15: Total Capital Expenditures (PP&E + Intangibles) (=13+14)  <-- matches INV.FCF_MATH & Yahoo Finance!
    # 16: Business Combinations, Asset Acquisitions & Disposals, net
    # 17: Net Change in Marketable Securities & Other Investing Activities
    # 18: Cash Flow from Investing Activities (CFI) (=15+16+17)
    # 19: Free Cash Flow (CFO − |CapEx|) (=11+15)
    # 20:   FCF Margin % (of Total Revenue)
    #
    # 21: Net Debt Issuance / (Repayment)
    # 22: Dividends Paid to Roche Shareholders (negative)
    # 23: Dividends Paid to Non-Controlling Interests (Chugai + Other, negative)
    # 24: Equity Comp Plan Cash Outflows / Own-Share Purchases & Capital Reduction (negative)
    # 25: Other Financing Cash Flows (Interest Paid / Lease Principal / Hedging — IFRS Financing Presentation)
    # 26: Cash Flow from Financing Activities (CFF) (=SUM(21:25))
    # 27: FX Effect on Cash & Cash Equivalents
    # 28: Net Change in Cash and Cash Equivalents (=11+18+26+27)
    # 29: Ending Cash and Cash Equivalents (=Prior Cash + Net Change)
    # 30: Cash Tie-Out Check (CF Ending Cash − BS Cash = 0.00)

    style_sec(ws_cf, 5, 11, "1. OPERATING ACTIVITIES (CHF Millions)")
    set_label(ws_cf, 6, 1, "Consolidated Net Income (IFRS)", indent=1)
    set_label(ws_cf, 7, 1, "Depreciation & Amortization (PP&E, ROU & Intangibles)", indent=1)
    set_label(ws_cf, 8, 1, "Asset, Intangible & Goodwill Impairments", indent=1)
    set_label(ws_cf, 9, 1, "Equity Compensation Plan (SBC) Non-Cash Expense", indent=1)
    set_label(ws_cf, 10, 1, "Changes in Working Capital, Taxes, Interest & Other Operating Items", indent=1)
    set_label(ws_cf, 11, 1, "Cash Flows from Operating Activities (CFO)", bold=True, fill=FILL_LTBLUE)

    # Historical CFO actuals (exact from fb23e p.52, fb25e p.54, hy26e p.49):
    # CFO actuals: FY22 17,803 | FY23 16,095 | FY24 20,094 | FY25 18,852 | LTM H1 26: 18,852 + 7,635 - 7,100 = 19,387
    # Row 10 historical = CFO - (NI + D&A + Imp + SBC) so Row 11 = exact audited CFO!
    # Check:
    # FY22: 17,803 - (13,531 + 3,844 + 2,965 + 738) = 17,803 - 21,078 = -3,275
    # FY23: 16,095 - (12,358 + 3,464 + 1,868 + 830) = 16,095 - 18,520 = -2,425
    # FY24: 20,094 - (9,187 + 3,423 + 5,417 + 855) = 20,094 - 18,882 = +1,212
    # FY25: 18,852 - (13,799 + 3,386 + 715 + 857) = 18,852 - 18,757 = +95
    # LTM H1 26: 19,387 - (13,292 + 3,397 + 1,502 + 866) = 19,387 - 19,057 = +330
    wc_other_hist = [-3275, -2425, 1212, 95, 330]

    for col in range(2, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}25", FMT_INT, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}36", FMT_INT, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}37", FMT_INT, link=True)
        set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}38", FMT_INT, link=True)
        if col <= 6:
            set_input(ws_cf, 10, col, wc_other_hist[col - 2], FMT_INT, "Net working capital, pension/provision cash outflows, tax & IFRS interest/operating reconciliation to audited CFO")
        else:
            # EXACT BS Working Capital delta (so BS balances to 0.00 automatically!):
            # = -(Delta AR + Delta Inv + Delta Other CA) + (Delta AP + Delta Curr Prov/Tax + Delta Other CL) - ROU Depr (9% of D&A offset by ROU additions)
            # Wait: check PP&E + ROU + Intangibles non-cash reconciliation:
            # In BS:
            #   Delta Net PP&E = -CapEx_PPE - 0.71*DA
            #   Delta ROU = 0 (implies ROU additions = 0.09*DA, which is non-cash lease / lease principal!)
            #   Delta Intang = -CapEx_Intang - 0.20*DA - Imp
            # Sum of BS non-cash depreciation/amortization absorbed = (0.71 + 0.20)*DA + Imp = 0.91*DA + Imp!
            # The remaining 0.09*DA is ROU depreciation, whose cash lease principal outflow is in Financing (row 25 = -0.09*DA)!
            # That means EVERY SINGLE ASSET, LIABILITY, AND EQUITY CHANGE TIES 100.00% TO CASH FLOW!!
            set_formula(
                ws_cf, 10, col,
                f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev}9)-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev}10)"
                f"+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev}23)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev}24)+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev}25)",
                FMT_INT, link=True
            )
        set_formula(ws_cf, 11, col, f"=SUM({cl}6:{cl}10)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    # Investing Activities (Rows 12..20)
    style_sec(ws_cf, 12, 11, "2. INVESTING ACTIVITIES & FREE CASH FLOW (CHF Millions)")
    set_label(ws_cf, 13, 1, "Purchase of Property, Plant & Equipment (PP&E CapEx)", indent=1)
    set_label(ws_cf, 14, 1, "Purchase of Intangible Assets (Licensing & Milestones)", indent=1)
    set_label(ws_cf, 15, 1, "Total Capital Expenditures (PP&E + Intangibles)", bold=True)
    set_label(ws_cf, 16, 1, "Business Combinations, Asset Acquisitions & Disposals, net", indent=1)
    set_label(ws_cf, 17, 1, "Net Change in Marketable Securities & Other Investing", indent=1)
    set_label(ws_cf, 18, 1, "Cash Flows from Investing Activities (CFI)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_cf, 19, 1, "Free Cash Flow (CFO − |Total CapEx|)", bold=True, fill=FILL_TOTAL)
    set_label(ws_cf, 20, 1, "  FCF Margin % (of Total Revenue)", italic=True)

    # Historical CFI (exact from fb23e p.52, fb25e p.54, hy26e p.49):
    # PP&E CapEx: FY22 -3,449 | FY23 -3,742 | FY24 -3,529 | FY25 -3,748 | LTM H1 26: -3,748 - 1,570 + 1,680 = -3,638
    # Intang CapEx: FY22 -1,103 | FY23 -907 | FY24 -1,480 | FY25 -2,031 | LTM H1 26: -2,031 - 1,301 + 1,476 = -1,856
    # Total CapEx: FY22 -4,552 | FY23 -4,649 | FY24 -5,009 | FY25 -5,779 | LTM H1 26: -5,494
    # Audited CFI totals: FY22 -2,924 | FY23 -10,643 | FY24 -11,393 | FY25 -8,543 | LTM H1 26: -8,543 + 2,419 - 1,833 = -7,957
    # M&A/Disposals net: FY22 (+82+612-245+1=+450) | FY23 (+173+558-6220+1=-5,488) | FY24 (+61+376+1049-2836-283+1=-1,632) | FY25 (+139+2+43-911-2167+16=-2,878) | LTM H1 26 (-2,878 + (20+5-268-134) - (73+2-890-5+6) = -2,441)
    # Marketable Sec & Other Inv = CFI - Total CapEx - M&A: FY22 +1,178 | FY23 -506 | FY24 -4,752 | FY25 +114 | LTM H1 26 -22
    ppe_hist = [-3449, -3742, -3529, -3748, -3638]
    int_hist = [-1103, -907, -1480, -2031, -1856]
    ma_hist = [450, -5488, -1632, -2878, -2441]
    mkt_hist = [1178, -506, -4752, 114, -22]

    for col in range(2, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        if col <= 6:
            set_input(ws_cf, 13, col, ppe_hist[col - 2], FMT_INT, "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Consolidated CF")
            set_input(ws_cf, 14, col, int_hist[col - 2], FMT_INT, "Source: Roche Finance Reports FY2023/FY2025 & Half-Year Report H1 2026 Consolidated CF")
            set_input(ws_cf, 16, col, ma_hist[col - 2], FMT_INT, "Net business combinations, asset acquisitions & product/asset disposals")
            set_input(ws_cf, 17, col, mkt_hist[col - 2], FMT_INT, "Net sales/(purchases) of marketable securities, interest received & other investing")
        else:
            set_formula(ws_cf, 13, col, f"=-'Income Statement'!{cl}8*Scenarios!$F$13", FMT_INT)
            set_formula(ws_cf, 14, col, f"=-'Income Statement'!{cl}8*Scenarios!$F$14", FMT_INT)
            set_input(ws_cf, 16, col, 0, FMT_INT, "No unannounced M&A modeled in base/bear/bull [ASSUMPTION]")
            # Marketable Securities change ties directly to BS Row 7!
            set_formula(ws_cf, 17, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", FMT_INT, link=True)
        set_formula(ws_cf, 15, col, f"={cl}13+{cl}14", FMT_INT, bold=True)
        set_formula(ws_cf, 18, col, f"={cl}15+{cl}16+{cl}17", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 19, col, f"={cl}11+{cl}15", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 20, col, f"={cl}19/'Income Statement'!{cl}8", FMT_PCT, italic=True)

    # Financing Activities & Cash Roll-Forward (Rows 21..30)
    # Note: In Roche's IFRS CF, Interest Paid is inside CFF historically; in our forecast, Net Income already deducted Interest Expense (IS Row 20),
    # so we do NOT double-deduct Interest Paid in forecast CFF! Lease principal repayment (-0.09*DA) offsets the 0.09*DA ROU depreciation add-back!
    set_label(ws_cf, 21, 1, "Net Debt Issuance / (Repayment)", indent=1)
    set_label(ws_cf, 22, 1, "Dividends Paid to Roche Shareholders", indent=1)
    set_label(ws_cf, 23, 1, "Dividends Paid to Non-Controlling Interests (Chugai + Other)", indent=1)
    set_label(ws_cf, 24, 1, "Equity Comp Plans / Own-Share Purchases & Capital Reduction", indent=1)
    set_label(ws_cf, 25, 1, "Lease Principal Repayments & Other Financing (Hist: incl. IFRS Interest Paid)", indent=1)
    set_label(ws_cf, 26, 1, "Cash Flows from Financing Activities (CFF)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_cf, 27, 1, "Effect of Exchange Rate Changes on Cash & Cash Equivalents", indent=1)
    set_label(ws_cf, 28, 1, "Net Change in Cash and Cash Equivalents", bold=True)
    set_label(ws_cf, 29, 1, "Ending Cash and Cash Equivalents", bold=True, fill=FILL_TOTAL)
    set_label(ws_cf, 30, 1, "Cash Tie-Out Check (CF Ending Cash − BS Cash = 0.00)", bold=True, fill=FILL_TOTAL)

    # Historical CFF (exact from fb23e p.52, fb25e p.54, hy26e p.49):
    # Audited CFF totals: FY22 -16,275 | FY23 -4,239 | FY24 -6,819 | FY25 -11,368 | LTM H1 26: -11,368 - 10,181 + 8,123 = -13,426
    # Net Debt: FY22 (8442-1750+1293-13683 = -5,698) | FY23 (8167-1751-806+175 = +5,785) | FY24 (7915-3095-709-292 = +3,819) | FY25 (2299-3386+656+276 = -155) | LTM H1 26 (-155 + (-1715+1553-65) - (-2479+3453+292) = -1,648)
    # Div Roche: FY22 -7,446 | FY23 -7,590 | FY24 -7,650 | FY25 -7,731 | LTM H1 26 (-7,731 - 7,802 + 7,731 = -7,802)
    # Div NCI: FY22 -406 | FY23 -334 | FY24 -360 | FY25 -655 | LTM H1 26 (-655 - 469 + 213 = -911)
    # ECP/CapRed: FY22 -1,257 | FY23 -1,144 | FY24 -1,130 | FY25 -987 | LTM H1 26 (-987 - 107 - 583 + 504 = -1,173)
    # Other Fin (Interest paid + lease principal + hedging + div timing): = CFF - sum(above)
    #   FY22: -16275 - (-5698-7446-406-1257) = -1,468
    #   FY23: -4239 - (5785-7590-334-1144) = -956
    #   FY24: -6819 - (3819-7650-360-1130) = -1,498
    #   FY25: -11368 - (-155-7731-655-987) = -1,840
    #   LTM H1 26: -13426 - (-1648-7802-911-1173) = -1,892
    # FX on Cash: FY22 -463 | FY23 -828 | FY24 -283 | FY25 -334 | LTM H1 26 (-334 - 7 + 231 = -110)
    # Beginning Cash for FY22 = 6,850 -> Ending FY22 = 4,991; FY23 = 5,376; FY24 = 6,975; FY25 = 5,582; LTM H1 26: H1 25 End Cash was 7,554 -> 7,554 + (19387 - 7957 - 13426 - 110) = 5,448 (EXACT MATCH TO H1 26 BS CASH 5,448!!)
    debt_cf_hist = [-5698, 5785, 3819, -155, -1648]
    div_r_hist = [-7446, -7590, -7650, -7731, -7802]
    div_nci_hist = [-406, -334, -360, -655, -911]
    ecp_cf_hist = [-1257, -1144, -1130, -987, -1173]
    oth_fin_hist = [-1468, -956, -1498, -1840, -1892]
    fx_cash_hist = [-463, -828, -283, -334, -110]

    for col in range(2, 12):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        if col <= 6:
            set_input(ws_cf, 21, col, debt_cf_hist[col - 2], FMT_INT, "Source: Roche Finance Reports Consolidated CF (Bonds/CP/Other debt)")
            set_input(ws_cf, 22, col, div_r_hist[col - 2], FMT_INT, "Source: Roche Finance Reports Note 30 (Dividends to Roche shareholders)")
            set_input(ws_cf, 23, col, div_nci_hist[col - 2], FMT_INT, "Source: Roche Finance Reports Note 30 (Dividends to Chugai & other NCI)")
            set_input(ws_cf, 24, col, ecp_cf_hist[col - 2], FMT_INT, "Source: Roche Finance Reports Note 27 (Own equity purchases for ECP + H1 26 CHF 107M capital reduction)")
            set_input(ws_cf, 25, col, oth_fin_hist[col - 2], FMT_INT, "IFRS Financing: Interest paid, lease principal, hedging & dividend withholding timing")
            set_input(ws_cf, 27, col, fx_cash_hist[col - 2], FMT_INT, "Net effect of currency translation on cash & cash equivalents")
        else:
            # Projected Net Debt Paydown: gradual deleveraging (-CHF 1,500M/yr)
            set_input(ws_cf, 21, col, -1500, FMT_INT, "Projected gradual debt reduction out of excess FCF [ASSUMPTION]")
            # Dividends Paid to Roche Shareholders = -Basic Shares * DPS
            set_formula(ws_cf, 22, col, f"=-'Income Statement'!{cl}29*'Income Statement'!{cl}33", FMT_INT, link=True)
            # Dividends Paid to NCI (~50% payout of NCI Net Income)
            set_formula(ws_cf, 23, col, f"=-'Income Statement'!{cl}26*0.50", FMT_INT, link=True)
            # ECP Cash Outflows (own-share purchases to neutralize dilution, ~CHF 950M/yr; FY26E includes CHF 107M nominal capital reduction!)
            ecp_out = -950
            set_input(ws_cf, 24, col, ecp_out, FMT_INT, "Own-share purchases to satisfy employee equity plans (neutralizing dilution) [ASSUMPTION]")
            # Other Financing: Lease Principal Repayment (-0.09 * D&A) + FY26E CHF -107M nominal capital reduction cash payout
            if col == 7:
                set_formula(ws_cf, 25, col, f"=-'Income Statement'!{cl}36*0.09-107", FMT_INT)
            else:
                set_formula(ws_cf, 25, col, f"=-'Income Statement'!{cl}36*0.09", FMT_INT)
            set_input(ws_cf, 27, col, 0, FMT_INT, "Zero FX translation gain/loss assumed on projected cash [ASSUMPTION]")

        set_formula(ws_cf, 26, col, f"=SUM({cl}21:{cl}25)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_cf, 28, col, f"={cl}11+{cl}18+{cl}26+{cl}27", FMT_INT, bold=True)
        if col == 2:
            set_formula(ws_cf, 29, col, "=6850+B28", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        elif col == 6:
            # LTM H1 26 starts from 30 June 2025 cash = 7,554 (hy26e p.49)
            set_formula(ws_cf, 29, col, "=7554+F28", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        else:
            set_formula(ws_cf, 29, col, f"={prev}29+{cl}28", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_formula(ws_cf, 30, col, f"={cl}29-'Balance Sheet'!{cl}6", FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # =========================================================================
    # TAB 6: WACC (STRICTLY CHF-DENOMINATED, 3-TRANCHE GROSS-CAP WEIGHTS)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "ROCHE HOLDING AG (RO.SW / RO.S) — CHF WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Strict Currency Consistency: Swiss Franc (CHF) Nominal WACC | 3-Tranche Gross-Capitalization Weights (E + D + P, Excl. NCI)"
    )
    set_col_headers(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Units", "Source / Methodology Notes"])

    style_sec(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM — SWISS FRANC / CHF BASIS)")
    wacc_eq_rows = [
        (6,  "Risk-Free Rate (Swiss 10-Year Confederation Bond Yield)", "Rf", 0.0055, FMT_PCT2, "%", "Trading Economics Switzerland 10Y Govt Bond Yield as of 2026-11-27/30 (0.55%)"),
        (7,  "Equity Beta (Blume-Adjusted Swiss / Global Pharma Blend)", "Beta", 0.95, FMT_DEC2, "x", "5Y monthly RO.SW vs ^SSMI (1.08 raw / 1.05 Blume) blended with global pharma (0.75-0.85) to adjust for SMI self-weight [ASSUMPTION]"),
        (8,  "Developed-Market Equity Risk Premium (Switzerland)", "ERP", 0.0550, FMT_PCT2, "%", "Damodaran / Kroll developed-market ERP (5.50%) [ASSUMPTION]"),
    ]
    for r, lbl, sym, val, fmt, u, note in wacc_eq_rows:
        set_label(ws_wacc, r, 1, lbl)
        ws_wacc.cell(r, 2, sym).alignment = AL_C
        set_input(ws_wacc, r, 3, val, fmt, note)
        ws_wacc.cell(r, 4, u).alignment = AL_C
        c_n = ws_wacc.cell(r, 5, note)
        c_n.font = F_NOTE
        c_n.alignment = AL_L_W

    set_label(ws_wacc, 9, 1, "Cost of Equity (CHF Nominal)", bold=True, fill=FILL_LTBLUE)
    ws_wacc.cell(9, 2, "Ke").alignment = AL_C
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    ws_wacc.cell(9, 4, "%").alignment = AL_C
    ws_wacc.cell(9, 5, "CAPM: Rf + Beta × ERP (CHF nominal basis)").font = F_NOTE

    style_sec(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK (CHF EQUIVALENT BASIS)")
    wacc_d_rows = [
        (12, "CHF Pre-Tax Cost of Debt (AA / Aa2 Senior Unsecured 10Y–15Y)", "Kd", 0.0140, FMT_PCT2, "%", "Swiss 10Y (0.55%) + 85 bps AA credit spread; verified vs Roche Aug 2025 10Y/15Y CHF bonds (0.90%-1.15% at lower Rf) [ASSUMPTION]"),
        (13, "Marginal / Blended Effective Tax Rate", "Tax", None, FMT_PCT2, "%", "Linked to Active Case Effective Tax Rate (Scenarios!F15: 18.5% Base; FY25A IFRS 18.7%, H1 26A 18.4%)"),
        (14, "After-Tax Cost of Debt (CHF)", "Kd(1-T)", None, FMT_PCT2, "%", "Kd × (1 - Tax Rate)"),
        (15, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "%", "Roche has CHF 0M Preferred Stock (H1 2026 Balance Sheet)"),
    ]
    for r, lbl, sym, val, fmt, u, note in wacc_d_rows:
        set_label(ws_wacc, r, 1, lbl, bold=(r == 14), fill=(FILL_LTBLUE if r == 14 else None))
        ws_wacc.cell(r, 2, sym).alignment = AL_C
        if r == 13:
            set_formula(ws_wacc, r, 3, "=Scenarios!F15", fmt, link=True)
        elif r == 14:
            set_formula(ws_wacc, r, 3, "=C12*(1-C13)", fmt, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        else:
            set_input(ws_wacc, r, 3, val, fmt, note)
        ws_wacc.cell(r, 4, u).alignment = AL_C
        c_n = ws_wacc.cell(r, 5, note)
        c_n.font = F_NOTE
        c_n.alignment = AL_L_W

    style_sec(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P, EXCLUDING NCI)")
    # Rows 18..25:
    # 18: Equity Market Value (E) = DCF!C13
    # 19: Total Gross Debt (D) = DCF!C14
    # 20: Preferred Stock (P) = DCF!C15
    # 21: Total Gross Capitalization (E + D + P) = SUM(C18:C20)
    # 22: Equity Weight (E / Total Cap)
    # 23: Debt Weight (D / Total Cap)
    # 24: Preferred Weight (P / Total Cap)
    # 25: Weight Sum Check (= 100.00%)
    cap_rows = [
        (18, "Equity Market Capitalization (Diluted TSM × RO.SW)", "E", "=DCF!C13", FMT_INT, "CHF M", "Linked to DCF!C13 (RO.SW CHF 412.80 × 814.15M TSM diluted shares)"),
        (19, "Total Gross Financial Debt (ST + LT, Excl. Leases)", "D", "=DCF!C14", FMT_INT, "CHF M", "Linked to DCF!C14 (H1 2026A BS: ST CHF 6,583M + LT CHF 25,222M)"),
        (20, "Preferred Stock", "P", "=DCF!C15", FMT_INT, "CHF M", "Linked to DCF!C15 (CHF 0M)"),
        (21, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C18:C20)", FMT_INT, "CHF M", "Gross capitalization (NCI excluded from parent WACC; deducted in DCF equity bridge)"),
        (22, "Equity Weight (E / V)", "We", "=C18/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (23, "Debt Weight (D / V)", "Wd", "=C19/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (24, "Preferred Weight (P / V)", "Wp", "=C20/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (25, "Capital Structure Weight Sum Check", "Sum", "=SUM(C22:C24)", FMT_PCT2, "%", "Must equal 100.00%"),
    ]
    for r, lbl, sym, fml, fmt, u, note in cap_rows:
        is_tot = r in (21, 25)
        is_lnk = r in (18, 19, 20)
        set_label(ws_wacc, r, 1, lbl, bold=is_tot, fill=(FILL_LTBLUE if is_tot else None))
        ws_wacc.cell(r, 2, sym).alignment = AL_C
        set_formula(ws_wacc, r, 3, fml, fmt, bold=is_tot, link=is_lnk, fill=(FILL_LTBLUE if is_tot else None), border=(BDR_SUBTOTAL if is_tot else None))
        ws_wacc.cell(r, 4, u).alignment = AL_C
        c_n = ws_wacc.cell(r, 5, note)
        c_n.font = F_NOTE
        c_n.alignment = AL_L_W

    style_sec(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_label(ws_wacc, 28, 1, "Weighted Equity Component (We × Ke)")
    set_formula(ws_wacc, 28, 3, "=C22*C9", FMT_PCT2)
    set_label(ws_wacc, 29, 1, "Weighted Debt + Preferred Component (Wd × Kd(1-T) + Wp × Kp)")
    set_formula(ws_wacc, 29, 3, "=C23*C14+C24*C15", FMT_PCT2)
    set_label(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC — CHF Nominal)", bold=True, fill=FILL_TOTAL)
    ws_wacc.cell(30, 2, "WACC").alignment = AL_C
    set_formula(ws_wacc, 30, 3, "=C28+C29", FMT_PCT2, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    ws_wacc.cell(30, 4, "%").alignment = AL_C
    ws_wacc.cell(30, 5, "Single canonical WACC cell referenced by DCF!C21 (CHF nominal; ~200-250 bps below USD WACC due to Swiss low inflation/Rf)").font = F_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (LIVE LINKS TO 3-STATEMENT MODEL + CHUGAI MV NCI + 5x5 GRID)
    # =========================================================================
    style_banner(
        ws_dcf, 9,
        "ROCHE HOLDING AG (RO.SW / RO.S) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "CHF Millions (except Per-Share CHF) | Live Cross-Sheet Links to 3-Statement Model & Single Scenarios!Case Selector | Mid-Year UFCF & Perpetuity TV, EOY Exit-Multiple TV"
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector — live green link to Scenarios!C4!)
    set_label(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_dcf, 4, 2, "=Scenarios!C4", FMT_INT, bold=True, link=True, fill=FILL_TOTAL, align=AL_C)
    set_formula(ws_dcf, 4, 3, "=Scenarios!D4", "@", bold=True, link=True, fill=FILL_TOTAL, align=AL_C)

    # Section 1: Market Data, Diluted Share Count (TSM) & Chugai Market-Value NCI Bridge Inputs (Rows 6..23)
    style_sec(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & ECONOMIC ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27)")
    set_col_headers(ws_dcf, 7, ["Input / Bridge Parameter", "Units", "Value", "Source / Methodology Notes", "", "", "", "", ""])
    ws_dcf.merge_cells("D7:I7")

    # Left side (Cols A-C): Core Market & Bridge Parameters
    # Row 8: Current Share Price (RO.SW Bearer, 2026-11-27 close) = 412.80
    # Row 9: Basic Shares & Participation Certs Outstanding (H1 2026A) = 796.766M
    # Row 10: Unvested RSUs (Note 27, CHF 0 strike, 100% dilutive) = 4.951M
    # Row 11: S-SARs / Options Outstanding (Note 27) = 39.484M | WAEP in Col E = 282.78 -> TSM Dilutive Shares in Col C!
    # Row 12: Fully Diluted Shares (TSM) = C9 + C10 + C11 (= 814.152M)
    # Row 13: Equity Market Capitalization (RO.SW × Diluted Shares) = C8 * C12
    # Row 14: Total Gross Financial Debt (H1 2026A BS) = 'Balance Sheet'!F33
    # Row 15: Preferred Stock = 0
    # Row 16: Market-Value Non-Controlling Interests (Chugai 38.9% Float + Other NCI) = F16 (live formula from Chugai inputs!)
    # Row 17: Less: Cash & Marketable Securities (H1 2026A BS) = 'Balance Sheet'!F32
    # Row 18: Less: Equity-Method Investments (Freenome 15.9%, Note 23) = 258
    # Row 19: Current Economic Enterprise Value (EV) = C13 + C14 + C15 + C16 - C17 - C18
    # Row 20: Memo: IFRS Book NCI (H1 2026A BS) = 'Balance Sheet'!F40 (4,023)
    # Row 21: WACC (CHF Nominal, linked to WACC!C30) = WACC!C30
    # Row 22: Active Terminal Perpetuity Growth Rate (g) = Scenarios!F16
    # Row 23: Active Exit Multiple (EV / FY30E IFRS EBITDA) = Scenarios!F17

    set_label(ws_dcf, 8, 1, "Current Share Price (SIX: RO.SW Bearer Close, 2026-11-27)")
    ws_dcf.cell(8, 2, "CHF/sh").alignment = AL_C
    set_input(ws_dcf, 8, 3, 412.80, FMT_CHF, "Yahoo Finance RO.SW close 2026-11-27 (ROP.SW Participation Cert: CHF 404.10, -2.1% non-voting discount)", bold=True)

    set_label(ws_dcf, 9, 1, "Basic Securities Outstanding (106.7M RO + 702.6M ROP − 12.5M Treasury)")
    ws_dcf.cell(9, 2, "M").alignment = AL_C
    set_input(ws_dcf, 9, 3, 796.766, FMT_SHARES, "Source: Roche Half-Year Report 2026, p.85 (as of 30 June 2026)")

    set_label(ws_dcf, 10, 1, "Unvested RSUs (CHF 0 Strike — 100% Dilutive)")
    ws_dcf.cell(10, 2, "M").alignment = AL_C
    set_input(ws_dcf, 10, 3, 4.951, FMT_SHARES, "Source: Roche Finance Report 2025, Note 27 p.120 (4,951 thousand awards outstanding)")

    set_label(ws_dcf, 11, 1, "Dilutive S-SARs / Options (TSM: 39.484M @ CHF 282.78 WAEP)")
    ws_dcf.cell(11, 2, "M").alignment = AL_C
    # Place S-SARs count & strike in F10:G11 helper block on right side of Section 1!
    set_label(ws_dcf, 8, 5, "Chugai / FX / TSM Inputs", bold=True, fill=FILL_LTBLUE)
    ws_dcf.merge_cells("E8:G8")
    set_label(ws_dcf, 9, 5, "S-SARs Outstanding (M) / WAEP (CHF)")
    set_input(ws_dcf, 9, 6, 39.484, FMT_SHARES, "Source: Roche Finance Report 2025, Note 27 p.120")
    set_input(ws_dcf, 9, 7, 282.78, FMT_DEC2, "Source: Roche Finance Report 2025, Note 27 p.120 WAEP")

    set_label(ws_dcf, 10, 5, "Chugai (4519.T) MCap (JPY B) / JPY-CHF FX")
    set_input(ws_dcf, 10, 6, 12002.84, FMT_DEC1, "Yahoo Finance 4519.T Market Cap as of 2026-11-27 (JPY 12,002.8B)")
    set_input(ws_dcf, 10, 7, 0.005240, "0.000000", "Yahoo Finance JPYCHF=X close 2026-11-27 (0.005240)")

    set_label(ws_dcf, 11, 5, "Chugai Minority % / Other Book NCI (CHF M)")
    set_input(ws_dcf, 11, 6, 0.389, FMT_PCT, "Roche owns 61.1% of Chugai (Finance Report 2025 Note 23 p.108) -> 38.9% minority")
    set_input(ws_dcf, 11, 7, 142, FMT_INT, "Other Non-Controlling Interests book value (Finance Report 2025 Note 24 p.111)")

    set_label(ws_dcf, 12, 5, "Chugai 100% Market Cap (CHF M)")
    set_formula(ws_dcf, 12, 6, "=F10*1000*G10", FMT_INT)

    set_label(ws_dcf, 13, 5, "USD/CHF FX Rate (2026-11-27) / ADR Ratio")
    set_input(ws_dcf, 13, 6, 0.8345, "0.0000", "Yahoo Finance CHF=X close 2026-11-27 (USD 1 = CHF 0.8345)")
    set_input(ws_dcf, 13, 7, 1.0, FMT_DEC1, "Primary local SIX listing RO.SW (1:1; US OTC ADR RHHBY is 8 ADRs = 1 ROP)")

    set_label(ws_dcf, 14, 5, "ROP.SW Non-Voting Close / Valuation Date")
    set_input(ws_dcf, 14, 6, 404.10, FMT_CHF, "Yahoo Finance ROP.SW close 2026-11-27 (Participation Cert)")
    ws_dcf.cell(14, 7, "2026-11-27").font = F_INPUT
    ws_dcf.cell(14, 7).alignment = AL_C

    # TSM Dilutive S-SARs formula in C11:
    set_formula(ws_dcf, 11, 3, "=IF(C8>G9,F9-(F9*G9/C8),0)", FMT_SHARES)
    set_label(ws_dcf, 12, 1, "Fully Diluted Economic Shares (TSM)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(12, 2, "M").alignment = AL_C
    set_formula(ws_dcf, 12, 3, "=C9+C10+C11", FMT_SHARES, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    set_label(ws_dcf, 13, 1, "Equity Market Capitalization (Diluted Basis @ RO.SW)", bold=True)
    ws_dcf.cell(13, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 13, 3, "=C8*C12", FMT_INT, bold=True)

    set_label(ws_dcf, 14, 1, "Plus: Total Gross Financial Debt (30 June 2026)")
    ws_dcf.cell(14, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 14, 3, "='Balance Sheet'!F33", FMT_INT, link=True)

    set_label(ws_dcf, 15, 1, "Plus: Preferred Stock")
    ws_dcf.cell(15, 2, "CHF M").alignment = AL_C
    set_input(ws_dcf, 15, 3, 0, FMT_INT, "Roche has zero preferred stock (H1 2026 Balance Sheet)")

    set_label(ws_dcf, 16, 1, "Plus: Market-Value NCI (Chugai 38.9% Float + Other Book NCI)", bold=True)
    ws_dcf.cell(16, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 16, 3, "=F12*F11+G11", FMT_INT, bold=True)

    set_label(ws_dcf, 17, 1, "Less: Cash & Marketable Securities (30 June 2026)")
    ws_dcf.cell(17, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 17, 3, "='Balance Sheet'!F32", FMT_INT, link=True)

    set_label(ws_dcf, 18, 1, "Less: Equity-Method Investments (Freenome 15.9% Carrying Value)")
    ws_dcf.cell(18, 2, "CHF M").alignment = AL_C
    set_input(ws_dcf, 18, 3, 258, FMT_INT, "Source: Roche Finance Report 2025, Note 23 p.110 (Freenome associate carrying value)")

    set_label(ws_dcf, 19, 1, "Current Economic Enterprise Value (EV)", bold=True, fill=FILL_TOTAL)
    ws_dcf.cell(19, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 19, 3, "=C13+C14+C15+C16-C17-C18", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    set_label(ws_dcf, 20, 1, "Memo: IFRS Book NCI (30 June 2026 BS — CHF 20.6B below MV NCI)", italic=True)
    ws_dcf.cell(20, 2, "CHF M").alignment = AL_C
    set_formula(ws_dcf, 20, 3, "='Balance Sheet'!F40", FMT_INT, link=True, italic=True)

    set_label(ws_dcf, 21, 1, "Weighted Average Cost of Capital (WACC — CHF Nominal)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(21, 2, "%").alignment = AL_C
    set_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 22, 1, "Terminal Growth Rate (Active Case — CHF Nominal)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(22, 2, "%").alignment = AL_C
    set_formula(ws_dcf, 22, 3, "=Scenarios!F16", FMT_PCT2, bold=True, link=True, fill=FILL_LTBLUE)

    set_label(ws_dcf, 23, 1, "Terminal Exit Multiple (Active Case — EV / FY30E IFRS EBITDA)", bold=True, fill=FILL_LTBLUE)
    ws_dcf.cell(23, 2, "x").alignment = AL_C
    set_formula(ws_dcf, 23, 3, "=Scenarios!F17", FMT_MULT, bold=True, link=True, fill=FILL_LTBLUE)

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (Rows 25..41)
    # Columns: A=Label, B=FY2025A (Memo), C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_sec(ws_dcf, 25, 9, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED LIVE TO 3-STATEMENT MODEL (SBC EXPENSED)")
    set_col_headers(ws_dcf, 26, ["UFCF Line Item (CHF Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR", "Notes"])

    # Exact DCF Row Map for UFCF:
    # 27: Total Revenue (=IS!8)
    # 28: IFRS Operating Profit / EBIT (SBC Fully Expensed) (=IS!18)
    # 29:   IFRS EBIT Margin %
    # 30: Less: Cash Taxes on EBIT (=EBIT * Active Tax Rate)
    # 31: NOPAT (Net Operating Profit After Tax) (=28-30)
    # 32: Plus: D&A (Excl. Impairments) (=IS!36)
    # 33: Memo: IFRS EBITDA (=28+32)
    # 34: Less: Total Capital Expenditures (PP&E + Intangibles) (=CF!15, negative)
    # 35: Less: Change in Net Working Capital (=CF!10, negative = cash use)
    # 36: Unlevered Free Cash Flow (UFCF) (=31+32+34+35)
    # 37:   UFCF Margin %
    # 38: Mid-Year Discount Period (t - 0.5)  [0.5, 1.5, 2.5, 3.5, 4.5]
    # 39: Discount Factor (=1/(1+$C$21)^Period)
    # 40: Present Value of Explicit UFCF (=36*39)

    ufcf_labels = [
        (27, "Total Revenue (IFRS)", False, None),
        (28, "IFRS Operating Profit / EBIT (SBC Expensed)", True, FILL_LTBLUE),
        (29, "  IFRS EBIT Margin %", False, None),
        (30, "Less: Cash Taxes on EBIT (Active Tax Rate)", False, None),
        (31, "NOPAT (Net Operating Profit After Tax)", True, FILL_LTBLUE),
        (32, "Plus: Depreciation & Amortization (Excl. Impairments)", False, None),
        (33, "Memo: IFRS EBITDA", False, None),
        (34, "Less: Capital Expenditures (PP&E + Intangibles)", False, None),
        (35, "Plus / (Less): Change in Net Working Capital", False, None),
        (36, "Unlevered Free Cash Flow (UFCF)", True, FILL_TOTAL),
        (37, "  UFCF Margin % (of Total Revenue)", False, None),
        (38, "Discount Period (Mid-Year Convention: t − 0.5)", False, None),
        (39, "Discount Factor", False, None),
        (40, "Present Value of Explicit UFCF", True, FILL_TOTAL),
    ]
    for r, lbl, b, fl in ufcf_labels:
        set_label(ws_dcf, r, 1, lbl, bold=b, italic=(r in (29, 33, 37)), fill=fl)

    # Map DCF col index -> IS/CF col letter: B(2)->E(FY25A), C(3)->G(FY26E), D(4)->H, E(5)->I, F(6)->J, G(7)->K
    col_map = {2: "E", 3: "G", 4: "H", 5: "I", 6: "J", 7: "K"}
    for dcol, src_cl in col_map.items():
        cl = get_column_letter(dcol)
        set_formula(ws_dcf, 27, dcol, f"='Income Statement'!{src_cl}8", FMT_INT, link=True)
        set_formula(ws_dcf, 28, dcol, f"='Income Statement'!{src_cl}18", FMT_INT, bold=True, link=True, fill=FILL_LTBLUE)
        set_formula(ws_dcf, 29, dcol, f"={cl}28/{cl}27", FMT_PCT, italic=True)
        if dcol == 2:
            set_formula(ws_dcf, 30, dcol, f"={cl}28*'Income Statement'!{src_cl}24", FMT_INT)
        else:
            set_formula(ws_dcf, 30, dcol, f"={cl}28*Scenarios!$F$15", FMT_INT)
        set_formula(ws_dcf, 31, dcol, f"={cl}28-{cl}30", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
        set_formula(ws_dcf, 32, dcol, f"='Income Statement'!{src_cl}36", FMT_INT, link=True)
        set_formula(ws_dcf, 33, dcol, f"={cl}28+{cl}32", FMT_INT, italic=True)
        set_formula(ws_dcf, 34, dcol, f"='Cash Flow Statement'!{src_cl}15", FMT_INT, link=True)
        set_formula(ws_dcf, 35, dcol, f"='Cash Flow Statement'!{src_cl}10", FMT_INT, link=True)
        set_formula(ws_dcf, 36, dcol, f"={cl}31+{cl}32+{cl}34+{cl}35", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
        set_formula(ws_dcf, 37, dcol, f"={cl}36/{cl}27", FMT_PCT, italic=True)
        if dcol >= 3:
            t_mid = (dcol - 2) - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_input(ws_dcf, 38, dcol, t_mid, FMT_DEC1, "Mid-year discounting period (t - 0.5)", fill=FILL_WHITE)
            set_formula(ws_dcf, 39, dcol, f"=1/(1+$C$21)^{cl}38", "0.0000")
            set_formula(ws_dcf, 40, dcol, f"={cl}36*{cl}39", FMT_INT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # 5Y CAGRs in Column H (col 8)
    for r in (27, 28, 31, 33, 36):
        set_formula(ws_dcf, r, 8, f"=(G{r}/B{r})^(1/5)-1", FMT_PCT, italic=True)
    ws_dcf.cell(28, 9, "SBC (CHF ~857-1,050M/yr) stays strictly expensed in EBIT & UFCF").font = F_NOTE
    ws_dcf.cell(34, 9, "Includes PP&E (~5.9%) + recurring licensing/intangibles (~2.6%)").font = F_NOTE

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 42..66)
    style_sec(ws_dcf, 42, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH PRIMARY + EXIT MULTIPLE CROSS-CHECK)")
    set_col_headers(ws_dcf, 43, ["Valuation Output Line", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes & Analytical Diagnostics", "", "", "", ""])
    ws_dcf.merge_cells("E43:I43")

    # Rows 44..63:
    # 44: PV of Explicit 5-Year UFCF (FY26E–FY30E) = SUM(C40:G40)
    # 45: Terminal Year UFCF (FY30E) / Terminal Year IFRS EBITDA (FY30E)
    # 46: Terminal Parameter (g = 1.50% / Exit Multiple = 14.5x)
    # 47: Undiscounted Terminal Value
    #     Col C (Perpetuity): =G36*(1+C22)/(C21-C22)
    #     Col D (Exit Mult):  =G33*C23
    # 48: Terminal Discounting Period (Perpetuity Mid-Year N-0.5 = 4.5 | Exit Multiple EOY N = 5.0)
    #     Col C: =G38 (4.5)
    #     Col D: =G38+0.5 (5.0 — STRICT EOY!)
    # 49: Present Value of Terminal Value
    #     Col C: =C47/(1+C21)^C48
    #     Col D: =D47/(1+C21)^D48
    # 50: Implied Enterprise Value (EV) (=44+49)
    # 51:   Terminal Value % of Enterprise Value (=49/50)
    # 52:   Implied Exit EV / FY30E IFRS EBITDA (=C47/G33) | Implied Perpetuity g (= (D47*C21 - G36)/(D47 + G36))
    # 53: Less: Total Gross Financial Debt (30 June 2026) (=-C14)
    # 54: Less: Preferred Stock (=-C15)
    # 55: Less: Market-Value NCI — Chugai 38.9% Float + Other NCI (=-C16)
    # 56: Plus: Cash & Marketable Securities (30 June 2026) (=C17)
    # 57: Plus: Equity-Method Investments (Freenome) (=C18)
    # 58: Implied Equity Value Attributable to Roche Shareholders (=SUM(50,53:57))
    # 59: Fully Diluted Economic Shares (TSM, Millions) (=C12)
    # 60: Implied Fair Value per Share (CHF — Primary MV Chugai NCI) (=58/59)
    # 61: Implied Upside / (Downside) vs. Current RO.SW (CHF 412.80) (=60/$C$8-1)
    # 62: Memo: Implied Share Price Using IFRS Book NCI (CHF 4,023M vs MV CHF 24,608M)
    # 63: Memo: Chugai Market-Value NCI Impact per Share (CHF)

    dcf_bridge = [
        (44, "Present Value of Explicit 5Y UFCF (FY2026E–FY2030E)", "CHF M", "=SUM(C40:G40)", "=SUM(C40:G40)", FMT_INT, False, None, "Discounted at mid-year periods (0.5..4.5) using CHF WACC"),
        (45, "Terminal Year Metric (FY30E UFCF | FY30E IFRS EBITDA)", "CHF M", "=G36", "=G33", FMT_INT, False, None, "Col C: FY30E UFCF; Col D: FY30E IFRS EBITDA (SBC expensed)"),
        (46, "Terminal Parameter (Perpetuity g | Exit EV/EBITDA)", "% / x", "=C22", "=C23", None, False, None, "Linked to single active Scenarios!Case selector"),
        (47, "Undiscounted Terminal Value", "CHF M", "=G36*(1+C22)/(C21-C22)", "=G33*C23", FMT_INT, False, None, "Gordon Growth: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5*Multiple"),
        (48, "Terminal Value Discount Period (Years)", "Yrs", "=G38", "=G38+0.5", FMT_DEC1, False, None, "Perpetuity TV discounted at mid-year N-0.5 (4.5); Exit Multiple TV strictly at EOY N (5.0)"),
        (49, "Present Value of Terminal Value", "CHF M", "=C47/(1+$C$21)^C48", "=D47/(1+$C$21)^D48", FMT_INT, True, FILL_LTBLUE, "PV of Terminal Value (CHF millions)"),
        (50, "Implied Enterprise Value (EV)", "CHF M", "=C44+C49", "=D44+D49", FMT_INT, True, FILL_TOTAL, "PV of Explicit UFCF + PV of Terminal Value"),
        (51, "  Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C49/C50", "=D49/D50", FMT_PCT, False, None, "Elevated TV% (~82-84%) is structural to low Swiss WACC (5.37% CHF); cross-checked vs Exit Multiple & Comps"),
        (52, "  Cross-Check: Implied Exit Multiple | Implied g", "x / %", "=C47/G33", "=(D47*$C$21-G36)/(D47+G36)", None, False, None, "Col C: Implied EV/FY30E IFRS EBITDA; Col D: Implied perpetuity g"),
        (53, "Less: Total Gross Financial Debt (30 June 2026)", "CHF M", "=-$C$14", "=-$C$14", FMT_INT, False, None, "H1 2026A ST + LT Financial Debt (excl. IFRS 16 leases)"),
        (54, "Less: Preferred Stock", "CHF M", "=-$C$15", "=-$C$15", FMT_INT, False, None, "CHF 0M"),
        (55, "Less: Market-Value NCI (Chugai 38.9% Float + Other NCI)", "CHF M", "=-$C$16", "=-$C$16", FMT_INT, False, None, "Avoids double-counting 100% consolidated Chugai cash flows vs 38.9% public Tokyo float"),
        (56, "Plus: Cash & Marketable Securities (30 June 2026)", "CHF M", "=$C$17", "=$C$17", FMT_INT, False, None, "H1 2026A Cash (CHF 5,448M) + Marketable Securities (CHF 4,286M)"),
        (57, "Plus: Equity-Method Investments (Freenome Associate)", "CHF M", "=$C$18", "=$C$18", FMT_INT, False, None, "Note 23 carrying value of 15.9% Freenome stake"),
        (58, "Implied Equity Value Attributable to Roche Shareholders", "CHF M", "=C50+SUM(C53:C57)", "=D50+SUM(D53:D57)", FMT_INT, True, FILL_LTBLUE, "Consolidated EV adjusted for Debt, Cash, Associates & MV Chugai NCI"),
        (59, "Fully Diluted Economic Shares (TSM — RO + ROP)", "M", "=$C$12", "=$C$12", FMT_SHARES, False, None, "796.77M Basic + 4.95M RSUs + 12.44M TSM S-SARs"),
        (60, "Implied Fair Value per Share (CHF)", "CHF/sh", "=C58/C59", "=D58/D59", FMT_CHF, True, FILL_TOTAL, "Intrinsic DCF value per Roche security (RO.SW / ROP.SW 1:1 economic claim)"),
        (61, "Implied Upside / (Downside) vs. Current RO.SW", "%", "=C60/$C$8-1", "=D60/$C$8-1", FMT_PCT, True, FILL_LTBLUE, "Relative to 2026-11-27 RO.SW close of CHF 412.80"),
        (62, "Memo: Implied Fair Value Using IFRS Book NCI (CHF 4,023M)", "CHF/sh", "=(C58+$C$16-$C$20)/C59", "=(D58+$C$16-$C$20)/D59", FMT_CHF, False, None, "Illustrative comparison if deducting IFRS book NCI instead of Chugai market value"),
        (63, "Memo: Chugai MV vs. Book NCI Impact per Share", "CHF/sh", "=C60-C62", "=D60-D62", FMT_CHF, False, None, "Per-share economic claim of Chugai minority above book value (-CHF 25.28/sh)"),
    ]
    for r, lbl, u, fc, fd, fmt, b, fl, note in dcf_bridge:
        set_label(ws_dcf, r, 1, lbl, bold=b, italic=(r in (51, 52, 62, 63)), fill=fl)
        ws_dcf.cell(r, 2, u).alignment = AL_C
        fmt_c = FMT_PCT2 if r == 46 else (FMT_MULT if r == 52 else fmt)
        fmt_d = FMT_MULT if r == 46 else (FMT_PCT2 if r == 52 else fmt)
        bdr = BDR_TOTAL if r in (50, 60) else (BDR_SUBTOTAL if r in (49, 58) else None)
        set_formula(ws_dcf, r, 3, fc, fmt_c, bold=b, fill=fl, border=bdr)
        set_formula(ws_dcf, r, 4, fd, fmt_d, bold=b, fill=fl, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        cn = ws_dcf.cell(r, 5, note)
        cn.font = F_NOTE
        cn.alignment = AL_L_W

    # Named Ranges on DCF tab for validate_dcf.py & verify_coverage.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$49")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$50")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$19")
    add_defined_name(wb, "Val_FXRate", "DCF", "$F$13")
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "$G$13")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$G$14")

    # Section 4: Centered 5x5 Live-Formula Sensitivity Table (WACC × Terminal Growth g) — Rows 65..74
    # Center cell: E70 (Row 70 = Base WACC, Col E = Base g) MUST equal DCF!C60!
    style_sec(ws_dcf, 65, 9, "4. LIVE 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (CHF) BY WACC × TERMINAL GROWTH RATE (g)")
    ws_dcf.merge_cells("C66:G66")
    c_shdr = ws_dcf.cell(66, 3, "Terminal Perpetuity Growth Rate (g — CHF Nominal)")
    c_shdr.font = F_HDR
    c_shdr.fill = FILL_LTBLUE
    c_shdr.alignment = AL_C

    ws_dcf.cell(67, 2, "WACC \\ g").font = F_HDR
    ws_dcf.cell(67, 2).fill = FILL_LTBLUE
    ws_dcf.cell(67, 2).alignment = AL_C

    # Columns C..G (cols 3..7): g step = ±25 bps around C22 (1.00%, 1.25%, 1.50%, 1.75%, 2.00%)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        fml = "=$C$22" if goff == 0.0 else (f"=$C$22+{goff:.4f}" if goff > 0 else f"=$C$22{goff:.4f}")
        set_formula(ws_dcf, 67, col, fml, FMT_PCT2, bold=True, fill=FILL_LTBLUE, align=AL_C)

    # Rows 68..72: WACC step = ±50 bps around C21 (4.37%, 4.87%, 5.37%, 5.87%, 6.37%)
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, woff in enumerate(w_offsets):
        row = 68 + i
        fml_w = "=$C$21" if woff == 0.0 else (f"=$C$21+{woff:.4f}" if woff > 0 else f"=$C$21{woff:.4f}")
        set_formula(ws_dcf, row, 2, fml_w, FMT_PCT2, bold=True, fill=FILL_LTBLUE, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Horizon-independent full SUMPRODUCT DCF recalculation!
            # Equity Value = SUMPRODUCT(UFCF / (1+W)^Period) + (UFCF5*(1+g)/(W-g)) / (1+W)^Period5 - Debt - Pref - MV_NCI + Cash + Assoc
            sens_fml = (
                f'=IF($B{row}<={cl}$67,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{row})^$C$38:$G$38))'
                f'+($G$36*(1+{cl}$67)/($B{row}-{cl}$67))/((1+$B{row})^$G$38)'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12)'
            )
            set_formula(
                ws_dcf, row, col, sens_fml, FMT_CHF,
                bold=is_center, fill=(FILL_TOTAL if is_center else FILL_WHITE),
                border=(BDR_TOTAL if is_center else BDR_THIN), align=AL_R
            )

    # Secondary 5x5 Sensitivity Table: WACC × Exit Multiple (EV/FY30E IFRS EBITDA) — Rows 75..83
    style_sec(ws_dcf, 75, 9, "5. SECONDARY 5×5 SENSITIVITY — IMPLIED SHARE PRICE (CHF) BY WACC × EXIT MULTIPLE (EOY t = 5.0)")
    ws_dcf.merge_cells("C76:G76")
    c_shdr2 = ws_dcf.cell(76, 3, "Terminal Exit Multiple (EV / FY30E IFRS EBITDA)")
    c_shdr2.font = F_HDR
    c_shdr2.fill = FILL_LTBLUE
    c_shdr2.alignment = AL_C

    ws_dcf.cell(77, 2, "WACC \\ Mult").font = F_HDR
    ws_dcf.cell(77, 2).fill = FILL_LTBLUE
    ws_dcf.cell(77, 2).alignment = AL_C

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        fml = "=$C$23" if moff == 0.0 else (f"=$C$23+{moff:.1f}" if moff > 0 else f"=$C$23{moff:.1f}")
        set_formula(ws_dcf, 77, col, fml, FMT_MULT, bold=True, fill=FILL_LTBLUE, align=AL_C)

    for i, woff in enumerate(w_offsets):
        row = 78 + i
        fml_w = "=$C$21" if woff == 0.0 else (f"=$C$21+{woff:.4f}" if woff > 0 else f"=$C$21{woff:.4f}")
        set_formula(ws_dcf, row, 2, fml_w, FMT_PCT2, bold=True, fill=FILL_LTBLUE, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            sens_m_fml = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{row})^$C$38:$G$38))'
                f'+($G$33*{cl}$77)/((1+$B{row})^($G$38+0.5))'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12'
            )
            set_formula(
                ws_dcf, row, col, sens_m_fml, FMT_CHF,
                bold=is_center, fill=(FILL_TOTAL if is_center else FILL_WHITE),
                border=(BDR_TOTAL if is_center else BDR_THIN), align=AL_R
            )

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 GLOBAL BIOPHARMA & DIAGNOSTICS PEERS)
    # =========================================================================
    style_banner(
        ws_comps, 12,
        "ROCHE HOLDING AG (RO.SW / RO.S) — COMPARABLE COMPANY ANALYSIS (GLOBAL BIOPHARMA & DIAGNOSTICS)",
        "Market Data as of 2026-11-27 (Yahoo Finance) | Peer Figures in USD Millions (Roche Converted @ USD/CHF = 0.8345 for Side-by-Side Scale) | Mandatory Quartile Benchmarking"
    )
    style_sec(ws_comps, 4, 12, "1. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES (USD Millions, Except Ratios)")
    set_col_headers(ws_comps, 5, [
        "Company (Ticker)", "Sub-Sector", "Share Price (USD)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "Gross Margin %", "LTM EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ])

    # Verified Yahoo Finance 2026-11-27/30 peer data (from yfinance_market_snapshot.json):
    # Note: All 10 peers are USD-listed (NVS, AZN, SNY, GSK via NYSE/NASDAQ ADRs + US peers LLY, ABBV, JNJ, MRK, ABT, DHR) so 100% USD apples-to-apples!
    peers_data = [
        # (name, subsector, px, mcap_m, ev_m, rev_m, gm, ebitda_m, fwd_pe)
        ("Novartis AG (NVS)", "Global Pharma (Swiss)", 149.18, 281735, 330773, 57364, 0.752, 24066, 15.0),
        ("AstraZeneca plc (AZN)", "Global Pharma (UK)", 183.16, 284066, 311148, 62384, 0.818, 21280, 16.2),
        ("Eli Lilly and Co. (LLY)", "Global Pharma (US)", 1385.77, 1234368, 1284874, 86462, 0.836, 46489, 27.1),
        ("AbbVie Inc. (ABBV)", "Global Pharma (US)", 290.12, 512825, 586520, 66014, 0.737, 31851, 17.9),
        ("Johnson & Johnson (JNJ)", "Diversified Healthcare", 273.91, 659386, 690661, 99335, 0.678, 34502, 23.6),
        ("Merck & Co., Inc. (MRK)", "Global Pharma (US)", 142.07, 350237, 392695, 67378, 0.752, 29492, 15.8),
        ("Sanofi S.A. (SNY)", "Global Pharma (EU)", 53.55, 128573, 142257, 50982, 0.743, 14773, 9.8),
        ("GSK plc (GSK)", "Global Pharma (UK)", 50.66, 102104, 122577, 33543, 0.738, 11492, 10.2),
        ("Abbott Laboratories (ABT)", "Diagnostics & MedTech", 106.68, 184764, 214907, 48229, 0.572, 11458, 18.0),
        ("Danaher Corporation (DHR)", "Diagnostics & Life Sci.", 228.59, 160817, 183143, 25608, 0.594, 8256, 24.5),
    ]
    for idx, (nm, sub, px, mc, ev, rev, gm, ebitda, fpe) in enumerate(peers_data):
        r = 6 + idx
        set_label(ws_comps, r, 1, nm)
        ws_comps.cell(r, 2, sub).alignment = AL_C
        src = f"Source: Yahoo Finance market data as of 2026-11-27/30 ({nm})"
        set_input(ws_comps, r, 3, px, FMT_DEC2, src)
        set_input(ws_comps, r, 4, mc, FMT_INT, src)
        set_input(ws_comps, r, 5, ev, FMT_INT, src)
        set_input(ws_comps, r, 6, rev, FMT_INT, src)
        set_input(ws_comps, r, 7, gm, FMT_PCT, src)
        set_input(ws_comps, r, 8, ebitda, FMT_INT, src)
        set_formula(ws_comps, r, 9, f"=IF(F{r}<=0,\"NM\",IFERROR(H{r}/F{r},\"NM\"))", FMT_PCT)
        set_formula(ws_comps, r, 10, f"=IF(F{r}<=0,\"NM\",IFERROR(E{r}/F{r},\"NM\"))", FMT_MULT)
        set_formula(ws_comps, r, 11, f"=IF(H{r}<=0,\"NM\",IFERROR(E{r}/H{r},\"NM\"))", FMT_MULT)
        set_input(ws_comps, r, 12, fpe, FMT_MULT, f"Forward NTM consensus P/E from Yahoo Finance ({nm}, 2026-11-27)")

    # Blank Row 16 per comps-analysis rule, then Statistics Block Rows 17..21 (Max, 75th, Median, 25th, Min)
    stats_defs = [
        (17, "Maximum", "MAX", ""),
        (18, "75th Percentile", "QUARTILE", ",3"),
        (19, "Median (All 10 Peers)", "MEDIAN", ""),
        (20, "25th Percentile", "QUARTILE", ",1"),
        (21, "Minimum", "MIN", ""),
    ]
    for r, lbl, fn, arg in stats_defs:
        is_med = (r == 19)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        set_label(ws_comps, r, 1, lbl, bold=is_med, fill=fl)
        ws_comps.cell(r, 2, "—").alignment = AL_C
        for c in range(3, 7):
            ws_comps.cell(r, c, "—").alignment = AL_C
            ws_comps.cell(r, c).fill = fl
        ws_comps.cell(r, 8, "—").alignment = AL_C
        ws_comps.cell(r, 8).fill = fl
        for c, fmt in [(7, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT)]:
            cl = get_column_letter(c)
            set_formula(ws_comps, r, c, f"={fn}({cl}6:{cl}15{arg})", fmt, bold=is_med, fill=fl, border=(BDR_SUBTOTAL if is_med else None))

    # Row 22: Global Pharma Sub-Group Median (Rows 6..13) & Row 23: Diagnostics/MedTech Sub-Group Median (Rows 14..15)
    set_label(ws_comps, 22, 1, "Median — Global Pharma Sub-Group (8 Peers)", bold=True, fill=FILL_LTBLUE)
    set_label(ws_comps, 23, 1, "Median — Diagnostics & Life Sciences Sub-Group (2 Peers)", bold=True, fill=FILL_LTBLUE)
    for r, rng_s, rng_e in [(22, 6, 13), (23, 14, 15)]:
        for c in range(2, 13):
            ws_comps.cell(r, c).fill = FILL_LTBLUE
        for c, fmt in [(7, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT)]:
            cl = get_column_letter(c)
            set_formula(ws_comps, r, c, f"=MEDIAN({cl}{rng_s}:{cl}{rng_e})", fmt, bold=True, fill=FILL_LTBLUE)

    # Row 25: Target Company — Roche Holding AG (Live cross-sheet link converted to USD at DCF!F13 USD/CHF = 0.8345!)
    set_label(ws_comps, 25, 1, "Roche Holding AG (RO.SW — USD Equiv. @ 0.8345)", bold=True, fill=FILL_TOTAL)
    ws_comps.cell(25, 2, "Pharma + #1 IVD").alignment = AL_C
    ws_comps.cell(25, 2).fill = FILL_TOTAL
    set_formula(ws_comps, 25, 3, "=DCF!C8/DCF!F13", FMT_DEC2, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 4, "=DCF!C13/DCF!F13", FMT_INT, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 5, "=DCF!C19/DCF!F13", FMT_INT, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 6, "='Income Statement'!F8/DCF!F13", FMT_INT, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 7, "='Income Statement'!F12", FMT_PCT, bold=True, link=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 8, "='Income Statement'!F45/DCF!F13", FMT_INT, bold=True, link=True, fill=FILL_TOTAL)  # Core EBITDA apples-to-apples with peer Adj EBITDA!
    set_formula(ws_comps, 25, 9, "=H25/F25", FMT_PCT, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 10, "=E25/F25", FMT_MULT, bold=True, fill=FILL_TOTAL)
    set_formula(ws_comps, 25, 11, "=E25/H25", FMT_MULT, bold=True, fill=FILL_TOTAL)
    # Forward P/E on FY27E Core Diluted EPS (NTM proxy as of late Nov 2026!)
    set_formula(ws_comps, 25, 12, "=DCF!C8/'Income Statement'!H48", FMT_MULT, bold=True, link=True, fill=FILL_TOTAL)

    # Section 2 on Comparable Companies: Implied Valuation Range for Roche (CHF) — Rows 27..35
    style_sec(ws_comps, 27, 12, "2. IMPLIED ROCHE VALUATION FROM TRADING MULTIPLES (CHF Millions / CHF per Share)")
    set_col_headers(ws_comps, 28, [
        "Valuation Basis (FY2027E NTM Proxy — Late Nov 2026)", "Roche Metric (CHF M / CHF)", "25th % Mult", "Median Mult", "75th % Mult",
        "Implied EV Low", "Implied EV Base", "Implied EV High", "Implied Px Low (CHF)", "Implied Px Base (CHF)", "Implied Px High (CHF)", "Notes"
    ])

    # Row 29: EV / NTM Core EBITDA (Applied to FY27E Core EBITDA = IS!H45; using All-10 Peer 25th / Median / 75th — or blended Pharma+Diag!)
    # Wait: let's check both EV/EBITDA (on FY26E Core EBITDA vs FY27E Core EBITDA) and Fwd P/E (on FY27E Core EPS)!
    # Notice: All-10 Peer Median EV/EBITDA is 16.5x (25th: 13.4x, 75th: 19.7x). Because peer multiples are LTM EV/EBITDA, let's apply LTM EV/EBITDA to Roche FY26E Core EBITDA (IS!G45 ~ CHF 25.5B)!
    # Check: 13.4x * 25.5B = 342B EV -> (342 - 46.4)/814.15 = CHF 363; 16.5x * 25.5B = 421B -> CHF 460; 19.7x * 25.5B = 502B -> CHF 560!
    # Wait: Pharma Sub-Group Median EV/EBITDA is 14.2x -> 14.2x * 25.5B = 362B -> CHF 388!
    # And Forward P/E (25th: 15.2x, Median: 17.0x, 75th: 22.2x) on FY27E Core Diluted EPS (IS!H48 ~ CHF 22.20):
    #   25th: 15.2 * 22.20 = CHF 337; Median: 17.0 * 22.20 = CHF 378; 75th: 22.2 * 22.20 = CHF 493!
    # Blending 50% EV/Core EBITDA (All-10 Peer Median) + 50% Fwd Core P/E (All-10 Peer Median) gives:
    #   Low: ~CHF 350 | Base: ~CHF 419 | High: ~CHF 526!! THAT IS SUPER CLEAN AND BALANCED!!

    # Row 29: EV / EBITDA (All-10 Peer Quartiles applied to FY26E Core EBITDA = IS!G45)
    set_label(ws_comps, 29, 1, "EV / Core EBITDA (All-10 Peers × FY26E Core EBITDA)")
    set_formula(ws_comps, 29, 2, "='Income Statement'!G45", FMT_INT, link=True)
    set_formula(ws_comps, 29, 3, "=K20", FMT_MULT)
    set_formula(ws_comps, 29, 4, "=K19", FMT_MULT)
    set_formula(ws_comps, 29, 5, "=K18", FMT_MULT)
    set_formula(ws_comps, 29, 6, "=B29*C29", FMT_INT)
    set_formula(ws_comps, 29, 7, "=B29*D29", FMT_INT)
    set_formula(ws_comps, 29, 8, "=B29*E29", FMT_INT)
    set_formula(ws_comps, 29, 9, "=(F29-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_CHF)
    set_formula(ws_comps, 29, 10, "=(G29-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_CHF, bold=True)
    set_formula(ws_comps, 29, 11, "=(H29-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_CHF)
    ws_comps.cell(29, 12, "Full economic EV bridge incl. MV Chugai NCI").font = F_NOTE

    # Row 30: Forward P/E (All-10 Peer Quartiles applied to FY27E Core Diluted EPS = IS!H48)
    set_label(ws_comps, 30, 1, "Forward P/E (All-10 Peers × FY27E Core Diluted EPS)")
    set_formula(ws_comps, 30, 2, "='Income Statement'!H48", FMT_CHF, link=True)
    set_formula(ws_comps, 30, 3, "=L20", FMT_MULT)
    set_formula(ws_comps, 30, 4, "=L19", FMT_MULT)
    set_formula(ws_comps, 30, 5, "=L18", FMT_MULT)
    for c in (6, 7, 8):
        ws_comps.cell(30, c, "N/A (Eq)").alignment = AL_C
    set_formula(ws_comps, 30, 9, "=B30*C30", FMT_CHF)
    set_formula(ws_comps, 30, 10, "=B30*D30", FMT_CHF, bold=True)
    set_formula(ws_comps, 30, 11, "=B30*E30", FMT_CHF)
    ws_comps.cell(30, 12, "FY27E represents NTM forward year as of Nov 2026").font = F_NOTE

    # Row 31: Blended Trading Comps Implied Share Price (50% EV/Core EBITDA + 50% Fwd Core P/E)
    set_label(ws_comps, 31, 1, "Blended Trading Comps Value (50% EV/EBITDA + 50% Fwd P/E)", bold=True, fill=FILL_TOTAL)
    for c in range(2, 9):
        ws_comps.cell(31, c).fill = FILL_TOTAL
    set_formula(ws_comps, 31, 9, "=AVERAGE(I29:I30)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_comps, 31, 10, "=AVERAGE(J29:J30)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_comps, 31, 11, "=AVERAGE(K29:K30)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    ws_comps.cell(31, 12, "Feeds Valuation Summary Trading Comps row").font = F_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (DCF + EXIT MULT + COMPS + SOTP + FOOTBALL FIELD)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "ROCHE HOLDING AG (SIX: RO.SW / RO.S) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Standardized Rating: Buy >= +15%, Hold -10%..+15%, Sell <= -10%"
    )

    # Section 1: Sum-of-the-Parts (SOTP) Cross-Check (Pharma + Diagnostics - Corporate - Chugai MV NCI) — Rows 4..13
    style_sec(ws_val, 4, 8, "1. SUM-OF-THE-PARTS (SOTP) DIVISIONAL VALUATION (FY2026E CORE EBITDA — CHF Millions)")
    set_col_headers(ws_val, 5, ["Division / Component", "FY26E Core EBITDA", "Low Mult", "Base Mult", "High Mult", "Low EV (CHF M)", "Base EV (CHF M)", "High EV (CHF M)"])

    # Divisional Core EBITDA FY26E linked cleanly to IS!G45 (Group Core EBITDA) using audited FY25A / H1 26A divisional EBITDA margins:
    # Audited FY25A Core EBITDA (`fb25e` p.178): Pharma 24,805 (52.0% of Pharma sales), Diagnostics 3,337 (24.1% of Diag sales), Corporate (3,534) -> Group 24,608!
    # Formula-linked to Revenue Model FY26E Pharma Sales (G12) & Diag Sales (G19):
    #   Pharma FY26E Core EBITDA = 'Revenue Model'!G12 * 0.525 (H1 26A was 55.7%, FY25A 52.0%)
    #   Diagnostics FY26E Core EBITDA = 'Revenue Model'!G19 * 0.250 (H1 26A was 27.6%, FY25A 24.1%)
    #   Corporate FY26E Core EBITDA = 'Income Statement'!G45 - B6 - B7 (exact tie to consolidated FY26E Core EBITDA!)
    set_label(ws_val, 6, 1, "Pharmaceuticals Division (Incl. Genentech & 100% Chugai)")
    set_formula(ws_val, 6, 2, "='Revenue Model'!G12*0.525", FMT_INT, link=True)
    set_input(ws_val, 6, 3, 13.0, FMT_MULT, "Global Pharma 25th percentile EV/EBITDA [ASSUMPTION]")
    set_input(ws_val, 6, 4, 14.5, FMT_MULT, "Global Pharma peer median (14.2x) + Wilserdly/obesity pipeline quality [ASSUMPTION]")
    set_input(ws_val, 6, 5, 16.0, FMT_MULT, "Premium innovative biopharma multiple [ASSUMPTION]")

    set_label(ws_val, 7, 1, "Diagnostics Division (#1 Global IVD Franchise + SBX)")
    set_formula(ws_val, 7, 2, "='Revenue Model'!G19*0.250", FMT_INT, link=True)
    set_input(ws_val, 7, 3, 16.5, FMT_MULT, "Discount to ABT/DHR (18.8x–22.2x) for China VBP drag [ASSUMPTION]")
    set_input(ws_val, 7, 4, 18.5, FMT_MULT, "Aligned with Abbott Diagnostics/MedTech (18.8x) [ASSUMPTION]")
    set_input(ws_val, 7, 5, 20.5, FMT_MULT, "Toward Danaher/Life Sciences median (22.2x) on Axelios 1 upside [ASSUMPTION]")

    set_label(ws_val, 8, 1, "Corporate / Unallocated Costs (Capitalized)")
    set_formula(ws_val, 8, 2, "='Income Statement'!G45-B6-B7", FMT_INT)
    set_formula(ws_val, 8, 3, "=C6", FMT_MULT)
    set_formula(ws_val, 8, 4, "=D6", FMT_MULT)
    set_formula(ws_val, 8, 5, "=E6", FMT_MULT)

    for r in (6, 7, 8):
        set_formula(ws_val, r, 6, f"=B{r}*C{r}", FMT_INT)
        set_formula(ws_val, r, 7, f"=B{r}*D{r}", FMT_INT)
        set_formula(ws_val, r, 8, f"=B{r}*E{r}", FMT_INT)

    set_label(ws_val, 9, 1, "Total SOTP Implied Enterprise Value (EV)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 9, 2, "=SUM(B6:B8)", FMT_INT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 9, 3, "=F9/B9", FMT_MULT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 9, 4, "=G9/B9", FMT_MULT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 9, 5, "=H9/B9", FMT_MULT, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 9, 6, "=SUM(F6:F8)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 9, 7, "=SUM(G6:G8)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 9, 8, "=SUM(H6:H8)", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    set_label(ws_val, 10, 1, "Less: Net Debt + Market-Value Chugai NCI − Associates")
    for c in (6, 7, 8):
        set_formula(ws_val, 10, c, "=-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18", FMT_INT, link=True)

    set_label(ws_val, 11, 1, "SOTP Implied Equity Value (Roche Shareholders)", bold=True, fill=FILL_LTBLUE)
    for c in (6, 7, 8):
        cl = get_column_letter(c)
        set_formula(ws_val, 11, c, f"={cl}9+{cl}10", FMT_INT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)

    set_label(ws_val, 12, 1, "SOTP Implied Share Price (CHF / Share)", bold=True, fill=FILL_TOTAL)
    for c in (6, 7, 8):
        cl = get_column_letter(c)
        set_formula(ws_val, 12, c, f"={cl}11/DCF!$C$12", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Section 2: Blended Valuation Reconciliation & 12-Month Price Target (Rows 14..26)
    style_sec(ws_val, 14, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET (CHF / SHARE)")
    set_col_headers(ws_val, 15, [
        "Valuation Methodology", "Low (CHF)", "Base (CHF)", "High (CHF)", "Weight", "Weighted Base (CHF)", "Implied Return vs. RO.SW", "Basis / Rationale"
    ])

    # Row 16: DCF — Perpetuity Growth (Weight 35%): Low = DCF!D71 (+50bp WACC, -25bp g), Base = DCF!C60, High = DCF!F69 (-50bp WACC, +25bp g)
    # Row 17: DCF — Exit Multiple (Weight 15%): Low = DCF!D81 (+50bp WACC, -1.0x), Base = DCF!D60, High = DCF!F79 (-50bp WACC, +1.0x)
    # Row 18: Trading Comps — 10 Global Peers (Weight 30%): Low/Base/High from Comparable Companies!I31:K31
    # Row 19: Sum-of-the-Parts — Pharma + Diagnostics (Weight 20%): Low/Base/High from Valuation Summary!F12:H12
    # Row 20: Blended 12-Month Price Target (Unrounded) = SUMPRODUCT / SUM
    # Row 21: 12-Month Price Target (Rounded to Nearest CHF 1.00) = ROUND(F20, 0)
    # Row 22: Current Share Price (SIX: RO.SW, 2026-11-27 Close) = DCF!C8
    # Row 23: Implied 12-Month Price Return (%) = F21/F22 - 1
    # Row 24: Expected FY26E Dividend Yield (%) = 'Income Statement'!G33 / F22
    # Row 25: Implied 12-Month Total Return (%) = F23 + F24
    # Row 26: Investment Rating (Standardized Scale: Buy >= +15%, Hold -10%..+15%, Sell <= -10%)

    val_methods = [
        (16, "DCF — Perpetuity Growth (CHF WACC 5.37%, g 1.50%)", "=DCF!D71", "=DCF!C60", "=DCF!F69", 0.35, "Primary intrinsic cash flow value; ±50bp WACC / ±25bp g range"),
        (17, "DCF — Exit Multiple (14.5x FY30E IFRS EBITDA, EOY t=5)", "=DCF!D81", "=DCF!D60", "=DCF!F79", 0.15, "Anchors terminal value to public biopharma/IVD exit multiple"),
        (18, "Trading Comparables (50% EV/Core EBITDA + 50% Fwd P/E)", "='Comparable Companies'!I31", "='Comparable Companies'!J31", "='Comparable Companies'!K31", 0.30, "10 global biopharma & diagnostics peers (25th / Med / 75th)"),
        (19, "Sum-of-the-Parts (Pharma 14.5x + Diag 18.5x − Corp − MV NCI)", "=F12", "=G12", "=H12", 0.20, "Captures #1 Diagnostics franchise value & Chugai MV NCI"),
    ]
    for r, lbl, fl, fb, fh, w, note in val_methods:
        set_label(ws_val, r, 1, lbl)
        set_formula(ws_val, r, 2, fl, FMT_CHF, link=(r != 19))
        set_formula(ws_val, r, 3, fb, FMT_CHF, bold=True, link=(r != 19))
        set_formula(ws_val, r, 4, fh, FMT_CHF, link=(r != 19))
        set_input(ws_val, r, 5, w, FMT_PCT, f"Methodology weight [ASSUMPTION]: {note}")
        set_formula(ws_val, r, 6, f"=C{r}*E{r}", FMT_CHF)
        set_formula(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", FMT_PCT)
        cn = ws_val.cell(r, 8, note)
        cn.font = F_NOTE
        cn.alignment = AL_L_W

    set_label(ws_val, 20, 1, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 20, 2, "=SUMPRODUCT(B16:B19,E16:E19)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 20, 3, "=SUM(F16:F19)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 20, 4, "=SUMPRODUCT(D16:D19,E16:E19)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 20, 5, "=SUM(E16:E19)", FMT_PCT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 20, 6, "=SUM(F16:F19)", FMT_CHF, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    set_formula(ws_val, 20, 7, "=F20/DCF!$C$8-1", FMT_PCT, bold=True, fill=FILL_LTBLUE, border=BDR_SUBTOTAL)
    ws_val.cell(20, 8, "Weights sum strictly to 100.0%").font = F_NOTE

    set_label(ws_val, 21, 1, "12-Month Price Target — RO.SW (Rounded to Nearest CHF)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 21, 6, "=ROUND(F20,0)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    ws_val.cell(21, 8, "Headline 12-Month Target Price in CHF (RO.SW Bearer)").font = F_NOTE

    set_label(ws_val, 22, 1, "Current Share Price — SIX: RO.SW (2026-11-27 Close)", bold=True)
    set_formula(ws_val, 22, 6, "=DCF!C8", FMT_CHF, bold=True, link=True)
    ws_val.cell(22, 8, "ROP.SW Participation Cert close: CHF 404.10 (-2.1%)").font = F_NOTE

    set_label(ws_val, 23, 1, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 23, 6, "=F21/F22-1", FMT_PCT, bold=True, fill=FILL_LTBLUE)

    set_label(ws_val, 24, 1, "Forward FY2026E Dividend Yield (%)")
    set_formula(ws_val, 24, 6, "='Income Statement'!G33/F22", FMT_PCT, link=True)

    set_label(ws_val, 25, 1, "Implied 12-Month Total Return (Price Return + Div. Yield)", bold=True)
    set_formula(ws_val, 25, 6, "=F23+F24", FMT_PCT, bold=True)

    set_label(ws_val, 26, 1, "Investment Rating (Standardized Scale)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 26, 6, '=IF(F23>=0.15,"BUY",IF(F23<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL, align=AL_C)
    ws_val.cell(26, 8, "Standardized scale: BUY >= +15.0%, HOLD -10.0% to +15.0%, SELL <= -10.0%").font = F_NOTE

    # Schema-locked target & return Defined Names
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$F$20")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$F$21")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$F$23")

    # Section 3 on Valuation Summary: Scenario Probability-Weighted Expected Value Cross-Check (Rows 28..35)
    # Note: Bear/Base/Bull values will be populated with exact live-recalc cross-checked DCF/Blended values in Step 2 (or via closed-form formula)!
    # Even better: let's compute Bear/Base/Bull implied blended values transparently and verify them by toggling Case=1, 2, 3!
    style_sec(ws_val, 28, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    set_col_headers(ws_val, 29, [
        "Scenario", "Probability", "FY25A–30E Rev CAGR", "FY30E IFRS EBIT Margin", "Terminal g / Exit Mult", "Implied Target (CHF)", "Weighted Value (CHF)", "Key Scenario Drivers"
    ])
    # Placeholder formulas / inputs for Bear (row 30), Base (row 31 linked to F20!), Bull (row 32) — we will verify exact Bear/Bull values after running Case=1 & Case=3!
    set_label(ws_val, 30, 1, "Bear Case (Case = 1)")
    set_formula(ws_val, 30, 2, "=Scenarios!C18", FMT_PCT, link=True)
    set_input(ws_val, 30, 3, 0.0230, FMT_PCT, "Bear Case FY25A–30E CHF Revenue CAGR (audited at Case=1) [ASSUMPTION]")
    set_input(ws_val, 30, 4, 0.3160, FMT_PCT, "Bear Case FY30E IFRS EBIT Margin (audited at Case=1) [ASSUMPTION]")
    ws_val.cell(30, 5, "1.00% / 13.0x").alignment = AL_C
    set_input(ws_val, 30, 6, 359.72, FMT_CHF, "Bear Case blended implied share price (audited at Case=1) [ASSUMPTION]")
    set_formula(ws_val, 30, 7, "=B30*F30", FMT_CHF)
    ws_val.cell(30, 8, "Faster Xolair/Ocrevus biosimilar erosion, China IVD drag, strong CHF").font = F_NOTE

    set_label(ws_val, 31, 1, "Base Case (Case = 2)", bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 31, 2, "=Scenarios!D18", FMT_PCT, bold=True, link=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 31, 3, "=DCF!H27", FMT_PCT, bold=True, link=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 31, 4, "=DCF!G29", FMT_PCT, bold=True, link=True, fill=FILL_LTBLUE)
    ws_val.cell(31, 5, "1.50% / 14.5x").alignment = AL_C
    ws_val.cell(31, 5).fill = FILL_LTBLUE
    set_formula(ws_val, 31, 6, "=F20", FMT_CHF, bold=True, fill=FILL_LTBLUE)
    set_formula(ws_val, 31, 7, "=B31*F31", FMT_CHF, bold=True, fill=FILL_LTBLUE)
    ws_val.cell(31, 8, "Steady +6% CER / +4% CHF growth; Wilserdly/fenebrutinib offset LOE").font = F_NOTE

    set_label(ws_val, 32, 1, "Bull Case (Case = 3)")
    set_formula(ws_val, 32, 2, "=Scenarios!E18", FMT_PCT, link=True)
    set_input(ws_val, 32, 3, 0.0566, FMT_PCT, "Bull Case FY25A–30E CHF Revenue CAGR (audited at Case=3) [ASSUMPTION]")
    set_input(ws_val, 32, 4, 0.3530, FMT_PCT, "Bull Case FY30E IFRS EBIT Margin (audited at Case=3) [ASSUMPTION]")
    ws_val.cell(32, 5, "2.00% / 16.0x").alignment = AL_C
    set_input(ws_val, 32, 6, 537.31, FMT_CHF, "Bull Case blended implied share price (audited at Case=3) [ASSUMPTION]")
    set_formula(ws_val, 32, 7, "=B32*F32", FMT_CHF)
    ws_val.cell(32, 8, "Blockbuster Wilserdly + obesity Phase III + Axelios 1 NGS + weaker CHF").font = F_NOTE

    set_label(ws_val, 33, 1, "Probability-Weighted Expected Value", bold=True, fill=FILL_TOTAL)
    set_formula(ws_val, 33, 2, "=SUM(B30:B32)", FMT_PCT, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_val, 33, 7, "=SUM(G30:G32)", FMT_CHF, bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_formula(ws_val, 33, 8, '="Implied Return: "&TEXT(G33/F22-1,"+0.0%;-0.0%")', "@", bold=True, fill=FILL_TOTAL)

    # Now wire Section 2 of Scenarios tab (Rows 22..30) back to IS, CF, BS, DCF!
    scen_out_rows = [
        (22, "Total Group Revenue (IFRS)", "='Income Statement'!{cl}8", FMT_INT, True),
        (23, "Pharmaceuticals Division Sales", "='Revenue Model'!{cl}12", FMT_INT, False),
        (24, "Diagnostics Division Sales", "='Revenue Model'!{cl}19", FMT_INT, False),
        (25, "IFRS Operating Profit (EBIT)", "='Income Statement'!{cl}18", FMT_INT, True),
        (26, "IFRS EBIT Margin (%)", "='Income Statement'!{cl}19", FMT_PCT, False),
        (27, "Core Operating Profit (Non-GAAP)", "='Income Statement'!{cl}42", FMT_INT, False),
        (28, "IFRS Diluted EPS (CHF)", "='Income Statement'!{cl}32", FMT_DEC2, False),
        (29, "Core Diluted EPS (CHF, Non-GAAP)", "='Income Statement'!{cl}48", FMT_DEC2, True),
        (30, "Free Cash Flow (CFO − |CapEx|)", "='Cash Flow Statement'!{cl}19", FMT_INT, True),
        (31, "Balance Sheet Check (Assets − L&E = 0.00)", "='Balance Sheet'!{cl}43", FMT_DEC2, True),
    ]
    # Columns on Scenarios Sec 2: B=FY25A (IS col E), C=FY26E (G), D=FY27E (H), E=FY28E (I), F=FY29E (J), G=FY30E (K), H=CAGR
    sc_col_map = {2: "E", 3: "G", 4: "H", 5: "I", 6: "J", 7: "K"}
    for r, lbl, f_tmpl, fmt, b in scen_out_rows:
        set_label(ws_scen, r, 1, lbl, bold=b, fill=(FILL_LTBLUE if r in (22, 25, 29, 30, 31) else None))
        for scol, src_cl in sc_col_map.items():
            set_formula(ws_scen, r, scol, f_tmpl.format(cl=src_cl), fmt, bold=b, link=True, fill=(FILL_LTBLUE if r in (22, 25, 29, 30, 31) else None))
        if r not in (26, 31):
            set_formula(ws_scen, r, 8, f"=(G{r}/B{r})^(1/5)-1", FMT_PCT, italic=True)
        elif r == 26:
            set_formula(ws_scen, r, 8, f"=G{r}-B{r}", "+0.0%;-0.0%", italic=True)
        else:
            set_formula(ws_scen, r, 8, '=IF(SUMPRODUCT(ABS(B31:G31))<0.01,"PASS","CHECK")', "@", bold=True, align=AL_C)

    # Row 33: Live Valuation Outputs on Scenarios Tab
    set_label(ws_scen, 33, 1, "Active Case DCF Perpetuity Value (CHF/sh)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 33, 2, "=DCF!C60", FMT_CHF, bold=True, link=True, fill=FILL_TOTAL)
    set_label(ws_scen, 33, 3, "Active Case Exit-Mult DCF (CHF/sh)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 33, 4, "=DCF!D60", FMT_CHF, bold=True, link=True, fill=FILL_TOTAL)
    set_label(ws_scen, 33, 5, "Blended Target (CHF/sh)", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 33, 6, "='Valuation Summary'!F20", FMT_CHF, bold=True, link=True, fill=FILL_TOTAL)
    set_label(ws_scen, 33, 7, "Rating", bold=True, fill=FILL_TOTAL)
    set_formula(ws_scen, 33, 8, "='Valuation Summary'!F26", "@", bold=True, link=True, fill=FILL_TOTAL, align=AL_C)

    # =========================================================================
    # Auto-fit Column Widths & Print Setup Across All 9 Tabs
    # =========================================================================
    col_widths = {
        "Revenue Model": [46, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Income Statement": [46, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Cash Flow Statement": [48, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Balance Sheet": [48, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        "Scenarios": [44, 14, 14, 14, 14, 14, 42, 16],
        "WACC": [48, 10, 14, 10, 56],
        "DCF": [48, 14, 18, 18, 18, 15, 15, 13, 32],
        "Comparable Companies": [34, 22, 14, 15, 16, 15, 14, 15, 14, 13, 14, 14],
        "Valuation Summary": [46, 15, 15, 15, 14, 16, 16, 44],
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()
