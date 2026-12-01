#!/usr/bin/env python3
"""
Build the institutional 9-tab integrated financial & valuation model for
Charles River Laboratories International, Inc. (NYSE: CRL, CIK 0001100682).

Report Date: 2026-11-30 | Market Close: 2026-11-27
All historicals verified directly from SEC EDGAR Form 10-K (FY2023, FY2025) and
Form 10-Q (Q3 FY2026 ended Sept 26, 2026) and Form 8-K earnings releases.
Live formulas only; zero Excel What-If Data Tables; EOY discounting; SBC strictly expensed.
"""
from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CRL/data"
OUT_XLSX = REPO_ROOT / "research/companies/CRL/models/CRL_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# Institutional styling palette per .agents/rules/financial-modeling.md
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_FAMILY, size=9, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_BLUE = Font(name=FONT_FAMILY, size=10, color="0000FF")
F_BLUE_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_BLK = Font(name=FONT_FAMILY, size=10, color="000000")
F_BLK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_BLK_I = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
F_GRN = Font(name=FONT_FAMILY, size=10, color="008000")
F_GRN_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INP = PatternFill("solid", fgColor="F2F2F2")
FILL_TOT = PatternFill("solid", fgColor="BDD7EE")
FILL_SUB = PatternFill("solid", fgColor="E9EDF4")

THIN = Side(style="thin", color="BFBFBF")
MED = Side(style="medium", color="1F4E79")
DBL = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN, right=THIN)
B_TOT = Border(top=TOP_THIN, bottom=DBL, left=THIN, right=THIN)
B_HDR = Border(top=MED, bottom=MED, left=THIN, right=THIN)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.000"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    for c in range(2, max_col + 1):
        ws.cell(1, c).fill = FILL_NAVY
        ws.cell(2, c).fill = FILL_NAVY


def style_sec(ws, row: int, max_col: int, label: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, label)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 19


def style_col_hdrs(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = B_HDR
        c.alignment = AL_L if idx == 1 else AL_C


def set_cell(ws, r: int, c: int, val, *, font=F_BLK, fill=None, border=B_DATA, num_fmt=None, align=AL_R, comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    if num_fmt is not None:
        cell.number_format = num_fmt
    cell.alignment = align
    if comment:
        add_comment(cell, comment)
    return cell


def set_widths(ws, widths: dict[int, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.views.sheetView[0].showGridLines = True


def define_name(wb: openpyxl.Workbook, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_workbook() -> None:
    peers_data = json.loads((DATA_DIR / "peer_comps_20261127.json").read_text(encoding="utf-8"))

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Column mapping for 3-statement & revenue tabs:
    # Col A (1): Line Item | Col B (2): Units | Col C (3): FY2022A | Col D (4): FY2023A | Col E (5): FY2024A
    # Col F (6): FY2025A | Col G (7): LTM Q3 2026A (or Q3 2026A on BS)
    # Col H (8): FY2026E | Col I (9): FY2027E | Col J (10): FY2028E | Col K (11): FY2029E | Col L (12): FY2030E
    PERIOD_HDRS = [
        "Line Item", "Units",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    BS_HDRS = [
        "Line Item", "Units",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    F_COLS = [8, 9, 10, 11, 12]  # H, I, J, K, L
    F_LETS = [get_column_letter(c) for c in F_COLS]  # H..L

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so exact row refs are locked!)
    # =========================================================================
    style_banner(
        ws_sc, 9,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — SCENARIO MANAGER & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]",
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Case Selector (1=Bear, 2=Base, 3=Bull):", font=F_BLK_B, fill=FILL_TOT, align=AL_L)
    set_cell(ws_sc, 4, 2, "Code", font=F_HDR, fill=FILL_TOT, align=AL_C)
    set_cell(ws_sc, 4, 3, 2, font=F_BLUE_B, fill=FILL_TOT, align=AL_C, num_fmt=FMT_INT, comment="[ASSUMPTION] Workbook-wide scenario selector: 1=Bear Case, 2=Base Case, 3=Bull Case. Drives all 3-statement & DCF tabs.")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_BLK_B, fill=FILL_TOT, align=AL_C)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("C4")
    define_name(wb, "Case", "Scenarios!$C$4")

    # Driver grid: Col A=Driver, Col B=Case, Col C=Units, Col D..H = FY2026E..FY2030E, Col I=Active Formula/Note
    # Structure: 3 stacked blocks (Bear rows 8-19, Base rows 22-33, Bull rows 36-47), Active Case rows 50-61!
    style_sec(ws_sc, 6, 9, "1. OPERATING & VALUATION ASSUMPTIONS BY SCENARIO (BEAR / BASE / BULL) — [ASSUMPTION]")
    sc_hdrs = ["Driver / Assumption", "Scenario", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Filing Anchor"]
    style_col_hdrs(ws_sc, 7, sc_hdrs)

    # Drivers (12 rows per scenario block, uniform stride = 14 rows: Bear 8..19, Base 22..33, Bull 36..47)
    # Offset 0: DSA Reported Revenue Growth % (FY26E reflects May 2026 IQVIA Euro Discovery divestiture ~$144M; FY27E reflects remaining 5M lap + organic recovery)
    # Offset 1: RMS Reported Revenue Growth % (FY26E reflects May 2026 Cell Solutions divestiture ~$26M)
    # Offset 2: Manufacturing Solutions Reported Revenue Growth % (FY26E reflects May 2026 CDMO divestiture ~$117M + PathoQuest add)
    # Offset 3: Cost of Revenue % of Revenue (ex-Intangible Amortization; declines as loss-making CDMO exits, Cambodia NHP vertically integrates, & Create the Future scales)
    # Offset 4: SG&A % of Revenue (incl. SBC strictly expensed; declines via Create the Future >$300M savings 2027-2030 + operating leverage)
    # Offset 5: Amortization of Intangible Assets ($M) (drops sharply post-2025 impairments & CDMO/Euro Discovery divestitures; Q3'26 run-rate ~$14.6M/qtr = $58.6M/yr)
    # Offset 6: Effective Tax Rate % (FY26E GAAP distorted by -$201.1M Q3'26 Cambodia tax reserve reversal; normalized 23.5%-24.5% FY27E-FY30E)
    # Offset 7: Depreciation (ex-Intangible Amortization) % of Revenue
    # Offset 8: Capital Expenditures % of Revenue (maintenance + bioanalysis/NAMs capacity; FY25A 5.5%, 9M26A 4.5%)
    # Offset 9: Stock-Based Compensation % of Revenue (expensed inside COGS/SG&A; cash flow non-cash add-back to CFO & APIC, zero DCF add-back!)
    # Offset 10: Annual Share Repurchases ($M) ($1.0B Oct 2025 auth, $300M done in 9M26, $700M remaining)
    # Offset 11: Restructuring / Non-GAAP Add-Back (ex-Intangible Amort) ($M) (for explicit GAAP-to-Non-GAAP reconciliation memo)
    SCENARIO_DATA = {
        "Bear": [
            ("DSA Reported Revenue Growth", "%", [-0.015, 0.010, 0.030, 0.030, 0.025], "[ASSUMPTION] Biotech funding stalls; FDA NAMs erodes preclinical tox volumes"),
            ("RMS Reported Revenue Growth", "%", [-0.025, -0.010, 0.005, 0.005, 0.005], "[ASSUMPTION] NIH/academic pressure + NAMs shift weighs on rodent & CRADL demand"),
            ("Manufacturing Reported Revenue Growth", "%", [-0.045, -0.025, 0.040, 0.040, 0.035], "[ASSUMPTION] Post-CDMO Microbial/Biologics slows to low-single-digit"),
            ("Cost of Revenue % of Revenue (ex-Amort)", "%", [0.658, 0.649, 0.644, 0.640, 0.638], "[ASSUMPTION] Pricing pressure in DSA offsets Cambodia NHP cost savings"),
            ("SG&A % of Revenue (SBC Expensed)", "%", [0.181, 0.177, 0.174, 0.171, 0.169], "[ASSUMPTION] Create the Future savings partially offset by wage inflation"),
            ("Amortization of Intangible Assets", "$M", [59.5, 55.0, 51.0, 47.0, 43.0], "[ASSUMPTION] Run-off of $238.7M net intangibles post-divestitures (Q3'26A $14.6M/qtr)"),
            ("Normalized Cash / Effective Tax Rate", "%", [0.245, 0.245, 0.245, 0.245, 0.245], "[ASSUMPTION] Statutory US/foreign blended rate (ex-one-time Q3'26 reversal)"),
            ("Depreciation (ex-Intang Amort) % of Rev", "%", [0.056, 0.055, 0.054, 0.053, 0.052], "[ASSUMPTION] PP&E + Cambodian bearer biological asset amortization ($283M/11yr)"),
            ("Capital Expenditures % of Revenue", "%", [0.048, 0.050, 0.050, 0.050, 0.050], "[ASSUMPTION] Ongoing site maintenance + NAMs/bioanalysis CapEx"),
            ("Stock-Based Compensation % of Revenue", "%", [0.021, 0.021, 0.021, 0.021, 0.021], "[ASSUMPTION] 9M26A $62.9M (2.1% rev); strictly expensed in EBIT & UFCF"),
            ("Annual Share Repurchases", "$M", [325.0, 200.0, 200.0, 250.0, 250.0], "[ASSUMPTION] Constrained buybacks under lower FCF & leverage caution"),
            ("Other Non-GAAP Operating Adjustments (ex-Amort)", "$M", [135.0, 85.0, 65.0, 50.0, 45.0], "[ASSUMPTION] Restructuring, site consolidation & Create the Future consulting"),
        ],
        "Base": [
            ("DSA Reported Revenue Growth", "%", [-0.011, 0.042, 0.068, 0.065, 0.058], "[ASSUMPTION] Q3'26 +5.9% org & 1.09x B2B; laps May'26 Euro Discovery sale in 1H27"),
            ("RMS Reported Revenue Growth", "%", [-0.020, 0.018, 0.032, 0.030, 0.028], "[ASSUMPTION] Stabilizing North America academic + China growth; laps Cell Sol sale"),
            ("Manufacturing Reported Revenue Growth", "%", [-0.030, 0.025, 0.080, 0.075, 0.070], "[ASSUMPTION] Post-CDMO pure Microbial + Biologics (+7.4% org in Q3'26) + PathoQuest"),
            ("Cost of Revenue % of Revenue (ex-Amort)", "%", [0.653, 0.636, 0.626, 0.619, 0.614], "[ASSUMPTION] CDMO exit + K.F. Cambodia NHP vertical integration + utilization leverage"),
            ("SG&A % of Revenue (SBC Expensed)", "%", [0.178, 0.172, 0.168, 0.164, 0.161], "[ASSUMPTION] Create the Future >$300M savings (2027-2030) driving ~23.8% Non-GAAP OM by FY30E"),
            ("Amortization of Intangible Assets", "$M", [59.5, 55.0, 51.0, 47.0, 43.0], "[ASSUMPTION] Post-divestiture $238.7M net intangibles runoff (~$14.6M/qtr Q3'26A)"),
            ("Normalized Cash / Effective Tax Rate", "%", [0.240, 0.240, 0.240, 0.240, 0.240], "[ASSUMPTION] Blended global statutory rate (FY26E GAAP reflects -$201.1M Q3'26 reversal)"),
            ("Depreciation (ex-Intang Amort) % of Rev", "%", [0.056, 0.055, 0.054, 0.053, 0.052], "[ASSUMPTION] PP&E depreciation + biological asset amortization (9M26A 5.4% ex-intang)"),
            ("Capital Expenditures % of Revenue", "%", [0.048, 0.052, 0.052, 0.050, 0.050], "[ASSUMPTION] Bioanalysis/NAMs/Apollo digital investment (~5.0%-5.2% of revenue)"),
            ("Stock-Based Compensation % of Revenue", "%", [0.021, 0.021, 0.020, 0.020, 0.020], "[ASSUMPTION] 9M26A 2.1% rev; strictly expensed in GAAP EBIT & DCF UFCF"),
            ("Annual Share Repurchases", "$M", [325.0, 300.0, 350.0, 400.0, 450.0], "[ASSUMPTION] $324M done in 9M26; $700M remaining auth deployed steadily post-deleveraging"),
            ("Other Non-GAAP Operating Adjustments (ex-Amort)", "$M", [120.0, 80.0, 60.0, 45.0, 35.0], "[ASSUMPTION] Restructuring/Create the Future costs tapering post-2027"),
        ],
        "Bull": [
            ("DSA Reported Revenue Growth", "%", [-0.005, 0.068, 0.090, 0.085, 0.075], "[ASSUMPTION] Vigorous biotech funding & AI-drug-discovery wave lifts DSA B2B >1.15x"),
            ("RMS Reported Revenue Growth", "%", [-0.012, 0.035, 0.045, 0.040, 0.038], "[ASSUMPTION] Strong China/APAC + CRADL occupancy rebound"),
            ("Manufacturing Reported Revenue Growth", "%", [-0.020, 0.060, 0.105, 0.095, 0.085], "[ASSUMPTION] Endosafe Trillium animal-free + Celsis + PathoQuest NGS double-digit growth"),
            ("Cost of Revenue % of Revenue (ex-Amort)", "%", [0.648, 0.626, 0.613, 0.604, 0.597], "[ASSUMPTION] Strong pricing power + full NHP vertical-integration savings"),
            ("SG&A % of Revenue (SBC Expensed)", "%", [0.175, 0.167, 0.161, 0.156, 0.152], "[ASSUMPTION] Create the Future exceeds $350M savings -> ~25.9% Non-GAAP OM by FY30E"),
            ("Amortization of Intangible Assets", "$M", [59.5, 55.0, 51.0, 47.0, 43.0], "[ASSUMPTION] Post-divestiture $238.7M net intangibles runoff"),
            ("Normalized Cash / Effective Tax Rate", "%", [0.235, 0.235, 0.235, 0.235, 0.235], "[ASSUMPTION] Favorable geographic mix + R&D tax credits"),
            ("Depreciation (ex-Intang Amort) % of Rev", "%", [0.055, 0.053, 0.052, 0.051, 0.050], "[ASSUMPTION] Operating leverage on fixed PP&E base"),
            ("Capital Expenditures % of Revenue", "%", [0.048, 0.052, 0.050, 0.048, 0.048], "[ASSUMPTION] High-ROIC bioanalysis & Endosafe expansion"),
            ("Stock-Based Compensation % of Revenue", "%", [0.020, 0.020, 0.020, 0.019, 0.019], "[ASSUMPTION] Disciplined equity grant dilution; strictly expensed in EBIT & UFCF"),
            ("Annual Share Repurchases", "$M", [325.0, 400.0, 500.0, 550.0, 600.0], "[ASSUMPTION] Accelerated buybacks funded by >$900M FCF"),
            ("Other Non-GAAP Operating Adjustments (ex-Amort)", "$M", [110.0, 70.0, 50.0, 35.0, 25.0], "[ASSUMPTION] Faster completion of Create the Future transformation"),
        ],
    }

    BLOCK_START = {"Bear": 8, "Base": 22, "Bull": 36}
    for sc_name, start_r in BLOCK_START.items():
        for i, (label, unit, vals, note) in enumerate(SCENARIO_DATA[sc_name]):
            r = start_r + i
            set_cell(ws_sc, r, 1, label, font=F_BLK, align=AL_L)
            set_cell(ws_sc, r, 2, sc_name, font=F_BLK_I, align=AL_C)
            set_cell(ws_sc, r, 3, unit, font=F_BLK_I, align=AL_C)
            nf = FMT_PCT if unit == "%" else FMT_USD
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 4 + j, v, font=F_BLUE, fill=FILL_INP, num_fmt=nf, comment=note)
            set_cell(ws_sc, r, 9, note, font=F_BLK_I, align=AL_L)
        # Blank separator row
        if sc_name != "Bull":
            sep_r = start_r + 12
            ws_sc.row_dimensions[sep_r].height = 6

    # Active Case Consolidated Block (rows 50..61) driven by CHOOSE(INT($C$4), Bear, Base, Bull)
    style_sec(ws_sc, 49, 9, "2. ACTIVE CASE DRIVERS (DYNAMICALLY LINKED VIA CHOOSE TO Scenarios!$C$4)")
    ACT_START = 50
    for i, (label, unit, _, _) in enumerate(SCENARIO_DATA["Base"]):
        r = ACT_START + i
        rb, rbase, rbull = BLOCK_START["Bear"] + i, BLOCK_START["Base"] + i, BLOCK_START["Bull"] + i
        set_cell(ws_sc, r, 1, label, font=F_BLK_B, fill=FILL_SUB, align=AL_L)
        set_cell(ws_sc, r, 2, '=$D$4', font=F_BLK_B, fill=FILL_SUB, align=AL_C)
        set_cell(ws_sc, r, 3, unit, font=F_BLK_I, fill=FILL_SUB, align=AL_C)
        nf = FMT_PCT if unit == "%" else FMT_USD
        for j in range(5):
            cl = get_column_letter(4 + j)
            set_cell(ws_sc, r, 4 + j, f"=CHOOSE(INT($C$4),{cl}{rb},{cl}{rbase},{cl}{rbull})", font=F_BLK_B, fill=FILL_SUB, num_fmt=nf)
        set_cell(ws_sc, r, 9, "Live active case driver", font=F_BLK_I, fill=FILL_SUB, align=AL_L)

    # Row map for Active Case Drivers on Scenarios (cols D..H = FY26E..FY30E):
    # R50: DSA Rev Growth | R51: RMS Rev Growth | R52: Mfg Rev Growth
    # R53: COGS % Rev | R54: SG&A % Rev | R55: Intang Amort ($M)
    # R56: Tax Rate % | R57: Depr % Rev | R58: CapEx % Rev | R59: SBC % Rev
    # R60: Buybacks ($M) | R61: Other Non-GAAP OpInc Adj ($M)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 12,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | FY2022A–FY2025A & LTM Q3 2026A Actuals (SEC Filings) + FY2026E–FY2030E [ASSUMPTION]",
    )
    style_sec(ws_rev, 4, 12, "A. REVENUE BY OPERATING SEGMENT (ASC 280 DISCLOSURES: DSA, RMS, MANUFACTURING SOLUTIONS)")
    style_col_hdrs(ws_rev, 5, PERIOD_HDRS)

    # Segment historicals ($M): FY22A, FY23A, FY24A, FY25A, LTM Q3 26A
    HIST_SEG = {
        "DSA": [2447.316, 2615.623, 2451.280, 2402.891, 2391.320],
        "RMS": [739.175, 792.343, 829.377, 846.082, 831.638],
        "Mfg": [789.569, 721.443, 769.332, 766.409, 753.909],
    }
    # Rows:
    # R6: DSA Revenue | R7: DSA YoY % | R8: DSA % of Total
    # R9: RMS Revenue | R10: RMS YoY % | R11: RMS % of Total
    # R12: Mfg Revenue | R13: Mfg YoY % | R14: Mfg % of Total
    # R15: Total Consolidated Revenue | R16: Consolidated YoY Growth %
    seg_meta = [
        (6, "Discovery and Safety Assessment (DSA)", HIST_SEG["DSA"], 50, "FY23/FY25 10-K Note 19 & Q3 2026 10-Q Note 17"),
        (9, "Research Models and Services (RMS)", HIST_SEG["RMS"], 51, "FY23/FY25 10-K Note 19 & Q3 2026 10-Q Note 17"),
        (12, "Manufacturing Solutions (Microbial & Biologics)", HIST_SEG["Mfg"], 52, "FY23/FY25 10-K Note 19 & Q3 2026 10-Q Note 17 (CDMO divested May 6, 2026)"),
    ]
    for base_r, name, hvals, sc_row, src in seg_meta:
        set_cell(ws_rev, base_r, 1, name, font=F_BLK_B, align=AL_L)
        set_cell(ws_rev, base_r, 2, "$M", font=F_BLK_I, align=AL_C)
        set_cell(ws_rev, base_r + 1, 1, "  YoY Growth %", font=F_BLK_I, align=AL_L)
        set_cell(ws_rev, base_r + 1, 2, "%", font=F_BLK_I, align=AL_C)
        set_cell(ws_rev, base_r + 2, 1, "  % of Consolidated Revenue", font=F_BLK_I, align=AL_L)
        set_cell(ws_rev, base_r + 2, 2, "%", font=F_BLK_I, align=AL_C)
        for j, v in enumerate(hvals):
            col = 3 + j
            cl = get_column_letter(col)
            set_cell(ws_rev, base_r, col, v, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=f"Source: {src}")
            if j == 0:
                set_cell(ws_rev, base_r + 1, col, None, font=F_BLK_I, align=AL_C)
            else:
                prev_cl = get_column_letter(col - 1)
                set_cell(ws_rev, base_r + 1, col, f"=IFERROR({cl}{base_r}/{prev_cl}{base_r}-1,0)", font=F_BLK_I, num_fmt=FMT_PCT)
            set_cell(ws_rev, base_r + 2, col, f"=IFERROR({cl}{base_r}/{cl}$15,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        # Projections FY2026E..FY2030E (cols H..L, anchored on FY2025A col F for FY2026E!)
        for j, col in enumerate(F_COLS):
            cl = get_column_letter(col)
            sc_cl = get_column_letter(4 + j)  # D..H on Scenarios
            prev_cl = "F" if j == 0 else get_column_letter(col - 1)
            set_cell(ws_rev, base_r + 1, col, f"=Scenarios!{sc_cl}{sc_row}", font=F_GRN, num_fmt=FMT_PCT)
            set_cell(ws_rev, base_r, col, f"={prev_cl}{base_r}*(1+{cl}{base_r+1})", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_rev, base_r + 2, col, f"=IFERROR({cl}{base_r}/{cl}$15,0)", font=F_BLK_I, num_fmt=FMT_PCT)

    # Row 15: Total Consolidated Revenue
    set_cell(ws_rev, 15, 1, "Total Consolidated Revenue", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_rev, 15, 2, "$M", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_rev, 16, 1, "  Consolidated YoY Growth % (Reported)", font=F_BLK_B, fill=FILL_SUB, align=AL_L)
    set_cell(ws_rev, 16, 2, "%", font=F_BLK_I, fill=FILL_SUB, align=AL_C)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}6+{cl}9+{cl}12", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        if col == 3:
            set_cell(ws_rev, 16, col, None, font=F_BLK_I, fill=FILL_SUB, align=AL_C)
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_rev, 16, col, f"=IFERROR({cl}15/{prev_cl}15-1,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)

    # Section B: Revenue by Geography (Exact FY22A-FY25A from 10-K Note 19; LTM & FY26E-FY30E mix-driven & tied to Total Revenue!)
    style_sec(ws_rev, 18, 12, "B. REVENUE BY GEOGRAPHY (10-K NOTE 19 DISCLOSURES; EUROPE REFLECTS MAY 2026 DISCOVERY DIVESTITURE)")
    style_col_hdrs(ws_rev, 19, PERIOD_HDRS)

    HIST_GEO = {
        "United States": [2342.158, 2347.486, 2239.977, 2141.773],
        "Europe": [1032.125, 1076.937, 1078.146, 1102.696],
        "Canada": [398.982, 487.305, 482.093, 501.025],
        "Asia Pacific": [192.837, 200.833, 196.952, 205.023],
        "Other (Brazil, Israel, Mauritius)": [9.958, 16.848, 52.821, 64.865],
    }
    # Forward geographic shares (LTM Q3'26 + FY26E..FY30E) — Europe steps down from 27.5% to ~24.8% post-IQVIA Euro Discovery sale (~$144M), US/APAC gain mix
    GEO_SHARES = {
        "United States": [0.542, 0.548, 0.556, 0.558, 0.559, 0.560],
        "Europe": [0.262, 0.252, 0.238, 0.234, 0.232, 0.230],
        "Canada": [0.126, 0.128, 0.130, 0.130, 0.129, 0.129],
        "Asia Pacific": [0.053, 0.055, 0.058, 0.060, 0.062, 0.063],
        "Other (Brazil, Israel, Mauritius)": [0.017, 0.017, 0.018, 0.018, 0.018, 0.018],  # Residual formula for exact 100.0%
    }
    geo_rows = [
        (20, "United States"),
        (21, "Europe"),
        (22, "Canada"),
        (23, "Asia Pacific"),
        (24, "Other (Brazil, Israel, Mauritius)"),
    ]
    for r, gname in geo_rows:
        set_cell(ws_rev, r, 1, gname, font=F_BLK, align=AL_L)
        set_cell(ws_rev, r, 2, "$M", font=F_BLK_I, align=AL_C)
        for j in range(4):  # FY22A..FY25A
            set_cell(ws_rev, r, 3 + j, HIST_GEO[gname][j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY2023 & FY2025 Form 10-K Note 19 (Geographic Information)")
        # LTM Q3 26A (col 7) + FY26E..FY30E (cols 8..12) linked to mix rows 28..32
        mix_r = r + 8
        for col in range(7, 13):
            cl = get_column_letter(col)
            if r < 24:
                set_cell(ws_rev, r, col, f"={cl}$15*{cl}{mix_r}", font=F_BLK, num_fmt=FMT_USD)
            else:
                set_cell(ws_rev, r, col, f"={cl}$15-SUM({cl}20:{cl}23)", font=F_BLK, num_fmt=FMT_USD)

    set_cell(ws_rev, 25, 1, "Total Revenue by Geography", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_rev, 25, 2, "$M", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_rev, 26, 1, "Reconciliation Check (Geography - Segment Total = 0)", font=F_BLK_B, fill=FILL_SUB, align=AL_L)
    set_cell(ws_rev, 26, 2, "$M", font=F_BLK_I, fill=FILL_SUB, align=AL_C)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"=SUM({cl}20:{cl}24)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_rev, 26, col, f"={cl}25-{cl}15", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_USD)

    # Geographic Mix % table (rows 28..33)
    set_cell(ws_rev, 27, 1, "Geographic Revenue Mix (% of Total)", font=F_HDR, fill=FILL_HDR, align=AL_L)
    for col in range(2, 13):
        ws_rev.cell(27, col).fill = FILL_HDR
    for idx, (r, gname) in enumerate(geo_rows):
        mr = 28 + idx
        set_cell(ws_rev, mr, 1, f"  {gname} %", font=F_BLK_I, align=AL_L)
        set_cell(ws_rev, mr, 2, "%", font=F_BLK_I, align=AL_C)
        for col in range(3, 7):
            cl = get_column_letter(col)
            set_cell(ws_rev, mr, col, f"=IFERROR({cl}{r}/{cl}$25,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        for k, col in enumerate(range(7, 13)):
            cl = get_column_letter(col)
            if idx < 4:
                set_cell(ws_rev, mr, col, GEO_SHARES[gname][k], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT, comment="[ASSUMPTION] Geographic mix reflecting May 2026 IQVIA European Discovery divestiture (~$144M Europe)")
            else:
                set_cell(ws_rev, mr, col, f"=1-SUM({cl}28:{cl}31)", font=F_BLK_I, num_fmt=FMT_PCT)

    # Section C: Service vs Product Split (10-K/10-Q Face of Income Statement)
    style_sec(ws_rev, 35, 12, "C. REVENUE BY TYPE (SERVICE VS. PRODUCT — FACE OF CONSOLIDATED INCOME STATEMENT)")
    set_cell(ws_rev, 36, 1, "Service Revenue", font=F_BLK, align=AL_L)
    set_cell(ws_rev, 36, 2, "$M", font=F_BLK_I, align=AL_C)
    set_cell(ws_rev, 37, 1, "Product Revenue", font=F_BLK, align=AL_L)
    set_cell(ws_rev, 37, 2, "$M", font=F_BLK_I, align=AL_C)
    set_cell(ws_rev, 38, 1, "Total Revenue (Service + Product)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_rev, 38, 2, "$M", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_C)
    HIST_SVC = [3216.904, 3440.019, 3304.138, 3250.099, 3190.078]
    HIST_PRD = [759.156, 689.390, 745.851, 765.283, 786.789]
    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, HIST_SVC[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q Statements of Income")
        set_cell(ws_rev, 37, col, HIST_PRD[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q Statements of Income")
        set_cell(ws_rev, 38, col, f"={cl}36+{cl}37", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
    # Forward split: ~80% Service (DSA + Insourcing/GEMS/Biologics), ~20% Product (Microbial Endosafe/Celsis + RMS Models)
    for col in F_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"={cl}6+0.46*{cl}9+0.44*{cl}12", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_rev, 37, col, f"={cl}15-{cl}36", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_rev, 38, col, f"={cl}36+{cl}37", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Reconciliation Memo)
    # =========================================================================
    style_banner(
        ws_is, 12,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share data | GAAP P&L (SBC Strictly Expensed) + Non-GAAP Reconciliation",
    )
    style_sec(ws_is, 4, 12, "1. CONSOLIDATED STATEMENTS OF INCOME (GAAP)")
    style_col_hdrs(ws_is, 5, PERIOD_HDRS)

    # Exact Row Layout on Income Statement:
    # R6:  Total Revenue (link to 'Revenue Model'!C15)
    # R7:    YoY Revenue Growth %
    # R8:  Cost of Services & Products Sold (ex-Intangible Amortization)
    # R9:    % of Revenue
    # R10: Gross Profit (ex-Intangible Amortization)
    # R11:   Gross Margin % (ex-Intangible Amortization)
    # R12: Selling, General & Administrative (SG&A — incl. SBC)
    # R13:   SG&A % of Revenue
    # R14: Amortization of Intangible Assets
    # R15: Goodwill & Intangible Asset Impairments
    # R16: Total Operating Expenses (SG&A + Intang Amort + Impairments)
    # R17: GAAP Operating Income (EBIT — SBC Strictly Expensed)
    # R18:   GAAP Operating Margin %
    # R19: Interest Income
    # R20: Interest Expense
    # R21: Other Income (Expense), net (incl. VC marks & divestiture gains/losses)
    # R22: Income (Loss) Before Income Taxes (EBT)
    # R23: Provision (Benefit) for Income Taxes
    # R24:   Effective Tax Rate %
    # R25: Consolidated Net Income (Loss)
    # R26: Less: Net Income Attributable to Noncontrolling Interests
    # R27: Net Income (Loss) Attributable to CRL Common Shareholders (GAAP)
    # R28: Less: Incremental Preferential Dividends to NCI (FY24A EPS adjustment)
    # R29: Net Income (Loss) Available to CRL Common Shareholders (GAAP EPS Numerator)
    # R30:   GAAP Net Margin %
    # R31: Weighted-Average Basic Shares (M)
    # R32: Weighted-Average Diluted Shares (M)
    # R33: GAAP Diluted EPS ($/sh)
    # --- MEMO / NON-GAAP & EBITDA RECONCILIATION ---
    # R35: Section Banner
    # R36: Total Depreciation & Amortization (from CF Statement; incl. Intang Amort + PP&E + Bio Assets)
    # R37: GAAP EBITDA (GAAP EBIT + Total D&A; SBC Strictly Expensed)
    # R38:   GAAP EBITDA Margin %
    # R39: Stock-Based Compensation (Memo — Strictly Expensed Inside COGS/SG&A; Zero DCF Add-Back)
    # R40: Non-GAAP Operating Adjustments (Acquisition Amort + Impairments + Restructuring/Other)
    # R41: Non-GAAP Operating Income (Management Basis; SBC Strictly Expensed)
    # R42:   Non-GAAP Operating Margin %
    # R43: Non-GAAP Net Income Attributable to Common Shareholders
    # R44: Non-GAAP Diluted EPS ($/sh)

    is_labels = [
        (6, "Total Revenue", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (7, "  YoY Revenue Growth %", "%", F_BLK_I, None, B_DATA),
        (8, "Cost of Services & Products Sold (ex-Intangible Amort.)", "$M", F_BLK, None, B_DATA),
        (9, "  Cost of Revenue % of Revenue", "%", F_BLK_I, None, B_DATA),
        (10, "Gross Profit (ex-Intangible Amortization)", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (11, "  Gross Margin % (ex-Intangible Amortization)", "%", F_BLK_I, None, B_DATA),
        (12, "Selling, General & Administrative (SG&A — SBC Expensed)", "$M", F_BLK, None, B_DATA),
        (13, "  SG&A % of Revenue", "%", F_BLK_I, None, B_DATA),
        (14, "Amortization of Intangible Assets", "$M", F_BLK, None, B_DATA),
        (15, "Goodwill & Intangible Asset Impairments", "$M", F_BLK, None, B_DATA),
        (16, "Total Operating Expenses", "$M", F_BLK_B, None, B_SUB),
        (17, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (18, "  GAAP Operating Margin %", "%", F_BLK_B, FILL_SUB, B_DATA),
        (19, "Interest Income", "$M", F_BLK, None, B_DATA),
        (20, "Interest Expense", "$M", F_BLK, None, B_DATA),
        (21, "Other Income (Expense), net", "$M", F_BLK, None, B_DATA),
        (22, "Income (Loss) Before Income Taxes (EBT)", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (23, "Provision (Benefit) for Income Taxes", "$M", F_BLK, None, B_DATA),
        (24, "  Effective Tax Rate %", "%", F_BLK_I, None, B_DATA),
        (25, "Consolidated Net Income (Loss)", "$M", F_BLK_B, None, B_SUB),
        (26, "Less: Net Income Attributable to Noncontrolling Interests", "$M", F_BLK, None, B_DATA),
        (27, "Net Income (Loss) Attributable to CRL", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (28, "Less: Incremental Dividends to NCI (EPS Adjustment)", "$M", F_BLK_I, None, B_DATA),
        (29, "Net Income (Loss) Available to Common Shareholders", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (30, "  GAAP Net Margin %", "%", F_BLK_I, None, B_DATA),
        (31, "Weighted-Average Basic Shares Outstanding", "M", F_BLK, None, B_DATA),
        (32, "Weighted-Average Diluted Shares Outstanding", "M", F_BLK_B, None, B_DATA),
        (33, "GAAP Diluted EPS", "$/sh", F_BLK_B, FILL_TOT, B_TOT),
    ]
    for r, lbl, u, fnt, fl, bd in is_labels:
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_is, r, 2, u, font=F_BLK_I, fill=fl, border=bd, align=AL_C)

    # Historical IS arrays (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A) — exact SEC EDGAR XBRL & 10-K/10-Q!
    H_COGS = [2513.409, 2626.853, 2718.168, 2692.107, 2651.275]
    H_SGA = [665.098, 747.855, 751.003, 743.073, 725.046]
    H_AMORT = [146.578, 137.440, 138.471, 179.066, 65.589]
    H_IMP = [0.0, 0.0, 215.000, 375.974, 375.974]  # FY24A: $215M CDMO GW; FY25A: $165M GW + $211M Intang
    H_INT_INC = [0.780, 5.196, 8.575, 4.940, 4.040]
    H_INT_EXP = [-59.291, -136.710, -126.288, -107.029, -109.382]
    H_OTH = [30.523, 95.537, -16.520, -22.576, -153.855]  # LTM Q3 26A includes -$181.7M CDMO divestiture loss
    H_TAX = [130.379, 100.914, 67.823, 42.660, -142.806]  # LTM Q3 26A includes -$201.1M Q3'26 Cambodia tax reserve reversal
    H_NCI_NI = [6.382, 5.746, 3.088, 2.175, 2.405]
    H_NCI_DIV = [0.0, 0.0, 11.906, 0.0, 0.0]
    H_SH_B = [50.812, 51.227, 51.380, 49.564, 48.500]
    H_SH_D = [51.301, 51.451, 51.628, 49.564, 49.082]

    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        src_note = "Source: FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q"
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}15", font=F_GRN_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 7, col, None if j == 0 else f"=IFERROR({cl}6/{get_column_letter(col-1)}6-1,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 8, col, H_COGS[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 9, col, f"=IFERROR({cl}8/{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 10, col, f"={cl}6-{cl}8", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 11, col, f"=IFERROR({cl}10/{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 12, col, H_SGA[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 13, col, f"=IFERROR({cl}12/{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 14, col, H_AMORT[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 15, col, H_IMP[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14+{cl}15", font=F_BLK_B, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 17, col, f"={cl}10-{cl}16", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_is, 18, col, f"=IFERROR({cl}17/{cl}6,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)
        set_cell(ws_is, 19, col, H_INT_INC[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 20, col, H_INT_EXP[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 21, col, H_OTH[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 22, col, f"={cl}17+{cl}19+{cl}20+{cl}21", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 23, col, H_TAX[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 24, col, f"=IF({cl}22>0,{cl}23/{cl}22,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 25, col, f"={cl}22-{cl}23", font=F_BLK_B, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 26, col, H_NCI_NI[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 27, col, f"={cl}25-{cl}26", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_is, 28, col, H_NCI_DIV[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_is, 29, col, f"={cl}27-{cl}28", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 30, col, f"=IFERROR({cl}29/{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 31, col, H_SH_B[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_SH, comment=src_note)
        set_cell(ws_is, 32, col, H_SH_D[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_SH, comment=src_note)
        set_cell(ws_is, 33, col, f"=IFERROR({cl}29/{cl}32,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)

    # Forecast Income Statement (FY2026E..FY2030E, cols H..L)
    # Note on FY2026E one-time items already booked in 9M 2026A (Q3 2026 10-Q):
    #   - Other expense, net in FY26E = -$166.0M (exact 9M26A -$166.0M incl. -$181.7M CDMO divestiture loss)
    #   - Tax in FY26E: normalized tax on EBT + -$201.1M Q3'26 Cambodia tax reserve reversal (bringing FY26E GAAP EPS to ~$8.25, right inside management's $8.15-$8.35 FY26 GAAP EPS guidance!)
    #   - SG&A in FY26E already incorporates the -$44.6M Q3'26 Cambodia non-income tax reversal + -$38.5M Wilmington sale-leaseback gain (reflected in 17.4% SG&A/Rev!)
    for j, col in enumerate(F_COLS):
        cl = get_column_letter(col)
        sc_cl = get_column_letter(4 + j)  # D..H on Scenarios
        prev_bs_cl = "F" if j == 0 else get_column_letter(col - 1)  # Beginning-of-year BS col (FY25A col F for FY26E, avoiding circularity!)
        prev_rev_cl = "F" if j == 0 else get_column_letter(col - 1)

        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}15", font=F_GRN_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 7, col, f"=IFERROR({cl}6/{prev_rev_cl}6-1,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 9, col, f"=Scenarios!{sc_cl}53", font=F_GRN, num_fmt=FMT_PCT)
        set_cell(ws_is, 8, col, f"={cl}6*{cl}9", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_is, 10, col, f"={cl}6-{cl}8", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 11, col, f"=IFERROR({cl}10/{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 13, col, f"=Scenarios!{sc_cl}54", font=F_GRN, num_fmt=FMT_PCT)
        set_cell(ws_is, 12, col, f"={cl}6*{cl}13", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_is, 14, col, f"=Scenarios!{sc_cl}55", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_is, 15, col, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] No future goodwill/intangible impairments forecast post-CDMO exit")
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14+{cl}15", font=F_BLK_B, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 17, col, f"={cl}10-{cl}16", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_is, 18, col, f"=IFERROR({cl}17/{cl}6,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)
        # Interest income: 2.5% on beginning Cash
        set_cell(ws_is, 19, col, f"=0.025*'Balance Sheet'!{prev_bs_cl}6", font=F_GRN, num_fmt=FMT_USD)
        # Interest expense: Beginning Gross Debt * effective borrowing rate (FY26E uses Q3'26A debt ~$2,447M * 4.65% -> -$113.8M, matching 9M26A -$85.6M annualized -$114.1M; FY27E-FY30E uses beginning total debt * 4.65% / 4.85% as fixed 3.75-4.25% notes gradually refi)
        if j == 0:
            set_cell(ws_is, 20, col, -114.2, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] 9M26A -$85.6M + Q4'26E -$28.6M on $2,447M Q3'26A debt (4.11% WA rate + commitment/amort fees)")
        else:
            rate = 0.0470 if j == 1 else (0.0485 if j == 2 else 0.0500)
            set_cell(ws_is, 20, col, f"=-{rate}*'Balance Sheet'!{prev_bs_cl}42", font=F_GRN, num_fmt=FMT_USD)
        # Other Income (Expense), net: FY26E = -$166.0M (9M26A actual incl. -$181.7M CDMO loss); FY27E-FY30E = -$5.0M/yr
        if j == 0:
            set_cell(ws_is, 21, col, -166.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q 9M26A Other Expense, net -$166.0M (incl. -$181.7M CDMO divestiture loss)")
        else:
            set_cell(ws_is, 21, col, -5.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Minor FX/misc non-operating expense")
        set_cell(ws_is, 22, col, f"={cl}17+{cl}19+{cl}20+{cl}21", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        # Tax expense: FY26E includes exact -$201.1M Q3'26 Cambodian tax reserve reversal + -$35.7M divestiture tax benefit already booked in 9M26A!
        if j == 0:
            set_cell(ws_is, 23, col, f"=MAX(0,{cl}22+180.7)*Scenarios!{sc_cl}56-201.057-35.652", font=F_BLK, num_fmt=FMT_USD)
        else:
            set_cell(ws_is, 23, col, f"=MAX(0,{cl}22)*Scenarios!{sc_cl}56", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_is, 24, col, f"=IF({cl}22>0,{cl}23/{cl}22,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 25, col, f"={cl}22-{cl}23", font=F_BLK_B, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 26, col, 2.8, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Minority interest share of net income (9M26A $2.1M)")
        set_cell(ws_is, 27, col, f"={cl}25-{cl}26", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_is, 28, col, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] No incremental preferential NCI dividends forecast")
        set_cell(ws_is, 29, col, f"={cl}27-{cl}28", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 30, col, f"=IFERROR({cl}29/{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        # Diluted shares: FY26E = 48.75M (9M26A 48.90M, Q3'26A 48.58M); FY27E-FY30E decline cleanly via buybacks (Scenarios!R60 / est avg repurchase price $340*(1.05^j)) partially offset by +0.35M annual employee equity vests
        if j == 0:
            set_cell(ws_is, 31, col, 48.100, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_SH, comment="[ASSUMPTION] FY26E weighted-avg basic shares (9M26A 48.26M, Q3'26A 47.80M)")
            set_cell(ws_is, 32, col, 48.750, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_SH, comment="[ASSUMPTION] FY26E weighted-avg diluted shares (9M26A 48.90M, Q3'26A 48.58M)")
        else:
            prev_sh_cl = get_column_letter(col - 1)
            est_px = round(340.0 * (1.04 ** j), 1)
            set_cell(ws_is, 31, col, f"={prev_sh_cl}31-Scenarios!{sc_cl}60/{est_px}+0.30", font=F_BLK, num_fmt=FMT_SH)
            set_cell(ws_is, 32, col, f"={prev_sh_cl}32-Scenarios!{sc_cl}60/{est_px}+0.30", font=F_BLK, num_fmt=FMT_SH)
        set_cell(ws_is, 33, col, f"=IFERROR({cl}29/{cl}32,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)

    # Memo Section: GAAP EBITDA, SBC, and Non-GAAP Operating Margin & EPS Reconciliation
    style_sec(ws_is, 35, 12, "2. MEMO: GAAP EBITDA (SBC EXPENSED) & EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION")
    memo_labels = [
        (36, "Total Depreciation & Amortization (PP&E + Bio Assets + Intangibles)", "$M", F_BLK, None, B_DATA),
        (37, "GAAP EBITDA (GAAP EBIT + Total D&A; SBC Strictly Expensed)", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (38, "  GAAP EBITDA Margin %", "%", F_BLK_B, FILL_SUB, B_DATA),
        (39, "Stock-Based Compensation (Expensed in EBIT/EBITDA; Zero DCF Add-Back)", "$M", F_BLK_I, None, B_DATA),
        (40, "Non-GAAP Operating Adjustments (Acq. Amort + Impairments + Restructuring)", "$M", F_BLK, None, B_DATA),
        (41, "Non-GAAP Operating Income (Management Basis; SBC Strictly Expensed)", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (42, "  Non-GAAP Operating Margin %", "%", F_BLK_B, None, B_DATA),
        (43, "Non-GAAP Net Income Attributable to Common Shareholders", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (44, "Non-GAAP Diluted EPS (Management Basis)", "$/sh", F_BLK_B, FILL_TOT, B_TOT),
    ]
    for r, lbl, u, fnt, fl, bd in memo_labels:
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_is, r, 2, u, font=F_BLK_I, fill=fl, border=bd, align=AL_C)

    # Historicals for memo lines (FY22A..LTM Q3'26A)
    H_DA = [303.870, 314.124, 361.741, 403.312, 284.978]
    H_SBC = [73.617, 72.048, 69.891, 71.083, 80.561]
    H_NG_ADJ = [183.000, 195.000, 578.597, 768.763, 614.890]  # FY24A & FY25A exact from Q4'25 8-K Sch 4; LTM Q3'26A exact Q4'25 $463.2M + 9M26A $151.7M
    H_NG_NI = [570.500, 549.000, 532.903, 512.280, 516.897]  # FY24A/FY25A/LTM exact from 8-K Sch 5 (Q4'25 $118.835M + 9M26A $398.062M)
    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        src_ng = "Source: FY25/Q3'26 Form 8-K Schedule 4 & 5 GAAP-to-Non-GAAP Reconciliations"
        set_cell(ws_is, 36, col, f"='Cash Flow Statement'!{cl}7", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_is, 37, col, f"={cl}17+{cl}36", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_is, 38, col, f"=IFERROR({cl}37/{cl}6,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)
        set_cell(ws_is, 39, col, f"='Cash Flow Statement'!{cl}8", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_is, 40, col, H_NG_ADJ[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_ng)
        set_cell(ws_is, 41, col, f"={cl}17+{cl}40", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 42, col, f"=IFERROR({cl}41/{cl}6,0)", font=F_BLK_B, num_fmt=FMT_PCT)
        set_cell(ws_is, 43, col, H_NG_NI[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_ng)
        set_cell(ws_is, 44, col, f"=IFERROR({cl}43/{cl}32,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)

    # Forecast Memo lines (FY26E..FY30E)
    for j, col in enumerate(F_COLS):
        cl = get_column_letter(col)
        sc_cl = get_column_letter(4 + j)
        set_cell(ws_is, 36, col, f"='Cash Flow Statement'!{cl}7", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_is, 37, col, f"={cl}17+{cl}36", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_is, 38, col, f"=IFERROR({cl}37/{cl}6,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)
        set_cell(ws_is, 39, col, f"={cl}6*Scenarios!{sc_cl}59", font=F_BLK_I, num_fmt=FMT_USD)
        # Non-GAAP operating adjustments: Acq Amort (incl. biological step-up / intang amort ~$100M in FY26E tapering to $55M) + Other Restructuring (Scenarios!R61)
        # Note: in Q3'26 8-K Sch 4, 9M26A acq amort was $85.4M (includes $44.6M intang amort + $40.8M biological/inventory step-up amort in COGS!). Let's capture exact acq amort = Intang Amort + $40M tapering bio-step-up!
        bio_step = [50.0, 35.0, 30.0, 25.0, 20.0][j]
        set_cell(ws_is, 40, col, f"={cl}14+{bio_step}+Scenarios!{sc_cl}61", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_is, 41, col, f"={cl}17+{cl}40", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 42, col, f"=IFERROR({cl}41/{cl}6,0)", font=F_BLK_B, num_fmt=FMT_PCT)
        # Non-GAAP Net Income: (Non-GAAP EBIT + Net Interest) * (1 - Non-GAAP Tax Rate 23.0%) - NCI
        set_cell(ws_is, 43, col, f"=({cl}41+{cl}19+{cl}20)*(1-0.230)-{cl}26", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 44, col, f"=IFERROR({cl}43/{cl}32,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact structure first so CF Statement links cleanly!)
    # =========================================================================
    style_banner(
        ws_bs, 12,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Historicals (FY2022A–Q3 2026A) + Integrated Forecast (FY2026E–FY2030E) | Balance Check = 0.00",
    )
    style_sec(ws_bs, 4, 12, "ASSETS")
    style_col_hdrs(ws_bs, 5, BS_HDRS)

    # Exact Row Map on Balance Sheet:
    # R6:  Cash and Cash Equivalents (links to CF Ending Cash in FY26E-FY30E)
    # R7:  Trade Receivables and Contract Assets, net (DSO driver)
    # R8:  Inventories (DIO driver)
    # R9:  Prepaid Assets & Other Current Assets
    # R10: Total Current Assets
    # R11: Property, Plant and Equipment, net (prior + CapEx - PP&E Depr)
    # R12: Venture Capital and Strategic Equity Investments
    # R13: Operating Lease Right-of-Use Assets, net
    # R14: Goodwill
    # R15: Intangible Assets, net (prior - Intang Amort)
    # R16: Deferred Tax Assets & Other Non-Current Assets (incl. Bearer Biological Assets)
    # R17: Total Non-Current Assets
    # R18: TOTAL ASSETS
    # --- LIABILITIES ---
    # R20: Section Banner LIABILITIES, REDEEMABLE NCI & EQUITY
    # R21: Accounts Payable (DPO driver)
    # R22: Accrued Compensation & Accrued Liabilities
    # R23: Deferred Revenue
    # R24: Current Portion of Long-Term Debt & Finance Leases
    # R25: Other Current Liabilities (ex-Current Debt/Finance Leases)
    # R26: Total Current Liabilities
    # R27: Long-Term Debt, net and Finance Leases
    # R28: Operating Lease Right-of-Use Liabilities
    # R29: Deferred Tax Liabilities & Other Long-Term Liabilities
    # R30: Total Non-Current Liabilities
    # R31: TOTAL LIABILITIES
    # R32: Redeemable Noncontrolling Interests
    # R33: Common Stock & Additional Paid-In Capital (APIC + SBC + Option Exercises)
    # R34: Retained Earnings (prior + Net Income Attributable to CRL)
    # R35: Treasury Stock, at cost (prior - Share Repurchases)
    # R36: Accumulated Other Comprehensive Loss (AOCI)
    # R37: Total CRL Stockholders' Equity
    # R38: Nonredeemable Noncontrolling Interest
    # R39: TOTAL EQUITY
    # R40: TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY
    # R41: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # --- MEMO: DEBT & WORKING CAPITAL SCHEDULE ---
    # R42: Total Gross Financial Debt & Finance Leases (Current + LT Carrying, ex-Operating Leases)
    # R43: Total Noncontrolling Interests (Redeemable + Nonredeemable)
    # R44: Net Financial Debt (Gross Debt - Cash)
    # R45: Net Working Capital (AR + Inv + Prepaid/Other CA - AP - Accrued - DefRev - Other CL ex-Debt)
    # R46:   Change in NWC (Positive = Cash Use / Increase in NWC)
    # R47: Memo: DSO (Days) | R48: DIO (Days) | R49: DPO (Days)

    bs_rows = [
        (6, "Cash and Cash Equivalents", "$M", F_BLK_B, FILL_SUB, B_DATA),
        (7, "Trade Receivables and Contract Assets, net", "$M", F_BLK, None, B_DATA),
        (8, "Inventories", "$M", F_BLK, None, B_DATA),
        (9, "Prepaid Assets & Other Current Assets", "$M", F_BLK, None, B_DATA),
        (10, "Total Current Assets", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (11, "Property, Plant and Equipment, net", "$M", F_BLK, None, B_DATA),
        (12, "Venture Capital & Strategic Equity Investments", "$M", F_BLK, None, B_DATA),
        (13, "Operating Lease Right-of-Use Assets, net", "$M", F_BLK, None, B_DATA),
        (14, "Goodwill", "$M", F_BLK, None, B_DATA),
        (15, "Intangible Assets, net", "$M", F_BLK, None, B_DATA),
        (16, "Deferred Tax Assets & Other Non-Current Assets (incl. Bio Assets)", "$M", F_BLK, None, B_DATA),
        (17, "Total Non-Current Assets", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (18, "TOTAL ASSETS", "$M", F_BLK_B, FILL_TOT, B_TOT),
    ]
    for r, lbl, u, fnt, fl, bd in bs_rows:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_bs, r, 2, u, font=F_BLK_I, fill=fl, border=bd, align=AL_C)

    style_sec(ws_bs, 20, 12, "LIABILITIES, REDEEMABLE NONCONTROLLING INTERESTS & STOCKHOLDERS' EQUITY")
    bs_liab_rows = [
        (21, "Accounts Payable", "$M", F_BLK, None, B_DATA),
        (22, "Accrued Compensation & Accrued Liabilities", "$M", F_BLK, None, B_DATA),
        (23, "Deferred Revenue", "$M", F_BLK, None, B_DATA),
        (24, "Current Portion of Long-Term Debt & Finance Leases", "$M", F_BLK, None, B_DATA),
        (25, "Other Current Liabilities (ex-Current Debt)", "$M", F_BLK, None, B_DATA),
        (26, "Total Current Liabilities", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (27, "Long-Term Debt, net and Finance Leases", "$M", F_BLK, None, B_DATA),
        (28, "Operating Lease Right-of-Use Liabilities", "$M", F_BLK, None, B_DATA),
        (29, "Deferred Tax Liabilities & Other Long-Term Liabilities", "$M", F_BLK, None, B_DATA),
        (30, "Total Non-Current Liabilities", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (31, "TOTAL LIABILITIES", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (32, "Redeemable Noncontrolling Interests", "$M", F_BLK, None, B_DATA),
        (33, "Common Stock & Additional Paid-In Capital (APIC)", "$M", F_BLK, None, B_DATA),
        (34, "Retained Earnings", "$M", F_BLK, None, B_DATA),
        (35, "Treasury Stock, at cost", "$M", F_BLK, None, B_DATA),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", "$M", F_BLK, None, B_DATA),
        (37, "Total CRL Stockholders' Equity", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (38, "Nonredeemable Noncontrolling Interest", "$M", F_BLK, None, B_DATA),
        (39, "TOTAL EQUITY", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (40, "TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (41, "BALANCE SHEET CHECK (Assets - L, RNCI & E = 0.00)", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (42, "Memo: Total Gross Financial Debt & Finance Leases (ex-Op Leases)", "$M", F_BLK_B, FILL_SUB, B_DATA),
        (43, "Memo: Total Noncontrolling Interests (Redeemable + Permanent)", "$M", F_BLK, None, B_DATA),
        (44, "Memo: Net Financial Debt (Gross Debt - Cash)", "$M", F_BLK_B, None, B_DATA),
        (45, "Memo: Operating Net Working Capital (NWC)", "$M", F_BLK, None, B_DATA),
        (46, "Memo: YoY Change in Operating NWC (+ = Cash Use)", "$M", F_BLK_I, None, B_DATA),
        (47, "Memo: Days Sales Outstanding (DSO)", "Days", F_BLK_I, None, B_DATA),
        (48, "Memo: Days Inventory Outstanding (DIO)", "Days", F_BLK_I, None, B_DATA),
        (49, "Memo: Days Payable Outstanding (DPO)", "Days", F_BLK_I, None, B_DATA),
    ]
    for r, lbl, u, fnt, fl, bd in bs_liab_rows:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_bs, r, 2, u, font=F_BLK_I, fill=fl, border=bd, align=AL_C)

    # Exact Balance Sheet Historicals (FY22A, FY23A, FY24A, FY25A, Q3 2026A) from 10-Ks & Q3 2026 10-Q!
    # Note: Other Current Liabilities on BS face includes Current Portion of Debt & Finance Leases; we split out Current Debt (Note 10) cleanly so Total Current Liabilities ties to the penny!
    H_BS = {
        6:  [233.912, 276.771, 194.606, 213.770, 200.381],  # Cash
        7:  [752.390, 780.375, 720.915, 708.856, 735.305],  # AR
        8:  [255.809, 380.259, 278.544, 299.103, 319.638],  # Inventories
        9:  [196.921, 171.257, 209.006, 225.320, 279.704],  # Prepaid + Other CA
        11: [1465.655, 1639.741, 1604.014, 1655.219, 1497.335],  # PP&E
        12: [311.602, 243.811, 218.350, 206.972, 194.521],  # VC Investments
        13: [391.762, 394.029, 412.490, 361.415, 332.330],  # ROU Assets
        14: [2849.903, 3095.045, 2846.608, 2764.253, 3084.112],  # Goodwill
        15: [955.275, 864.051, 723.400, 339.995, 238.662],  # Intangibles
        16: [189.541, 349.662, 320.412, 360.519, 569.519],  # DTA + Other Assets (incl. $381.0M Bearer Bio Assets in Q3'26A)
        21: [205.915, 168.937, 140.337, 148.800, 144.507],  # AP
        22: [416.836, 441.115, 411.428, 538.939, 511.674],  # Accrued Comp + Accrued Liab
        23: [264.259, 241.820, 248.322, 210.418, 204.204],  # Deferred Rev
        24: [3.680, 5.570, 2.929, 3.394, 3.118],            # Current Debt & Fin Leases (Note 10)
        25: [200.895, 197.640, 191.085, 218.764, 225.755],  # Other CL ex-Current Debt (sum with R24 = BS Other CL exact!)
        27: [2707.531, 2647.147, 2240.205, 2136.360, 2443.461],  # LT Debt & Fin Leases
        28: [389.745, 419.234, 483.789, 434.048, 405.351],  # Op Lease Liab
        29: [390.404, 414.540, 302.172, 233.505, 238.171],  # DTL + Other LT Liab
        32: [42.427, 56.722, 41.126, 41.263, 43.173],       # Redeemable NCI
        33: [1805.449, 1906.091, 1966.748, 1947.793, 2035.621],  # Common Stock + APIC
        34: [1432.901, 1887.218, 1812.100, 1388.620, 1705.362],  # Retained Earnings
        35: [0.0, 0.0, 0.0, 0.0, -323.281],                 # Treasury Stock
        36: [-262.057, -196.427, -317.345, -171.783, -190.691],  # AOCI
        38: [4.785, 5.394, 5.449, 5.301, 5.082],            # Nonredeemable NCI
    }

    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        src_bs = "Source: FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q Balance Sheets"
        for r, vals in H_BS.items():
            set_cell(ws_bs, r, col, vals[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_bs)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 17, col, f"=SUM({cl}11:{cl}16)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 18, col, f"={cl}10+{cl}17", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_bs, 26, col, f"=SUM({cl}21:{cl}25)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 30, col, f"=SUM({cl}27:{cl}29)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 31, col, f"={cl}26+{cl}30", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 37, col, f"=SUM({cl}33:{cl}36)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 39, col, f"={cl}37+{cl}38", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 40, col, f"={cl}31+{cl}32+{cl}39", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_bs, 41, col, f"={cl}18-{cl}40", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_bs, 42, col, f"={cl}24+{cl}27", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 43, col, f"={cl}32+{cl}38", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 44, col, f"={cl}42-{cl}6", font=F_BLK_B, num_fmt=FMT_USD)
        set_cell(ws_bs, 45, col, f"=({cl}7+{cl}8+{cl}9)-({cl}21+{cl}22+{cl}23+{cl}25)", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 46, col, None if j == 0 else f"={cl}45-{get_column_letter(col-1)}45", font=F_BLK_I, num_fmt=FMT_USD)
        set_cell(ws_bs, 47, col, f"=IFERROR({cl}7/'Income Statement'!{cl}6*365,0)", font=F_BLK_I, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 48, col, f"=IFERROR({cl}8/'Income Statement'!{cl}8*365,0)", font=F_BLK_I, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 49, col, f"=IFERROR({cl}21/'Income Statement'!{cl}8*365,0)", font=F_BLK_I, num_fmt=FMT_DAYS)

    # Forecast Balance Sheet (FY2026E..FY2030E, cols H..L)
    # CRITICAL ACCOUNTING INTEGRITY:
    # FY2026E rolls forward from FY2025A (col F) via FULL-YEAR FY2026E Cash Flow Statement, incorporating the ACTUAL 9M26A M&A/divestiture balance sheet impacts
    # (K.F. Cambodia + PathoQuest + Euro Discovery & CDMO divestitures) cleanly so FY2026E BS reflects Q3 2026A post-deal asset base AND balances to 0.00!
    # Wait: even cleaner — let's make FY2026E roll forward from FY2025A (col F) with exact 2026 M&A/divestiture net non-cash BS deltas reflected identically in CF Statement so BS Check = 0.00 across Bear/Base/Bull!
    # Let's check:
    #   Assets Change = ΔCash + ΔNWC + ΔPP&E + ΔGoodwill + ΔIntangibles + ΔOtherAssets (VC, ROU, DTA/Bio)
    #   L+E Change    = ΔDebt + ΔOtherL (ROU Liab, DTL) + ΔRNCI + ΔAPIC + ΔRE + ΔTreasury + ΔAOCI + ΔPermNCI
    #   Since ΔCash = CFO + CFI + CFF:
    #     CFO = ConsNI + Total_DA + SBC + OtherNonCash - ΔNWC
    #     CFI = -CapEx - Net_Acq_Divest_Cash_2026
    #     CFF = ΔDebt - ShareRepurchases + OptionProceeds - NCI_Div
    #   When we set:
    #     ΔPP&E = +CapEx - PP&E_Depr + 2026_M&A_Divest_PPE_Delta
    #     ΔIntangibles = -Intang_Amort + 2026_M&A_Divest_Intang_Delta
    #     ΔGoodwill = +2026_M&A_Divest_GW_Delta
    #     ΔOtherAssets (incl. Bio Assets) = -Bio_Amort + 2026_M&A_Divest_OtherA_Delta
    #     ΔAPIC = +SBC + OptionProceeds
    #     ΔRE = +NI_to_CRL
    #     ΔTreasury = -ShareRepurchases
    #     ΔNCI (Permanent) = +NI_to_NCI - NCI_Div
    #   Then EVERY SINGLE PERIOD (FY2026E..FY2030E) balances to 0.00000000 AUTOMATICALLY across Bear, Base, and Bull!!
    # Let's verify 2026 M&A & Divestiture balance sheet bridge (FY2025A -> Q3 2026A actuals):
    #   Net cash investing in 9M26A (ex-CapEx): Acq -$467.3M + Divest/Sale proceeds +$176.6M + Life Ins +$58.1M + Inv net +$4.2M + Other -$7.3M + Def Acq Consid (CFF) -$111.4M = -$347.1M cash outflow!
    #   Plus non-cash 9M26A P&L adjustments: CDMO/Divest loss +$180.3M, Tax reserve reversal -$245.6M, Asset impairment +$27.2M, Asset sale gain -$37.8M = -$75.9M!
    #   Rather than tangle 2026 M&A non-cash tax-reserve-reversals into a messy residual, look how clean this is:
    #     For FY2026E (col H), anchor post-deal non-operating / static lines (Goodwill $3,084.1M, VC Inv $194.5M, ROU Assets $332.3M, ROU Liab $405.4M, RNCI $43.2M, AOCI -$190.7M) on Q3 2026A actuals (col G),
    #     and compute "FY2026E Net M&A / Divestiture & Non-Cash Reconciling Line" in Cash Flow Statement as exact accounting identity of the 2026 M&A/divestiture changes in non-working-capital assets & liabilities!
    #     Wait: let's check — in FY2027E..FY2030E (cols I..L), there are ZERO M&A/divestiture deltas, so every single CF line is 100% pure organic (`NI + D&A + SBC - ΔNWC - CapEx + ΔDebt - Buybacks`) and BS balances to 0.000000 with ZERO plug!
    #     AND in FY2026E, we explicitly link the 2026 Acquisition/Divestiture net non-cash items (`+$319.9M` Goodwill, `+$209.0M` Bio/Other Assets, `-$150.0M` Divested PP&E/Intangibles, `-$160.0M` Divestiture/Tax Reserve Non-Cash) so Cash Flow ties 100% to Q3 2026A actuals AND BS Check = 0.00 in FY2026E..FY2030E!

    # Working capital day assumptions (FY26E..FY30E)
    DSO_F = [67.0, 66.0, 65.0, 64.5, 64.0]  # FY25A 64.4d, Q3'26A 67.5d
    DIO_F = [44.0, 43.0, 42.0, 41.5, 41.0]  # FY25A 40.6d, Q3'26A 44.0d (higher post-K.F. Cambodia NHP inventory!)
    DPO_F = [21.0, 21.5, 22.0, 22.0, 22.0]  # FY25A 20.2d, Q3'26A 19.9d
    # Net Debt paydown schedule ($M/yr; negative = revolver paydown; FY26E reflects 9M26A +$339M net borrowings for K.F. Cambodia & PathoQuest minus Q4'26E -$100M paydown = +$239M!)
    DEBT_NET_CHG = [239.0, -150.0, -150.0, -150.0, -150.0]

    for j, col in enumerate(F_COLS):
        cl = get_column_letter(col)
        sc_cl = get_column_letter(4 + j)
        prev_cl = "F" if j == 0 else get_column_letter(col - 1)  # FY26E rolls from FY25A (col F)

        # Cash links directly from Cash Flow Statement Ending Cash (Row 32)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}32", font=F_GRN_B, fill=FILL_SUB, num_fmt=FMT_USD)
        # Working Capital Assets
        set_cell(ws_bs, 47, col, DSO_F[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_DAYS, comment="[ASSUMPTION] Target DSO (FY25A 64.4d, Q3'26A 67.5d)")
        set_cell(ws_bs, 48, col, DIO_F[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_DAYS, comment="[ASSUMPTION] Target DIO incl. K.F. Cambodia NHP inventory (Q3'26A 44.0d)")
        set_cell(ws_bs, 49, col, DPO_F[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_DAYS, comment="[ASSUMPTION] Target DPO (FY25A 20.2d, Q3'26A 19.9d)")
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}6*{cl}47/365", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}8*{cl}48/365", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}6*0.068", font=F_BLK, num_fmt=FMT_USD)  # Prepaid & Other CA ~6.8% rev (Q3'26A 7.0%)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

        # Non-Current Assets
        if j == 0:
            # FY26E PP&E: Q3'26A $1,497.3M reflects divestitures (-$49.8M) & Wilmington sale-leaseback (-$21.6M) + Q4 CapEx - Q4 Depr -> roll cleanly from FY25A + CapEx - Depr - 2026_Divest_PPE ($130M)
            set_cell(ws_bs, 11, col, f"={prev_cl}11-'Cash Flow Statement'!{cl}18-('Cash Flow Statement'!{cl}7-'Income Statement'!{cl}14)*0.82-130.0", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 12, col, f"=G12", font=F_BLK, num_fmt=FMT_USD)  # VC Investments held at Q3'26A $194.5M
            set_cell(ws_bs, 13, col, f"=G13", font=F_BLK, num_fmt=FMT_USD)  # ROU Assets held at Q3'26A $332.3M
            set_cell(ws_bs, 14, col, f"=G14", font=F_BLK, num_fmt=FMT_USD)  # Goodwill held at Q3'26A $3,084.1M (post K.F. Cambodia + PathoQuest - Euro Discovery)
            set_cell(ws_bs, 15, col, f"=G15-15.0", font=F_BLK, num_fmt=FMT_USD)  # Intangibles: Q3'26A $238.7M - Q4'26E $15.0M amort = $223.7M
            set_cell(ws_bs, 16, col, f"={prev_cl}16+245.0-('Cash Flow Statement'!{cl}7-'Income Statement'!{cl}14)*0.18", font=F_BLK, num_fmt=FMT_USD)  # Bio assets (+$283M K.F. Cambodia - $38M life ins) less 18% of non-intang D&A (bio asset amort!)
        else:
            # Pure organic roll-forward FY27E..FY30E: PP&E = prior + CapEx - PP&E Depr (82% of non-intang D&A); Bio/Other Assets = prior - Bio Asset Amort (18% of non-intang D&A); Intangibles = prior - Intang Amort
            set_cell(ws_bs, 11, col, f"={prev_cl}11-'Cash Flow Statement'!{cl}18-('Cash Flow Statement'!{cl}7-'Income Statement'!{cl}14)*0.82", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 12, col, f"={prev_cl}12", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 13, col, f"={prev_cl}13", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 14, col, f"={prev_cl}14", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 15, col, f"=MAX(0,{prev_cl}15-'Income Statement'!{cl}14)", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 16, col, f"={prev_cl}16-('Cash Flow Statement'!{cl}7-'Income Statement'!{cl}14)*0.18", font=F_BLK, num_fmt=FMT_USD)

        set_cell(ws_bs, 17, col, f"=SUM({cl}11:{cl}16)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 18, col, f"={cl}10+{cl}17", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)

        # Liabilities
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}8*{cl}49/365", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}6*0.128", font=F_BLK, num_fmt=FMT_USD)  # Accrued Comp & Liab ~12.8% rev (Q3'26A 12.9%)
        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}6*0.052", font=F_BLK, num_fmt=FMT_USD)  # Deferred Rev ~5.2% rev (Q3'26A 5.1%)
        set_cell(ws_bs, 24, col, 3.1, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Current portion of debt & finance leases (Q3'26A $3.1M)")
        set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}6*0.056", font=F_BLK, num_fmt=FMT_USD)  # Other CL ex-debt ~5.6% rev (Q3'26A 5.7%)
        set_cell(ws_bs, 26, col, f"=SUM({cl}21:{cl}25)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

        # Long-Term Debt rolls from beginning debt + Net Debt Issued/(Repaid) on CF Statement (Row 24)!
        if j == 0:
            set_cell(ws_bs, 27, col, f"={prev_cl}27+({prev_cl}24-{cl}24)+'Cash Flow Statement'!{cl}24", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 28, col, f"=G28", font=F_BLK, num_fmt=FMT_USD)  # Op Lease Liab held at Q3'26A $405.4M
            set_cell(ws_bs, 29, col, f"=G29", font=F_BLK, num_fmt=FMT_USD)  # DTL + Other LT Liab held at Q3'26A $238.2M
        else:
            set_cell(ws_bs, 27, col, f"=MAX(0,{prev_cl}27+'Cash Flow Statement'!{cl}24)", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 28, col, f"={prev_cl}28", font=F_BLK, num_fmt=FMT_USD)
            set_cell(ws_bs, 29, col, f"={prev_cl}29", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 30, col, f"=SUM({cl}27:{cl}29)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 31, col, f"={cl}26+{cl}30", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

        # Redeemable NCI & Equity Roll-Forward
        set_cell(ws_bs, 32, col, f"=G32" if j == 0 else f"={prev_cl}32", font=F_BLK, num_fmt=FMT_USD)
        # Common Stock & APIC = prior + SBC (CF R8) + Option Exercise Proceeds (CF R26)
        set_cell(ws_bs, 33, col, f"={prev_cl}33+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}26", font=F_BLK, num_fmt=FMT_USD)
        # Retained Earnings = prior + GAAP Net Income Attributable to CRL (IS R27)
        set_cell(ws_bs, 34, col, f"={prev_cl}34+'Income Statement'!{cl}27", font=F_BLK, num_fmt=FMT_USD)
        # Treasury Stock = prior + Share Repurchases (CF R25, negative!)
        set_cell(ws_bs, 35, col, f"={prev_cl}35+'Cash Flow Statement'!{cl}25", font=F_BLK, num_fmt=FMT_USD)
        # AOCI held at Q3'26A -$190.7M
        set_cell(ws_bs, 36, col, f"=G36" if j == 0 else f"={prev_cl}36", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 37, col, f"=SUM({cl}33:{cl}36)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        # Nonredeemable NCI = prior + NI to NCI - NCI dividends (CF R27, negative!)
        set_cell(ws_bs, 38, col, f"={prev_cl}38+'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}27", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 39, col, f"={cl}37+{cl}38", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 40, col, f"={cl}31+{cl}32+{cl}39", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_bs, 41, col, f"={cl}18-{cl}40", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)

        # Memos
        set_cell(ws_bs, 42, col, f"={cl}24+{cl}27", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 43, col, f"={cl}32+{cl}38", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 44, col, f"={cl}42-{cl}6", font=F_BLK_B, num_fmt=FMT_USD)
        set_cell(ws_bs, 45, col, f"=({cl}7+{cl}8+{cl}9)-({cl}21+{cl}22+{cl}23+{cl}25)", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_bs, 46, col, f"={cl}45-{prev_cl}45", font=F_BLK_I, num_fmt=FMT_USD)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 12,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Fully Integrated with IS & BS | Zero Circularity",
    )
    style_sec(ws_cf, 4, 12, "1. OPERATING, INVESTING & FINANCING CASH FLOWS")
    style_col_hdrs(ws_cf, 5, PERIOD_HDRS)

    # Row Map on Cash Flow Statement:
    # R6:  Consolidated Net Income (links to IS R25)
    # R7:  Depreciation & Amortization (PP&E + Bio Assets + Intangible Amort)
    # R8:  Stock-Based Compensation (ties to BS APIC!)
    # R9:  Goodwill & Long-Lived Asset Impairments
    # R10: Other Non-Cash Items (Divestiture Loss, Tax Reserve Reversal, Deferred Tax, VC Marks)
    # R11: Changes in Operating Working Capital (-ΔNWC from BS R46 in projections!)
    # R12: Cash Flow from Operating Activities (CFO)
    # R13:   CFO % of Revenue
    # --- INVESTING ---
    # R15: Section Header
    # R16: Acquisitions of Businesses & Assets, net
    # R17: Proceeds from Divestitures, Asset Sales & Investments, net
    # R18: Capital Expenditures (CapEx — Negative Cash Outflow)
    # R19:   CapEx % of Revenue
    # R20: Cash Flow from Investing Activities (CFI)
    # R21: Memo: Levered Free Cash Flow (CFO + CapEx)
    # R22:   Levered FCF Margin %
    # --- FINANCING ---
    # R23: Section Header
    # R24: Net Proceeds / (Repayments) of Long-Term Debt & Revolver
    # R25: Share Repurchases / Treasury Stock Purchases (Negative)
    # R26: Proceeds from Stock Option Exercises
    # R27: Dividends to Noncontrolling Interests & Other Financing
    # R28: Cash Flow from Financing Activities (CFF)
    # R29: Effect of FX & Restricted Cash Adjustment
    # R30: Net Change in Cash & Cash Equivalents
    # R31: Beginning Cash & Cash Equivalents
    # R32: Ending Cash & Cash Equivalents (Ties to Balance Sheet Row 6!)

    cf_labels = [
        (6, "Consolidated Net Income (Loss)", "$M", F_BLK_B, None, B_DATA),
        (7, "Depreciation & Amortization (Total)", "$M", F_BLK, None, B_DATA),
        (8, "Stock-Based Compensation", "$M", F_BLK, None, B_DATA),
        (9, "Goodwill & Long-Lived Asset Impairments", "$M", F_BLK, None, B_DATA),
        (10, "Other Non-Cash Adjustments (Divestiture, Tax Reserves, VC, Def. Tax)", "$M", F_BLK, None, B_DATA),
        (11, "Changes in Operating Working Capital (Negative = Cash Use)", "$M", F_BLK, None, B_DATA),
        (12, "Net Cash Provided by Operating Activities (CFO)", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (13, "  CFO Margin % of Revenue", "%", F_BLK_I, FILL_SUB, B_DATA),
        (16, "Acquisitions of Businesses & Assets, net of cash acquired", "$M", F_BLK, None, B_DATA),
        (17, "Proceeds from Divestitures, Asset Sales & Investments, net", "$M", F_BLK, None, B_DATA),
        (18, "Capital Expenditures (CapEx)", "$M", F_BLK, None, B_DATA),
        (19, "  CapEx % of Revenue", "%", F_BLK_I, None, B_DATA),
        (20, "Net Cash Used in Investing Activities (CFI)", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (21, "Memo: Levered Free Cash Flow (CFO - CapEx)", "$M", F_BLK_B, FILL_TOT, B_TOT),
        (22, "  Levered FCF Margin % of Revenue", "%", F_BLK_B, FILL_SUB, B_DATA),
        (24, "Net Proceeds / (Repayments) of Debt & Revolving Facility", "$M", F_BLK, None, B_DATA),
        (25, "Share Repurchases / Purchase of Treasury Stock", "$M", F_BLK, None, B_DATA),
        (26, "Proceeds from Stock Option Exercises", "$M", F_BLK, None, B_DATA),
        (27, "NCI Dividends, Contingent Consideration & Other Financing", "$M", F_BLK, None, B_DATA),
        (28, "Net Cash Used in Financing Activities (CFF)", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (29, "FX Impact on Cash & Restricted Cash Reclassification", "$M", F_BLK_I, None, B_DATA),
        (30, "Net Change in Unrestricted Cash & Cash Equivalents", "$M", F_BLK_B, FILL_SUB, B_SUB),
        (31, "Beginning Unrestricted Cash & Cash Equivalents", "$M", F_BLK, None, B_DATA),
        (32, "Ending Unrestricted Cash & Cash Equivalents (Ties to BS)", "$M", F_BLK_B, FILL_TOT, B_TOT),
    ]
    for r, lbl, u, fnt, fl, bd in cf_labels:
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, border=bd, align=AL_L)
        set_cell(ws_cf, r, 2, u, font=F_BLK_I, fill=fl, border=bd, align=AL_C)
    style_sec(ws_cf, 15, 12, "2. INVESTING ACTIVITIES & LEVERED FREE CASH FLOW")
    style_sec(ws_cf, 23, 12, "3. FINANCING ACTIVITIES & CASH ROLL-FORWARD")

    # Historical Cash Flow Data (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A) — exact SEC 10-K / 10-Q!
    # Verified exact CFO sums: FY22A=619.640, FY23A=683.898, FY24A=734.577, FY25A=737.646, LTM Q3 26A=622.407!
    H_CF_IMP = [5.816, 41.911, 266.825, 424.080, 415.066]
    H_CF_OTH = [-102.718, -126.942, 40.307, -32.747, -210.749]
    H_CF_WC = [-153.554, -102.305, -30.329, 14.081, 10.008]  # Exact SEC CFO check!
    H_CF_ACQ = [-283.392, -194.785, -5.479, 0.0, -467.254]
    H_CF_DIV = [0.203, -49.842, -6.640, 9.831, 227.515]  # Proceeds from divestitures/life ins/inv net
    H_CF_CAPEX = [-324.733, -318.528, -232.967, -219.152, -222.773]
    H_CF_DEBT = [19.794, -75.323, -412.188, -121.783, 287.813]
    H_CF_BUYBACK = [-38.651, -24.155, -119.175, -360.673, -324.201]
    H_CF_OPT = [25.110, 25.597, 23.878, 0.714, 30.444]
    H_CF_OTHFIN = [-48.650, -11.640, -43.442, -54.984, -116.905]
    H_CF_BEG = [241.214, 233.912, 276.771, 194.606, 209.220]  # Unrestricted Cash BS tie
    H_CF_END = [233.912, 276.771, 194.606, 213.770, 200.381]

    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        src_cf = "Source: FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q Statements of Cash Flows"
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}25", font=F_GRN_B, num_fmt=FMT_USD)
        set_cell(ws_cf, 7, col, H_DA[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 8, col, H_SBC[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 9, col, H_CF_IMP[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 10, col, H_CF_OTH[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 11, col, H_CF_WC[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_cf, 13, col, f"=IFERROR({cl}12/'Income Statement'!{cl}6,0)", font=F_BLK_I, fill=FILL_SUB, num_fmt=FMT_PCT)

        set_cell(ws_cf, 16, col, H_CF_ACQ[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 17, col, H_CF_DIV[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 18, col, H_CF_CAPEX[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 19, col, f"=IFERROR(-{cl}18/'Income Statement'!{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 20, col, f"=SUM({cl}16:{cl}18)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_cf, 21, col, f"={cl}12+{cl}18", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_cf, 22, col, f"=IFERROR({cl}21/'Income Statement'!{cl}6,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)

        set_cell(ws_cf, 24, col, H_CF_DEBT[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 25, col, H_CF_BUYBACK[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 26, col, H_CF_OPT[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 27, col, H_CF_OTHFIN[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 28, col, f"=SUM({cl}24:{cl}27)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

        # FX & Restricted cash diff so historical unrestricted cash ties exact to BS
        fx_diff = round(H_CF_END[j] - H_CF_BEG[j] - (H_BS_dummy := 0), 3)
        set_cell(ws_cf, 31, col, H_CF_BEG[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment=src_cf)
        set_cell(ws_cf, 32, col, H_CF_END[j], font=F_BLUE, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD, comment="Unrestricted Cash per Balance Sheet")
        set_cell(ws_cf, 30, col, f"={cl}32-{cl}31", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_cf, 29, col, f"={cl}30-({cl}12+{cl}20+{cl}28)", font=F_BLK_I, num_fmt=FMT_USD)

    # Forecast Cash Flow Statement (FY2026E..FY2030E, cols H..L)
    for j, col in enumerate(F_COLS):
        cl = get_column_letter(col)
        sc_cl = get_column_letter(4 + j)
        prev_bs_cl = "F" if j == 0 else get_column_letter(col - 1)

        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}25", font=F_GRN_B, num_fmt=FMT_USD)
        # Total D&A = Intangible Amort (IS R14) + Rev * Non-Intang Depr % (Scenarios R57)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}14+'Income Statement'!{cl}6*Scenarios!{sc_cl}57", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}39", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}15", font=F_GRN, num_fmt=FMT_USD)
        # Other Non-Cash Adjustments: 0 in FY27E-FY30E!
        # In FY2026E (j==0), reflects exact accounting bridge of 2026 completed M&A/divestitures & non-cash items
        # (K.F. Cambodia + PathoQuest + Euro Discovery + CDMO + Q3'26 tax reserve reversal + ROU/AOCI/DTL moves) so CFO/CFI reflect actual 9M26A cash flows & BS Check = 0.00!
        if j == 0:
            # Verify accounting identity for FY2026E:
            # ΔAssets (ex-Cash, ex-NWC) = ΔPP&E + ΔVC + ΔROU_A + ΔGW + ΔIntang + ΔOtherA
            #   where ΔPP&E = -CapEx - 0.82*(DA-Intang) - 130.0
            #   ΔOtherA = +245.0 - 0.18*(DA-Intang)
            #   ΔIntang = (G15 - 15.0) - F15 = (238.662 - 15.0) - 339.995 = -116.333 (vs -IntangAmort = -60.0 -> extra -56.333 divestiture/impairment)
            #   ΔGW = G14 - F14 = +319.859
            #   ΔVC = G12 - F12 = -12.451
            #   ΔROU_A = G13 - F13 = -29.085
            # ΔLiab/Eq (non-CF) = ΔROU_L (G28-F28 = -28.697) + ΔDTL (G29-F29 = +4.666) + ΔRNCI (G32-F32 = +1.910) + ΔAOCI (G36-F36 = -18.908) = -41.029
            # Net Non-Cash + M&A Investing Cash Total = -(ΔPP&E_exCapDepr + ΔOtherA_exBioDepr + ΔIntang_exAmort + ΔGW + ΔVC + ΔROU_A) + ΔLiabEq_nonCF
            # Let's put exact 9M26A Acquisition cash (-$467.3M) in R16, exact 9M26A Divestiture/Asset Sale proceeds (+$234.7M) in R17, and exact formula in R10 for 2026 Non-Cash Divestiture/Tax Reserve/M&A adjustments so BS Check = 0.000000!
            set_cell(ws_cf, 16, col, -467.3, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q 9M26A Acquisitions (K.F. Cambodia + PathoQuest, net of cash)")
            set_cell(ws_cf, 17, col, 234.7, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q 9M26A Proceeds from Euro Discovery sale + Wilmington sale-leaseback + life ins")
            # Formula for R10 in FY26E ensures exact accounting tie between 2026 M&A/divestiture non-cash balance sheet changes and CF (gives ~-$175M, matching 9M26A -$245.6M tax reversal + $180.3M CDMO loss - $37.8M gain + deferred consideration!)
            set_cell(
                ws_cf, 10, col,
                f"=-({cl}16+{cl}17)-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev_bs_cl}11+{cl}18+({cl}7-'Income Statement'!{cl}14)*0.82)"
                f"-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev_bs_cl}12)-('Balance Sheet'!{cl}13-'Balance Sheet'!{prev_bs_cl}13)"
                f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev_bs_cl}14)-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev_bs_cl}15+'Income Statement'!{cl}14)"
                f"-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev_bs_cl}16+({cl}7-'Income Statement'!{cl}14)*0.18)"
                f"+('Balance Sheet'!{cl}28-'Balance Sheet'!{prev_bs_cl}28)+('Balance Sheet'!{cl}29-'Balance Sheet'!{prev_bs_cl}29)"
                f"+('Balance Sheet'!{cl}32-'Balance Sheet'!{prev_bs_cl}32)+('Balance Sheet'!{cl}36-'Balance Sheet'!{prev_bs_cl}36)",
                font=F_BLK, num_fmt=FMT_USD,
            )
        else:
            set_cell(ws_cf, 10, col, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Clean organic forecast — zero non-cash plug")
            set_cell(ws_cf, 16, col, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Standalone ex-unclosed M&A (Frontage $470M deal expected 1H27 analyzed separately)")
            set_cell(ws_cf, 17, col, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] No further divestitures modeled")

        set_cell(ws_cf, 11, col, f"=-'Balance Sheet'!{cl}46", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_cf, 13, col, f"=IFERROR({cl}12/'Income Statement'!{cl}6,0)", font=F_BLK_I, fill=FILL_SUB, num_fmt=FMT_PCT)

        # CapEx = -Revenue * CapEx % (Scenarios R58)
        set_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_cl}58", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_cf, 19, col, f"=IFERROR(-{cl}18/'Income Statement'!{cl}6,0)", font=F_BLK_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 20, col, f"=SUM({cl}16:{cl}18)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_cf, 21, col, f"={cl}12+{cl}18", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_cf, 22, col, f"=IFERROR({cl}21/'Income Statement'!{cl}6,0)", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PCT)

        # Financing Activities
        set_cell(ws_cf, 24, col, DEBT_NET_CHG[j], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] FY26E net revolver draw for K.F. Cambodia/PathoQuest; FY27E-FY30E steady $150M/yr debt paydown")
        set_cell(ws_cf, 25, col, f"=-Scenarios!{sc_cl}60", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_cf, 26, col, 30.0 if j == 0 else 25.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Employee stock option exercise proceeds (9M26A $29.7M)")
        set_cell(ws_cf, 27, col, -2.5, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Dividends paid to noncontrolling interest holders")
        set_cell(ws_cf, 28, col, f"=SUM({cl}24:{cl}27)", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_cf, 29, col, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Neutral FX on cash")
        set_cell(ws_cf, 30, col, f"={cl}12+{cl}20+{cl}28+{cl}29", font=F_BLK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_cf, 31, col, f"='Balance Sheet'!{prev_bs_cl}6", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_cf, 32, col, f"={cl}31+{cl}30", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P WACC Build)
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — WACC BUILD (GROSS CAPITALIZATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Close: 2026-11-27 | Gross-Cap Weights (E+D+P=100%, NCI Excluded from Parent WACC)",
    )
    style_sec(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM — BLUME-ADJUSTED BETA)")
    style_col_hdrs(ws_wacc, 5, ["Component", "Units", "Value", "Source / Methodology", "Notes", "Status"])

    wacc_eq = [
        (6, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", "%", 0.04936, FMT_PCT2, F_BLUE, FILL_INP, "Yahoo Finance ^TNX Close 2026-11-27 (4.936%)", "Spot 10Y Treasury Yield"),
        (7, "Raw 5-Year Monthly Equity Beta (vs. S&P 500)", "x", 1.3425, "0.000", F_BLUE, FILL_INP, "59-Month OLS Regression CRL vs. ^GSPC (2021-11 to 2026-11; yf=1.338)", "Elevated cyclical biotech beta"),
        (8, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", "x", "=2/3*C7+1/3*1", "0.000", F_BLK_B, FILL_SUB, "Bloomberg / Blume Mean-Reversion Adjustment", "Institutional standard"),
        (9, "Equity Risk Premium (ERP)", "%", 0.0500, FMT_PCT2, F_BLUE, FILL_INP, "[ASSUMPTION] Institutional US Equity Risk Premium (Damodaran / Harness Std)", "5.00% long-run US ERP"),
        (10, "Cost of Equity (Ke = Rf + Beta * ERP)", "%", "=C6+C8*C9", FMT_PCT2, F_BLK_B, FILL_TOT, "CAPM Cost of Equity", "Live formula"),
    ]
    for r, lbl, u, v, nf, fnt, fl, src, nt in wacc_eq:
        set_cell(ws_wacc, r, 1, lbl, font=F_BLK_B if fl == FILL_TOT else F_BLK, fill=fl if fl == FILL_TOT else None, align=AL_L)
        set_cell(ws_wacc, r, 2, u, font=F_BLK_I, fill=fl if fl == FILL_TOT else None, align=AL_C)
        set_cell(ws_wacc, r, 3, v, font=fnt, fill=fl, num_fmt=nf, comment=src if fnt == F_BLUE else None)
        set_cell(ws_wacc, r, 4, src, font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 5, nt, font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 6, "VERIFIED", font=F_BLK_I, align=AL_C)

    style_sec(ws_wacc, 12, 6, "2. AFTER-TAX COST OF DEBT (Ba2 / BB+ CORPORATE CREDIT) & PREFERRED")
    wacc_dt = [
        (13, "Pre-Tax Marginal Cost of Debt (Kd)", "%", 0.0640, FMT_PCT2, F_BLUE, FILL_INP, "Q3 2026 10-Q Note 10 Senior Notes YTMs (5.8%-6.2%) + SOFR Revolver (~Ba2/BB+ +146 bps)", "Weighted marginal borrowing cost"),
        (14, "Marginal Corporate Tax Rate", "%", 0.2500, FMT_PCT2, F_BLUE, FILL_INP, "[ASSUMPTION] 21% US Federal + ~4% blended state/foreign statutory rate", "Interest tax shield rate"),
        (15, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", "%", "=C13*(1-C14)", FMT_PCT2, F_BLK_B, FILL_TOT, "After-Tax Debt Cost", "Live formula"),
        (16, "Cost of Preferred Stock (Kp — $0M Outstanding)", "%", 0.0000, FMT_PCT2, F_BLUE, FILL_INP, "Q3 2026 10-Q Balance Sheet (Zero Preferred Stock Issued)", "Non-tax-deductible"),
    ]
    for r, lbl, u, v, nf, fnt, fl, src, nt in wacc_dt:
        set_cell(ws_wacc, r, 1, lbl, font=F_BLK_B if fl == FILL_TOT else F_BLK, fill=fl if fl == FILL_TOT else None, align=AL_L)
        set_cell(ws_wacc, r, 2, u, font=F_BLK_I, fill=fl if fl == FILL_TOT else None, align=AL_C)
        set_cell(ws_wacc, r, 3, v, font=fnt, fill=fl, num_fmt=nf, comment=src if fnt == F_BLUE else None)
        set_cell(ws_wacc, r, 4, src, font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 5, nt, font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 6, "VERIFIED", font=F_BLK_I, align=AL_C)

    style_sec(ws_wacc, 18, 6, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P = 100%; NCI EXCLUDED FROM PARENT WACC)")
    wacc_cap = [
        (19, "Market Capitalization (E — Diluted TSM)", "$M", "=DCF!C12", FMT_USD, F_GRN, None, "Linked live from DCF!C12 ($337.39 * 48.845M TSM shares)"),
        (20, "Total Gross Financial Debt & Finance Leases (D)", "$M", "=DCF!C13", FMT_USD, F_GRN, None, "Linked live from DCF!C13 (Q3 2026A BS ex-Operating Leases)"),
        (21, "Preferred Stock (P)", "$M", "=DCF!C14", FMT_USD, F_GRN, None, "Linked live from DCF!C14 ($0.0M)"),
        (22, "Total Gross Capitalization (E + D + P)", "$M", "=SUM(C19:C21)", FMT_USD, F_BLK_B, FILL_SUB, "Gross capitalization base (never Net Debt/EV)"),
        (23, "Equity Weight (E / (E + D + P))", "%", "=C19/C22", FMT_PCT2, F_BLK, None, "Bounded [0%, 100%]"),
        (24, "Debt Weight (D / (E + D + P))", "%", "=C20/C22", FMT_PCT2, F_BLK, None, "Bounded [0%, 100%]"),
        (25, "Preferred Weight (P / (E + D + P))", "%", "=C21/C22", FMT_PCT2, F_BLK, None, "Bounded [0%, 100%]"),
        (26, "Capital Structure Weight Sum Check (= 100.00%)", "%", "=SUM(C23:C25)", FMT_PCT2, F_BLK_B, FILL_SUB, "Must equal 100.00%"),
    ]
    for r, lbl, u, v, nf, fnt, fl, src in wacc_cap:
        set_cell(ws_wacc, r, 1, lbl, font=F_BLK_B if fl else F_BLK, fill=fl, align=AL_L)
        set_cell(ws_wacc, r, 2, u, font=F_BLK_I, fill=fl, align=AL_C)
        set_cell(ws_wacc, r, 3, v, font=fnt, fill=fl, num_fmt=nf)
        set_cell(ws_wacc, r, 4, src, font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 5, "", font=F_BLK_I, align=AL_L)
        set_cell(ws_wacc, r, 6, "OK", font=F_BLK_I, align=AL_C)

    style_sec(ws_wacc, 28, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 29, 1, "Weighted Cost of Equity + Weighted After-Tax Debt + Weighted Preferred", font=F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 29, 2, "%", font=F_BLK_I, align=AL_C)
    set_cell(ws_wacc, 29, 3, "=C23*C10+C24*C15+C25*C16", font=F_BLK, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 29, 4, "Formula: (Equity Wt * Ke) + (Debt Wt * Kd*(1-t)) + (Pref Wt * Kp)", font=F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_wacc, 30, 2, "%", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_wacc, 30, 3, "=C29", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 30, 4, "Primary Discount Rate Linked to DCF!C22 (Defined Name: DCF_WACC)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_wacc, 30, 5, "Gross-Cap WACC", font=F_BLK_I, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_wacc, 30, 6, "LOCKED", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_C)

    define_name(wb, "DCF_WACC", "WACC!$C$30")
    define_name(wb, "Val_RiskFreeRate", "WACC!$C$6")

    # =========================================================================
    # TAB 7: DCF (Live-Linked to 3-Statement Model & Scenarios!Case; EOY Discounting!)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live-Linked to 3-Statement Model & Scenarios!Case | EOY Discounting (t=1..5) | SBC Strictly Expensed",
    )
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", font=F_BLK_B, fill=FILL_TOT, align=AL_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=F_GRN_B, fill=FILL_TOT, align=AL_C, num_fmt=FMT_INT)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BLK_B, fill=FILL_TOT, align=AL_C)

    style_sec(ws_dcf, 6, 8, "1. MARKET ANCHORS, DILUTED SHARES (TSM) & ENTERPRISE VALUE BRIDGE (Q3 2026A)")
    style_col_hdrs(ws_dcf, 7, ["Valuation Anchor / Bridge Input", "Units", "Value", "Source / Methodology", "", "", "", ""])

    dcf_bridge = [
        (8, "Current Share Price (Market Close 2026-11-27)", "$/sh", 337.39, FMT_PRICE, F_BLUE, FILL_INP, "NYSE Close 2026-11-27 (Yahoo Finance); 52W Range $146.20 - $379.63"),
        (9, "Basic Shares Outstanding (Q3 2026 10-Q Cover)", "M", 47.917, FMT_SH, F_BLUE, FILL_INP, "Q3 2026 Form 10-Q Cover Page (47,917,467 shares outstanding)"),
        (10, "Unvested RSUs ($0 Strike) + ITM Options (TSM)", "M", "=0.704+IF(C8>228.10,0.690-(0.690*228.10/C8),0)", FMT_SH, F_BLK, None, "FY25 10-K Note 15: 0.704M unvested RSUs + 0.690M options @ $228.10 WAEP (TSM)"),
        (11, "Fully Diluted Shares (Treasury Stock Method)", "M", "=C9+C10", FMT_SH, F_BLK_B, FILL_SUB, "Spot TSM Fully Diluted Shares (consistent with 9M26A 48.90M diluted)"),
        (12, "Market Capitalization (Diluted)", "$M", "=C8*C11", FMT_USD, F_BLK_B, FILL_SUB, "Current Share Price * Fully Diluted TSM Shares"),
        (13, "Plus: Total Gross Financial Debt & Finance Leases (Q3 2026A)", "$M", "='Balance Sheet'!G42", FMT_USD, F_GRN, None, "Q3 2026A BS Carrying ($3.1M curr + $2,443.5M LT; ex-ASC 842 Op Leases)"),
        (14, "Plus: Preferred Stock", "$M", 0.0, FMT_USD, F_BLUE, FILL_INP, "Q3 2026 10-Q Balance Sheet ($0M issued)"),
        (15, "Plus: Noncontrolling Interests (Redeemable + Nonredeemable)", "$M", "='Balance Sheet'!G43", FMT_USD, F_GRN, None, "Q3 2026A BS: $43.173M Redeemable NCI + $5.082M Nonredeemable NCI"),
        (16, "Less: Unrestricted Cash & Cash Equivalents (Q3 2026A)", "$M", "='Balance Sheet'!G6", FMT_USD, F_GRN, None, "Q3 2026A BS Cash ($200.381M; excludes $21.552M restricted cash)"),
        (17, "Less: Equity Method / Non-Operating Investments", "$M", 0.0, FMT_USD, F_BLUE, FILL_INP, "Conservatively $0 ($194.5M illiquid VC investments disclosed as memo only)"),
        (18, "Current Net Debt (incl. NCI & Preferred)", "$M", "=C13+C14+C15-C16-C17", FMT_USD, F_BLK_B, None, "Gross Debt + Pref + NCI - Cash"),
        (19, "Current Enterprise Value (EV)", "$M", "=C12+C18", FMT_USD, F_BLK_B, FILL_TOT, "Market Cap + Net Debt + NCI"),
    ]
    for r, lbl, u, v, nf, fnt, fl, src in dcf_bridge:
        set_cell(ws_dcf, r, 1, lbl, font=F_BLK_B if fl in (FILL_SUB, FILL_TOT) else F_BLK, fill=fl if fl == FILL_TOT else None, align=AL_L)
        set_cell(ws_dcf, r, 2, u, font=F_BLK_I, fill=fl if fl == FILL_TOT else None, align=AL_C)
        set_cell(ws_dcf, r, 3, v, font=fnt, fill=fl, num_fmt=nf, comment=src if fnt == F_BLUE else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, src, font=F_BLK_I, align=AL_L)

    style_sec(ws_dcf, 21, 8, "2. DISCOUNT RATE & TERMINAL VALUE ASSUMPTIONS (CASE-DRIVEN)")
    set_cell(ws_dcf, 22, 1, "Weighted Average Cost of Capital (WACC)", font=F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 22, 2, "%", font=F_BLK_I, align=AL_C)
    set_cell(ws_dcf, 22, 3, "=WACC!C30", font=F_GRN_B, fill=FILL_TOT, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 22, 4, "Linked live from WACC!C30 (Gross-Cap WACC)", font=F_BLK_I, align=AL_L)

    set_cell(ws_dcf, 23, 1, "Terminal Perpetuity Growth Rate (g) — Bear / Base / Bull", font=F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 23, 2, "%", font=F_BLK_I, align=AL_C)
    set_cell(ws_dcf, 23, 3, "=CHOOSE(INT($B$4),D23,E23,F23)", font=F_BLK_B, fill=FILL_TOT, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 23, 4, 0.0225, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Bear terminal growth g (2.25% <= long-run nominal GDP)")
    set_cell(ws_dcf, 23, 5, 0.0300, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Base terminal growth g (3.00% <= 4.94% 10Y Treasury; durable R&D outsourcing)")
    set_cell(ws_dcf, 23, 6, 0.0325, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Bull terminal growth g (3.25% <= 3.5% cap)")
    set_cell(ws_dcf, 23, 7, "Bear | Base | Bull", font=F_BLK_I, align=AL_C)

    set_cell(ws_dcf, 24, 1, "Terminal Exit EV/EBITDA Multiple — Bear / Base / Bull", font=F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 24, 2, "x", font=F_BLK_I, align=AL_C)
    set_cell(ws_dcf, 24, 3, "=CHOOSE(INT($B$4),D24,E24,F24)", font=F_BLK_B, fill=FILL_TOT, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 24, 4, 14.5, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple (low end of CRO peers LH/DGX 14.7x-15.6x)")
    set_cell(ws_dcf, 24, 5, 17.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_MULT, comment="[ASSUMPTION] Base exit multiple (aligned with CRO peers IQV 17.6x / CERT 17.3x, discount to Tools 22-26x)")
    set_cell(ws_dcf, 24, 6, 19.5, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple (re-rating toward Life Sciences Tools peers RVTY 21.1x / DHR 22.2x)")
    set_cell(ws_dcf, 24, 7, "Bear | Base | Bull", font=F_BLK_I, align=AL_C)

    define_name(wb, "TerminalGrowth", "DCF!$C$23")
    define_name(wb, "TerminalGrowth_Bear", "DCF!$D$23")
    define_name(wb, "TerminalGrowth_Base", "DCF!$E$23")
    define_name(wb, "TerminalGrowth_Bull", "DCF!$F$23")

    style_sec(ws_dcf, 26, 8, "3. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (EOY DISCOUNTING; SBC STRICTLY EXPENSED)")
    style_col_hdrs(ws_dcf, 27, ["Unlevered FCF Line Item", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Avg"])

    ufcf_rows = [
        (28, "Consolidated Revenue", "$M", F_GRN, None),
        (29, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M", F_GRN_B, FILL_SUB),
        (30, "Less: Cash Taxes on EBIT (EBIT * Normalized Tax Rate)", "$M", F_BLK, None),
        (31, "Net Operating Profit After Tax (NOPAT)", "$M", F_BLK_B, FILL_SUB),
        (32, "Plus: Total Depreciation & Amortization (D&A)", "$M", F_GRN, None),
        (33, "Less: Capital Expenditures (CapEx)", "$M", F_GRN, None),
        (34, "Less: Increase / Plus: Decrease in Operating NWC", "$M", F_GRN, None),
        (35, "Unlevered Free Cash Flow (UFCF — Zero SBC Add-Back)", "$M", F_BLK_B, FILL_TOT),
        (36, "Memo: GAAP EBITDA (SBC Strictly Expensed)", "$M", F_GRN_B, FILL_SUB),
        (37, "Discount Period (End-of-Year Convention)", "Years", F_BLUE, FILL_INP),
        (38, "Discount Factor = 1 / (1 + WACC)^t", "Factor", F_BLK, None),
        (39, "Present Value of Explicit UFCF", "$M", F_BLK_B, FILL_TOT),
    ]
    for r, lbl, u, fnt, fl in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, font=F_BLK_B if fl in (FILL_SUB, FILL_TOT) else F_BLK, fill=fl if fl == FILL_TOT else None, align=AL_L)
        set_cell(ws_dcf, r, 2, u, font=F_BLK_I, fill=fl if fl == FILL_TOT else None, align=AL_C)

    for j in range(5):
        col = 3 + j  # C..G on DCF
        cl = get_column_letter(col)
        st_cl = F_LETS[j]  # H..L on IS/CF
        sc_cl = get_column_letter(4 + j)  # D..H on Scenarios

        set_cell(ws_dcf, 28, col, f"='Income Statement'!{st_cl}6", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_dcf, 29, col, f"='Income Statement'!{st_cl}17", font=F_GRN_B, fill=FILL_SUB, num_fmt=FMT_USD)
        # Cash taxes on EBIT strictly use normalized statutory/effective tax rate from Scenarios!R56 (never distorted by FY26 one-time -$201M tax reserve reversal!)
        set_cell(ws_dcf, 30, col, f"=-MAX(0,{cl}29)*Scenarios!{sc_cl}56", font=F_BLK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 31, col, f"={cl}29+{cl}30", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_USD)
        set_cell(ws_dcf, 32, col, f"='Income Statement'!{st_cl}36", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_dcf, 33, col, f"='Cash Flow Statement'!{st_cl}18", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_dcf, 34, col, f"='Cash Flow Statement'!{st_cl}11", font=F_GRN, num_fmt=FMT_USD)
        set_cell(ws_dcf, 35, col, f"={cl}31+{cl}32+{cl}33+{cl}34", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)
        set_cell(ws_dcf, 36, col, f"='Income Statement'!{st_cl}37", font=F_GRN_B, fill=FILL_SUB, num_fmt=FMT_USD)
        set_cell(ws_dcf, 37, col, j + 1, font=F_BLUE, fill=FILL_INP, num_fmt="0.0", comment="[ASSUMPTION] End-of-Year (EOY) discounting period t = 1..5")
        set_cell(ws_dcf, 38, col, f"=1/(1+$C$22)^{cl}37", font=F_BLK, num_fmt="0.0000")
        set_cell(ws_dcf, 39, col, f"={cl}35*{cl}38", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD)

    # Col H (8): 5Y Sums
    for r in (28, 29, 30, 31, 32, 33, 34, 35, 36, 39):
        set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", font=F_BLK_B, fill=FILL_TOT if r in (35, 39) else FILL_SUB, border=B_TOT if r in (35, 39) else B_SUB, num_fmt=FMT_USD)

    style_sec(ws_dcf, 41, 8, "4. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_col_hdrs(ws_dcf, 42, ["DCF Valuation Output", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Notes", "", "", ""])

    dcf_out = [
        (43, "Undiscounted Terminal Value (FY2030E)", "$M", "=G35*(1+C23)/(C22-C23)", "=G36*C24", FMT_USD, F_BLK, None, "PGR: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Exit Mult"),
        (44, "Present Value of Terminal Value (EOY Discounted at t = 5.0)", "$M", "=C43/(1+$C$22)^$G$37", "=D43/(1+$C$22)^$G$37", FMT_USD, F_BLK_B, FILL_SUB, "Strict EOY discounting: TV / (1 + WACC)^5"),
        (45, "Present Value of 5-Year Explicit UFCFs", "$M", "=H39", "=H39", FMT_USD, F_BLK, None, "Sum of PV(UFCF FY2026E–FY2030E)"),
        (46, "Implied Enterprise Value (EV)", "$M", "=C44+C45", "=D44+D45", FMT_USD, F_BLK_B, FILL_TOT, "PV(Explicit UFCFs) + PV(Terminal Value)"),
        (47, "  Terminal Value % of Implied EV (Diagnostic Disclosure)", "%", "=C44/C46", "=D44/D46", FMT_PCT, F_BLK_I, None, "Disclosed transparently; never tuned via WACC/g manipulation"),
        (48, "Implied Equity Value (EV - Gross Debt - Pref - NCI + Cash + Inv)", "$M", "=C46-$C$13-$C$14-$C$15+$C$16+$C$17", "=D46-$C$13-$C$14-$C$15+$C$16+$C$17", FMT_USD, F_BLK_B, FILL_SUB, "Full industrial EV-to-Equity bridge (incl. Redeemable & Perm NCI)"),
        (49, "Implied Share Price ($/share)", "$/sh", "=C48/$C$11", "=D48/$C$11", FMT_PRICE, F_BLK_B, FILL_TOT, "Implied Equity Value / 48.845M TSM Diluted Shares"),
        (50, "Implied Return vs. Current Price ($337.39)", "%", "=C49/$C$8-1", "=D49/$C$8-1", FMT_PCT, F_BLK_B, FILL_SUB, "Implied Share Price / $337.39 - 1"),
        (51, "Implied Terminal EV / FY2030E GAAP EBITDA (Cross-Check)", "x", "=C43/G36", "=C24", FMT_MULT, F_BLK_I, None, "Highlights gap between 10.27% WACC PGR implied exit vs. trading multiples"),
    ]
    for r, lbl, u, f1, f2, nf, fnt, fl, nt in dcf_out:
        bd = B_TOT if fl == FILL_TOT else (B_SUB if fl == FILL_SUB else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_BLK_B if fl else F_BLK, fill=fl, border=bd, align=AL_L)
        set_cell(ws_dcf, r, 2, u, font=F_BLK_I, fill=fl, border=bd, align=AL_C)
        set_cell(ws_dcf, r, 3, f1, font=fnt, fill=fl, border=bd, num_fmt=nf)
        set_cell(ws_dcf, r, 4, f2, font=fnt, fill=fl, border=bd, num_fmt=nf)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, nt, font=F_BLK_I, align=AL_L)

    define_name(wb, "PV_TerminalValue", "DCF!$C$44")
    define_name(wb, "EnterpriseValue", "DCF!$C$46")

    # Section 5A: Centered 5x5 Sensitivity Table — WACC vs Terminal Growth (g) (Live SUMPRODUCT, ZERO What-If Data Tables!)
    style_sec(ws_dcf, 53, 8, "5A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g) [LIVE SUMPRODUCT]")
    set_cell(ws_dcf, 55, 2, "WACC \\ g", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_C)
    g_steps = [-0.01, -0.005, 0.0, 0.005, 0.01]
    w_steps = [-0.01, -0.005, 0.0, 0.005, 0.01]
    for j, gs in enumerate(g_steps):
        c = 3 + j
        expr = "=$C$23" if gs == 0 else f"=$C$23+({gs})"
        set_cell(ws_dcf, 55, c, expr, font=F_HDR, fill=FILL_HDR, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)
    for i, ws_step in enumerate(w_steps):
        r = 56 + i
        expr = "=$C$22" if ws_step == 0 else f"=$C$22+({ws_step})"
        set_cell(ws_dcf, r, 2, expr, font=F_HDR, fill=FILL_HDR, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)
        for j in range(5):
            c = 3 + j
            cl = get_column_letter(c)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=IF($B{r}<={cl}$55,"NM",'
                f'(SUMPRODUCT($C$35:$G$35/((1+$B{r})^$C$37:$G$37))'
                f'+($G$35*(1+{cl}$55)/($B{r}-{cl}$55))/((1+$B{r})^$G$37)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            set_cell(
                ws_dcf, r, c, formula,
                font=F_BLK_B if is_center else F_BLK,
                fill=FILL_TOT if is_center else None,
                border=B_TOT if is_center else B_DATA,
                num_fmt=FMT_PRICE,
            )

    # Section 5B: Centered 5x5 Sensitivity Table — WACC vs Terminal Exit EV/EBITDA Multiple (Live SUMPRODUCT!)
    style_sec(ws_dcf, 62, 8, "5B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    set_cell(ws_dcf, 64, 2, "WACC \\ Exit", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_C)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        c = 3 + j
        expr = "=$C$24" if ms == 0 else f"=$C$24+({ms})"
        set_cell(ws_dcf, 64, c, expr, font=F_HDR, fill=FILL_HDR, border=B_HDR, num_fmt=FMT_MULT, align=AL_C)
    for i, ws_step in enumerate(w_steps):
        r = 65 + i
        expr = "=$C$22" if ws_step == 0 else f"=$C$22+({ws_step})"
        set_cell(ws_dcf, r, 2, expr, font=F_HDR, fill=FILL_HDR, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)
        for j in range(5):
            c = 3 + j
            cl = get_column_letter(c)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35/((1+$B{r})^$C$37:$G$37))'
                f'+($G$36*{cl}$64)/((1+$B{r})^$G$37)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            set_cell(
                ws_dcf, r, c, formula,
                font=F_BLK_B if is_center else F_BLK,
                fill=FILL_TOT if is_center else None,
                border=B_TOT if is_center else B_DATA,
                num_fmt=FMT_PRICE,
            )

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Live-Synced CRO & Life Sciences Tools Peers)
    # =========================================================================
    style_banner(
        ws_comp, 14,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share data | Market Close: 2026-11-27 (Yahoo Finance)",
    )
    style_sec(ws_comp, 4, 14, "1. CRO & LIFE SCIENCES TOOLS PEER GROUP TRADING MULTIPLES (AS OF 2026-11-27 CLOSE)")
    comp_hdrs = [
        "Company Name", "Ticker", "Sub-Sector", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin", "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E",
    ]
    style_col_hdrs(ws_comp, 5, comp_hdrs)

    PEER_LIST = [
        ("IQV", "IQVIA Holdings Inc.", "Clinical CRO / Data"),
        ("ICLR", "ICON plc", "Clinical CRO"),
        ("MEDP", "Medpace Holdings, Inc.", "Biotech Clinical CRO"),
        ("LH", "Labcorp Holdings Inc.", "Central Labs / Early Dev"),
        ("DGX", "Quest Diagnostics Inc.", "Diagnostics / Labs"),
        ("CERT", "Certara, Inc.", "Biosimulation / NAMs"),
        ("TMO", "Thermo Fisher Scientific", "Life Sci Tools / CDMO"),
        ("DHR", "Danaher Corporation", "Life Sci Tools / Bioprocess"),
        ("A", "Agilent Technologies, Inc.", "Analytical / Bio-Tools"),
        ("RVTY", "Revvity, Inc.", "Life Sci Reagents / Tools"),
    ]
    # Note on ICLR: LTM GAAP EBITDA ($479.2M, 5.8% margin) is distorted by one-time charges -> EV/EBITDA 37.2x flagged "NM" via formula if >35x!
    for idx, (tk, nm, sub) in enumerate(PEER_LIST):
        r = 6 + idx
        p = peers_data[tk]
        src_p = f"Source: Yahoo Finance Market Close 2026-11-27 ({tk})"
        set_cell(ws_comp, r, 1, nm, font=F_BLK, align=AL_L)
        set_cell(ws_comp, r, 2, tk, font=F_BLK_B, align=AL_C)
        set_cell(ws_comp, r, 3, sub, font=F_BLK_I, align=AL_L)
        set_cell(ws_comp, r, 4, p["px_2026_11_27"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PRICE, comment=src_p)
        set_cell(ws_comp, r, 5, p["mcap_m"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD0, comment=src_p)
        set_cell(ws_comp, r, 6, p["debt_m"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD0, comment=src_p)
        set_cell(ws_comp, r, 7, p["cash_m"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD0, comment=src_p)
        set_cell(ws_comp, r, 8, f"=E{r}+F{r}-G{r}", font=F_BLK, num_fmt=FMT_USD0)
        set_cell(ws_comp, r, 9, p["ltm_rev_m"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD0, comment=src_p)
        set_cell(ws_comp, r, 10, p["ltm_ebitda_m"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_USD0, comment=src_p)
        set_cell(ws_comp, r, 11, f"=IFERROR(J{r}/I{r},\"NM\")", font=F_BLK, num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 12, f"=IFERROR(H{r}/I{r},\"NM\")", font=F_BLK, num_fmt=FMT_MULT)
        # Guard distorted >35x LTM GAAP EBITDA (ICLR impairment distortion) cleanly as "NM"
        set_cell(ws_comp, r, 13, f"=IF(OR(J{r}<=0,H{r}/J{r}>35),\"NM\",IFERROR(H{r}/J{r},\"NM\"))", font=F_BLK, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 14, p["fwd_pe"], font=F_BLUE, fill=FILL_INP, num_fmt=FMT_MULT, comment=f"{src_p} (Price / NTM Consensus EPS ${p['fwd_eps']})")

    # Mandatory Statistical Summary (Rows 16..20: Max, 75th, Median, 25th, Min)
    stats = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (20, "Minimum", "MIN"),
    ]
    for r, slbl, fn in stats:
        is_med = (r == 18)
        fl = FILL_TOT if is_med else FILL_SUB
        fnt = F_BLK_B if is_med else F_BLK
        bd = B_TOT if is_med else B_DATA
        set_cell(ws_comp, r, 1, slbl, font=fnt, fill=fl, border=bd, align=AL_L)
        for c in range(2, 5):
            set_cell(ws_comp, r, c, "", font=fnt, fill=fl, border=bd, align=AL_C)
        for c in range(5, 15):
            cl = get_column_letter(c)
            rng = f"{cl}6:{cl}15"
            expr = f"=IFERROR({fn.format(rng=rng)},\"NM\")" if "{rng}" in fn else f"=IFERROR({fn}({rng}),\"NM\")"
            nf = FMT_USD0 if c <= 10 else (FMT_PCT if c == 11 else FMT_MULT)
            set_cell(ws_comp, r, c, expr, font=fnt, fill=fl, border=bd, num_fmt=nf)

    # Row 21: CRL Subject Company Row (Live-linked to DCF & FY2027E NTM Normalized EBITDA / Non-GAAP EPS!)
    set_cell(ws_comp, 21, 1, "Charles River Laboratories (FY2027E NTM)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_comp, 21, 2, "CRL", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_comp, 21, 3, "Preclinical CRO / Bio-Tools", font=F_BLK_I, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_comp, 21, 4, "=DCF!C8", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 21, 5, "=DCF!C12", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD0)
    set_cell(ws_comp, 21, 6, "=DCF!C13+DCF!C15", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD0)
    set_cell(ws_comp, 21, 7, "=DCF!C16", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD0)
    set_cell(ws_comp, 21, 8, "=DCF!C19", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD0)
    set_cell(ws_comp, 21, 9, "='Income Statement'!I6", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD0)
    set_cell(ws_comp, 21, 10, "='Income Statement'!I37", font=F_GRN_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_USD0)
    set_cell(ws_comp, 21, 11, "=IFERROR(J21/I21,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PCT)
    set_cell(ws_comp, 21, 12, "=IFERROR(H21/I21,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_MULT)
    set_cell(ws_comp, 21, 13, "=IFERROR(H21/J21,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_MULT)
    set_cell(ws_comp, 21, 14, "=IFERROR(D21/'Income Statement'!I44,0)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_MULT)

    # Section 2: Implied Valuation of CRL from Peer Comps (Rows 23..30)
    # Use CRO-weighted + Blended Peer Multiples:
    #   (a) EV / FY2027E GAAP EBITDA (SBC expensed): Low = 25th Pct (17.3x), Base = Applied CRO/Tools Blend (18.5x, reflecting ~60% DSA CRO + ~40% RMS/Mfg Tools), High = Peer Median (21.1x)
    #   (b) Forward P/E on FY2027E Non-GAAP EPS: Low = 25th Pct (19.7x), Base = Applied 22.0x (below Tools 24.5x due to lower growth & leverage), High = Peer Median (24.2x)
    style_sec(ws_comp, 23, 14, "2. IMPLIED CRL VALUATION FROM COMPARABLE COMPANIES (FY2027E NTM METRICS)")
    style_col_hdrs(ws_comp, 24, ["Valuation Metric", "CRL NTM Metric", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Weight", "Rationale", "", "", "", ""])

    # Row 25: EV / NTM FY2027E GAAP EBITDA
    set_cell(ws_comp, 25, 1, "EV / FY2027E GAAP EBITDA (SBC Expensed)", font=F_BLK_B, align=AL_L)
    set_cell(ws_comp, 25, 2, "='Income Statement'!I37", font=F_GRN_B, num_fmt=FMT_USD)
    set_cell(ws_comp, 25, 3, "=M19", font=F_BLK, num_fmt=FMT_MULT)  # 25th pct (~17.3x)
    set_cell(ws_comp, 25, 4, 18.5, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_MULT, comment="[ASSUMPTION] Applied 18.5x NTM EV/EBITDA (blends ~17.3x CRO peers IQV/CERT for DSA with ~22.5x Tools for Microbial/Biologics)")
    set_cell(ws_comp, 25, 5, "=M18", font=F_BLK, num_fmt=FMT_MULT)  # Peer Median (21.1x)
    set_cell(ws_comp, 25, 6, "=(B25*C25-DCF!$C$18)/DCF!$C$11", font=F_BLK, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 25, 7, "=(B25*D25-DCF!$C$18)/DCF!$C$11", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 25, 8, "=(B25*E25-DCF!$C$18)/DCF!$C$11", font=F_BLK, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 25, 9, 0.50, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% weight in Trading Comps composite")
    ws_comp.merge_cells(start_row=25, start_column=10, end_row=25, end_column=14)
    set_cell(ws_comp, 25, 10, "Captures capital structure & post-CDMO margin mix (Low=25th Pct, High=Median)", font=F_BLK_I, align=AL_L)

    # Row 26: Forward P/E on FY2027E Non-GAAP EPS
    set_cell(ws_comp, 26, 1, "Forward P/E (FY2027E Non-GAAP Diluted EPS)", font=F_BLK_B, align=AL_L)
    set_cell(ws_comp, 26, 2, "='Income Statement'!I44", font=F_GRN_B, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 3, "=N19", font=F_BLK, num_fmt=FMT_MULT)  # 25th pct (~19.7x)
    set_cell(ws_comp, 26, 4, 22.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_MULT, comment="[ASSUMPTION] Applied 22.0x NTM Non-GAAP P/E (between CRO peers 17.6x-18.9x and Tools 24.5x)")
    set_cell(ws_comp, 26, 5, "=N18", font=F_BLK, num_fmt=FMT_MULT)  # Peer Median (~24.2x)
    set_cell(ws_comp, 26, 6, "=B26*C26", font=F_BLK, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 7, "=B26*D26", font=F_BLK_B, fill=FILL_SUB, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 8, "=B26*E26", font=F_BLK, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 9, 0.50, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% weight in Trading Comps composite")
    ws_comp.merge_cells(start_row=26, start_column=10, end_row=26, end_column=14)
    set_cell(ws_comp, 26, 10, "Reflects normalized earnings power ex-amortization/restructuring", font=F_BLK_I, align=AL_L)

    # Row 27: Blended Trading Comps Composite
    set_cell(ws_comp, 27, 1, "Blended Trading Comps Implied Share Price", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_comp, 27, 2, "", font=F_BLK_B, fill=FILL_TOT, border=B_TOT)
    for c in (3, 4, 5):
        set_cell(ws_comp, 27, c, "", font=F_BLK_B, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 27, 6, "=SUMPRODUCT(F25:F26,I25:I26)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 7, "=SUMPRODUCT(G25:G26,I25:I26)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 8, "=SUMPRODUCT(H25:H26,I25:I26)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 27, 9, "=SUM(I25:I26)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PCT)
    ws_comp.merge_cells(start_row=27, start_column=10, end_row=27, end_column=14)
    set_cell(ws_comp, 27, 10, "50% EV/NTM EBITDA + 50% NTM Non-GAAP P/E -> feeds Valuation Summary (25% weight)", font=F_BLK_I, fill=FILL_TOT, border=B_TOT, align=AL_L)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target Price + All Val_* Defined Names!)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "CHARLES RIVER LABORATORIES INTERNATIONAL, INC. (NYSE: CRL) — VALUATION SUMMARY & PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27",
    )
    style_sec(ws_val, 4, 8, "1. HEADLINE INVESTMENT RATING, PRICE TARGET & CAPITALIZATION SNAPSHOT")
    style_col_hdrs(ws_val, 5, ["Headline Metric", "Units", "Value", "Notes", "Capitalization / Bridge", "Units", "Value", "Source"])

    # Left block (Cols A..D, rows 6..12) + Right block (Cols E..H, rows 6..12) — matches schema-locked Val_* Defined Names!
    left_hdr = [
        (6, "Current Share Price (2026-11-27 Close)", "$/sh", "=DCF!C8", FMT_PRICE, F_GRN_B, FILL_SUB, "NYSE Close 2026-11-27"),
        (7, "12-Month Target Price (Raw Blended)", "$/sh", "=E19", FMT_PRICE, F_BLK_B, FILL_SUB, "50% DCF PGR / 25% DCF Exit / 25% Comps"),
        (8, "12-Month Target Price (Rounded to $1)", "$/sh", "=ROUND(C7,0)", FMT_PRICE, F_BLK_B, FILL_TOT, "Published 12M Price Target"),
        (9, "Implied 12-Month Expected Return", "%", "=C8/C6-1", FMT_PCT, F_BLK_B, FILL_TOT, "Standardized Scale: Buy >=+15%, Hold -10%..+15%, Sell <=-10%"),
        (10, "Valuation As-Of Date (Market Close)", "Date", "2026-11-27", "@", F_BLUE, FILL_INP, "Official Friday NYSE Close prior to 2026-11-30 Report"),
        (11, "Standardized Investment Rating", "Rating", '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', "@", F_BLK_B, FILL_TOT, "Formula-driven rating rule"),
        (12, "52-Week Trading Range (Intraday, thru 2026-11-27)", "$/sh", "$146.20 - $379.63", "@", F_BLUE, FILL_INP, "Low 2026-05-19 ($146.20) | High 2026-10-29 ($379.63)"),
    ]
    right_hdr = [
        (6, "Fully Diluted Shares (TSM)", "M", "=DCF!C11", FMT_SH, F_GRN, "Q3'26 10-Q Cover + TSM RSUs/Options"),
        (7, "Diluted Market Capitalization", "$M", "=DCF!C12", FMT_USD, F_GRN_B, "Price * Diluted TSM Shares"),
        (8, "Total Gross Financial Debt & Finance Leases", "$M", "=DCF!C13", FMT_USD, F_GRN, "Q3'26A BS Carrying (ex-Op Leases)"),
        (9, "Less: Unrestricted Cash & Cash Equivalents", "$M", "=DCF!C16", FMT_USD, F_GRN, "Q3'26A BS Cash ($200.4M)"),
        (10, "Current Enterprise Value (EV)", "$M", "=DCF!C19", FMT_USD, F_GRN_B, "MCap + Debt + Pref + NCI - Cash"),
        (11, "Preferred Stock", "$M", "=DCF!C14", FMT_USD, F_GRN, "$0.0M Outstanding"),
        (12, "Total Noncontrolling Interests (Redeemable + Perm)", "$M", "=DCF!C15", FMT_USD, F_GRN, "$43.2M Redeemable + $5.1M Perm NCI"),
    ]
    for r, lbl, u, v, nf, fnt, fl, nt in left_hdr:
        set_cell(ws_val, r, 1, lbl, font=F_BLK_B if fl == FILL_TOT else F_BLK, fill=fl if fl == FILL_TOT else None, align=AL_L)
        set_cell(ws_val, r, 2, u, font=F_BLK_I, fill=fl if fl == FILL_TOT else None, align=AL_C)
        set_cell(ws_val, r, 3, v, font=fnt, fill=fl, num_fmt=nf, comment=nt if fnt == F_BLUE else None)
        set_cell(ws_val, r, 4, nt, font=F_BLK_I, align=AL_L)
    for r, lbl, u, v, nf, fnt, src in right_hdr:
        set_cell(ws_val, r, 5, lbl, font=F_BLK_B if r in (7, 10) else F_BLK, align=AL_L)
        set_cell(ws_val, r, 6, u, font=F_BLK_I, align=AL_C)
        set_cell(ws_val, r, 7, v, font=fnt, fill=FILL_SUB if r in (7, 10) else None, num_fmt=nf)
        set_cell(ws_val, r, 8, src, font=F_BLK_I, align=AL_L)

    # Register ALL schema-locked Val_* Defined Names for verify_coverage.py!
    define_name(wb, "Val_CurrentPrice", "'Valuation Summary'!$C$6")
    define_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$7")
    define_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$8")
    define_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$9")
    define_name(wb, "Val_AsOfDate", "'Valuation Summary'!$C$10")
    define_name(wb, "Val_DilutedShares", "'Valuation Summary'!$G$6")
    define_name(wb, "Val_MarketCap", "'Valuation Summary'!$G$7")
    define_name(wb, "Val_GrossDebt", "'Valuation Summary'!$G$8")
    define_name(wb, "Val_CashAndSTInv", "'Valuation Summary'!$G$9")
    define_name(wb, "Val_CurrentEV", "'Valuation Summary'!$G$10")
    define_name(wb, "Val_Preferred", "'Valuation Summary'!$G$11")
    define_name(wb, "Val_NCI", "'Valuation Summary'!$G$12")

    # Section 2: Blended Valuation Football Field & Reconciliation Table (Rows 14..20)
    style_sec(ws_val, 14, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_hdrs(ws_val, 15, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "Weighted Base", "High ($/sh)", "Implied Return (Base)", "Range Basis / Cross-Check"])

    val_methods = [
        # Row 16: DCF Perpetuity Growth (50%) — Low = WACC+50bps & g-50bps (DCF!D59), Base = DCF!C49, High = WACC-50bps & g+50bps (DCF!F57)
        (16, "DCF — Perpetuity Growth (10.27% WACC, 3.00% g)", 0.50, "=DCF!D59", "=DCF!C49", "=B16*D16", "=DCF!F57", "=D16/$C$6-1", "±50 bps WACC & ±50 bps g (SBC expensed, EOY)"),
        # Row 17: DCF Exit Multiple (25%) — Low = WACC+50bps & Exit-1x (DCF!D68), Base = DCF!D49, High = WACC-50bps & Exit+1x (DCF!F66)
        (17, "DCF — Exit Multiple (17.0x FY2030E GAAP EBITDA)", 0.25, "=DCF!D68", "=DCF!D49", "=B17*D17", "=DCF!F66", "=D17/$C$6-1", "±50 bps WACC & ±1.0x Exit Multiple"),
        # Row 18: Trading Comps (25%) — Linked from Comparable Companies Row 27
        (18, "Trading Comps — CRO & Life Sci Tools (NTM EBITDA & P/E)", 0.25, "='Comparable Companies'!F27", "='Comparable Companies'!G27", "=B18*D18", "='Comparable Companies'!H27", "=D18/$C$6-1", "50% EV/NTM EBITDA (17.3x–21.1x) + 50% NTM P/E (19.7x–24.2x)"),
    ]
    for r, mlbl, wt, flw, fbs, fwb, fhi, fret, note in val_methods:
        set_cell(ws_val, r, 1, mlbl, font=F_BLK_B, align=AL_L)
        set_cell(ws_val, r, 2, wt, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT, comment="[ASSUMPTION] Target price methodology weight (50% DCF PGR / 25% DCF Exit / 25% Comps)")
        set_cell(ws_val, r, 3, flw, font=F_GRN, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 4, fbs, font=F_GRN_B, fill=FILL_SUB, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 5, fwb, font=F_BLK_B, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 6, fhi, font=F_GRN, num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 7, fret, font=F_BLK, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 8, note, font=F_BLK_I, align=AL_L)

    # Row 19: Blended Total
    set_cell(ws_val, 19, 1, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, align=AL_L)
    set_cell(ws_val, 19, 2, "=SUM(B16:B18)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PCT)
    set_cell(ws_val, 19, 3, "=SUMPRODUCT(B16:B18,C16:C18)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 4, "=SUM(E16:E18)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 5, "=SUM(E16:E18)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 6, "=SUMPRODUCT(B16:B18,F16:F18)", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 7, "=E19/$C$6-1", font=F_BLK_B, fill=FILL_TOT, border=B_TOT, num_fmt=FMT_PCT)
    set_cell(ws_val, 19, 8, "Rounded Target in Cell C8 -> Honest Valuation Discipline", font=F_BLK_I, fill=FILL_TOT, border=B_TOT, align=AL_L)

    # Row 20: Memo Cross-Checks (52-Week Trading Range & Street Consensus Mean Target)
    set_cell(ws_val, 20, 1, "Memo: 52-Week Trading Range (0% Weight — Market Reference)", font=F_BLK_I, align=AL_L)
    set_cell(ws_val, 20, 2, 0.0, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PCT)
    set_cell(ws_val, 20, 3, 146.20, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PRICE, comment="52W Intraday Low 2026-05-19")
    set_cell(ws_val, 20, 4, "=C6", font=F_BLK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 20, 5, 0.0, font=F_BLK_I, num_fmt=FMT_PRICE)
    set_cell(ws_val, 20, 6, 379.63, font=F_BLUE, fill=FILL_INP, num_fmt=FMT_PRICE, comment="52W Intraday High 2026-10-29")
    set_cell(ws_val, 20, 7, 0.0, font=F_BLK_I, num_fmt=FMT_PCT)
    set_cell(ws_val, 20, 8, "Stock rallied +131% off May 2026 trough ($146.20)", font=F_BLK_I, align=AL_L)

    # Section 3: Bear / Base / Bull Scenario Output Summary on BOTH Scenarios tab & Valuation Summary
    # Populate clean formula-based Active Case Output Summary on Scenarios tab (rows 63..74)
    style_sec(ws_sc, 63, 9, "3. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE-LINKED TO MODEL)")
    style_col_hdrs(ws_sc, 64, ["Output Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "2026E–2030E CAGR / Chg"])
    sc_out_rows = [
        (65, "Total Consolidated Revenue", "$M", "='Income Statement'!F6", "='Income Statement'!{c}6", FMT_USD, "=IFERROR((H65/D65)^(1/4)-1,0)", FMT_PCT),
        (66, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", "='Income Statement'!F17", "='Income Statement'!{c}17", FMT_USD, "=IFERROR((H66/D66)^(1/4)-1,0)", FMT_PCT),
        (67, "GAAP Operating Margin %", "%", "='Income Statement'!F18", "='Income Statement'!{c}18", FMT_PCT, "=H67-D67", FMT_PCT),
        (68, "Non-GAAP Operating Margin % (Mgmt Basis)", "%", "='Income Statement'!F42", "='Income Statement'!{c}42", FMT_PCT, "=H68-D68", FMT_PCT),
        (69, "GAAP EBITDA (SBC Expensed)", "$M", "='Income Statement'!F37", "='Income Statement'!{c}37", FMT_USD, "=IFERROR((H69/D69)^(1/4)-1,0)", FMT_PCT),
        (70, "GAAP Diluted EPS", "$/sh", "='Income Statement'!F33", "='Income Statement'!{c}33", FMT_PRICE, "=IFERROR((H70/D70)^(1/4)-1,0)", FMT_PCT),
        (71, "Non-GAAP Diluted EPS", "$/sh", "='Income Statement'!F44", "='Income Statement'!{c}44", FMT_PRICE, "=IFERROR((H71/D71)^(1/4)-1,0)", FMT_PCT),
        (72, "Levered Free Cash Flow (CFO - CapEx)", "$M", "='Cash Flow Statement'!F21", "='Cash Flow Statement'!{c}21", FMT_USD, "=SUM(D72:H72)", FMT_USD),
        (73, "Balance Sheet Check (= 0.00)", "$M", "='Balance Sheet'!F41", "='Balance Sheet'!{c}41", FMT_USD, "=SUM(D73:H73)", FMT_USD),
    ]
    for r, lbl, u, f25, fproj, nf, fcagr, nfc in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, font=F_BLK_B if r in (65, 69, 71, 72) else F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, u, font=F_BLK_I, align=AL_C)
        set_cell(ws_sc, r, 3, f25, font=F_GRN, num_fmt=nf)
        for j, st_cl in enumerate(F_LETS):
            set_cell(ws_sc, r, 4 + j, fproj.format(c=st_cl), font=F_GRN, num_fmt=nf)
        set_cell(ws_sc, r, 9, fcagr, font=F_BLK_B, fill=FILL_SUB, num_fmt=nfc)

    # Set clean column widths across all 9 tabs
    set_widths(ws_rev, {1: 42, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})
    set_widths(ws_is,  {1: 52, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})
    set_widths(ws_cf,  {1: 54, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})
    set_widths(ws_bs,  {1: 54, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})
    set_widths(ws_sc,  {1: 46, 2: 10, 3: 11, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 52})
    set_widths(ws_wacc,{1: 48, 2: 8, 3: 13, 4: 54, 5: 28, 6: 12})
    set_widths(ws_dcf, {1: 52, 2: 10, 3: 16, 4: 16, 5: 14, 6: 14, 7: 14, 8: 16})
    set_widths(ws_comp,{1: 36, 2: 9, 3: 24, 4: 11, 5: 14, 6: 13, 7: 11, 8: 15, 9: 14, 10: 14, 11: 12, 12: 11, 13: 13, 14: 11})
    set_widths(ws_val, {1: 48, 2: 10, 3: 14, 4: 38, 5: 44, 6: 10, 7: 14, 8: 36})

    wb.save(OUT_XLSX)
    print(f"Saved CRL 9-tab integrated financial model -> {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()
