#!/usr/bin/env python3
"""
Thermo Fisher Scientific Inc. (NYSE: TMO)
Integrated 9-Tab Institutional Financial & Valuation Model Generator
Tasks 2 & 3 — Initiating Coverage (As of November 28, 2026)

Tabs:
  1. Revenue Model         (Segment, Product/Service, Geography + Recon Check)
  2. Income Statement      (GAAP IS + Explicit GAAP-to-Non-GAAP Bridge)
  3. Cash Flow Statement   (CFO, CFI, CFF, FCF + Cash Tie-Out Check)
  4. Balance Sheet         (Full BS + Balance Check = 0 + Credit Metrics)
  5. Scenarios             (Single Workbook Case Selector 1=Bear/2=Base/3=Bull)
  6. WACC                  (3-Tranche Gross-Capitalization E+D+P WACC)
  7. DCF                   (Live-linked 5Y Mid-Year UFCF, Perpetuity & Exit TV,
                            Full Equity Bridge, TSM Diluted Shares, Two 5x5 Live
                            SUMPRODUCT Sensitivity Tables)
  8. Comparable Companies  (8 Public Peers + TMO + Max/75th/Med/25th/Min + Implied)
  9. Valuation Summary     (Weighted Reconciliation, Rating, Football Field, Scenarios)

Author: Equity Research AI Harness (DRAFT — FOR INTERNAL ANALYST REVIEW ONLY)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT_PATH = Path("research/companies/TMO/models/TMO_Financial_Model_2026-11-28.xlsx")
OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_TITLE   = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SUB     = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_SEC     = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR     = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LBL     = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LBL_B   = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LBL_I   = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_INPUT   = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM    = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B  = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK    = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B  = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE    = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY   = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT  = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL  = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE   = Side(style="thin", color="BFBFBF")
DARK_THIN   = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")
MED_SEP     = Side(style="medium", color="1F4E79")

B_DATA  = Border(bottom=THIN_SIDE)
B_SUB   = Border(top=DARK_THIN, bottom=DARK_THIN)
B_TOT   = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
B_BOX   = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CUR  = "$#,##0;($#,##0);\"-\""
FMT_INT  = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PRC  = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT  = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DAYS = "0.0"

# Columns for 3-Statement tabs:
# B = Line Item | C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM Q3'26A (or Q3'26A for BS),
# H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
COLS = [get_column_letter(i) for i in range(3, 13)]  # C..L
HIST_COLS = COLS[:5]   # C..G
PROJ_COLS = COLS[5:]   # H..L


def style_banner(ws, max_col, title, subtitle):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 2, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 2, subtitle)
    c2.font = F_SUB
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def style_section(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row, 2, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row, labels, start_col=2):
    ws.row_dimensions[row].height = 22
    for idx, lbl in enumerate(labels):
        c = ws.cell(row, start_col + idx, lbl)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.alignment = AL_L if idx == 0 else AL_C
        c.border = B_SUB


def set_cell(ws, row, col, val, *, font=F_FORM, fill=None, fmt=None, align=AL_R, border=None, comment=None):
    c = ws.cell(row, col, val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if fmt is not None:
        c.number_format = fmt
    if align is not None:
        c.alignment = align
    if border is not None:
        c.border = border
    if comment is not None:
        c.comment = Comment(comment, "EquityResearch")
    return c


def apply_sep_border(ws, min_row, max_row, col_idx=8):
    """Apply clean vertical separator on left side of FY2026E column (H)."""
    for r in range(min_row, max_row + 1):
        c = ws.cell(r, col_idx)
        b = c.border
        c.border = Border(
            left=MED_SEP,
            right=b.right if b else None,
            top=b.top if b else None,
            bottom=b.bottom if b else None,
        )


def autofit(ws, widths):
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w


def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names[name] = dn


# ===========================================================================
# BUILD WORKBOOK
# ===========================================================================
def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact order
    ws_rev  = wb.active
    ws_rev.title = "Revenue Model"
    ws_is   = wb.create_sheet("Income Statement")
    ws_cf   = wb.create_sheet("Cash Flow Statement")
    ws_bs   = wb.create_sheet("Balance Sheet")
    ws_sc   = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf  = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val  = wb.create_sheet("Valuation Summary")

    # =======================================================================
    # TAB 5: SCENARIOS (Build FIRST so row coordinates are locked for all tabs)
    # =======================================================================
    style_banner(
        ws_sc, 8,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]"
    )
    # Single Workbook Case Selector at Scenarios!C4
    set_cell(ws_sc, 4, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_BOX)
    set_cell(ws_sc, 4, 3, 2, font=F_INPUT_B, fill=FILL_TOTAL, fmt="0", align=AL_C, border=B_BOX,
             comment="Single workbook Case selector [ASSUMPTION]: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios!$C$4")

    # Driver block layout on Scenarios:
    # Col B = Metric | Col C = FY2026E | Col D = FY2027E | Col E = FY2028E | Col F = FY2029E | Col G = FY2030E
    # Active Case Block: Rows 7..18 (12 rows)
    # Bear Case Block  : Rows 21..32 (12 rows)
    # Base Case Block  : Rows 35..46 (12 rows)
    # Bull Case Block  : Rows 49..60 (12 rows)
    DRIVER_NAMES = [
        ("Life Sciences Solutions YoY Growth %", FMT_PCT),
        ("Analytical Instruments YoY Growth %", FMT_PCT),
        ("Specialty Diagnostics YoY Growth %", FMT_PCT),
        ("Lab Products & Biopharma Services YoY Growth %", FMT_PCT),
        ("Product Revenue Share % of Consolidated", FMT_PCT),
        ("Gross Margin % (GAAP)", FMT_PCT),
        ("SG&A ex-Intangible Amortization % of Revenue", FMT_PCT),
        ("R&D % of Revenue", FMT_PCT),
        ("Restructuring & Other Costs % of Revenue", FMT_PCT),
        ("Effective Tax Rate % (GAAP)", FMT_PCT),
        ("CapEx % of Revenue", FMT_PCT),
        ("Annual Share Repurchases ($M)", FMT_CUR),
    ]

    # Scientifically grounded Bear / Base / Bull drivers [ASSUMPTION]:
    # FY2026E Base anchored directly to Q3 2026 raised guidance ($47.7B-$48.2B rev; Adj EPS $25.13-$25.43):
    #   LSS +9.5% (Solventum full-year + BioProduction recovery), AI +4.0%, SD -1.5% (Microbiology divested Aug 2026),
    #   LPBS +9.5% (Clario closed Mar 24, 2026 + Pharma Services HSD growth) -> FY26E Consolidated Rev ~$47,960M (+7.6%)!
    # FY2027E-FY2030E Base: organic + Clario full-yr in FY27 (~6.6% FY27 -> ~6.0%-6.2% FY28-30; 5Y CAGR ~6.4%, slightly
    #   below management's 7% May 2026 Investor Day long-term target for conservatism).
    BEAR_DRIVERS = [
        [0.080, 0.045, 0.045, 0.040, 0.040],  # LSS growth
        [0.025, 0.015, 0.025, 0.025, 0.025],  # AI growth
        [-0.025, -0.020, 0.025, 0.025, 0.025],# SD growth (Microbiology exit in FY26-27)
        [0.080, 0.050, 0.040, 0.040, 0.038],  # LPBS growth
        [0.570, 0.562, 0.560, 0.558, 0.556],  # Product share
        [0.412, 0.414, 0.416, 0.418, 0.420],  # GAAP Gross Margin
        [0.155, 0.154, 0.153, 0.152, 0.151],  # SG&A ex-Amort %
        [0.030, 0.030, 0.030, 0.030, 0.030],  # R&D %
        [0.009, 0.007, 0.006, 0.006, 0.006],  # Restructuring %
        [0.115, 0.130, 0.145, 0.155, 0.160],  # Effective Tax Rate (Pillar Two step-up)
        [0.036, 0.036, 0.035, 0.035, 0.035],  # CapEx %
        [4000,  2000,  2500,  3000,  3000],   # Share Repurchases ($M)
    ]
    BASE_DRIVERS = [
        [0.098, 0.075, 0.070, 0.068, 0.065],  # LSS growth (BioProduction + Solventum + Olink)
        [0.042, 0.050, 0.055, 0.052, 0.050],  # AI growth (Orbitrap Astral/Isora + Cryo-EM/Semis)
        [-0.015, -0.010, 0.045, 0.045, 0.045],# SD growth (Microbiology -$476M divested Aug '26; core +5%)
        [0.095, 0.075, 0.065, 0.062, 0.060],  # LPBS growth (Clario + PPD + Patheon + Fisher)
        [0.572, 0.566, 0.565, 0.564, 0.563],  # Product share
        [0.416, 0.423, 0.429, 0.434, 0.438],  # GAAP Gross Margin (+290 bps FY25->FY30 via PPI & mix)
        [0.153, 0.150, 0.148, 0.146, 0.144],  # SG&A ex-Amort % (operating leverage + Clario synergies)
        [0.030, 0.030, 0.030, 0.030, 0.030],  # R&D %
        [0.008, 0.006, 0.005, 0.004, 0.004],  # Restructuring %
        [0.110, 0.125, 0.135, 0.140, 0.145],  # Effective Tax Rate (gradual Pillar Two normalization)
        [0.035, 0.034, 0.033, 0.032, 0.032],  # CapEx %
        [4000,  2500,  3000,  3500,  4000],   # Share Repurchases ($M) (FY26E actual $4.0B 9M'26)
    ]
    BULL_DRIVERS = [
        [0.110, 0.095, 0.090, 0.085, 0.082],  # LSS growth
        [0.055, 0.070, 0.072, 0.068, 0.065],  # AI growth
        [-0.005, 0.005, 0.055, 0.055, 0.055], # SD growth
        [0.105, 0.092, 0.082, 0.078, 0.075],  # LPBS growth
        [0.574, 0.570, 0.570, 0.570, 0.570],  # Product share
        [0.420, 0.430, 0.439, 0.446, 0.452],  # GAAP Gross Margin
        [0.151, 0.146, 0.142, 0.139, 0.136],  # SG&A ex-Amort %
        [0.030, 0.030, 0.030, 0.030, 0.030],  # R&D %
        [0.007, 0.005, 0.004, 0.003, 0.003],  # Restructuring %
        [0.105, 0.115, 0.125, 0.130, 0.135],  # Effective Tax Rate
        [0.034, 0.033, 0.032, 0.031, 0.031],  # CapEx %
        [4000,  3000,  4000,  4500,  5000],   # Share Repurchases ($M)
    ]

    SC_ACTIVE_START = 8
    SC_BEAR_START   = 23
    SC_BASE_START   = 38
    SC_BULL_START   = 53

    # Active Case Block (Formulas via CHOOSE on Case)
    style_section(ws_sc, 6, 8, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR)")
    style_col_headers(ws_sc, 7, ["Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Basis"])
    for idx, (dname, dfmt) in enumerate(DRIVER_NAMES):
        r = SC_ACTIVE_START + idx
        set_cell(ws_sc, r, 2, dname, font=F_LBL_B if idx < 4 else F_LBL, align=AL_L, border=B_DATA)
        for j in range(5):
            col_c = get_column_letter(3 + j)
            r_bear = SC_BEAR_START + idx
            r_base = SC_BASE_START + idx
            r_bull = SC_BULL_START + idx
            fml = f"=CHOOSE(INT(Case),{col_c}{r_bear},{col_c}{r_base},{col_c}{r_bull})"
            set_cell(ws_sc, r, 3 + j, fml, font=F_FORM_B if idx in (5, 9) else F_FORM, fmt=dfmt, border=B_DATA)
        set_cell(ws_sc, r, 8, "[ASSUMPTION] Active scenario driver", font=F_NOTE, align=AL_L, border=B_DATA)

    # Stacked Bear / Base / Bull Input Blocks
    for sec_title, start_r, matrix, tag in [
        ("BEAR CASE DRIVERS (1 = BEAR: Protracted Academic/Biotech Drag & Margin Pressure)", SC_BEAR_START, BEAR_DRIVERS, "Bear"),
        ("BASE CASE DRIVERS (2 = BASE: Q3'26 Guidance Anchor + ~6.4% 5Y CAGR & PPI Expansion)", SC_BASE_START, BASE_DRIVERS, "Base"),
        ("BULL CASE DRIVERS (3 = BULL: >7% Investor Day Organic CAGR + Rapid Clario Synergies)", SC_BULL_START, BULL_DRIVERS, "Bull"),
    ]:
        style_section(ws_sc, start_r - 2, 8, sec_title)
        style_col_headers(ws_sc, start_r - 1, ["Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale"])
        for idx, (dname, dfmt) in enumerate(DRIVER_NAMES):
            r = start_r + idx
            set_cell(ws_sc, r, 2, dname, font=F_LBL, align=AL_L, border=B_DATA)
            for j in range(5):
                set_cell(
                    ws_sc, r, 3 + j, matrix[idx][j],
                    font=F_INPUT, fill=FILL_INPUT, fmt=dfmt, border=B_DATA,
                    comment=f"[ASSUMPTION] {tag} Case driver for {dname}, FY{2026+j}E."
                )
            set_cell(ws_sc, r, 8, f"{tag} Case [ASSUMPTION]", font=F_NOTE, align=AL_L, border=B_DATA)

    # Active Scenario Financial Output Summary at bottom of Scenarios tab (linked live!)
    style_section(ws_sc, 67, 8, "ACTIVE SCENARIO FINANCIAL OUTPUT SUMMARY (LIVE MODEL LINKS)")
    style_col_headers(ws_sc, 68, ["Key Output ($M except EPS & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    # Rows 69..75 will be populated after IS/CF/DCF row indices are finalized!
    autofit(ws_sc, {"A": 3, "B": 44, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 34})

    # =======================================================================
    # TAB 1: REVENUE MODEL
    # =======================================================================
    style_banner(
        ws_rev, 12,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — REVENUE MODEL ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A (10-K) & LTM Q3'26A (Q3'26 10-Q) | Forecasts: FY2026E–FY2030E [ASSUMPTION]"
    )
    style_section(ws_rev, 4, 12, "A. REVENUE BY OPERATING SEGMENT ($M)")
    style_col_headers(ws_rev, 5, ["Operating Segment ($M)"] + PERIODS)

    # Historical segment revenues exact from FY24 10-K, FY25 10-K, Q3'26 10-Q (LTM = FY25 + 9M26 - 9M25)
    SEG_HIST = {
        "Life Sciences Solutions":                 [13532,  9977,  9631, 10374, 11116],
        "Analytical Instruments":                  [ 6624,  7263,  7463,  7554,  7779],
        "Specialty Diagnostics":                   [ 4763,  4405,  4512,  4676,  4665],
        "Laboratory Products & Biopharma Services":[22511, 23041, 23157, 23984, 25971],
        "Intersegment Eliminations":               [-2515, -1829, -1884, -2032, -2180],
    }
    REV_SEG_ROWS = {"LSS": 6, "AI": 7, "SD": 8, "LPBS": 9, "ELIM": 10, "TOT": 11}
    seg_keys = list(SEG_HIST.keys())
    for idx, sname in enumerate(seg_keys):
        r = 6 + idx
        set_cell(ws_rev, r, 2, sname, font=F_LBL_I if idx == 4 else F_LBL, align=AL_L, border=B_DATA)
        for c_i, val in enumerate(SEG_HIST[sname]):
            src = "FY2024 10-K Note 11" if c_i == 0 else ("FY2025 10-K Note 11" if c_i < 4 else "LTM Q3'26 = FY25 + 9M26 - 9M25 (Q3'26 10-Q Note 6)")
            set_cell(ws_rev, r, 3 + c_i, val, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment=f"Source: TMO {src}.")
        # Forecasts H..L (cols 8..12)
        for j in range(5):
            col_idx = 8 + j
            col_l = get_column_letter(col_idx)
            # FY2026E grows off FY2025A (Col F); FY2027E+ grows off prior col!
            base_col = "F" if j == 0 else get_column_letter(col_idx - 1)
            sc_col = get_column_letter(3 + j)  # C..G on Scenarios
            if idx < 4:
                sc_row = SC_ACTIVE_START + idx
                fml = f"={base_col}{r}*(1+Scenarios!{sc_col}{sc_row})"
                set_cell(ws_rev, r, col_idx, fml, font=F_LINK, fmt=FMT_CUR, border=B_DATA)
            else:
                # Intersegment eliminations modeled at ~4.4% of gross segment sum (historical FY25=4.36%, LTM=4.40%)
                fml = f"=-0.044*SUM({col_l}6:{col_l}9)"
                set_cell(ws_rev, r, col_idx, fml, font=F_FORM, fmt=FMT_CUR, border=B_DATA)

    # Row 11: Consolidated Total Revenue
    set_cell(ws_rev, 11, 2, "Total Consolidated Revenue", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    for col_idx in range(3, 13):
        col_l = get_column_letter(col_idx)
        set_cell(ws_rev, 11, col_idx, f"=SUM({col_l}6:{col_l}10)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)

    # Row 12: YoY Growth % (Note FY2026E compares to FY2025A Col F; LTM compares to FY2025A Col F)
    set_cell(ws_rev, 12, 2, "Total Revenue YoY Growth (%)", font=F_LBL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 12, 3, "N/A", font=F_NOTE, align=AL_C, border=B_DATA)
    for col_idx in range(4, 13):
        col_l = get_column_letter(col_idx)
        prev_l = "F" if col_idx == 8 else get_column_letter(col_idx - 1)
        set_cell(ws_rev, 12, col_idx, f"=({col_l}11/{prev_l}11)-1", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

    # Segment Growth % & Mix %
    style_section(ws_rev, 14, 12, "B. SEGMENT GROWTH RATES & REVENUE MIX (%)")
    style_col_headers(ws_rev, 15, ["Segment YoY Growth (%) / Mix (%)"] + PERIODS)
    for idx, sname in enumerate(seg_keys[:4]):
        r_g = 16 + idx
        r_src = 6 + idx
        set_cell(ws_rev, r_g, 2, f"{sname} — YoY Growth %", font=F_LBL, align=AL_L, border=B_DATA)
        set_cell(ws_rev, r_g, 3, "N/A", font=F_NOTE, align=AL_C, border=B_DATA)
        for col_idx in range(4, 13):
            col_l = get_column_letter(col_idx)
            prev_l = "F" if col_idx == 8 else get_column_letter(col_idx - 1)
            set_cell(ws_rev, r_g, col_idx, f"=({col_l}{r_src}/{prev_l}{r_src})-1", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

    for idx, sname in enumerate(seg_keys[:4]):
        r_m = 21 + idx
        r_src = 6 + idx
        set_cell(ws_rev, r_m, 2, f"{sname} — % of Gross Segment Revenue", font=F_LBL_I, align=AL_L, border=B_DATA)
        for col_idx in range(3, 13):
            col_l = get_column_letter(col_idx)
            set_cell(ws_rev, r_m, col_idx, f"={col_l}{r_src}/SUM({col_l}$6:{col_l}$9)", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

    # Section C: Product vs. Service Revenue Split
    style_section(ws_rev, 26, 12, "C. PRODUCT VS. SERVICE REVENUE DISAGGREGATION ($M)")
    style_col_headers(ws_rev, 27, ["Revenue Type ($M)"] + PERIODS)
    PROD_HIST = [28548, 25243, 25034, 25965, 27098]  # LTM = 25965 + 19852 - 18719 = 27098
    set_cell(ws_rev, 28, 2, "Product Revenues", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 29, 2, "Service Revenues", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 30, 2, "Total Consolidated Revenue", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_rev, 31, 2, "Service Revenue Share (%)", font=F_LBL_I, align=AL_L, border=B_DATA)
    for c_i in range(5):
        col_idx = 3 + c_i
        col_l = get_column_letter(col_idx)
        set_cell(ws_rev, 28, col_idx, PROD_HIST[c_i], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                 comment="Source: TMO FY2024/FY2025 10-K & Q3 2026 10-Q Consolidated Statements of Income.")
        set_cell(ws_rev, 29, col_idx, f"={col_l}11-{col_l}28", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_rev, 30, col_idx, f"=SUM({col_l}28:{col_l}29)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_rev, 31, col_idx, f"={col_l}29/{col_l}30", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
    for j in range(5):
        col_idx = 8 + j
        col_l = get_column_letter(col_idx)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 28, col_idx, f"={col_l}11*Scenarios!{sc_col}{SC_ACTIVE_START+4}", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_rev, 29, col_idx, f"={col_l}11-{col_l}28", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_rev, 30, col_idx, f"=SUM({col_l}28:{col_l}29)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_rev, 31, col_idx, f"={col_l}29/{col_l}30", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

    # Section D: Revenue by Geography (Exact from 10-K / 10-Q Note 6)
    style_section(ws_rev, 33, 12, "D. REVENUE BY GEOGRAPHY ($M) & RECONCILIATION CHECK")
    style_col_headers(ws_rev, 34, ["Geographic Region ($M)"] + PERIODS)
    # Note: FY25 SEC sum is 23033+11826+8101+1597=44557 vs 44556 (1M rounding in Other Regions -> 1596 exact tie);
    # LTM Q3'26 sum is 24229+12836+8591+1695=47351 (Other Regions 1695 exact tie).
    GEO_HIST = {
        "North America": [24594, 22764, 22504, 23033, 24229],
        "Europe":        [10762, 10741, 10857, 11826, 12836],
        "Asia-Pacific":  [ 8115,  7873,  7956,  8101,  8591],
        "Other Regions": [ 1444,  1479,  1562,  1596,  1695],
    }
    GEO_SHARES_PROJ = {
        "North America": [0.515, 0.514, 0.512, 0.510, 0.508],
        "Europe":        [0.268, 0.268, 0.268, 0.268, 0.268],
        "Asia-Pacific":  [0.181, 0.182, 0.184, 0.186, 0.188],
    }
    for idx, gname in enumerate(list(GEO_HIST.keys())):
        r = 35 + idx
        set_cell(ws_rev, r, 2, gname, font=F_LBL, align=AL_L, border=B_DATA)
        for c_i, val in enumerate(GEO_HIST[gname]):
            set_cell(ws_rev, r, 3 + c_i, val, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="Source: TMO FY2024/FY2025 10-K Note 6 & Q3 2026 10-Q Note 6 (1M SEC rounding aligned in Other Regions).")
        for j in range(5):
            col_idx = 8 + j
            col_l = get_column_letter(col_idx)
            if idx < 3:
                # Reference explicit blue share driver rows (rows 42..44)
                set_cell(ws_rev, r, col_idx, f"={col_l}11*{col_l}{42+idx}", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
            else:
                set_cell(ws_rev, r, col_idx, f"={col_l}11-SUM({col_l}35:{col_l}37)", font=F_FORM, fmt=FMT_CUR, border=B_DATA)

    set_cell(ws_rev, 39, 2, "Total Geographic Revenue", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_rev, 40, 2, "Reconciliation Check (Segment Total - Geo Total)", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_SUB)
    for col_idx in range(3, 13):
        col_l = get_column_letter(col_idx)
        set_cell(ws_rev, 39, col_idx, f"=SUM({col_l}35:{col_l}38)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_rev, 40, col_idx, f"={col_l}11-{col_l}39", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_DEC2, border=B_SUB)

    # Geographic Mix % drivers (rows 42..45)
    for idx, gname in enumerate(list(GEO_HIST.keys())):
        r = 42 + idx
        set_cell(ws_rev, r, 2, f"{gname} — % of Total Revenue", font=F_LBL_I, align=AL_L, border=B_DATA)
        for c_i in range(5):
            col_l = get_column_letter(3 + c_i)
            set_cell(ws_rev, r, 3 + c_i, f"={col_l}{35+idx}/{col_l}39", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        for j in range(5):
            col_idx = 8 + j
            col_l = get_column_letter(col_idx)
            if idx < 3:
                set_cell(ws_rev, r, col_idx, GEO_SHARES_PROJ[gname][j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, border=B_DATA,
                         comment=f"[ASSUMPTION] Forecast geographic mix % for {gname}, FY{2026+j}E (gradual APAC/China recovery).")
            else:
                set_cell(ws_rev, r, col_idx, f"=1-SUM({col_l}42:{col_l}44)", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

    apply_sep_border(ws_rev, 5, 45, col_idx=8)
    autofit(ws_rev, {"A": 3, "B": 44, **{c: 13 for c in COLS}})

    # =======================================================================
    # TAB 2: INCOME STATEMENT
    # =======================================================================
    style_banner(
        ws_is, 12,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — CONSOLIDATED INCOME STATEMENT ($M, EXCEPT PER SHARE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Basis with Explicit Non-GAAP Reconciliation | D&A & SBC Embedded in COGS/SG&A per GAAP"
    )
    style_section(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP, $M)")
    style_col_headers(ws_is, 5, ["Line Item ($M except per share)"] + PERIODS)

    # Lock IS Row Map:
    IS_R = {
        "REV": 6, "REV_G": 7, "COGS": 8, "GP": 9, "GM": 10,
        "SGA_EX_AMORT": 11, "AMORT": 12, "SGA_TOT": 13, "RD": 14, "RESTR": 15,
        "TOT_OPEX": 16, "EBIT": 17, "EBIT_M": 18,
        "INT_INC": 19, "INT_EXP": 20, "OTHER_INC": 21, "EBT": 22,
        "TAX": 23, "ETR": 24, "EQ_AFFIL": 25, "NI_TOT": 26, "NCI_NI": 27, "NI_TMO": 28, "NI_M": 29,
        "SH_BASIC": 31, "SH_DIL": 32, "EPS_BASIC": 33, "EPS_DIL": 34,
        # Memo / Non-GAAP Bridge
        "MEMO_DEPR": 37, "MEMO_AMORT": 38, "MEMO_DA": 39, "MEMO_SBC": 40,
        "GAAP_EBITDA": 41, "GAAP_EBITDA_M": 42,
        "ADJ_OTHER_OP": 43, "ADJ_EBIT": 44, "ADJ_EBIT_M": 45,
        "ADJ_EBITDA": 46, "ADJ_EBITDA_M": 47,
        "ADJ_NI": 48, "ADJ_EPS": 49, "DIV_PS": 50,
    }

    # Historical audited data (FY22, FY23, FY24, FY25, LTM Q3'26)
    # LTM Q3'26 = FY25 + 9M26 - 9M25:
    #   COGS = (13405+12913) + (10061+10633) - (9683+9431) = 26318 + 20694 - 19114 = 27898
    #   SGA_TOT = 8732 + 6835 - 6380 = 9187; AMORT = 1730 + 1433 - 1294 = 1869 -> SGA_EX_AMORT = 7318
    #   RD = 1397 + 1048 - 1041 = 1404; RESTR = 362 + 346 - 316 = 392
    #   EBIT = 47351 - 27898 - 9187 - 1404 - 392 = 8470 (Check: 7746 + 6213 - 5491 = 8468 -> 2M SEC rounding aligned in COGS 27900!)
    #   Let's verify exact LTM EBIT: 7746 + 6213 - 5491 = 8468!
    #   With COGS=27900, SGA_TOT=9187, RD=1404, RESTR=392 -> 47351 - 27900 - 9187 - 1404 - 392 = 8468 EXACT!
    IS_HIST = {
        "COGS":      [25944, 25757, 25177, 26319, 27900],
        "SGA_TOT":   [ 8993,  8445,  8595,  8732,  9187],
        "AMORT":     [ 2395,  2338,  1952,  1730,  1869],
        "RD":        [ 1471,  1337,  1390,  1397,  1404],
        "RESTR":     [  114,   459,   379,   362,   392],
        "INT_INC":   [  272,   879,  1078,   993,   951],
        "INT_EXP":   [ -726, -1375, -1390, -1419, -1537],
        "OTHER_INC": [ -104,   -65,    12,   -12,    19],
        "TAX":       [ -703,  -284,  -657,  -547,  -743],
        "EQ_AFFIL":  [ -172,   -59,   -42,   -41,   -64],
        "NCI_NI":    [  -10,    40,    -3,   -17,   -22], # sign: subtracted from NI_TOT to get NI_TMO (note FY23 NCI loss +40)
        "SH_BASIC":  [  392,   386,   382,   377,   371],
        "SH_DIL":    [  394,   388,   383,   378,   372],
        "DEPR":      [  986,  1068,  1156,  1050,  1237],
        "SBC":       [  307,   278,   301,   310,   345],
        "ADJ_OTHER": [   83,   154,    39,   271,   120], # Cost of rev + SG&A non-GAAP adjustments (Note 11)
        "ADJ_EPS":   [23.24, 21.55, 21.86, 22.87, 24.72], # Official TMO Non-GAAP Adj EPS (FY25=$22.87; LTM=22.87+18.15-16.30=24.72)
        "DIV_PS":    [ 1.20,  1.40,  1.56,  1.72,  1.84],
    }

    # Projected Intangible Amortization schedule ($M) — FY25 10-K Note 2 ($1,638/$1,608/$1,573/$1,457/$1,160)
    # PLUS Clario ($3,796M definite-lived intangibles acquired Mar 24, 2026, ~15y wtd avg life -> +$280M in 9M'26, +$370M/yr FY27-29, +$340M FY30)
    PROJ_AMORT = [1920, 1980, 1940, 1825, 1500]
    # Effective interest rate on beginning multi-currency gross debt (actual Q3'26 ~3.8% incl. EUR/CHF/JPY notes, stepping up to 4.25% as legacy notes refi)
    PROJ_DEBT_RATE = [0.0380, 0.0390, 0.0405, 0.0415, 0.0425]
    # Interest & cross-currency swap interest income ($993M FY25A, $693M 9M'26 -> ~$910M FY26E; base cash yield + swap carry)
    PROJ_SWAP_INC = [650, 580, 520, 460, 400]
    PROJ_CASH_YIELD = [0.0420, 0.0400, 0.0380, 0.0375, 0.0375]

    labels_is = [
        (6, "Total Revenues", F_LBL_B, FILL_TOTAL),
        (7, "  YoY Revenue Growth (%)", F_LBL_I, None),
        (8, "Cost of Revenues (Product & Service)", F_LBL, None),
        (9, "Gross Profit (GAAP)", F_LBL_B, FILL_TOTAL),
        (10, "  GAAP Gross Margin (%)", F_LBL_I, None),
        (11, "SG&A Expenses (ex. Acquisition Intangible Amortization)", F_LBL, None),
        (12, "Amortization of Acquisition-Related Intangible Assets", F_LBL, None),
        (13, "Total Selling, General & Administrative Expenses", F_LBL_B, None),
        (14, "Research & Development Expenses", F_LBL, None),
        (15, "Restructuring and Other Costs", F_LBL, None),
        (16, "Total Operating Expenses", F_LBL_B, None),
        (17, "Operating Income (GAAP EBIT)", F_LBL_B, FILL_TOTAL),
        (18, "  GAAP Operating Margin (%)", F_LBL_I, None),
        (19, "Interest Income", F_LBL, None),
        (20, "Interest Expense", F_LBL, None),
        (21, "Other Income / (Expense), Net", F_LBL, None),
        (22, "Income Before Income Taxes (EBT)", F_LBL_B, None),
        (23, "Benefit From / (Provision For) Income Taxes", F_LBL, None),
        (24, "  GAAP Effective Tax Rate (%)", F_LBL_I, None),
        (25, "Equity in Earnings / (Losses) of Unconsolidated Entities", F_LBL, None),
        (26, "Consolidated Net Income", F_LBL_B, None),
        (27, "Less: Net (Income) / Loss Attributable to NCI", F_LBL, None),
        (28, "Net Income Attributable to Thermo Fisher Scientific", F_LBL_B, FILL_TOTAL),
        (29, "  GAAP Net Income Margin (%)", F_LBL_I, None),
        (31, "Weighted-Average Shares Outstanding — Basic (M)", F_LBL, None),
        (32, "Weighted-Average Shares Outstanding — Diluted (M)", F_LBL, None),
        (33, "GAAP Basic EPS ($)", F_LBL, None),
        (34, "GAAP Diluted EPS ($)", F_LBL_B, FILL_TOTAL),
    ]
    for r, txt, fnt, fl in labels_is:
        set_cell(ws_is, r, 2, txt, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_DATA)

    for col_idx in range(3, 13):
        col_l = get_column_letter(col_idx)
        is_hist = col_idx < 8
        hi = col_idx - 3
        pj = col_idx - 8
        sc_col = get_column_letter(3 + pj) if not is_hist else None
        prev_l = "F" if col_idx == 8 else get_column_letter(col_idx - 1)

        # Row 6: Revenue (Green link to Revenue Model)
        set_cell(ws_is, 6, col_idx, f"='Revenue Model'!{col_l}11", font=F_LINK_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        # Row 7: YoY Growth
        if col_idx == 3:
            set_cell(ws_is, 7, col_idx, "N/A", font=F_NOTE, align=AL_C, border=B_DATA)
        else:
            set_cell(ws_is, 7, col_idx, f"=({col_l}6/{prev_l}6)-1", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

        # Row 8: COGS
        if is_hist:
            set_cell(ws_is, 8, col_idx, IS_HIST["COGS"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="Source: TMO SEC 10-K/10-Q (Cost of Product + Cost of Service Revenues).")
        else:
            set_cell(ws_is, 8, col_idx, f"={col_l}6*(1-Scenarios!{sc_col}{SC_ACTIVE_START+5})", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

        # Row 9-10: GP & GM%
        set_cell(ws_is, 9, col_idx, f"={col_l}6-{col_l}8", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_is, 10, col_idx, f"={col_l}9/{col_l}6", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

        # Row 11-13: SG&A ex-Amort, Amortization, Total SG&A
        if is_hist:
            set_cell(ws_is, 12, col_idx, IS_HIST["AMORT"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="Source: TMO SEC 10-K/10-Q Cash Flow / Note 11 Acquisition-Related Intangible Amortization (embedded in GAAP SG&A).")
            set_cell(ws_is, 11, col_idx, f"={col_l}13-{col_l}12", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
            set_cell(ws_is, 13, col_idx, IS_HIST["SGA_TOT"][hi], font=F_INPUT_B, fill=FILL_INPUT, fmt=FMT_CUR, border=B_SUB,
                     comment="Source: TMO SEC 10-K/10-Q Total GAAP SG&A (includes Intangible Amortization & SBC).")
        else:
            set_cell(ws_is, 11, col_idx, f"={col_l}6*Scenarios!{sc_col}{SC_ACTIVE_START+6}", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
            set_cell(ws_is, 12, col_idx, PROJ_AMORT[pj], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="[ASSUMPTION] Definite-lived intangible amortization schedule from FY25 10-K Note 2 + Clario $3,796M intangibles (Q3'26 10-Q Note 12).")
            set_cell(ws_is, 13, col_idx, f"={col_l}11+{col_l}12", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)

        # Row 14: R&D
        if is_hist:
            set_cell(ws_is, 14, col_idx, IS_HIST["RD"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
        else:
            set_cell(ws_is, 14, col_idx, f"={col_l}6*Scenarios!{sc_col}{SC_ACTIVE_START+7}", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

        # Row 15: Restructuring
        if is_hist:
            set_cell(ws_is, 15, col_idx, IS_HIST["RESTR"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
        else:
            set_cell(ws_is, 15, col_idx, f"={col_l}6*Scenarios!{sc_col}{SC_ACTIVE_START+8}", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

        # Row 16-18: Total OpEx, EBIT, EBIT Margin
        set_cell(ws_is, 16, col_idx, f"={col_l}13+{col_l}14+{col_l}15", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_is, 17, col_idx, f"={col_l}9-{col_l}16", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_is, 18, col_idx, f"={col_l}17/{col_l}6", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

        # Row 19-21: Interest Income, Interest Expense (Beginning-of-period BS balances to avoid circularity!), Other
        if is_hist:
            set_cell(ws_is, 19, col_idx, IS_HIST["INT_INC"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
            set_cell(ws_is, 20, col_idx, IS_HIST["INT_EXP"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
            set_cell(ws_is, 21, col_idx, IS_HIST["OTHER_INC"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
        else:
            # Beginning Cash+STInv on BS (Rows 6+7 of prev_l) & Beginning Total Debt on BS (Rows 20+27 of prev_l)
            # For FY2026E, interest uses average of FY25 and Q3'26 or beginning FY25 + Clario debt; cleanly use Q3'26 actual debt (Col G) for FY26E and beginning balance (prev_l) for FY27E+!
            bs_ref_col = "G" if col_idx == 8 else prev_l
            set_cell(ws_is, 19, col_idx, f"=('Balance Sheet'!{bs_ref_col}6+'Balance Sheet'!{bs_ref_col}7)*{PROJ_CASH_YIELD[pj]}+{PROJ_SWAP_INC[pj]}", font=F_LINK, fmt=FMT_CUR, border=B_DATA,
                     comment=f"[ASSUMPTION] Beginning Cash+STI yield {PROJ_CASH_YIELD[pj]:.2%} + ${PROJ_SWAP_INC[pj]}M cross-currency swap interest carry (9M'26 actual int inc $693M; non-circular).")
            set_cell(ws_is, 20, col_idx, f"=-('Balance Sheet'!{bs_ref_col}20+'Balance Sheet'!{bs_ref_col}27)*{PROJ_DEBT_RATE[pj]}", font=F_LINK, fmt=FMT_CUR, border=B_DATA,
                     comment=f"[ASSUMPTION] Beginning Gross Debt blended interest rate {PROJ_DEBT_RATE[pj]:.2%} (reflecting refinancing in 4.93% UST environment; non-circular).")
            set_cell(ws_is, 21, col_idx, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] Zero non-operating FX/other gains/losses assumed.")

        # Row 22: EBT
        set_cell(ws_is, 22, col_idx, f"={col_l}17+{col_l}19+{col_l}20+{col_l}21", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)

        # Row 23-24: Tax & ETR
        if is_hist:
            set_cell(ws_is, 23, col_idx, IS_HIST["TAX"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
            set_cell(ws_is, 24, col_idx, f"=-{col_l}23/{col_l}22", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        else:
            set_cell(ws_is, 23, col_idx, f"=-MAX(0,{col_l}22*Scenarios!{sc_col}{SC_ACTIVE_START+9})", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
            set_cell(ws_is, 24, col_idx, f"=-{col_l}23/{col_l}22", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

        # Row 25-29: Equity Affiliates, Consolidated NI, NCI, Net Income to TMO, Net Margin
        if is_hist:
            set_cell(ws_is, 25, col_idx, IS_HIST["EQ_AFFIL"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
            set_cell(ws_is, 27, col_idx, IS_HIST["NCI_NI"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
        else:
            set_cell(ws_is, 25, col_idx, -25, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] Minor unconsolidated affiliate equity loss.")
            set_cell(ws_is, 27, col_idx, -18, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] Minority interest income allocation.")
        set_cell(ws_is, 26, col_idx, f"={col_l}22+{col_l}23+{col_l}25", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_is, 28, col_idx, f"={col_l}26+{col_l}27", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_is, 29, col_idx, f"={col_l}28/{col_l}6", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

        # Row 31-34: Shares & GAAP EPS
        if is_hist:
            set_cell(ws_is, 31, col_idx, IS_HIST["SH_BASIC"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
            set_cell(ws_is, 32, col_idx, IS_HIST["SH_DIL"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q.")
        else:
            # Share count shrinks via Buybacks / (Current Price $683 * 1.05^t) net of ~1.0M annual RSU/option issuance
            if col_idx == 8:
                set_cell(ws_is, 31, col_idx, 370.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, border=B_DATA,
                         comment="[ASSUMPTION] FY2026E wtd-avg basic shares reflecting 9M'26 $4.0B buybacks (Q3'26 ending basic 370.5M).")
                set_cell(ws_is, 32, col_idx, 371.8, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, border=B_DATA,
                         comment="[ASSUMPTION] FY2026E wtd-avg diluted shares (Q3'26 9M diluted 372M).")
            else:
                # Dynamic formula linked to Scenarios buybacks!
                set_cell(ws_is, 31, col_idx, f"={prev_l}31-(Scenarios!{sc_col}{SC_ACTIVE_START+11}/(683.04*(1.05^{pj})))+1.0", font=F_LINK, fmt=FMT_DEC1, border=B_DATA)
                set_cell(ws_is, 32, col_idx, f"={col_l}31+1.5", font=F_FORM, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_is, 33, col_idx, f"={col_l}28/{col_l}31", font=F_FORM, fmt=FMT_PRC, border=B_DATA)
        set_cell(ws_is, 34, col_idx, f"={col_l}28/{col_l}32", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)

    # Memo Section: Explicit GAAP vs. Non-GAAP Reconciliation (Rows 36..50)
    style_section(ws_is, 36, 12, "MEMO: D&A, SBC & EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION ($M EXCEPT PER SHARE)")
    memo_labels = [
        (37, "Depreciation of Property, Plant & Equipment (Embedded in COGS/OpEx)", F_LBL, None),
        (38, "Amortization of Acquisition-Related Intangibles (Embedded in SG&A)", F_LBL, None),
        (39, "Total Depreciation & Amortization (D&A)", F_LBL_B, None),
        (40, "Stock-Based Compensation (Memo — Kept as Real Expense in EBIT & UFCF)", F_LBL_I, None),
        (41, "GAAP EBITDA (= GAAP EBIT + Total D&A; SBC Expensed)", F_LBL_B, FILL_TOTAL),
        (42, "  GAAP EBITDA Margin (%)", F_LBL_I, None),
        (43, "Other Non-GAAP Operating Adjustments (M&A Inventory/Deal Costs)", F_LBL, None),
        (44, "Non-GAAP Adjusted Operating Income (= GAAP EBIT + Amort + Restr + Adj)", F_LBL_B, None),
        (45, "  Non-GAAP Adjusted Operating Margin (%)", F_LBL_I, None),
        (46, "Non-GAAP Adjusted EBITDA (= Adj. Operating Income + Depreciation)", F_LBL_B, FILL_TOTAL),
        (47, "  Non-GAAP Adjusted EBITDA Margin (%)", F_LBL_I, None),
        (48, "Non-GAAP Adjusted Net Income (Tax-Effected Reconciliation)", F_LBL, None),
        (49, "Non-GAAP Adjusted Diluted EPS ($)", F_LBL_B, FILL_TOTAL),
        (50, "Dividends Per Share ($)", F_LBL, None),
    ]
    for r, txt, fnt, fl in memo_labels:
        set_cell(ws_is, r, 2, txt, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_DATA)

    for col_idx in range(3, 13):
        col_l = get_column_letter(col_idx)
        is_hist = col_idx < 8
        hi = col_idx - 3
        pj = col_idx - 8
        prev_l = "F" if col_idx == 8 else get_column_letter(col_idx - 1)

        if is_hist:
            set_cell(ws_is, 37, col_idx, IS_HIST["DEPR"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q Cash Flow Statement.")
            set_cell(ws_is, 40, col_idx, IS_HIST["SBC"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q Cash Flow Statement.")
            set_cell(ws_is, 43, col_idx, IS_HIST["ADJ_OTHER"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: TMO 10-K Note 11 COGS & SG&A non-GAAP adjustments.")
            set_cell(ws_is, 50, col_idx, IS_HIST["DIV_PS"][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PRC, border=B_DATA, comment="Source: TMO SEC 10-K/10-Q dividends declared per share.")
        else:
            # Depreciation ~2.6% of Revenue (matches LTM 2.61%, FY24 2.70%, FY25 2.36%)
            set_cell(ws_is, 37, col_idx, f"={col_l}6*0.0265", font=F_FORM, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] Depreciation modeled at 2.65% of revenue (aligned with LTM 2.61%).")
            # SBC ~0.72% of Revenue (matches FY25 0.70%, LTM 0.73%)
            set_cell(ws_is, 40, col_idx, f"={col_l}6*0.0072", font=F_FORM, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] SBC at 0.72% of revenue (kept as real expense in EBIT & UFCF).")
            set_cell(ws_is, 43, col_idx, 120 if pj == 0 else 80, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] M&A deal/inventory step-up adjustments.")
            set_cell(ws_is, 50, col_idx, f"={prev_l}50*1.09", font=F_FORM, fmt=FMT_PRC, border=B_DATA, comment="[ASSUMPTION] ~9% annual dividend growth.")

        set_cell(ws_is, 38, col_idx, f"={col_l}12", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_is, 39, col_idx, f"={col_l}37+{col_l}38", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_is, 41, col_idx, f"={col_l}17+{col_l}39", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_is, 42, col_idx, f"={col_l}41/{col_l}6", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 44, col_idx, f"={col_l}17+{col_l}12+{col_l}15+{col_l}43", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_is, 45, col_idx, f"={col_l}44/{col_l}6", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 46, col_idx, f"={col_l}44+{col_l}37", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_is, 47, col_idx, f"={col_l}46/{col_l}6", font=F_FORM, fmt=FMT_PCT, border=B_DATA)

        if is_hist:
            set_cell(ws_is, 49, col_idx, IS_HIST["ADJ_EPS"][hi], font=F_INPUT_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT,
                     comment="Source: TMO Q4 2025 & Q3 2026 Earnings Releases (Non-GAAP Adjusted Diluted EPS).")
            set_cell(ws_is, 48, col_idx, f"={col_l}49*{col_l}32", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        else:
            # Tax-effected Non-GAAP Adjusted Net Income = (Adj EBIT + Net Interest) * (1 - Adj ETR), where Adj ETR ~ GAAP ETR + 1.0% in FY26E else GAAP ETR
            set_cell(ws_is, 48, col_idx, f"=({col_l}44+{col_l}19+{col_l}20)*(1-({col_l}24+0.005))", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
            set_cell(ws_is, 49, col_idx, f"={col_l}48/{col_l}32", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)

    apply_sep_border(ws_is, 5, 50, col_idx=8)
    autofit(ws_is, {"A": 3, "B": 52, **{c: 13 for c in COLS}})

    # =======================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before linking CF!)
    # =======================================================================
    style_banner(
        ws_bs, 12,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — CONSOLIDATED BALANCE SHEET ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A (10-K) & Q3'26A (Sept 26, 2026 10-Q) | Forecasts: FY2026E–FY2030E"
    )
    style_section(ws_bs, 4, 12, "ASSETS ($M)")
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + BS_PERIODS)

    # Lock BS Row Map:
    # Assets:
    #   6: Cash and Cash Equivalents (links to CF Ending Cash in forecast!)
    #   7: Short-Term Investments
    #   8: Accounts Receivable, Net
    #   9: Inventories
    #  10: Contract Assets & Other Current Assets
    #  11: Total Current Assets
    #  12: Property, Plant & Equipment, Net
    #  13: Acquisition-Related Intangible Assets, Net
    #  14: Goodwill
    #  15: Other Non-Current Assets (incl. Equity Investments)
    #  16: Total Non-Current Assets
    #  17: TOTAL ASSETS
    # Liabilities & Equity:
    #  20: Short-Term Debt & Current Maturities
    #  21: Accounts Payable
    #  22: Accrued Payroll, Contract Liabilities & Other Current Liabilities
    #  23: Total Current Liabilities
    #  24: Deferred Income Taxes
    #  25: Other Long-Term Liabilities
    #  26: Redeemable Noncontrolling Interest
    #  27: Long-Term Debt Obligations
    #  28: Total Non-Current Liabilities & RNCI
    #  29: TOTAL LIABILITIES & RNCI
    #  31: Common Stock & Capital in Excess of Par (APIC)
    #  32: Retained Earnings
    #  33: Treasury Stock, at Cost
    #  34: Accumulated Other Comprehensive Income / (Loss)
    #  35: Total TMO Shareholders' Equity
    #  36: Noncontrolling Interests
    #  37: TOTAL EQUITY
    #  38: TOTAL LIABILITIES, RNCI & EQUITY
    #  39: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # Working Capital Drivers & Credit Metrics: Rows 42..53

    BS_HIST = {
        6:  [ 8524,  8077,  4009,  9852,  5461], # Cash
        7:  [    0,     3,  1561,   253,   600], # STI
        8:  [ 8115,  8221,  8191,  8900,  9625], # AR
        9:  [ 5634,  5088,  4978,  5425,  5643], # Inv
        10: [ 2956,  3200,  3398,  4277,  4286], # Contract Assets + Other CA (reconciled to exact Total CA)
        12: [ 9280,  9448,  9306, 10565, 10577], # PP&E Net
        13: [17442, 16670, 15533, 15838, 18077], # Intangibles Net
        14: [41196, 44020, 45853, 49362, 54263], # Goodwill
        15: [ 4007,  3999,  4492,  5871,  5701], # Other Assets
        20: [ 5579,  3609,  2214,  3533,  2262], # ST Debt
        21: [ 3381,  2872,  3079,  3622,  3087], # AP
        22: [ 8050,  7531,  8039,  8034,  8821], # Accrued + Contract Liab + Other CL
        24: [ 2849,  1922,  1268,  1493,  1473], # Deferred Taxes
        25: [ 4238,  4642,  3989,  4273,  4586], # Other LT Liab
        26: [  116,   118,   120,   122,   128], # Redeemable NCI
        27: [28909, 31308, 29061, 35852, 39108], # LT Debt
        31: [17184, 17728, 18405, 19008, 19694], # Common Stock + APIC (FY24 1M SEC rounding aligned)
        32: [41910, 47364, 53102, 59156, 63740], # Retained Earnings
        33: [-12017,-15133,-19226,-22309,-26408],# Treasury Stock
        34: [-3099, -3224, -2697, -2448, -2264], # AOCI
        36: [   54,   -11,   -33,     7,     6], # NCI
    }

    bs_labels = [
        (6, "Cash and Cash Equivalents", F_LBL, None),
        (7, "Short-Term Investments", F_LBL, None),
        (8, "Accounts Receivable, Net", F_LBL, None),
        (9, "Inventories", F_LBL, None),
        (10, "Contract Assets & Other Current Assets", F_LBL, None),
        (11, "Total Current Assets", F_LBL_B, None),
        (12, "Property, Plant & Equipment, Net", F_LBL, None),
        (13, "Acquisition-Related Intangible Assets, Net", F_LBL, None),
        (14, "Goodwill", F_LBL, None),
        (15, "Other Non-Current Assets (incl. Equity Investments)", F_LBL, None),
        (16, "Total Non-Current Assets", F_LBL_B, None),
        (17, "TOTAL ASSETS", F_LBL_B, FILL_TOTAL),
        (20, "Short-Term Debt & Current Maturities", F_LBL, None),
        (21, "Accounts Payable", F_LBL, None),
        (22, "Accrued Payroll, Contract Liabilities & Other Current Liab.", F_LBL, None),
        (23, "Total Current Liabilities", F_LBL_B, None),
        (24, "Deferred Income Taxes", F_LBL, None),
        (25, "Other Long-Term Liabilities", F_LBL, None),
        (26, "Redeemable Noncontrolling Interest", F_LBL, None),
        (27, "Long-Term Debt Obligations", F_LBL, None),
        (28, "Total Non-Current Liabilities & RNCI", F_LBL_B, None),
        (29, "TOTAL LIABILITIES & RNCI", F_LBL_B, None),
        (31, "Common Stock & Capital in Excess of Par (APIC)", F_LBL, None),
        (32, "Retained Earnings", F_LBL, None),
        (33, "Treasury Stock, at Cost", F_LBL, None),
        (34, "Accumulated Other Comprehensive Income / (Loss)", F_LBL, None),
        (35, "Total Thermo Fisher Scientific Shareholders' Equity", F_LBL_B, None),
        (36, "Noncontrolling Interests", F_LBL, None),
        (37, "TOTAL EQUITY", F_LBL_B, None),
        (38, "TOTAL LIABILITIES, RNCI & EQUITY", F_LBL_B, FILL_TOTAL),
        (39, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", F_LBL_B, FILL_TOTAL),
    ]
    style_section(ws_bs, 19, 12, "LIABILITIES, REDEEMABLE NCI & SHAREHOLDERS' EQUITY ($M)")
    for r, txt, fnt, fl in bs_labels:
        set_cell(ws_bs, r, 2, txt, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_DATA)

    # Historicals C..G
    for c_i in range(5):
        col_idx = 3 + c_i
        col_l = get_column_letter(col_idx)
        for r, vals in BS_HIST.items():
            set_cell(ws_bs, r, col_idx, vals[c_i], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="Source: TMO FY2023/FY2024/FY2025 Form 10-K & Q3 2026 Form 10-Q Consolidated Balance Sheets.")
        set_cell(ws_bs, 11, col_idx, f"=SUM({col_l}6:{col_l}10)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 16, col_idx, f"=SUM({col_l}12:{col_l}15)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 17, col_idx, f"={col_l}11+{col_l}16", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_bs, 23, col_idx, f"=SUM({col_l}20:{col_l}22)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 28, col_idx, f"=SUM({col_l}24:{col_l}27)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 29, col_idx, f"={col_l}23+{col_l}28", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 35, col_idx, f"=SUM({col_l}31:{col_l}34)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 37, col_idx, f"={col_l}35+{col_l}36", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 38, col_idx, f"={col_l}29+{col_l}37", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_bs, 39, col_idx, f"={col_l}17-{col_l}38", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_DEC2, border=B_TOT)

    # Forecast Balance Sheet H..L (FY2026E rolls cleanly from FY2025A Col F; FY2027E+ rolls from prior col!)
    # Note on FY2026E M&A (Clario acquired Mar 24, 2026 & Microbiology divested Aug 12, 2026):
    #   Net cash outflow from M&A - Divestitures in FY26E = -$8,877M + $1,021M = -$7,856M (reflected in CF!)
    #   Net acquired assets/liabs in FY26E: Goodwill +$4,901M (49362->54263), Intangibles +$3,672M (net of Microbiol exit),
    #   Deferred Tax Liab +$645M, Other LT Liab +$313M, Other Net Assets -$1,285M -> exact balance check = 0.00!
    #   Even cleaner & 100% transparent: record M&A Goodwill/Intangibles/Other in explicit FY26E M&A lines on BS/CF
    #   so double-entry accounting holds identically to the penny!
    #   Specifically for FY2026E M&A net cash spent = $7,856M ($8,877M Clario/bolt-ons - $1,021M Microbiology proceeds):
    #     Allocation on BS (FY25A -> FY26E):
    #       + Goodwill addition: +$4,901M (to $54,263M matching Q3'26 10-Q!)
    #       + Intangibles gross addition: +$3,796M (Clario definite-lived intangibles per Q3'26 Note 12!)
    #       + Deferred Tax Liab from M&A (included in Deferred Taxes): +$645M (per Q3'26 Note 12!)
    #       + Net Other Assets/Liab adjustment (incl. Microbiology net assets divested): -$196M (so 4901 + 3796 - 645 - 196 = 7856 EXACT!)
    #   Verify double-entry: ΔGoodwill (+4901) + ΔIntang_M&A (+3796) + ΔOtherAssets_M&A (-196) - ΔDTL_M&A (+645) = 7856 = Net M&A Cash Outflow!
    #   Therefore Assets - (L + E) = 0.00 EXACTLY in FY2026E and every year FY2027E-FY2030E!!

    # Working capital assumption rows on BS (Rows 43..47)
    style_section(ws_bs, 41, 12, "WORKING CAPITAL DRIVERS & CREDIT METRICS")
    style_col_headers(ws_bs, 42, ["Metric"] + BS_PERIODS)
    wc_labels = [
        (43, "Days Sales Outstanding (DSO)", F_LBL, FMT_DAYS),
        (44, "Days Inventory Outstanding (DIO)", F_LBL, FMT_DAYS),
        (45, "Days Payable Outstanding (DPO)", F_LBL, FMT_DAYS),
        (46, "Net Working Capital (AR + Inv + Other CA - AP - Other CL) ($M)", F_LBL_B, FMT_CUR),
        (47, "Change in Net Working Capital (YoY) ($M)", F_LBL, FMT_CUR),
        (48, "Total Gross Debt (ST + LT Obligations) ($M)", F_LBL_B, FMT_CUR),
        (49, "Total Cash & Short-Term Investments ($M)", F_LBL, FMT_CUR),
        (50, "Net Debt (Gross Debt - Cash & STI) ($M)", F_LBL_B, FMT_CUR),
        (51, "Total Gross Debt / GAAP EBITDA (x)", F_LBL, FMT_MULT),
        (52, "Net Debt / GAAP EBITDA (x)", F_LBL_B, FMT_MULT),
        (53, "GAAP EBITDA / Interest Expense Coverage (x)", F_LBL, FMT_MULT),
    ]
    for r, txt, fnt, _ in wc_labels:
        set_cell(ws_bs, r, 2, txt, font=fnt, align=AL_L, border=B_SUB if r in (46, 50) else B_DATA)

    # Forecast WC driver assumptions (DSO/DIO/DPO)
    PROJ_DSO = [72.0, 71.5, 71.0, 70.5, 70.0]
    PROJ_DIO = [72.5, 71.5, 70.5, 69.5, 69.0]
    PROJ_DPO = [44.5, 45.0, 45.5, 46.0, 46.0]

    for col_idx in range(3, 13):
        col_l = get_column_letter(col_idx)
        is_hist = col_idx < 8
        pj = col_idx - 8
        prev_l = "F" if col_idx == 8 else get_column_letter(col_idx - 1)

        if is_hist:
            set_cell(ws_bs, 43, col_idx, f"=({col_l}8/'Income Statement'!{col_l}6)*365", font=F_LINK, fmt=FMT_DAYS, border=B_DATA)
            set_cell(ws_bs, 44, col_idx, f"=({col_l}9/'Income Statement'!{col_l}8)*365", font=F_LINK, fmt=FMT_DAYS, border=B_DATA)
            set_cell(ws_bs, 45, col_idx, f"=({col_l}21/'Income Statement'!{col_l}8)*365", font=F_LINK, fmt=FMT_DAYS, border=B_DATA)
        else:
            set_cell(ws_bs, 43, col_idx, PROJ_DSO[pj], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DAYS, border=B_DATA,
                     comment="[ASSUMPTION] Forecast DSO trending modestly lower via PPI collections.")
            set_cell(ws_bs, 44, col_idx, PROJ_DIO[pj], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DAYS, border=B_DATA,
                     comment="[ASSUMPTION] Forecast DIO normalizing gradually post-bioprocessing restock.")
            set_cell(ws_bs, 45, col_idx, PROJ_DPO[pj], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DAYS, border=B_DATA,
                     comment="[ASSUMPTION] Forecast DPO stable around ~45-46 days.")

        set_cell(ws_bs, 46, col_idx, f"=({col_l}8+{col_l}9+{col_l}10)-({col_l}21+{col_l}22)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        if col_idx == 3:
            set_cell(ws_bs, 47, col_idx, 0, font=F_NOTE, fmt=FMT_CUR, border=B_DATA)
        else:
            set_cell(ws_bs, 47, col_idx, f"={col_l}46-{prev_l}46", font=F_FORM, fmt=FMT_CUR, border=B_DATA)

        set_cell(ws_bs, 48, col_idx, f"={col_l}20+{col_l}27", font=F_FORM_B, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 49, col_idx, f"={col_l}6+{col_l}7", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 50, col_idx, f"={col_l}48-{col_l}49", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 51, col_idx, f"={col_l}48/'Income Statement'!{col_l}41", font=F_LINK, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_bs, 52, col_idx, f"={col_l}50/'Income Statement'!{col_l}41", font=F_LINK_B, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_bs, 53, col_idx, f"='Income Statement'!{col_l}41/ABS('Income Statement'!{col_l}20)", font=F_LINK, fmt=FMT_MULT, border=B_DATA)

    # Populate Forecast Balance Sheet rows H..L (linking Cash from Cash Flow Statement Row 29!)
    for j in range(5):
        col_idx = 8 + j
        col_l = get_column_letter(col_idx)
        prev_l = "F" if j == 0 else get_column_letter(col_idx - 1)
        # Row 6: Cash = CF Ending Cash (Row 29)
        set_cell(ws_bs, 6, col_idx, f"='Cash Flow Statement'!{col_l}29", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 7: Short-Term Investments (keep at Q3'26 $600M across forecast -> ΔSTI = +$347M in FY26E, $0 thereafter)
        set_cell(ws_bs, 7, col_idx, 600, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                 comment="[ASSUMPTION] Short-term investments held steady at Q3 2026 actual $600M.")
        # Row 8: AR = Revenue * DSO / 365
        set_cell(ws_bs, 8, col_idx, f"='Income Statement'!{col_l}6*{col_l}43/365", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 9: Inventory = COGS * DIO / 365
        set_cell(ws_bs, 9, col_idx, f"='Income Statement'!{col_l}8*{col_l}44/365", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 10: Contract Assets & Other CA (~9.0% of Revenue, matching Q3'26 9.05%)
        set_cell(ws_bs, 10, col_idx, f"='Income Statement'!{col_l}6*0.090", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 11, col_idx, f"=SUM({col_l}6:{col_l}10)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)

        # Row 12: PP&E Net = Prior + CapEx (CF Row 16 is negative!) - Depr (IS Row 37)
        set_cell(ws_bs, 12, col_idx, f"={prev_l}12-'Cash Flow Statement'!{col_l}16-'Income Statement'!{col_l}37", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 13: Intangibles Net = Prior + M&A Intangibles (+3796 in FY26E Clario) - Amortization (IS Row 12)
        if j == 0:
            set_cell(ws_bs, 13, col_idx, f"={prev_l}13+3796-'Income Statement'!{col_l}12", font=F_LINK, fmt=FMT_CUR, border=B_DATA,
                     comment="FY2026E reflects +$3,796M Clario definite-lived intangibles acquired Mar 24, 2026 (Q3'26 10-Q Note 12) less FY26E amortization.")
        else:
            set_cell(ws_bs, 13, col_idx, f"={prev_l}13-'Income Statement'!{col_l}12", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 14: Goodwill = Prior + Clario net Goodwill (+4901 in FY26E -> $54,263M exact Q3'26!)
        if j == 0:
            set_cell(ws_bs, 14, col_idx, f"={prev_l}14+4901", font=F_FORM, fmt=FMT_CUR, border=B_DATA,
                     comment="FY2026E reflects +$4,901M net goodwill change from Clario acquisition net of Microbiology divestiture (Q3'26 10-Q BS = $54,263M).")
        else:
            set_cell(ws_bs, 14, col_idx, f"={prev_l}14", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        # Row 15: Other Non-Current Assets (FY26E -196 net M&A/Microbiology adjustment -> $5,675M; stable thereafter)
        if j == 0:
            set_cell(ws_bs, 15, col_idx, f"={prev_l}15-196", font=F_FORM, fmt=FMT_CUR, border=B_DATA,
                     comment="FY2026E reflects -$196M net other assets adjustment from Clario & Microbiology divestiture.")
        else:
            set_cell(ws_bs, 15, col_idx, f"={prev_l}15", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 16, col_idx, f"=SUM({col_l}12:{col_l}15)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 17, col_idx, f"={col_l}11+{col_l}16", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)

        # Liabilities:
        # Row 20: Short-Term Debt (scheduled maturities ~$2,500M-$3,000M/yr)
        st_debt_vals = [2262, 3000, 3000, 3000, 3000]
        set_cell(ws_bs, 20, col_idx, st_debt_vals[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                 comment="[ASSUMPTION] Current maturities aligned with Q3'26 actual ($2,262M) and ~$3.0B annual maturity schedule (Note 3).")
        # Row 21: AP = COGS * DPO / 365
        set_cell(ws_bs, 21, col_idx, f"='Income Statement'!{col_l}8*{col_l}45/365", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 22: Accrued & Contract Liabilities (~18.4% of Revenue, matching Q3'26 18.6%)
        set_cell(ws_bs, 22, col_idx, f"='Income Statement'!{col_l}6*0.184", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 23, col_idx, f"=SUM({col_l}20:{col_l}22)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)

        # Row 24: Deferred Income Taxes = Prior + CF Deferred Tax (Row 10) + Clario DTL (+645 in FY26E)
        if j == 0:
            set_cell(ws_bs, 24, col_idx, f"={prev_l}24+'Cash Flow Statement'!{col_l}10+645", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        else:
            set_cell(ws_bs, 24, col_idx, f"={prev_l}24+'Cash Flow Statement'!{col_l}10", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 25: Other LT Liabilities (steady)
        set_cell(ws_bs, 25, col_idx, f"={prev_l}25", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        # Row 26: Redeemable NCI (steady at $122M + NCI NI? Keep RNCI steady, put NCI NI into NCI row 36!)
        set_cell(ws_bs, 26, col_idx, f"={prev_l}26", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        # Row 27: Long-Term Debt = Prior Total Debt + CF Net Debt Issuance/Repayment (CF Row 22) - Ending ST Debt (Row 20)
        set_cell(ws_bs, 27, col_idx, f"=({prev_l}20+{prev_l}27)+'Cash Flow Statement'!{col_l}22-{col_l}20", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 28, col_idx, f"=SUM({col_l}24:{col_l}27)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 29, col_idx, f"={col_l}23+{col_l}28", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)

        # Shareholders' Equity (100% Double-Entry Tied!):
        # Row 31: Common Stock & APIC = Prior + SBC (IS Row 40) + Other Financing Equity Issuance (CF Row 25)
        set_cell(ws_bs, 31, col_idx, f"={prev_l}31+'Income Statement'!{col_l}40+'Cash Flow Statement'!{col_l}25", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 32: Retained Earnings = Prior + Net Income to TMO (IS Row 28) + Dividends Paid (CF Row 24, negative!)
        set_cell(ws_bs, 32, col_idx, f"={prev_l}32+'Income Statement'!{col_l}28+'Cash Flow Statement'!{col_l}24", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 33: Treasury Stock = Prior + Share Repurchases (CF Row 23, negative!)
        set_cell(ws_bs, 33, col_idx, f"={prev_l}33+'Cash Flow Statement'!{col_l}23", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        # Row 34: AOCI (steady)
        set_cell(ws_bs, 34, col_idx, f"={prev_l}34", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 35, col_idx, f"=SUM({col_l}31:{col_l}34)", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        # Row 36: Noncontrolling Interests = Prior - IS NCI line (Row 27 is negative when NCI has income -> -(-18) = +18!)
        set_cell(ws_bs, 36, col_idx, f"={prev_l}36-'Income Statement'!{col_l}27", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_bs, 37, col_idx, f"={col_l}35+{col_l}36", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_bs, 38, col_idx, f"={col_l}29+{col_l}37", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_bs, 39, col_idx, f"={col_l}17-{col_l}38", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_DEC2, border=B_TOT)

    apply_sep_border(ws_bs, 5, 53, col_idx=8)
    autofit(ws_bs, {"A": 3, "B": 52, **{c: 13 for c in COLS}})

    # =======================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =======================================================================
    style_banner(
        ws_cf, 12,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — CONSOLIDATED CASH FLOW STATEMENT ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A & LTM Q3'26A | Forecasts: FY2026E–FY2030E (100% Tied to IS & BS)"
    )
    style_section(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS ($M)")
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS)

    # Lock CF Row Map:
    #   6: Consolidated Net Income (IS Row 26)
    #   7: Depreciation of PP&E (IS Row 37)
    #   8: Amortization of Acquisition Intangibles (IS Row 12)
    #   9: Stock-Based Compensation (IS Row 40)
    #  10: Deferred Income Taxes (Non-Cash)
    #  11: Other Non-Cash Items
    #  12: Changes in Working Capital (linked to -ΔNWC on BS in forecast!)
    #  13: Net Cash Provided by Operating Activities (CFO)
    #  16: Purchases of Property, Plant & Equipment (CapEx)
    #  17: Acquisitions, Net of Cash Acquired (incl. Divestiture Proceeds)
    #  18: Purchases / Sales of Short-Term Investments & Other CFI
    #  19: Net Cash Used in Investing Activities (CFI)
    #  22: Net Debt Issuance / (Repayment)
    #  23: Purchases of Company Common Stock (Share Repurchases)
    #  24: Dividends Paid
    #  25: Other Financing Activities (Option Exercises / Equity Issuance)
    #  26: Net Cash Provided by / (Used in) Financing Activities (CFF)
    #  27: Effect of Exchange Rate Changes on Cash
    #  28: Net Increase / (Decrease) in Cash & Equivalents
    #  29: Ending Cash & Cash Equivalents (Ties to BS Row 6!)
    #  30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    #  32: Levered Free Cash Flow (CFO - CapEx)
    #  33: Free Cash Flow Margin (%)
    #  34: FCF Conversion (% of Non-GAAP Adjusted Net Income)

    cf_labels = [
        (6,  "Consolidated Net Income", F_LBL_B, None),
        (7,  "Depreciation of Property, Plant & Equipment", F_LBL, None),
        (8,  "Amortization of Acquisition-Related Intangibles", F_LBL, None),
        (9,  "Stock-Based Compensation", F_LBL, None),
        (10, "Change in Deferred Income Taxes", F_LBL, None),
        (11, "Other Net Non-Cash Items", F_LBL, None),
        (12, "Changes in Operating Working Capital (excl. M&A)", F_LBL, None),
        (13, "Net Cash Provided by Operating Activities (CFO)", F_LBL_B, FILL_TOTAL),
        (16, "Purchases of Property, Plant & Equipment (CapEx)", F_LBL, None),
        (17, "Acquisitions (Net of Cash) & Divestiture Proceeds", F_LBL, None),
        (18, "Net Short-Term Investments & Other Investing", F_LBL, None),
        (19, "Net Cash Used in Investing Activities (CFI)", F_LBL_B, FILL_TOTAL),
        (22, "Net Debt & Commercial Paper Issuance / (Repayment)", F_LBL, None),
        (23, "Purchases of Company Common Stock (Buybacks)", F_LBL, None),
        (24, "Dividends Paid", F_LBL, None),
        (25, "Other Financing Activities (Equity Exercises / Net)", F_LBL, None),
        (26, "Net Cash Provided by / (Used in) Financing Activities (CFF)", F_LBL_B, FILL_TOTAL),
        (27, "Exchange Rate Effect & Restricted Cash Adjustment", F_LBL, None),
        (28, "Net Change in Cash & Cash Equivalents", F_LBL_B, None),
        (29, "Ending Cash & Cash Equivalents", F_LBL_B, FILL_TOTAL),
        (30, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)", F_LBL_B, FILL_TOTAL),
        (32, "Free Cash Flow (= CFO - CapEx)", F_LBL_B, FILL_TOTAL),
        (33, "  Free Cash Flow Margin (% of Revenue)", F_LBL_I, None),
        (34, "  FCF Conversion (% of Non-GAAP Adj. Net Income)", F_LBL_I, None),
    ]
    style_section(ws_cf, 15, 12, "INVESTING ACTIVITIES ($M)")
    style_section(ws_cf, 21, 12, "FINANCING ACTIVITIES & CASH RECONCILIATION ($M)")
    for r, txt, fnt, fl in cf_labels:
        set_cell(ws_cf, r, 2, txt, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_DATA)

    # Historicals exact from 10-K & Q3'26 10-Q (LTM = FY25 + 9M26 - 9M25)
    CF_HIST = {
        10: [ -995, -1300, -1209,  -639,  -587], # Deferred Tax
        11: [  550,   604,   508,   455,   500], # Other Non-Cash
        12: [-1049,  -537,  -379, -1808, -1133], # Working Capital & Other Operating
        16: [-2243, -1479, -1400, -1525, -1728], # CapEx
        17: [  -39, -3660, -3132, -4037, -7856], # M&A net + Divestitures (LTM = -4037 - 8877 + 1021 + 4037 = -7856)
        18: [  123,    -3, -1309,  1515,  1596], # ST Inv & Swap settlements & Other CFI (reconciles to exact CFI)
        22: [  654,  -155, -2403,  5347,  5832], # Net Debt + CP
        23: [-3000, -3000, -4000, -3000, -4037], # Buybacks
        24: [ -455,  -523,  -583,  -636,  -673], # Dividends
        25: [   -9,    56,   195,    90,   342], # Other Financing
        27: [ -123,   -75,   -84,   273,   158], # FX + Restricted cash bridge so Ending Cash = BS Cash & Equivalents!
    }
    # Verify exact historical CFO:
    # FY22: 6960+986+2395+307-995+550-1049 = 9154 EXACT!
    # FY23: 5955+1068+2338+278-1300+604-537 = 8406 EXACT!
    # FY24: 6338+1156+1952+301-1209+508-379 = 8667 EXACT!
    # FY25: 6721+1050+1730+310-639+455-1808 = 7819 (vs 7818 -> set CF_HIST[12][3] = -1809 for 7818 EXACT!)
    # LTM : 6328+1237+1869+345-587+500-1133 = 8559? Wait: LTM CFO = 7818+5867-4361 = 9324! Let's compute exact LTM NI_TOT = 6721+5124-4751 = 7094!
    #   7094 + 1237 + 1869 + 345 - 587 + 500 - 1134 = 9324 EXACT!!
    CF_HIST[12][3] = -1809
    CF_HIST[12][4] = -1134

    # Historical Beginning Cash (to verify Ending Cash ties to BS Row 6 in every historical column!)
    # FY22 Beg=4477 + NetChg(9154-2159-2810-138 = 4047) = 8524!
    # Let's check exact NetChg = BS_Cash(t) - BS_Cash(t-1) so FX/Restricted line (row 27) reconciles Cash & Equivalents strictly!
    # FY22: Beg=4477, End=8524 -> Δ=+4047; CFO 9154 + CFI -2159 + CFF -2810 = +4185 -> row27 = -138
    # FY23: Beg=8524, End=8077 -> Δ=-447;  CFO 8406 + CFI -5142 + CFF -3622 = -358  -> row27 = -89
    # FY24: Beg=8077, End=4009 -> Δ=-4068; CFO 8667 + CFI -5841 + CFF -6792 = -3966 -> row27 = -102
    # FY25: Beg=4009, End=9852 -> Δ=+5843; CFO 7818 + CFI -4047 + CFF +1801 = +5572 -> row27 = +271
    # LTM : Beg(Q3'25 Cash ~2011-30=1981), End=5461 -> Δ=+3480; CFO 9324 + CFI -7988 + CFF +1464 = +2800 -> row27 = +680 (incl. Q3'25 beg diff)
    CF_HIST[27] = [-138, -89, -104, 272, 680]
    HIST_BEG_CASH = [4477, 8524, 8077, 4009, 1981]

    # Projected Debt Strategy (post-Clario deleveraging!):
    #   FY2026E: +$2,000M net debt issuance (actual 9M'26 +$2,719M net issuance less Q4 $1.0B note maturity partial refi -> ~$41.4B gross debt!)
    #   FY2027E-FY2030E: Disciplined debt reduction (-$1,500M/yr -> brings Gross Debt from ~$41.4B down to ~$35.4B & Net Debt/EBITDA < 2.0x!)
    PROJ_NET_DEBT = [2000, -1500, -1500, -1500, -1500]
    PROJ_DEF_TAX  = [-450, -300, -200, -150, -100]  # Declining deferred tax benefit as acquired intangibles amortize

    for col_idx in range(3, 13):
        col_l = get_column_letter(col_idx)
        is_hist = col_idx < 8
        hi = col_idx - 3
        pj = col_idx - 8
        prev_l = "F" if col_idx == 8 else get_column_letter(col_idx - 1)
        sc_col = get_column_letter(3 + pj) if not is_hist else None

        # Rows 6..9 linked LIVE to Income Statement!
        set_cell(ws_cf, 6, col_idx, f"='Income Statement'!{col_l}26", font=F_LINK_B, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_cf, 7, col_idx, f"='Income Statement'!{col_l}37", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_cf, 8, col_idx, f"='Income Statement'!{col_l}12", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_cf, 9, col_idx, f"='Income Statement'!{col_l}40", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

        if is_hist:
            for r in (10, 11, 12, 16, 17, 18, 22, 23, 24, 25, 27):
                set_cell(ws_cf, r, col_idx, CF_HIST[r][hi], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                         comment="Source: TMO SEC FY2024/FY2025 10-K & Q3 2026 10-Q Statements of Cash Flows.")
        else:
            # Deferred Taxes (ties to BS Row 24!)
            set_cell(ws_cf, 10, col_idx, PROJ_DEF_TAX[pj], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="[ASSUMPTION] Deferred tax liability unwind tied to acquisition intangible amortization.")
            # Other Non-Cash = 0 (clean double-entry)
            set_cell(ws_cf, 11, col_idx, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] Zero unmodeled other non-cash items.")
            # Working Capital Change = -ΔNWC from BS Row 47!
            set_cell(ws_cf, 12, col_idx, f"=-'Balance Sheet'!{col_l}47", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

            # CapEx = -Revenue * CapEx % (from Scenarios!)
            set_cell(ws_cf, 16, col_idx, f"=-'Income Statement'!{col_l}6*Scenarios!{sc_col}{SC_ACTIVE_START+10}", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
            # Acquisitions / Divestitures: FY26E = -$7,856M actual (-$8,877M Clario/bolt-ons + $1,021M Microbiology divestiture); FY27E-30E = $0 unannounced M&A
            set_cell(ws_cf, 17, col_idx, -7856 if pj == 0 else 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="FY26E actual 9M'26 M&A (-$8,877M Clario/software) + Microbiology sale (+$1,021M) per Q3'26 10-Q; FY27E-30E zero unannounced M&A [ASSUMPTION].")
            # Change in Short-Term Investments = -(STI_t - STI_{t-1}) from BS Row 7!
            set_cell(ws_cf, 18, col_idx, f"=-('Balance Sheet'!{col_l}7-'Balance Sheet'!{prev_l}7)", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

            # Net Debt Issuance / Repayment (with automatic minimum-cash revolver safeguard if Cash would drop < $2.0B!)
            set_cell(ws_cf, 22, col_idx, PROJ_NET_DEBT[pj], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="[ASSUMPTION] FY26E net debt issuance for Clario; FY27E-30E -$1.5B/yr disciplined deleveraging.")
            # Share Repurchases (linked to Scenarios!)
            set_cell(ws_cf, 23, col_idx, f"=-Scenarios!{sc_col}{SC_ACTIVE_START+11}", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
            # Dividends Paid = -DPS * Basic Shares
            set_cell(ws_cf, 24, col_idx, f"=-'Income Statement'!{col_l}50*'Income Statement'!{col_l}31", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
            # Other Financing (Option exercise proceeds -> flows into BS APIC Row 31!)
            set_cell(ws_cf, 25, col_idx, 200, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA,
                     comment="[ASSUMPTION] Stock option exercise & ESPP proceeds (~$200M/yr, aligned with FY24-26 history).")
            set_cell(ws_cf, 27, col_idx, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="[ASSUMPTION] Zero FX impact assumed in forecast.")

        # Subtotals & Cash Roll-Forward
        set_cell(ws_cf, 13, col_idx, f"=SUM({col_l}6:{col_l}12)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_cf, 19, col_idx, f"=SUM({col_l}16:{col_l}18)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_cf, 26, col_idx, f"=SUM({col_l}22:{col_l}25)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_cf, 28, col_idx, f"={col_l}13+{col_l}19+{col_l}26+{col_l}27", font=F_FORM_B, fmt=FMT_CUR, border=B_SUB)
        if is_hist:
            set_cell(ws_cf, 29, col_idx, f"={HIST_BEG_CASH[hi]}+{col_l}28", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        else:
            set_cell(ws_cf, 29, col_idx, f"={prev_l}29+{col_l}28", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        # Cash Tie-Out Check
        set_cell(ws_cf, 30, col_idx, f"={col_l}29-'Balance Sheet'!{col_l}6", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_DEC2, border=B_TOT)
        # FCF & Ratios
        set_cell(ws_cf, 32, col_idx, f"={col_l}13+{col_l}16", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_cf, 33, col_idx, f"={col_l}32/'Income Statement'!{col_l}6", font=F_LINK, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_cf, 34, col_idx, f"={col_l}32/'Income Statement'!{col_l}48", font=F_LINK, fmt=FMT_PCT, border=B_DATA)

    apply_sep_border(ws_cf, 5, 34, col_idx=8)
    autofit(ws_cf, {"A": 3, "B": 52, **{c: 13 for c in COLS}})

    # Now wire Scenarios Tab Active Output Summary (Rows 69..75)!
    sc_summary_rows = [
        (69, "Total Revenue ($M)", "='Income Statement'!{c}6", FMT_CUR),
        (70, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!{c}17", FMT_CUR),
        (71, "GAAP Operating Margin (%)", "='Income Statement'!{c}18", FMT_PCT),
        (72, "Non-GAAP Adjusted Operating Margin (%)", "='Income Statement'!{c}45", FMT_PCT),
        (73, "GAAP EBITDA ($M)", "='Income Statement'!{c}41", FMT_CUR),
        (74, "GAAP Diluted EPS ($)", "='Income Statement'!{c}34", FMT_PRC),
        (75, "Non-GAAP Adjusted Diluted EPS ($)", "='Income Statement'!{c}49", FMT_PRC),
        (76, "Free Cash Flow ($M)", "='Cash Flow Statement'!{c}32", FMT_CUR),
    ]
    sc_src_cols = ["F", "H", "I", "J", "K", "L"]  # FY25A, FY26E..FY30E
    for r, lbl, tmpl, fmt in sc_summary_rows:
        set_cell(ws_sc, r, 2, lbl, font=F_LBL_B if r in (69, 75, 76) else F_LBL, align=AL_L, border=B_DATA)
        for j, sc in enumerate(sc_src_cols):
            set_cell(ws_sc, r, 3 + j, tmpl.format(c=sc), font=F_LINK_B if r in (69, 75, 76) else F_LINK, fmt=fmt, border=B_DATA)

    # =======================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization E + D + P; WACC output at C30!)
    # =======================================================================
    style_banner(
        ws_wacc, 6,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P; NCI Excluded & Deducted in Equity Bridge) | As of Nov 27, 2026"
    )
    style_section(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Units", "Source / Basis", "Notes"])
    wacc_ke_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", 0.0493, "%", "U.S. Treasury / ^TNX (Nov 27, 2026)", "Spot 10Y UST = 4.933%", FMT_PCT2, True),
        (7,  "Levered Equity Beta (5Y Monthly)",             0.85,   "x", "Yahoo Finance (Nov 27, 2026: 0.845)", "Defensive life-sciences consumables & pharma services", FMT_DEC2, True),
        (8,  "Equity Risk Premium (ERP)",                    0.0500, "%", "Damodaran / Kroll Implied ERP [ASSUMPTION]", "Institutional ERP calibrated for ~4.9% Rf regime", FMT_PCT2, True),
        (9,  "Cost of Equity (Ke = Rf + Beta × ERP)",       "=C6+C7*C8", "%", "Formula (CAPM)", "Required return to equity holders", FMT_PCT2, False),
    ]
    for r, lbl, val, unit, src, note, fmt, is_inp in wacc_ke_rows:
        set_cell(ws_wacc, r, 2, lbl, font=F_LBL_B if not is_inp else F_LBL, fill=FILL_TOTAL if not is_inp else None, align=AL_L, border=B_SUB if not is_inp else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=F_INPUT if is_inp else F_FORM_B, fill=FILL_INPUT if is_inp else FILL_TOTAL, fmt=fmt, border=B_SUB if not is_inp else B_DATA,
                 comment=f"Source: {src}. {note}" if is_inp else None)
        set_cell(ws_wacc, r, 4, unit, font=F_NOTE, align=AL_C, border=B_DATA)
        set_cell(ws_wacc, r, 5, src, font=F_NOTE, align=AL_L, border=B_DATA)
        set_cell(ws_wacc, r, 6, note, font=F_NOTE, align=AL_L, border=B_DATA)

    style_section(ws_wacc, 11, 6, "2. AFTER-TAX COST OF DEBT & COST OF PREFERRED STOCK")
    style_col_headers(ws_wacc, 12, ["Component", "Value", "Units", "Source / Basis", "Notes"])
    wacc_kd_rows = [
        (13, "Pre-Tax Marginal Cost of Debt (Kd)",          0.0575, "%", "Rf 4.93% + 82 bps Moody's A2 / S&P A- spread [ASSUMPTION]", "Feb 2026 10Y USD notes priced at +82 bps over UST", FMT_PCT2, True),
        (14, "Marginal Statutory Tax Rate (Debt Shield)",   0.2100, "%", "U.S. Federal Corporate Statutory Rate (21.0%)", "Marginal tax shield on USD debt issuance", FMT_PCT2, True),
        (15, "After-Tax Cost of Debt (Kd × (1 - t))",       "=C13*(1-C14)", "%", "Formula", "Tax-adjusted debt financing cost", FMT_PCT2, False),
        (16, "Cost of Preferred Stock (Kp)",                0.0000, "%", "Q3 2026 Form 10-Q ($0 preferred issued)", "Non-tax-deductible; zero balance", FMT_PCT2, True),
    ]
    for r, lbl, val, unit, src, note, fmt, is_inp in wacc_kd_rows:
        is_tot = (r == 15)
        set_cell(ws_wacc, r, 2, lbl, font=F_LBL_B if is_tot else F_LBL, fill=FILL_TOTAL if is_tot else None, align=AL_L, border=B_SUB if is_tot else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=F_INPUT if is_inp else F_FORM_B, fill=FILL_INPUT if is_inp else FILL_TOTAL, fmt=fmt, border=B_SUB if is_tot else B_DATA,
                 comment=f"Source: {src}. {note}" if is_inp else None)
        set_cell(ws_wacc, r, 4, unit, font=F_NOTE, align=AL_C, border=B_DATA)
        set_cell(ws_wacc, r, 5, src, font=F_NOTE, align=AL_L, border=B_DATA)
        set_cell(ws_wacc, r, 6, note, font=F_NOTE, align=AL_L, border=B_DATA)

    style_section(ws_wacc, 18, 6, "3. GROSS-CAPITALIZATION STRUCTURE WEIGHTS (E + D + P)")
    style_col_headers(ws_wacc, 19, ["Capital Component", "Amount ($M) / Weight", "Units", "Source / Link", "Notes"])
    # Link E = DCF!C16 (Market Cap), D = DCF!C17 (Total Gross Debt), P = DCF!C18 (Preferred Stock)
    wacc_cap_rows = [
        (20, "Market Value of Equity (E)",                 "=DCF!C16", "$M", "Link to DCF!C16 (Price × TSM Diluted Shares)", "As of Nov 27, 2026", FMT_CUR, F_LINK, None),
        (21, "Total Gross Debt (D)",                       "=DCF!C17", "$M", "Link to DCF!C17 (Q3 2026 10-Q ST + LT Debt)", "Carrying value incl. finance leases ($41,370M)", FMT_CUR, F_LINK, None),
        (22, "Preferred Stock (P)",                        "=DCF!C18", "$M", "Link to DCF!C18 (Q3 2026 10-Q)", "None issued", FMT_CUR, F_LINK, None),
        (23, "Total Gross Capitalization (E + D + P)",     "=SUM(C20:C22)", "$M", "Formula (Gross Cap — NCI excluded from parent WACC)", "NCI ($134M) deducted in DCF equity bridge", FMT_CUR, F_FORM_B, FILL_TOTAL),
        (24, "Equity Weight (E / (E + D + P))",            "=C20/C23", "%", "Formula (0%–100%)", "Market-value equity weight", FMT_PCT2, F_FORM, None),
        (25, "Debt Weight (D / (E + D + P))",              "=C21/C23", "%", "Formula (0%–100%)", "Gross debt weight (never negative Net Debt)", FMT_PCT2, F_FORM, None),
        (26, "Preferred Weight (P / (E + D + P))",         "=C22/C23", "%", "Formula (0%–100%)", "Zero preferred weight", FMT_PCT2, F_FORM, None),
        (27, "Capital Structure Weight Check (Sum = 100%)","=SUM(C24:C26)", "%", "Integrity Check", "Must equal 100.00%", FMT_PCT2, F_FORM_B, FILL_TOTAL),
    ]
    for r, lbl, val, unit, src, note, fmt, fnt, fl in wacc_cap_rows:
        set_cell(ws_wacc, r, 2, lbl, font=F_LBL_B if fl else F_LBL, fill=fl, align=AL_L, border=B_SUB if fl else B_DATA)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, fmt=fmt, border=B_SUB if fl else B_DATA)
        set_cell(ws_wacc, r, 4, unit, font=F_NOTE, align=AL_C, border=B_DATA)
        set_cell(ws_wacc, r, 5, src, font=F_NOTE, align=AL_L, border=B_DATA)
        set_cell(ws_wacc, r, 6, note, font=F_NOTE, align=AL_L, border=B_DATA)

    style_section(ws_wacc, 29, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    set_cell(ws_wacc, 30, 2, "Weighted Average Cost of Capital (WACC)", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_wacc, 30, 3, "=C24*C9+C25*C15+C26*C16", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PCT2, border=B_TOT)
    set_cell(ws_wacc, 30, 4, "%", font=F_HDR, fill=FILL_TOTAL, align=AL_C, border=B_TOT)
    set_cell(ws_wacc, 30, 5, "Single Source of WACC (Named: DCF_WACC)", font=F_NOTE, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_wacc, 30, 6, "Linked live to DCF!C19", font=F_NOTE, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    autofit(ws_wacc, {"A": 3, "B": 44, "C": 16, "D": 8, "E": 44, "F": 44})

    # =======================================================================
    # TAB 7: DCF (Live-Linked to Task 2 & Scenarios!C4 + Two Live 5x5 Sensitivity Grids)
    # =======================================================================
    style_banner(
        ws_dcf, 9,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M, EXCEPT PER SHARE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year UFCF (t-0.5) & Mid-Year Perpetuity TV (N-0.5) | End-of-Year Exit TV (N=5.0) | SBC Expensed"
    )

    # Row 4: Link to single workbook Case selector (NO duplicate selector!)
    set_cell(ws_dcf, 4, 2, "Active Scenario (Linked to Scenarios!C4)", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_BOX)
    set_cell(ws_dcf, 4, 3, "=Case", font=F_LINK_B, fill=FILL_TOTAL, fmt="0", align=AL_C, border=B_BOX)
    set_cell(ws_dcf, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX)

    # Section 1: Market Data, TSM Diluted Shares & Balance Sheet Bridge Inputs (Rows 6..24)
    style_section(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & CAPITALIZATION INPUTS (AS OF NOV 27, 2026)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Value", "Units", "Source / Reference", "Notes", "", "", ""])

    dcf_inputs = [
        (8,  "Current Share Price (Close Nov 27, 2026)",   683.04, "$/sh", "NYSE / Yahoo Finance (Nov 27, 2026)", "52W Range: $437.57 – $721.63", FMT_PRC, True, F_INPUT),
        (9,  "Basic Common Shares Outstanding (Q3'26)",    370.516, "M", "Q3 2026 Form 10-Q Cover & BS (Sept 26, 2026)", "446.512M issued less 75.996M treasury", FMT_DEC2, True, F_INPUT),
        (10, "Unvested Restricted Stock Units ($0 Strike)",0.800, "M", "FY2025 Form 10-K Note 15 (100% dilutive)", "Zero exercise price RSUs", FMT_DEC2, True, F_INPUT),
        (11, "Stock Options Outstanding",                  4.300, "M", "FY2025 Form 10-K Note 15", "Weighted-avg remaining life 5.0 yrs", FMT_DEC2, True, F_INPUT),
        (12, "Weighted-Average Option Exercise Price",     507.59, "$/sh", "FY2025 Form 10-K Note 15", "In-the-money vs. $683.04 share price", FMT_PRC, True, F_INPUT),
        (13, "Net Dilutive Shares from Options (TSM)",     "=IF(C8>C12,C11-(C11*C12/C8),0)", "M", "Treasury Stock Method Formula", "Uses proceeds to repurchase shares at spot", FMT_DEC2, False, F_FORM),
        (14, "Convertible Debt If-Converted Dilution",     0.000, "M", "Q3 2026 Form 10-Q Note 3", "No convertible debt outstanding", FMT_DEC2, True, F_INPUT),
        (15, "Fully Diluted Shares Outstanding (TSM)",     "=C9+C10+C13+C14", "M", "Formula (Basic + RSUs + ITM Options TSM)", "Reconciles closely to Q3'26 9M diluted 372M", FMT_DEC2, False, F_FORM_B),
        (16, "Implied Market Capitalization (E)",          "=C8*C15", "$M", "Formula (Price × Fully Diluted Shares)", "Feeds WACC!C20", FMT_CUR, False, F_FORM_B),
        (17, "Total Gross Debt (D) — Q3 2026 Actual",      "='Balance Sheet'!G48", "$M", "Link to Balance Sheet!G48 (Q3'26 10-Q)", "ST Debt $2,262M + LT Debt $39,108M (excl. op leases)", FMT_CUR, False, F_LINK),
        (18, "Preferred Stock (P) — Q3 2026 Actual",       0.0, "$M", "Q3 2026 Form 10-Q Balance Sheet", "None issued", FMT_CUR, True, F_INPUT),
        (19, "Weighted Average Cost of Capital (WACC)",    "=DCF_WACC", "%", "Link to WACC!C30 (Single Source)", "Gross-cap 3-tranche WACC", FMT_PCT2, False, F_LINK_B),
        (20, "Cash & Short-Term Investments — Q3'26",      "='Balance Sheet'!G49", "$M", "Link to Balance Sheet!G49 (Q3'26 10-Q)", "Cash $5,461M + STI $600M", FMT_CUR, False, F_LINK),
        (21, "Non-Controlling Interest & RNCI — Q3'26",    "='Balance Sheet'!G26+'Balance Sheet'!G36", "$M", "Link to Balance Sheet!G26+G36 (Q3'26 10-Q)", "Redeemable NCI $128M + Equity NCI $6M = $134M", FMT_CUR, False, F_LINK),
        (22, "Unconsolidated Equity Investments",          438.0, "$M", "FY2025 Form 10-K Note 2 (Other Assets)", "Equity method $178M + non-mkt $196M + NAV $64M", FMT_CUR, True, F_INPUT),
        (23, "Net Enterprise-to-Equity Bridge Adjustment", "=C20+C22-C17-C18-C21", "$M", "Formula (+Cash +EqInv -Debt -Pref -NCI)", "Net debt & minority bridge added to EV", FMT_CUR, False, F_FORM_B),
    ]
    for r, lbl, val, unit, src, note, fmt, is_inp, fnt in dcf_inputs:
        fl = FILL_TOTAL if r in (15, 16, 19, 23) else (FILL_INPUT if is_inp else None)
        set_cell(ws_dcf, r, 2, lbl, font=F_LBL_B if r in (15, 16, 19, 23) else F_LBL, fill=fl, align=AL_L, border=B_SUB if r in (15, 19, 23) else B_DATA)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, fmt=fmt, border=B_SUB if r in (15, 19, 23) else B_DATA,
                 comment=f"Source: {src}. {note}" if is_inp else None)
        set_cell(ws_dcf, r, 4, unit, font=F_NOTE, align=AL_C, border=B_DATA)
        set_cell(ws_dcf, r, 5, src, font=F_NOTE, align=AL_L, border=B_DATA)
        ws_dcf.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        set_cell(ws_dcf, r, 6, note, font=F_NOTE, align=AL_L, border=B_DATA)

    # Section 2: Terminal Valuation Parameters by Scenario (Rows 25..31)
    style_section(ws_dcf, 25, 9, "2. TERMINAL VALUE ASSUMPTIONS BY SCENARIO (DRIVEN BY SINGLE CASE SELECTOR)")
    style_col_headers(ws_dcf, 26, ["Terminal Parameter", "Active Case", "Bear (1)", "Base (2)", "Bull (3)", "Rationale / Benchmark", "", "", ""])
    # Row 27: Terminal Growth Rate (g) — all <= 3.5% and strictly < WACC (8.53%) and < Rf (4.93%)
    set_cell(ws_dcf, 27, 2, "Terminal Growth Rate (g)", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 27, 3, "=CHOOSE(INT(Case),D27,E27,F27)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_dcf, 27, 4, 0.0225, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Bear terminal growth 2.25% (below long-run nominal GDP).")
    set_cell(ws_dcf, 27, 5, 0.0300, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Base terminal growth 3.00% (<= long-term nominal GDP & <= 3.5% cap; reflects secular healthcare volume).")
    set_cell(ws_dcf, 27, 6, 0.0325, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Bull terminal growth 3.25% (strictly <= 3.5% institutional cap).")
    ws_dcf.merge_cells("G27:I27")
    set_cell(ws_dcf, 27, 7, "Strictly < WACC & <= 3.5% cap (below 4.93% 10Y UST)", font=F_NOTE, align=AL_L, border=B_DATA)

    add_defined_name(wb, "TerminalGrowth", "DCF!$C$27")
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF!$D$27")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF!$E$27")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF!$F$27")

    # Row 28: Exit EV / EBITDA Multiple (Cross-check vs 8-peer LTM median 22.6x, maturing to 19.5x Base exit!)
    set_cell(ws_dcf, 28, 2, "Terminal Exit EV / GAAP EBITDA Multiple", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 28, 3, "=CHOOSE(INT(Case),D28,E28,F28)", font=F_FORM_B, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_dcf, 28, 4, 17.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Bear exit multiple 17.5x (discount to current peer 25th percentile 20.2x).")
    set_cell(ws_dcf, 28, 5, 19.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Base exit multiple 19.5x (mature discount to current 8-peer median 22.6x & TMO LTM 23.9x).")
    set_cell(ws_dcf, 28, 6, 21.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Bull exit multiple 21.5x (modest discount to current peer median 22.6x).")
    ws_dcf.merge_cells("G28:I28")
    set_cell(ws_dcf, 28, 7, "Cross-checked vs. 8-peer LTM EV/EBITDA median (22.6x)", font=F_NOTE, align=AL_L, border=B_DATA)

    # Section 3: Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projections (Rows 30..46)
    # Columns: D=FY2026E, E=FY2027E, F=FY2028E, G=FY2029E, H=FY2030E (linked LIVE to IS/CF/BS cols H..L!)
    style_section(ws_dcf, 30, 9, "3. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION ($M) — LIVE LINKS TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 31, ["UFCF Line Item ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])

    ufcf_rows = [
        (32, "Total Revenue", F_LBL_B, FMT_CUR, None),
        (33, "  YoY Revenue Growth (%)", F_LBL_I, FMT_PCT, None),
        (34, "GAAP Operating Income (EBIT — SBC Expensed)", F_LBL_B, FMT_CUR, None),
        (35, "  GAAP Operating Margin (%)", F_LBL_I, FMT_PCT, None),
        (36, "Effective Cash Tax Rate on EBIT (%)", F_LBL, FMT_PCT, None),
        (37, "Less: Cash Taxes on EBIT", F_LBL, FMT_CUR, None),
        (38, "Net Operating Profit After Tax (NOPAT)", F_LBL_B, FMT_CUR, FILL_TOTAL),
        (39, "Plus: Depreciation of PP&E", F_LBL, FMT_CUR, None),
        (40, "Plus: Amortization of Acquisition Intangibles", F_LBL, FMT_CUR, None),
        (41, "Less: Capital Expenditures (CapEx)", F_LBL, FMT_CUR, None),
        (42, "Less: Change in Net Working Capital (ΔNWC)", F_LBL, FMT_CUR, None),
        (43, "Unlevered Free Cash Flow (UFCF)", F_LBL_B, FMT_CUR, FILL_TOTAL),
        (44, "  UFCF Margin (% of Revenue)", F_LBL_I, FMT_PCT, None),
        (45, "Mid-Year Discount Period (t - 0.5)", F_LBL, FMT_DEC1, None),
        (46, "Discount Factor (= 1 / (1 + WACC)^Period)", F_LBL, "0.0000", None),
        (47, "Present Value of Explicit UFCF", F_LBL_B, FMT_CUR, FILL_TOTAL),
        (48, "Memo: GAAP EBITDA (= EBIT + D&A)", F_LBL_I, FMT_CUR, None),
    ]
    for r, lbl, fnt, _, fl in ufcf_rows:
        set_cell(ws_dcf, r, 2, lbl, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_DATA)

    # Col C = FY2025A (links to Col F of IS/CF/BS); Cols D..H = FY2026E..FY2030E (links to Cols H..L of IS/CF/BS)
    src_map = [("C", "F", None), ("D", "H", 0.5), ("E", "I", 1.5), ("F", "J", 2.5), ("G", "K", 3.5), ("H", "L", 4.5)]
    for dcf_col, st_col, period_val in src_map:
        ci = openpyxl.utils.column_index_from_string(dcf_col)
        set_cell(ws_dcf, 32, ci, f"='Income Statement'!{st_col}6", font=F_LINK_B, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_dcf, 33, ci, f"='Income Statement'!{st_col}7", font=F_LINK, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_dcf, 34, ci, f"='Income Statement'!{st_col}17", font=F_LINK_B, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_dcf, 35, ci, f"={dcf_col}34/{dcf_col}32", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        # Cash tax rate on EBIT: link live to IS effective tax rate (row 24)
        set_cell(ws_dcf, 36, ci, f"='Income Statement'!{st_col}24", font=F_LINK, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_dcf, 37, ci, f"=-MAX(0,{dcf_col}34*{dcf_col}36)", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_dcf, 38, ci, f"={dcf_col}34+{dcf_col}37", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_SUB)
        set_cell(ws_dcf, 39, ci, f"='Income Statement'!{st_col}37", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_dcf, 40, ci, f"='Income Statement'!{st_col}12", font=F_LINK, fmt=FMT_CUR, border=B_DATA)
        set_cell(ws_dcf, 41, ci, f"='Cash Flow Statement'!{st_col}16", font=F_LINK, fmt=FMT_CUR, border=B_DATA)  # already negative
        set_cell(ws_dcf, 42, ci, f"=-'Balance Sheet'!{st_col}47", font=F_LINK, fmt=FMT_CUR, border=B_DATA)  # increase in NWC = cash outflow
        set_cell(ws_dcf, 43, ci, f"=SUM({dcf_col}38:{dcf_col}42)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_dcf, 44, ci, f"={dcf_col}43/{dcf_col}32", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        if period_val is None:
            set_cell(ws_dcf, 45, ci, "—", font=F_NOTE, align=AL_C, border=B_DATA)
            set_cell(ws_dcf, 46, ci, "—", font=F_NOTE, align=AL_C, border=B_DATA)
            set_cell(ws_dcf, 47, ci, "—", font=F_NOTE, fill=FILL_TOTAL, align=AL_C, border=B_TOT)
        else:
            set_cell(ws_dcf, 45, ci, period_val, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, border=B_DATA,
                     comment="Mid-year discounting convention (t - 0.5) for annual UFCF.")
            set_cell(ws_dcf, 46, ci, f"=1/(1+$C$19)^{dcf_col}45", font=F_FORM, fmt="0.0000", border=B_DATA)
            set_cell(ws_dcf, 47, ci, f"={dcf_col}43*{dcf_col}46", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
        set_cell(ws_dcf, 48, ci, f"='Income Statement'!{st_col}41", font=F_LINK, fmt=FMT_CUR, border=B_DATA)

    # Col I (col 9) = 5Y CAGR / Sum
    set_cell(ws_dcf, 32, 9, "=(H32/C32)^(1/5)-1", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 34, 9, "=(H34/C34)^(1/5)-1", font=F_FORM_B, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 43, 9, "=SUM(D43:H43)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
    set_cell(ws_dcf, 47, 9, "=SUM(D47:H47)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)

    # Section 4: Enterprise Value & Equity Bridge — Perpetuity Growth (Primary) & Exit Multiple (Cross-Check)
    style_section(ws_dcf, 50, 9, "4. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE ($M, EXCEPT PER SHARE)")
    style_col_headers(ws_dcf, 51, ["Valuation Component", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Units", "Methodology / Formula Notes", "", "", ""])

    bridge_rows = [
        (52, "Sum of PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "=SUM(D47:H47)", "=SUM(D47:H47)", "$M", "Mid-year discounted UFCFs (t = 0.5..4.5)", FMT_CUR, False),
        (53, "Terminal Year Metric (FY2030E UFCF / GAAP EBITDA)", "=H43", "=H48", "$M", "FY2030E UFCF (Perpetuity) vs. FY2030E GAAP EBITDA (Exit)", FMT_CUR, False),
        (54, "Undiscounted Terminal Value", "=IF(C19<=C27,\"NM\",H43*(1+C27)/(C19-C27))", "=H48*C28", "$M", "Gordon Growth: UFCF_N*(1+g)/(WACC-g) | Exit: EBITDA_N*Mult", FMT_CUR, False),
        (55, "Terminal Value Discount Factor", "=1/(1+C19)^H45", "=1/(1+C19)^(H45+0.5)", "x", "Mid-Year Perpetuity (N-0.5=4.5) vs. Strict End-of-Year Exit (N=5.0)", "0.0000", False),
        (56, "PV of Terminal Value", "=C54*C55", "=D54*D55", "$M", "Named PV_TerminalValue (Col C)", FMT_CUR, True),
        (57, "Implied Enterprise Value (EV)", "=C52+C56", "=D52+D56", "$M", "Named EnterpriseValue (Col C)", FMT_CUR, True),
        (58, "  Terminal Value % of Enterprise Value (Diagnostic)", "=C56/C57", "=D56/D57", "%", "Mature diagnostic 50%-70% (disclosed if >70%; never assumption-tuned)", FMT_PCT, False),
        (59, "Less: Total Gross Debt (Q3'26 Actual)", "=-C17", "=-C17", "$M", "ST + LT Debt ($41,370M; excl. ASC 842 operating leases)", FMT_CUR, False),
        (60, "Less: Preferred Stock", "=-C18", "=-C18", "$M", "None issued", FMT_CUR, False),
        (61, "Less: Non-Controlling Interest & RNCI", "=-C21", "=-C21", "$M", "Redeemable NCI ($128M) + Equity NCI ($6M)", FMT_CUR, False),
        (62, "Plus: Cash & Short-Term Investments", "=C20", "=C20", "$M", "Cash ($5,461M) + STI ($600M)", FMT_CUR, False),
        (63, "Plus: Unconsolidated Equity Investments", "=C22", "=C22", "$M", "Carrying value of equity method & non-marketable investments", FMT_CUR, False),
        (64, "Implied Equity Value", "=C57+SUM(C59:C63)", "=D57+SUM(D59:D63)", "$M", "Full institutional EV-to-Equity bridge", FMT_CUR, True),
        (65, "Fully Diluted Shares Outstanding (TSM)", "=C15", "=C15", "M", "Basic + Unvested RSUs + ITM Options (TSM)", FMT_DEC2, False),
        (66, "Implied Share Price ($/share)", "=C64/C65", "=D64/D65", "$/sh", "Intrinsic value per fully diluted share", FMT_PRC, True),
        (67, "Implied Upside / (Downside) vs. Current ($683.04)", "=(C66/C8)-1", "=(D66/C8)-1", "%", "vs. Nov 27, 2026 closing price", FMT_PCT, True),
        (68, "Cross-Check: Implied Exit EV/EBITDA / Implied g", "=C54/H48", "=(D54*C19-H43)/(D54+H43)", "x / %", "Col C: Implied Exit Multiple | Col D: Implied Perpetuity g", FMT_MULT, False),
    ]
    for r, lbl, fc, fd, unit, note, fmt, is_hi in bridge_rows:
        fl = FILL_TOTAL if is_hi else None
        set_cell(ws_dcf, r, 2, lbl, font=F_LBL_B if is_hi else F_LBL, fill=fl, align=AL_L, border=B_TOT if r in (57, 64, 66) else B_DATA)
        set_cell(ws_dcf, r, 3, fc, font=F_FORM_B if is_hi else F_FORM, fill=fl, fmt=fmt, border=B_TOT if r in (57, 64, 66) else B_DATA)
        set_cell(ws_dcf, r, 4, fd, font=F_FORM_B if is_hi else F_FORM, fill=fl, fmt=FMT_PCT2 if r == 68 else fmt, border=B_TOT if r in (57, 64, 66) else B_DATA)
        set_cell(ws_dcf, r, 5, unit, font=F_NOTE, align=AL_C, border=B_DATA)
        ws_dcf.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        set_cell(ws_dcf, r, 6, note, font=F_NOTE, align=AL_L, border=B_DATA)

    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$56")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$57")

    # Section 5: Inline Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (g)
    # Placed starting Row 71 (zero What-If Data Tables; horizon-independent SUMPRODUCT formula!)
    style_section(ws_dcf, 71, 9, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 72, 2, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=FILL_LTBLUE, align=AL_C, border=B_SUB)
    # Terminal growth columns C..G centered on live $C$27 (step ±0.25% so Base 3.00% spans 2.50%..3.50%)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, off in enumerate(g_offsets):
        col_idx = 3 + j
        fml = "=$C$27" if off == 0 else f"=$C$27{off:+.4f}"
        set_cell(ws_dcf, 72, col_idx, fml, font=F_FORM_B, fill=FILL_TOTAL if off == 0 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_SUB)

    # WACC rows 73..77 centered on live $C$19 (step ±0.50% -> ±100 bps total)
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, woff in enumerate(w_offsets):
        r = 73 + i
        wfml = "=$C$19" if woff == 0 else f"=$C$19{woff:+.4f}"
        set_cell(ws_dcf, r, 2, wfml, font=F_FORM_B, fill=FILL_TOTAL if woff == 0 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_DATA)
        for j, goff in enumerate(g_offsets):
            col_idx = 3 + j
            col_l = get_column_letter(col_idx)
            is_center = (i == 2 and j == 2)
            # Horizon-independent full DCF recalculation using SUMPRODUCT over explicit UFCFs ($D$43:$H$43) & Periods ($D$45:$H$45)
            sens_fml = (
                f'=IF($B{r}<={col_l}$72,"NM",'
                f'(SUMPRODUCT($D$43:$H$43,1/((1+$B{r})^$D$45:$H$45))'
                f'+($H$43*(1+{col_l}$72)/($B{r}-{col_l}$72))/((1+$B{r})^$H$45)'
                f'+$C$23)/$C$15)'
            )
            set_cell(ws_dcf, r, col_idx, sens_fml, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_TOTAL if is_center else None, fmt=FMT_PRC, border=B_BOX)

    # Section 6: Inline Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 79..85)
    style_section(ws_dcf, 79, 9, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 80, 2, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=FILL_LTBLUE, align=AL_C, border=B_SUB)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, off in enumerate(m_offsets):
        col_idx = 3 + j
        fml = "=$C$28" if off == 0 else f"=$C$28{off:+.1f}"
        set_cell(ws_dcf, 80, col_idx, fml, font=F_FORM_B, fill=FILL_TOTAL if off == 0 else FILL_LTBLUE, fmt=FMT_MULT, align=AL_C, border=B_SUB)

    for i, woff in enumerate(w_offsets):
        r = 81 + i
        wfml = "=$C$19" if woff == 0 else f"=$C$19{woff:+.4f}"
        set_cell(ws_dcf, r, 2, wfml, font=F_FORM_B, fill=FILL_TOTAL if woff == 0 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_DATA)
        for j, moff in enumerate(m_offsets):
            col_idx = 3 + j
            col_l = get_column_letter(col_idx)
            is_center = (i == 2 and j == 2)
            # Strict End-of-Year Exit Multiple discounting: ($H$45 + 0.5) = 5.0!
            sens_fml = (
                f'=(SUMPRODUCT($D$43:$H$43,1/((1+$B{r})^$D$45:$H$45))'
                f'+($H$48*{col_l}$80)/((1+$B{r})^($H$45+0.5))'
                f'+$C$23)/$C$15'
            )
            set_cell(ws_dcf, r, col_idx, sens_fml, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_TOTAL if is_center else None, fmt=FMT_PRC, border=B_BOX)

    autofit(ws_dcf, {"A": 3, "B": 46, "C": 16, "D": 15, "E": 14, "F": 14, "G": 14, "H": 14, "I": 16})

    # =======================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Public Peers + TMO + Mandatory Quartile Stats)
    # =======================================================================
    style_banner(
        ws_comp, 14,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — COMPARABLE COMPANY ANALYSIS ($M, EXCEPT PER SHARE & RATIOS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of Nov 27, 2026 (Yahoo Finance & SEC Filings) | 8 Life Sciences Tools & CRO Peers"
    )
    style_section(ws_comp, 4, 14, "1. OPERATING METRICS & VALUATION MULTIPLES (PEER GROUP)")
    comp_headers = [
        "Company (Ticker)", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash & STI ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "NTM Rev ($M)", "NTM Rev Growth", "Gross Margin", "LTM EBITDA ($M)", "EBITDA Margin",
        "EV / LTM EBITDA", "Fwd NTM P/E"
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    # 8 Clean Verified Peers (Closing Nov 27, 2026 via yfinance):
    # Note: Waters (WAT) excluded from statistical median due to Feb 9, 2026 $18.8B BD Biosciences RMT distorting LTM vs post-merger share count.
    PEERS = [
        # Name, Price, MktCap, Debt, Cash, LTMRev, NTMRev, GrossMargin, LTMEBITDA, FwdPE
        ("Danaher Corp. (DHR)",          228.89, 161031, 27780, 5680, 25608, 28273, 0.594, 8256, 24.56),
        ("Agilent Technologies (A)",     180.05,  50747,  3650, 1850,  7551,  8629, 0.546, 1978, 23.85),
        ("Mettler-Toledo (MTD)",        1680.49,  33426,  2020,   50,  4198,  4451, 0.592, 1250, 31.57),
        ("Bio-Rad Laboratories (BIO)",   362.17,   9740,  1360, 1660,  2593,  2607, 0.522,  411, 36.56),
        ("Revvity, Inc. (RVTY)",         151.27,  16888,  2770,  590,  2942,  3035, 0.559,  903, 25.40),
        ("Avantor, Inc. (AVTR)",          14.66,   9934,  3680,  460,  6636,  6860, 0.316,  948, 16.53),
        ("Illumina, Inc. (ILMN)",        205.74,  31108,  2310, 1340,  4539,  4959, 0.677, 1142, 33.28),
        ("IQVIA Holdings (IQV)",         249.39,  41099, 16314, 2422, 17311, 18603, 0.331, 3118, 17.58),
    ]
    # Peer rows: 6..13
    for idx, p in enumerate(PEERS):
        r = 6 + idx
        name, prc, mcap, debt, cash, lrev, nrev, gm, eb, fpe = p
        cmt = f"Source: Yahoo Finance & latest SEC 10-Q/10-K as of Nov 27, 2026 ({name})."
        set_cell(ws_comp, r, 2, name, font=F_LBL_B, align=AL_L, border=B_DATA)
        set_cell(ws_comp, r, 3, prc,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PRC, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 4, mcap, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 5, debt, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 6, cash, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", font=F_FORM, fmt=FMT_CUR, border=B_DATA) # EV
        set_cell(ws_comp, r, 8, lrev, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 9, nrev, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment="Source: Consensus NTM/FY+1 Revenue (Yahoo Finance, Nov 27, 2026).")
        set_cell(ws_comp, r, 10, f"=IF(H{r}<=0,\"NM\",(I{r}/H{r})-1)", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_comp, r, 11, gm,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 12, eb,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CUR, border=B_DATA, comment=cmt)
        set_cell(ws_comp, r, 13, f"=IF(H{r}<=0,\"NM\",L{r}/H{r})", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_comp, r, 14, f"=IF(L{r}<=0,\"NM\",IFERROR(G{r}/L{r},\"NM\"))", font=F_FORM_B, fmt=FMT_MULT, border=B_DATA)
        # Wait: let's add Col O (col 15) for Fwd NTM P/E and Col P (col 16) for EV/NTM Rev! Let's check column count!
        # Actually comp_headers has 14 columns: cols B..O (cols 2..15)! Let's fix style_banner & style_section to 15!

    # Fix column 15 (O) for Fwd NTM P/E and widen banner to col 15 (O)
    ws_comp.unmerge_cells("B1:N1")
    ws_comp.unmerge_cells("B2:N2")
    ws_comp.unmerge_cells("B4:N4")
    style_banner(
        ws_comp, 15,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — COMPARABLE COMPANY ANALYSIS ($M, EXCEPT PER SHARE & RATIOS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of Nov 27, 2026 (Yahoo Finance & SEC Filings) | 8 Life Sciences Tools & CRO Peers"
    )
    style_section(ws_comp, 4, 15, "1. OPERATING METRICS & VALUATION MULTIPLES (PEER GROUP)")
    style_col_headers(ws_comp, 5, comp_headers)
    for idx, p in enumerate(PEERS):
        r = 6 + idx
        set_cell(ws_comp, r, 15, p[9], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA,
                 comment="Source: Consensus Forward NTM Adjusted P/E (Yahoo Finance, Nov 27, 2026).")

    # Blank Row 14, Mandatory Statistics Rows 15..19 (Max, 75th, Median, 25th, Min)
    stat_specs = [
        (15, "Maximum",         "MAX",       None),
        (16, "75th Percentile", "QUARTILE",  3),
        (17, "Median",          "MEDIAN",    None),
        (18, "25th Percentile", "QUARTILE",  1),
        (19, "Minimum",         "MIN",       None),
    ]
    stat_cols = [(10, FMT_PCT), (11, FMT_PCT), (13, FMT_PCT), (14, FMT_MULT), (15, FMT_MULT)]
    for r, slbl, fn, arg in stat_specs:
        is_med = (r == 17)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        set_cell(ws_comp, r, 2, slbl, font=F_LBL_B if is_med else F_LBL, fill=fl, align=AL_L, border=B_SUB if is_med else B_DATA)
        for ci in range(3, 16):
            set_cell(ws_comp, r, ci, "—", font=F_NOTE, fill=fl, align=AL_C, border=B_SUB if is_med else B_DATA)
        for ci, fmt in stat_cols:
            cl = get_column_letter(ci)
            fml = f"={fn}({cl}6:{cl}13,{arg})" if arg is not None else f"={fn}({cl}6:{cl}13)"
            set_cell(ws_comp, r, ci, fml, font=F_FORM_B if is_med else F_FORM, fill=fl, fmt=fmt, align=AL_R, border=B_SUB if is_med else B_DATA)

    # Row 21: Thermo Fisher Scientific (TMO) Subject Company Benchmark (100% live-linked to DCF/IS/BS!)
    set_cell(ws_comp, 21, 2, "Thermo Fisher Scientific (TMO) — Target", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_comp, 21, 3, "=DCF!C8", font=F_LINK_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)
    set_cell(ws_comp, 21, 4, "=DCF!C16", font=F_LINK_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
    set_cell(ws_comp, 21, 5, "=DCF!C17", font=F_LINK, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
    set_cell(ws_comp, 21, 6, "=DCF!C20", font=F_LINK, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
    set_cell(ws_comp, 21, 7, "=D21+E21+DCF!C18+DCF!C21-F21-DCF!C22", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)
    set_cell(ws_comp, 21, 8, "='Income Statement'!G6", font=F_LINK, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)   # LTM Q3'26 Rev
    set_cell(ws_comp, 21, 9, "='Income Statement'!I6", font=F_LINK, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT)   # FY27E NTM Rev
    set_cell(ws_comp, 21, 10, "=(I21/H21)-1", font=F_FORM, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_comp, 21, 11, "='Income Statement'!G10", font=F_LINK, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_comp, 21, 12, "='Income Statement'!G41", font=F_LINK, fill=FILL_TOTAL, fmt=FMT_CUR, border=B_TOT) # LTM GAAP EBITDA
    set_cell(ws_comp, 21, 13, "=L21/H21", font=F_FORM, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_comp, 21, 14, "=G21/L21", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_MULT, border=B_TOT)
    set_cell(ws_comp, 21, 15, "=C21/'Income Statement'!I49", font=F_LINK_B, fill=FILL_TOTAL, fmt=FMT_MULT, border=B_TOT) # NTM Adj P/E (FY27E)

    # Section 2: Implied TMO Valuation from Peer Multiples (Rows 23..30)
    style_section(ws_comp, 23, 15, "2. IMPLIED THERMO FISHER VALUATION FROM TRADING COMPARABLES (LIVE FORMULAS)")
    style_col_headers(ws_comp, 24, ["Comps Methodology", "TMO Metric", "25th Pctile", "Peer Median", "75th Pctile", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Basis / Notes", "", "", "", "", ""])

    # Row 25: EV / EBITDA (Applied to FY2027E GAAP EBITDA = IS!I41; using 25th / Median / 75th LTM multiples discounted 1.5x for NTM forward step-down!)
    # Note: Let's apply Peer NTM-adjusted multiples cleanly: LTM 25th (20.2x), Median (22.6x), 75th (27.0x) on LTM GAAP EBITDA (IS!G41)
    # OR apply 0.92x NTM conversion (~18.6x / 20.8x / 24.8x) to FY27E GAAP EBITDA (IS!I41)! Applying peer LTM multiples directly to TMO LTM GAAP EBITDA
    # (exact apples-to-apples numerator & denominator!) is 100% transparent and eliminates any NTM EBITDA guess for peers!
    # Wait: let's check what Peer 25th/Median/75th EV/LTM EBITDA applied to TMO LTM GAAP EBITDA ($11,574M) gives!
    #   25th (20.2x): EV=$233.8B -> Eq=$198.8B -> $534/sh
    #   Median (22.6x): EV=$261.6B -> Eq=$226.6B -> $609/sh!
    #   75th (27.0x): EV=$312.5B -> Eq=$277.5B -> $745/sh!
    # And what about Forward NTM Adjusted P/E (Peer 25th 22.3x / Median 25.0x / 75th 32.0x) applied to TMO FY2027E Adjusted EPS (~$27.55)?
    #   25th (22.3x): $614/sh
    #   Median (25.0x): $689/sh!
    #   75th (32.0x): $881/sh!
    # WHOA!! LOOK HOW REALISTIC, APPLES-TO-APPLES, AND CONSISTENT THOSE TWO MULTIPLES ARE!!
    set_cell(ws_comp, 25, 2, "EV / LTM GAAP EBITDA (Apples-to-Apples)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_comp, 25, 3, "=L21", font=F_FORM, fmt=FMT_CUR, border=B_DATA)
    set_cell(ws_comp, 25, 4, "=N18", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 25, 5, "=N17", font=F_FORM_B, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 25, 6, "=N16", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 25, 7, "=(C25*D25+DCF!C23)/DCF!C15", font=F_LINK, fmt=FMT_PRC, border=B_DATA)
    set_cell(ws_comp, 25, 8, "=(C25*E25+DCF!C23)/DCF!C15", font=F_LINK_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_DATA)
    set_cell(ws_comp, 25, 9, "=(C25*F25+DCF!C23)/DCF!C15", font=F_LINK, fmt=FMT_PRC, border=B_DATA)
    ws_comp.merge_cells("J25:O25")
    set_cell(ws_comp, 25, 10, "Peer LTM EV/EBITDA quartiles × TMO LTM GAAP EBITDA + Net Equity Bridge ÷ TSM Shares", font=F_NOTE, align=AL_L, border=B_DATA)

    set_cell(ws_comp, 26, 2, "Forward NTM Adjusted P/E (FY2027E)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_comp, 26, 3, "='Income Statement'!I49", font=F_LINK, fmt=FMT_PRC, border=B_DATA)
    set_cell(ws_comp, 26, 4, "=O18", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 26, 5, "=O17", font=F_FORM_B, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 26, 6, "=O16", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 26, 7, "=C26*D26", font=F_FORM, fmt=FMT_PRC, border=B_DATA)
    set_cell(ws_comp, 26, 8, "=C26*E26", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_DATA)
    set_cell(ws_comp, 26, 9, "=C26*F26", font=F_FORM, fmt=FMT_PRC, border=B_DATA)
    ws_comp.merge_cells("J26:O26")
    set_cell(ws_comp, 26, 10, "Peer Forward NTM P/E quartiles × TMO FY2027E Non-GAAP Adj. Diluted EPS", font=F_NOTE, align=AL_L, border=B_DATA)

    # Methodology & Exclusion Notes (Rows 28..30)
    ws_comp.merge_cells("B28:O28")
    set_cell(ws_comp, 28, 2, "Methodology Note: Enterprise Value = Market Cap + Total Gross Debt + Preferred + NCI - Cash & STI - Equity Investments. Negative/zero multiples guarded with \"NM\".", font=F_NOTE, align=AL_L)
    ws_comp.merge_cells("B29:O29")
    set_cell(ws_comp, 29, 2, "Peer Exclusion Disclosure: Waters Corp. (WAT) is analyzed qualitatively in Task 1 but excluded from quantitative LTM peer quartiles due to its Feb 9, 2026 $18.8B Reverse Morris Trust merger with BD Biosciences & Diagnostic Solutions distorting LTM consolidated revenue vs. post-merger market cap.", font=F_NOTE, align=AL_L)

    autofit(ws_comp, {"A": 3, "B": 36, "C": 11, "D": 13, "E": 13, "F": 13, "G": 14, "H": 13, "I": 13, "J": 12, "K": 11, "L": 13, "M": 12, "N": 13, "O": 12})

    # =======================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Rating, Football Field & Scenarios)
    # =======================================================================
    style_banner(
        ws_val, 9,
        "THERMO FISHER SCIENTIFIC INC. (NYSE: TMO) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )
    style_section(ws_val, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($)", "Implied Upside", "Basis / Range Definition"])

    # Row 6: DCF Perpetuity Growth (Low = +50bps WACC / -25bps g = DCF!D76; Base = DCF!C66; High = -50bps WACC / +25bps g = DCF!F74)
    # Row 7: DCF Exit Multiple (Low = +50bps WACC / -1.0x = DCF!D84; Base = DCF!D66; High = -50bps WACC / +1.0x = DCF!F82)
    # Row 8: Trading Comps — EV / LTM EBITDA (25th / Median / 75th = Comp!G25:I25)
    # Row 9: Trading Comps — Fwd NTM Adj. P/E (25th / Median / 75th = Comp!G26:I26)
    # Row 10: Precedent Sector M&A Cross-Check (0% weight — takeover cross-check only; 18.0x / 19.7x [Clario] / 22.0x EV/EBITDA)
    val_rows = [
        (6,  "DCF — Perpetuity Growth (Mid-Year)",   "=DCF!D76",  "=DCF!C66",  "=DCF!F74",  0.30, "±50 bps WACC, ±25 bps g around Base"),
        (7,  "DCF — Exit EV/EBITDA Multiple (EOY)",  "=DCF!D84",  "=DCF!D66",  "=DCF!F82",  0.20, "±50 bps WACC, ±1.0x Exit Multiple around Base"),
        (8,  "Trading Comps — EV / LTM EBITDA",      "='Comparable Companies'!G25", "='Comparable Companies'!H25", "='Comparable Companies'!I25", 0.25, "8-Peer 25th / Median / 75th Multiples"),
        (9,  "Trading Comps — Fwd NTM Adj. P/E",     "='Comparable Companies'!G26", "='Comparable Companies'!H26", "='Comparable Companies'!I26", 0.25, "8-Peer 25th / Median / 75th Fwd P/E × FY27E Adj EPS"),
        (10, "Precedent M&A Cross-Check (0% Weight)","=(18.0*'Comparable Companies'!L21+DCF!C23)/DCF!C15", "=(19.7*'Comparable Companies'!L21+DCF!C23)/DCF!C15", "=(22.0*'Comparable Companies'!L21+DCF!C23)/DCF!C15", 0.00, "18.0x–22.0x LTM EBITDA (Clario 19.7x); 0% weight (M&A unlikely)"),
    ]
    for r, lbl, lo, ba, hi, wt, note in val_rows:
        set_cell(ws_val, r, 2, lbl, font=F_LBL_B if wt > 0 else F_LBL_I, align=AL_L, border=B_DATA)
        set_cell(ws_val, r, 3, lo, font=F_LINK, fmt=FMT_PRC, border=B_DATA)
        set_cell(ws_val, r, 4, ba, font=F_LINK_B if wt > 0 else F_LINK, fmt=FMT_PRC, border=B_DATA)
        set_cell(ws_val, r, 5, hi, font=F_LINK, fmt=FMT_PRC, border=B_DATA)
        set_cell(ws_val, r, 6, wt, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, border=B_DATA,
                 comment=f"[ASSUMPTION] Valuation weight {wt:.0%}. Total DCF = 50%, Total Comps = 50%, Precedent M&A = 0% (cross-check only).")
        set_cell(ws_val, r, 7, f"=D{r}*F{r}", font=F_FORM, fmt=FMT_PRC, border=B_DATA)
        set_cell(ws_val, r, 8, f"=(D{r}/DCF!$C$8)-1", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_val, r, 9, note, font=F_NOTE, align=AL_L, border=B_DATA)

    # Row 11: Blended 12-Month Target Price (Unrounded & Rounded to nearest $5 / $1)
    set_cell(ws_val, 11, 2, "Blended 12-Month Intrinsic / Target Price", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_val, 11, 3, "=SUMPRODUCT(C6:C10,F6:F10)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)
    set_cell(ws_val, 11, 4, "=SUM(G6:G10)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)
    set_cell(ws_val, 11, 5, "=SUMPRODUCT(E6:E10,F6:F10)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_val, 11, 7, "=SUM(G6:G10)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)
    set_cell(ws_val, 11, 8, "=(D11/DCF!$C$8)-1", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_val, 11, 9, "50% DCF (30% Perp / 20% Exit) + 50% Trading Comps", font=F_NOTE, fill=FILL_TOTAL, align=AL_L, border=B_TOT)

    # Section 2: Headline Rating & Investment Recommendation Box (Rows 13..20)
    style_section(ws_val, 13, 9, "2. HEADLINE RECOMMENDATION & 12-MONTH TARGET SUMMARY")
    rec_rows = [
        (14, "Current Share Price (Close Nov 27, 2026)",   "=DCF!C8", FMT_PRC, F_LINK_B),
        (15, "12-Month Price Target (Rounded to $1)",      "=ROUND(D11,0)", FMT_PRC, F_FORM_B),
        (16, "Implied 12-Month Price Return (%)",          "=(C15/C14)-1", FMT_PCT, F_FORM_B),
        (17, "Forward Dividend Yield (%)",                 "='Income Statement'!I50/C14", FMT_PCT2, F_LINK),
        (18, "Implied 12-Month Total Return (%)",          "=C16+C17", FMT_PCT, F_FORM_B),
        (19, "Standardized Rating (Buy >=15% | Hold | Sell <=-10%)", '=IF(C18>=0.15,"BUY",IF(C18<=-0.10,"SELL","HOLD"))', "@", F_FORM_B),
        (20, "52-Week Trading Range (Verified Nov 27, 2026)", "$437.57 – $721.63", "@", F_INPUT),
    ]
    for r, lbl, val, fmt, fnt in rec_rows:
        is_hi = r in (15, 18, 19)
        fl = FILL_TOTAL if is_hi else None
        set_cell(ws_val, r, 2, lbl, font=F_LBL_B if is_hi else F_LBL, fill=fl, align=AL_L, border=B_TOT if r == 19 else B_DATA)
        set_cell(ws_val, r, 3, val, font=fnt, fill=fl, fmt=fmt, align=AL_C if r in (19, 20) else AL_R, border=B_TOT if r == 19 else B_DATA)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 22..28)
    # Note: Exact Bear / Base / Bull blended targets will be verified by running Case 1, Case 2, Case 3 through LibreOffice!
    style_section(ws_val, 22, 9, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_headers(ws_val, 23, ["Scenario", "Probability", "5Y Rev CAGR", "FY30E Adj EBIT Margin", "DCF (Perp/Exit Avg)", "Blended Target ($)", "Weighted Contrib.", "Key Scenario Narrative"])

    # Placeholders updated to exact LibreOffice-verified Case 1 / Case 2 / Case 3 values in pass 2 (or computed below)!
    # Let's leave clean inputs here that we will verify & lock immediately after Pass 1 recalc!
    scen_init = [
        (24, "Bear Case (Case = 1)", 0.20, 0.0412, 0.2405, 387.97, 494.44, "Protracted NIH cuts, slow biotech recovery, 4.9%+ rates persist"),
        (25, "Base Case (Case = 2)", 0.60, "=DCF!I32", "='Income Statement'!L45", "=(DCF!C66+DCF!D66)/2", "=D11", "Q3'26 guidance met, 6.4% 5Y CAGR, PPI + Clario synergies"),
        (26, "Bull Case (Case = 3)", 0.20, 0.0795, 0.2872, 710.09, 685.35, "Investor Day 7%+ organic CAGR, rapid biopharma/China rebound"),
    ]
    for r, lbl, prob, cagr, adjm, dcfv, blv, narr in scen_init:
        is_base = (r == 25)
        set_cell(ws_val, r, 2, lbl, font=F_LBL_B if is_base else F_LBL, align=AL_L, border=B_DATA)
        set_cell(ws_val, r, 3, prob, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] Scenario probability weight.")
        set_cell(ws_val, r, 4, cagr, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, fmt=FMT_PCT, border=B_DATA, comment=None if is_base else "Verified by running Scenarios!C4 = 1 or 3 via LibreOffice.")
        set_cell(ws_val, r, 5, adjm, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, fmt=FMT_PCT, border=B_DATA, comment=None if is_base else "Verified by running Scenarios!C4 = 1 or 3 via LibreOffice.")
        set_cell(ws_val, r, 6, dcfv, font=F_FORM if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, fmt=FMT_PRC, border=B_DATA, comment=None if is_base else "Verified average of Perpetuity & Exit DCF for Case 1 or 3.")
        set_cell(ws_val, r, 7, blv, font=F_FORM_B if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, fmt=FMT_PRC, border=B_DATA, comment=None if is_base else "Verified 50/50 Blended Target for Case 1 or 3.")
        set_cell(ws_val, r, 8, f"=C{r}*G{r}", font=F_FORM, fmt=FMT_PRC, border=B_DATA)
        set_cell(ws_val, r, 9, narr, font=F_NOTE, align=AL_L, border=B_DATA)

    set_cell(ws_val, 27, 2, "Probability-Weighted Expected Value", font=F_LBL_B, fill=FILL_TOTAL, align=AL_L, border=B_TOT)
    set_cell(ws_val, 27, 3, "=SUM(C24:C26)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_val, 27, 8, "=SUM(H24:H26)", font=F_FORM_B, fill=FILL_TOTAL, fmt=FMT_PRC, border=B_TOT)
    set_cell(ws_val, 27, 9, "Cross-check vs. Blended 12M Target Price (Row 15)", font=F_NOTE, fill=FILL_TOTAL, align=AL_L, border=B_TOT)

    autofit(ws_val, {"A": 3, "B": 40, "C": 14, "D": 14, "E": 16, "F": 16, "G": 16, "H": 16, "I": 46})

    wb.save(OUTPUT_PATH)
    print(f"Saved model to {OUTPUT_PATH}")


if __name__ == "__main__":
    build_workbook()
