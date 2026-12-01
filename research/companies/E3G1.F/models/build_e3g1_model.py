#!/usr/bin/env python3
"""
Build the integrated 9-tab institutional financial & valuation model for
Evolution AB (publ) (FRA: E3G1.F / STO: EVO.ST) — Non-SEC Swedish Issuer, IFRS in EUR.

Report Date: 2026-11-30 | Market Close Reference: 2026-11-27
Canonical Output: research/companies/E3G1.F/models/E3G1.F_Financial_Model_2026-11-30.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")      # Section headers / banners
FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")    # Column headers / sub-headers
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")     # Hardcoded inputs & stats rows
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE") # Key totals, checks, center cell
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="D9E1F2")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")

THIN_GRAY = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_NAVY = Side(style="double", color="1F4E79")
THIN_BLACK = Side(style="thin", color="000000")

BORDER_DATA = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_NAVY)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_GRAY, right=THIN_GRAY)

FMT_EUR_M = "#,##0.0;(#,##0.0);\"-\""
FMT_EUR_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "€#,##0.00;(€#,##0.00);\"-\""
FMT_SEK = "\"SEK \"#,##0.00;(\"SEK \"#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.000"
FMT_DEC2 = "#,##0.00"
FMT_DEC4 = "#,##0.0000"
FMT_INT = "#,##0"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        c2 = ws.cell(row=row + 1, column=1, value=subtitle)
        c2.font = FONT_SUBTITLE
        c2.fill = FILL_NAVY
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18
        for col in range(2, max_col + 1):
            ws.cell(row=row + 1, column=col).fill = FILL_NAVY


def style_section(ws, row: int, max_col: int, label: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=label)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_COLHDR
        c.fill = FILL_HEADER
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)


def set_cell(ws, r: int, c: int, val, *, kind: str = "formula", bold: bool = False,
             fmt: str | None = None, fill=None, border=None, align: str = "right",
             comment: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    if kind == "input":
        cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        cell.fill = fill or FILL_INPUT
    elif kind == "link":
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            cell.fill = fill
    elif kind == "label":
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            cell.fill = fill
        align = "left"
    elif kind == "note":
        cell.font = FONT_ITALIC
        align = "left"
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(cell, comment)
    return cell


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    qsheet = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    # Convert e.g. C4 -> $C$4
    col_letters = "".join(ch for ch in coord if ch.isalpha())
    row_digits = "".join(ch for ch in coord if ch.isdigit())
    ref = f"{qsheet}!${col_letters}${row_digits}"
    wb.defined_names.add(DefinedName(name=name, attr_text=ref))


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_model(output_path: Path, case_num: int = 2) -> None:
    wb = Workbook()
    # Remove default sheet after creating canonical tabs
    default_ws = wb.active

    # Create all 9 canonical tabs in institutional order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")
    wb.remove(default_ws)

    # Common period columns across 3-statement tabs (Cols B..K = 10 periods)
    # B: FY2022A | C: FY2023A | D: FY2024A | E: FY2025A | F: LTM Q3 26 | G: FY2026E | H: FY2027E | I: FY2028E | J: FY2029E | K: FY2030E
    PERIODS = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    FC_COLS = [7, 8, 9, 10, 11]  # G..K (FY2026E..FY2030E)
    HIST_COLS = [2, 3, 4, 5, 6]  # B..F (FY2022A..LTM Q3 26)
    ALL_COLS = HIST_COLS + FC_COLS

    # =======================================================================
    # TAB 5 (BUILT FIRST FOR COORDINATES): SCENARIOS
    # =======================================================================
    style_banner(
        ws_scen, 1, 8,
        "EVOLUTION AB (publ) (FRA: E3G1.F / STO: EVO.ST) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except per-share data) | Report Date: 2026-11-30"
    )

    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 4, 2, case_num, kind="input", bold=True, fmt=FMT_INT, fill=FILL_HIGHLIGHT,
             comment="Single workbook-wide scenario control (1=Bear, 2=Base, 3=Bull). Drives 3-statement & DCF.")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True,
             fill=FILL_HIGHLIGHT, align="center")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["B4"])
    add_defined_name(wb, "Case", "Scenarios", "B4")

    # Scenario driver blocks: Bear (rows 7..22), Base (rows 25..40), Bull (rows 43..58)
    # Columns C..G = FY2026E..FY2030E
    SCEN_HEADERS = ["Driver / Parameter [ASSUMPTION]", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Notes"]

    # Driver definitions for each case (5 forecast years: FY26E, FY27E, FY28E, FY29E, FY30E)
    # Segment growth rates (Live & RNG) drive Segment Revenue; Geography growth rates drive 4 geos while Africa/Other or Europe reconciles?
    # Better: drive ALL 5 Geographies explicitly by regional growth AND Live vs RNG share, OR drive Live & RNG explicitly and 4 geos + plug?
    # Even cleaner: drive ALL 5 Geographies explicitly -> Sum = Total Net Revenue, and RNG growth explicitly -> Live = Total - RNG!
    # Wait: let's check both! If Live & RNG are driven independently (e.g., Live -0.7%, +5.8%, +7.3%, +6.6%, +5.8%; RNG +10.9%, +8.5%, +8.5%, +8.0%, +7.0%),
    # then Total Net Revenue = Live + RNG. And for Geography, we drive 4 regions (Europe, Asia, North America, LatAm) by explicit growth rates
    # and Africa & Other = Total Net Revenue - SUM(4 regions) OR drive all 5 geos explicitly and verify exact alignment!
    # Actually, let's drive ALL 5 Geographies explicitly AND compute RNG explicitly with Live = Total - RNG, OR drive Live & RNG explicitly
    # and apply regional mix shares summing to 100%! Regional mix shares summing to 100% guarantee Revenue_Seg == Revenue_Geo == IS_Rev = 0.00 across Bear/Base/Bull!
    # Wait: driving regional growth rates for Europe, Asia, North America, LatAm, and Africa & Other directly is EVEN MORE transparent for investors!
    # Let's verify: if Total Net Revenue = SUM(5 Geographies) on Revenue Model, and RNG Revenue = Prior_RNG * (1 + RNG_Growth), then Live Revenue = Total Net Revenue - RNG Revenue!
    # Let's check what that produces for FY26E..FY30E Base Case:
    # FY25A Geos: Europe 729.8, Asia 793.7, NA 296.7, LatAm 156.8, Africa/Other 89.6 (Sum = 2,066.54 -> set Other = 89.54 exact)
    # FY26E Base Geos:
    #   Europe: -5.5% -> 689.7 (9M 26 actual = 513.8 + Q4 175.9)
    #   Asia: -2.0% -> 777.8 (9M 26 actual = 580.4 + Q4 197.4)
    #   North America: +11.5% -> 330.8 (9M 26 actual = 244.0 + Q4 86.8)
    #   LatAm: +16.5% -> 182.7 (9M 26 actual = 143.3 + Q4 39.4 reflecting Oct 5 Brazil temporary studio closure!)
    #   Africa & Other: +18.5% -> 106.1 (9M 26 actual = 75.5 + Q4 30.6)
    #   Total FY26E Base = 2,087.1M (+1.0% YoY)!
    #   RNG FY26E (+10.9% -> 326.0M), Live = Total - RNG = 1,761.1M (-0.6% YoY)!
    # THAT MATCHES 9M 2026 ACTUALS + Q4 2026E BRAZIL DISRUPTION TO THE MILLION!!

    SCEN_DATA = {
        "Bear": {
            "start_row": 7,
            "title": "BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged Asia Piracy, Brazil Ban & EU Regulatory Drag [ASSUMPTION]",
            "rows": [
                ("Europe Net Revenue Growth", "%", [-0.065, -0.025, -0.010, 0.000, 0.005], "Post-ring-fencing drag & higher UK/EU taxes"),
                ("Asia Net Revenue Growth", "%", [-0.035, -0.040, -0.030, -0.020, -0.015], "Persistent stream hijacking & regulatory crackdowns"),
                ("North America Net Revenue Growth", "%", [0.100, 0.080, 0.070, 0.060, 0.050], "No new US iGaming states; competitive pressure"),
                ("Latin America Net Revenue Growth", "%", [0.110, -0.050, 0.050, 0.060, 0.060], "Prolonged Brazil closure; ex-Brazil moderates"),
                ("Africa & Other Net Revenue Growth", "%", [0.150, 0.100, 0.080, 0.070, 0.060], "Smaller base steady growth"),
                ("RNG Slots Revenue Growth", "%", [0.095, 0.050, 0.040, 0.035, 0.030], "Competitive slot saturation; Live = Total - RNG"),
                ("Regulated Markets Share of Net Rev", "%", [0.495, 0.515, 0.535, 0.555, 0.575], "Higher regulated share via Asia contraction"),
                ("Personnel Expenses (% of Net Rev)", "%", [0.238, 0.248, 0.254, 0.258, 0.262], "Negative operating leverage + US/EU wage inflation"),
                ("Other Operating Expenses (% of Net Rev, ex-one-offs)", "%", [0.112, 0.115, 0.118, 0.120, 0.123], "Elevated legal, compliance & anti-piracy tech costs"),
                ("D&A (% of Net Rev)", "%", [0.084, 0.085, 0.085, 0.085, 0.085], "Higher studio capex amortization on slower revenue"),
                ("Effective Tax Rate (Pillar II + Local)", "%", [0.162, 0.168, 0.170, 0.170, 0.170], "Pillar II 15% floor + adverse jurisdictional mix"),
                ("Total CapEx (Intangible + Tangible, % Net Rev)", "%", [0.068, 0.068, 0.066, 0.065, 0.065], "Maintenance & compliance studio investments"),
                ("Share Repurchases (EUR M)", "EUR M", [1350.0, 500.0, 350.0, 350.0, 350.0], "Completes reduced buyback pace to protect cash"),
                ("Dividend Payout Ratio (% of Net Profit)", "%", [0.000, 0.400, 0.500, 0.500, 0.500], "FY25 div suspended; resumes modestly in FY27E"),
                ("Perpetuity Terminal Growth Rate (g)", "%", [0.015, 0.015, 0.015, 0.015, 0.015], "Sub-inflation long-term terminal growth (1.50%)"),
                ("Terminal Exit Multiple (EV / FY30E Adj. EBITDA)", "x", [8.0, 8.0, 8.0, 8.0, 8.0], "Deep regulatory discount multiple (8.0x)"),
            ]
        },
        "Base": {
            "start_row": 26,
            "title": "BASE CASE ASSUMPTIONS (Case = 2) — Gradual Stabilization, Regulated Mix Shift & Capital Return [ASSUMPTION]",
            "rows": [
                ("Europe Net Revenue Growth", "%", [-0.055, 0.020, 0.040, 0.040, 0.035], "Laps 2025 ring-fencing; steady regulated EU recovery"),
                ("Asia Net Revenue Growth", "%", [-0.020, 0.030, 0.045, 0.040, 0.035], "Counter-piracy stabilizes; Philippines studio scales"),
                ("North America Net Revenue Growth", "%", [0.115, 0.130, 0.135, 0.120, 0.105], "7 states + Canada + Ice Fishing/Hasbro/Spinning Whale"),
                ("Latin America Net Revenue Growth", "%", [0.165, 0.100, 0.140, 0.120, 0.100], "Q4 26 Brazil hit; gradual LatAm/Brazil normalization"),
                ("Africa & Other Net Revenue Growth", "%", [0.185, 0.150, 0.130, 0.110, 0.100], "South Africa & emerging regulated growth"),
                ("RNG Slots Revenue Growth", "%", [0.109, 0.085, 0.080, 0.075, 0.065], "Nolimit City, NetEnt refresh, OSS cross-sell momentum"),
                ("Regulated Markets Share of Net Rev", "%", [0.495, 0.515, 0.540, 0.560, 0.580], "Steady structural shift toward regulated markets"),
                ("Personnel Expenses (% of Net Rev)", "%", [0.236, 0.238, 0.236, 0.234, 0.234], "US/LatAm studio mix balanced by table efficiency"),
                ("Other Operating Expenses (% of Net Rev, ex-one-offs)", "%", [0.107, 0.107, 0.106, 0.106, 0.106], "Stabilized ~10.6% ex-Q3 26 UKGC/Galaxy one-offs"),
                ("D&A (% of Net Rev)", "%", [0.083, 0.082, 0.080, 0.079, 0.078], "Gradual operating leverage on capitalized R&D/studios"),
                ("Effective Tax Rate (Pillar II + Local)", "%", [0.160, 0.160, 0.160, 0.160, 0.160], "Full OECD Pillar Two (15% floor) + regional mix"),
                ("Total CapEx (Intangible + Tangible, % Net Rev)", "%", [0.068, 0.068, 0.066, 0.065, 0.064], "~3.0% intangibles + ~3.5% studios/tables/servers"),
                ("Share Repurchases (EUR M)", "EUR M", [1450.0, 550.0, 450.0, 450.0, 450.0], "Completes EUR 2.0B program across FY26E-27E + ongoing"),
                ("Dividend Payout Ratio (% of Net Profit)", "%", [0.000, 0.500, 0.500, 0.500, 0.500], "FY25 div €0; returns to 50% policy from FY27E"),
                ("Perpetuity Terminal Growth Rate (g)", "%", [0.0225, 0.0225, 0.0225, 0.0225, 0.0225], "Disciplined EUR long-term nominal growth (2.25%)"),
                ("Terminal Exit Multiple (EV / FY30E Adj. EBITDA)", "x", [10.0, 10.0, 10.0, 10.0, 10.0], "Modest quality premium vs 8.2x peer median (10.0x)"),
            ]
        },
        "Bull": {
            "start_row": 45,
            "title": "BULL CASE ASSUMPTIONS (Case = 3) — Asia Rebound, New US States & Margin Leverage [ASSUMPTION]",
            "rows": [
                ("Europe Net Revenue Growth", "%", [-0.045, 0.055, 0.070, 0.065, 0.060], "Strong post-ring-fencing channelization recovery"),
                ("Asia Net Revenue Growth", "%", [-0.005, 0.080, 0.100, 0.090, 0.080], "Piracy neutralized; Philippines hub drives growth"),
                ("North America Net Revenue Growth", "%", [0.130, 0.180, 0.220, 0.200, 0.170], "2-3 new US states (e.g. NY/IL/OH) + Hasbro hit IP"),
                ("Latin America Net Revenue Growth", "%", [0.190, 0.220, 0.220, 0.180, 0.150], "Rapid Brazil re-regulation + Argentina/Mexico surge"),
                ("Africa & Other Net Revenue Growth", "%", [0.210, 0.200, 0.180, 0.160, 0.140], "Accelerated mobile adoption across Africa/RoW"),
                ("RNG Slots Revenue Growth", "%", [0.120, 0.130, 0.120, 0.110, 0.100], "Sustained double-digit RNG market share gains"),
                ("Regulated Markets Share of Net Rev", "%", [0.500, 0.530, 0.560, 0.590, 0.620], "New US/LatAm regulated markets expand regulated mix"),
                ("Personnel Expenses (% of Net Rev)", "%", [0.233, 0.228, 0.222, 0.218, 0.215], "High-margin game show operating leverage"),
                ("Other Operating Expenses (% of Net Rev, ex-one-offs)", "%", [0.104, 0.102, 0.100, 0.100, 0.100], "Legal fees normalize; fixed cost absorption"),
                ("D&A (% of Net Rev)", "%", [0.082, 0.079, 0.076, 0.074, 0.072], "Revenue scale outpaces studio amortization"),
                ("Effective Tax Rate (Pillar II + Local)", "%", [0.158, 0.155, 0.155, 0.155, 0.155], "Pillar II 15% floor with optimal structuring"),
                ("Total CapEx (Intangible + Tangible, % Net Rev)", "%", [0.068, 0.065, 0.062, 0.060, 0.058], "High-ROIC table density improvements"),
                ("Share Repurchases (EUR M)", "EUR M", [1450.0, 600.0, 550.0, 600.0, 650.0], "Stronger FCF funds larger ongoing buybacks"),
                ("Dividend Payout Ratio (% of Net Profit)", "%", [0.000, 0.500, 0.500, 0.500, 0.500], "Returns to 50% net profit payout in FY27E"),
                ("Perpetuity Terminal Growth Rate (g)", "%", [0.0275, 0.0275, 0.0275, 0.0275, 0.0275], "Higher regulated structural runway (2.75%)"),
                ("Terminal Exit Multiple (EV / FY30E Adj. EBITDA)", "x", [12.5, 12.5, 12.5, 12.5, 12.5], "Re-rating toward 75th percentile peer multiple (12.5x)"),
            ]
        },
    }

    for cname in ("Bear", "Base", "Bull"):
        cfg = SCEN_DATA[cname]
        sr = cfg["start_row"]
        style_section(ws_scen, sr, 8, cfg["title"])
        style_col_headers(ws_scen, sr + 1, SCEN_HEADERS)
        for i, (lbl, unit, vals, note) in enumerate(cfg["rows"]):
            r = sr + 2 + i
            set_cell(ws_scen, r, 1, lbl, kind="label", border=BORDER_DATA)
            set_cell(ws_scen, r, 2, unit, kind="label", align="center", border=BORDER_DATA)
            fmt = FMT_PCT2 if "Terminal Growth" in lbl else (FMT_PCT if unit == "%" else (FMT_MULT if unit == "x" else FMT_EUR_M))
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, kind="input", fmt=fmt, border=BORDER_DATA,
                         comment=f"[ASSUMPTION] {cname} Case {PERIODS[5+j]} {lbl}: {note}")
            set_cell(ws_scen, r, 8, note, kind="note", border=BORDER_DATA)

    # Active Case Consolidated Block (rows 64..81) using CHOOSE(INT($B$4), Bear, Base, Bull)
    ACTIVE_SR = 64
    style_section(ws_scen, ACTIVE_SR, 8, "ACTIVE CASE DRIVERS (Dynamically Driven by Case Selector in B4)")
    style_col_headers(ws_scen, ACTIVE_SR + 1, SCEN_HEADERS)
    # Row offsets 0..15 correspond to rows 66..81:
    # 66: Europe gr | 67: Asia gr | 68: NA gr | 69: LatAm gr | 70: Africa/Other gr
    # 71: RNG gr | 72: Reg share | 73: Personnel % | 74: Other OpEx % | 75: D&A %
    # 76: ETR % | 77: CapEx % | 78: Buybacks EUR M | 79: Div Payout % | 80: Terminal g | 81: Exit Mult
    for i, (lbl, unit, _, note) in enumerate(SCEN_DATA["Base"]["rows"]):
        r = ACTIVE_SR + 2 + i
        r_bear = SCEN_DATA["Bear"]["start_row"] + 2 + i
        r_base = SCEN_DATA["Base"]["start_row"] + 2 + i
        r_bull = SCEN_DATA["Bull"]["start_row"] + 2 + i
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=(i in (14, 15)), border=BORDER_DATA)
        set_cell(ws_scen, r, 2, unit, kind="label", align="center", border=BORDER_DATA)
        fmt = FMT_PCT2 if "Terminal Growth" in lbl else (FMT_PCT if unit == "%" else (FMT_MULT if unit == "x" else FMT_EUR_M))
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(ws_scen, r, 3 + j, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     kind="formula", bold=(i in (14, 15)), fmt=fmt, border=BORDER_DATA,
                     fill=(FILL_HIGHLIGHT if i in (14, 15) and j == 4 else None))
        set_cell(ws_scen, r, 8, f"Active: {lbl}", kind="note", border=BORDER_DATA)

    # Named ranges for Terminal Growth scenarios on Scenarios tab (Col G = FY30E)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"G{SCEN_DATA['Bear']['start_row']+2+14}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"G{SCEN_DATA['Base']['start_row']+2+14}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"G{SCEN_DATA['Bull']['start_row']+2+14}")

    # =======================================================================
    # TAB 1: REVENUE MODEL
    # =======================================================================
    style_banner(
        ws_rev, 1, 11,
        "EVOLUTION AB (publ) — REVENUE MODEL (GEOGRAPHY, SEGMENT & REGULATORY MIX)",
        "Audited IFRS FY2022A–FY2025A, Reviewed LTM Q3 2026 & Active Case Projections FY2026E–FY2030E | EUR Millions"
    )
    set_cell(ws_rev, 3, 1, "Active Scenario:", kind="label", bold=True)
    set_cell(ws_rev, 3, 2, "=Scenarios!C4", kind="link", bold=True, fill=FILL_HIGHLIGHT, align="center")

    style_section(ws_rev, 5, 11, "A. NET REVENUES BY GEOGRAPHY (END-USER PLAYER IP ADDRESS BASIS — NOTE 4c / Q3 2026 p. 5)")
    style_col_headers(ws_rev, 6, ["EUR Millions"] + PERIODS)

    # Exact historical Geo data (EUR M) from FY23 AR Note 2c, FY24 AR Note 4c, FY25 AR Note 4c, Q3 26 Interim Report p. 5
    # Note: Small 0.1-0.3M rounding in published geo tables absorbed in Africa & Other so SUM(Geo) == Exact Net Revenues to 0.01M!
    GEO_HIST = {
        "Europe":         [633.400, 709.900, 779.000, 729.800, 691.400],
        "Asia":           [478.300, 672.300, 802.700, 793.700, 774.000],
        "North America":  [189.300, 226.700, 257.700, 296.700, 321.100],
        "Latin America":  [ 88.600, 127.800, 145.500, 156.800, 186.500],
        "Africa & Other": [ 67.137,  61.901,  78.185,  89.540,  98.159],
    }
    GEO_ROWS = {"Europe": 7, "Asia": 8, "North America": 9, "Latin America": 10, "Africa & Other": 11}
    SCEN_GEO_ROWS = {"Europe": 66, "Asia": 67, "North America": 68, "Latin America": 69, "Africa & Other": 70}

    for gname, r in GEO_ROWS.items():
        set_cell(ws_rev, r, 1, gname, kind="label", border=BORDER_DATA)
        for idx, c in enumerate(HIST_COLS):
            src = "FY2023/FY2024/FY2025 AR Note 4(c); Q3 2026 Interim Report p. 5 (LTM = Q4 25–Q3 26 sum)."
            set_cell(ws_rev, r, c, GEO_HIST[gname][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src)
        sr_scen = SCEN_GEO_ROWS[gname]
        for j, c in enumerate(FC_COLS):
            # FY2026E (col G, c=7) grows off FY2025A (col E, c=5); FY27E..FY30E grow off prior annual column (c-1)
            prev_col = get_column_letter(5 if j == 0 else c - 1)
            scen_col = get_column_letter(3 + j)
            set_cell(ws_rev, r, c, f"={prev_col}{r}*(1+Scenarios!{scen_col}{sr_scen})", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)

    # Row 12: Total Net Revenues (Geography)
    set_cell(ws_rev, 12, 1, "Total Net Revenues (by Geography)", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for c in ALL_COLS:
        col_l = get_column_letter(c)
        set_cell(ws_rev, 12, c, f"=SUM({col_l}7:{col_l}11)", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Rows 13..17: YoY Growth % by Geography
    set_cell(ws_rev, 13, 1, "Total Net Revenue YoY Growth (%)", kind="label", bold=True, border=BORDER_DATA)
    for idx, c in enumerate(ALL_COLS):
        if idx == 0:
            set_cell(ws_rev, 13, c, "N/A", kind="note", align="right", border=BORDER_DATA)
        else:
            prev_c = 5 if c == 7 else (c - 1 if c != 6 else 5) # LTM vs FY25; FY26E vs FY25A
            col_l = get_column_letter(c)
            p_l = get_column_letter(prev_c)
            set_cell(ws_rev, 13, c, f"=IFERROR({col_l}12/{p_l}12-1,0)", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_DATA)

    for i, (gname, gr) in enumerate(GEO_ROWS.items()):
        r = 14 + i
        set_cell(ws_rev, r, 1, f"  {gname} % of Total Net Revenues", kind="label", border=BORDER_DATA)
        for c in ALL_COLS:
            col_l = get_column_letter(c)
            set_cell(ws_rev, r, c, f"=IFERROR({col_l}{gr}/{col_l}$12,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)

    # Section B: Net Revenues by Product / Segment (Live Casino vs RNG Slots)
    style_section(ws_rev, 20, 11, "B. NET REVENUES BY PRODUCT VERTICAL (LIVE CASINO vs. RNG SLOTS)")
    style_col_headers(ws_rev, 21, ["EUR Millions"] + PERIODS)

    LIVE_HIST = [1188.308, 1523.274, 1775.734, 1772.579, 1753.756]
    RNG_HIST  = [ 268.429,  275.327,  287.351,  293.961,  317.403]

    set_cell(ws_rev, 22, 1, "Live Casino Revenues", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 23, 1, "RNG Slots Revenues", kind="label", border=BORDER_DATA)
    for idx, c in enumerate(HIST_COLS):
        set_cell(ws_rev, 22, c, LIVE_HIST[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                 comment="Audited Consolidated Income Statement (FY23/24/25 AR & Q3 2026 Interim Report p. 8).")
        set_cell(ws_rev, 23, c, RNG_HIST[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                 comment="Audited Consolidated Income Statement (FY23/24/25 AR & Q3 2026 Interim Report p. 8).")
    for j, c in enumerate(FC_COLS):
        col_l = get_column_letter(c)
        prev_col = get_column_letter(5 if j == 0 else c - 1)
        scen_col = get_column_letter(3 + j)
        # RNG driven explicitly from Scenarios row 71; Live = Total Geo Revenue - RNG (guarantees exact Segment == Geo identity!)
        set_cell(ws_rev, 23, c, f"={prev_col}23*(1+Scenarios!{scen_col}71)", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_rev, 22, c, f"={col_l}12-{col_l}23", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)

    set_cell(ws_rev, 24, 1, "Total Net Revenues (by Product)", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_rev, 25, 1, "Live Casino YoY Growth (%)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 26, 1, "RNG Slots YoY Growth (%)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 27, 1, "Live Casino % of Net Revenues", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 28, 1, "RNG Slots % of Net Revenues", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 29, 1, "Segment vs. Geography Reconciliation Check (=0.0)", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    for idx, c in enumerate(ALL_COLS):
        col_l = get_column_letter(c)
        set_cell(ws_rev, 24, c, f"=SUM({col_l}22:{col_l}23)", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        if idx == 0:
            set_cell(ws_rev, 25, c, "N/A", kind="note", align="right", border=BORDER_DATA)
            set_cell(ws_rev, 26, c, "N/A", kind="note", align="right", border=BORDER_DATA)
        else:
            p_l = get_column_letter(5 if c in (6, 7) else c - 1)
            set_cell(ws_rev, 25, c, f"=IFERROR({col_l}22/{p_l}22-1,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 26, c, f"=IFERROR({col_l}23/{p_l}23-1,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 27, c, f"=IFERROR({col_l}22/{col_l}24,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 28, c, f"=IFERROR({col_l}23/{col_l}24,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 29, c, f"={col_l}24-{col_l}12", kind="formula", bold=True, fmt=FMT_DEC2, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Section C: Regulated vs. Non-Regulated / Grey Market Mix
    style_section(ws_rev, 31, 11, "C. REGULATED vs. NON-REGULATED (GREY) MARKET REVENUE MIX")
    style_col_headers(ws_rev, 32, ["EUR Millions"] + PERIODS)
    REG_HIST = [600.200, 718.600, 819.600, 942.800, 1004.700]

    set_cell(ws_rev, 33, 1, "Regulated Markets Net Revenues", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 34, 1, "Non-Regulated / Grey Markets Net Revenues", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 35, 1, "Regulated Markets Share (%)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_rev, 36, 1, "Non-Regulated Markets Share (%)", kind="label", border=BORDER_DATA)
    for idx, c in enumerate(HIST_COLS):
        col_l = get_column_letter(c)
        set_cell(ws_rev, 33, c, REG_HIST[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                 comment="Audited Note 2c/4c & Q3 2026 Interim Report p. 5 (LTM Q4 25-Q3 26 = 243.4+246.7+256.1+258.5).")
        set_cell(ws_rev, 34, c, f"={col_l}24-{col_l}33", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_rev, 35, c, f"=IFERROR({col_l}33/{col_l}24,0)", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 36, c, f"=IFERROR({col_l}34/{col_l}24,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
    for j, c in enumerate(FC_COLS):
        col_l = get_column_letter(c)
        scen_col = get_column_letter(3 + j)
        set_cell(ws_rev, 35, c, f"=Scenarios!{scen_col}72", kind="link", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 33, c, f"={col_l}24*{col_l}35", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_rev, 34, c, f"={col_l}24-{col_l}33", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_rev, 36, c, f"=1-{col_l}35", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)

    # =======================================================================
    # TAB 2: INCOME STATEMENT
    # =======================================================================
    style_banner(
        ws_is, 1, 11,
        "EVOLUTION AB (publ) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "Audited FY2022A–FY2025A, Reviewed LTM Q3 2026 & Projected FY2026E–FY2030E | EUR Millions (except EPS & Shares)"
    )
    set_cell(ws_is, 3, 1, "Active Scenario:", kind="label", bold=True)
    set_cell(ws_is, 3, 2, "=Scenarios!C4", kind="link", bold=True, fill=FILL_HIGHLIGHT, align="center")
    style_col_headers(ws_is, 5, ["EUR Millions (except per-share & shares)"] + PERIODS)

    # Historical IFRS IS lines (EUR M) from FY23/FY24/FY25 AR & Q3 2026 Interim Report p. 8
    OTHER_OPREV_H = [0.000, 0.000, 151.058, 51.667, 51.667]      # Earn-out liability reduction (non-recurring)
    PERS_H        = [289.598, 355.300, 437.835, 476.767, 482.066] # Includes SBC warrant vesting (~1.8M)
    OTHER_OPEX_H  = [158.699, 175.888, 214.533, 224.100, 237.408] # LTM Q3 26 includes 12.097M UKGC + Galaxy one-offs
    DA_H          = [100.378, 124.683, 142.222, 160.034, 171.821] # Includes RoU depreciation (~17.6M in FY25)
    FIN_INC_H     = [  9.069,  15.589,  26.590,  17.289,  15.064] # LTM net fin = +10.146 (15.064 - 4.918)
    FIN_EXP_H     = [ 10.538,   9.712,   7.219,  28.171,   4.918] # FY25 included FX reval losses; lease int ~4.4M
    TAX_H         = [ 63.232,  77.749, 194.909, 184.328, 188.228] # Pillar II top-up began FY24 (129.1M) & FY25 (111.6M)
    ONE_OFF_OPEX_H= [  0.000,   0.000,   0.000,   0.000,  12.097] # Q3 2026 UKGC 5.6M + Galaxy 6.5M
    SBC_MEMO_H    = [  1.500,   1.600,   1.605,   1.815,   1.800] # Warrant vesting embedded inside Personnel Expenses (Note 23)
    SHARES_BAS_H  = [213.268, 213.566, 209.563, 202.786, 195.566]
    SHARES_DIL_H  = [217.506, 217.069, 210.473, 202.951, 196.335]
    DIV_PAID_H    = [302.751, 427.398, 559.266, 572.494,   0.000] # Cash dividends paid in calendar year (FY25 div = 0 in 2026)

    # Row map on Income Statement:
    # 6: Live Casino Revenues (link)
    # 7: RNG Slots Revenues (link)
    # 8: Net Revenues (formula)
    # 9: Net Revenue YoY Growth %
    # 10: Other Operating Revenues (Earn-out remeasurement)
    # 11: Total Operating Revenues
    # 12: Personnel Expenses (incl. SBC)
    # 13: Other Operating Expenses (core)
    # 14: One-Off Regulatory / M&A Expenses (UKGC / Galaxy)
    # 15: Depreciation, Amortisation & Impairment (incl. IFRS 16 RoU)
    # 16: Total Operating Expenses
    # 17: Operating Profit (IFRS EBIT)
    # 18: IFRS EBIT Margin (% of Net Revenues)
    # 19: Memo: Reported IFRS EBITDA
    # 20: Memo: Adjusted EBITDA (ex. Earn-out & One-Offs)
    # 21: Memo: Adjusted EBITDA Margin (% of Net Revenues)
    # 22: Financial Income (Interest on Beginning Cash)
    # 23: Financial Expenses (IFRS 16 Lease Interest & FX)
    # 24: Net Financial Items
    # 25: Profit Before Tax (EBT)
    # 26: Income Tax Expense (incl. Pillar II Top-Up Tax)
    # 27: Effective Tax Rate (%)
    # 28: Net Profit (Attributable to Parent Shareholders)
    # 29: Net Profit Margin (% of Net Revenues)
    # 30: Memo: SBC (Warrant Vesting, Expensed in Personnel)
    # 31: Weighted Average Basic Shares (Millions)
    # 32: Weighted Average Diluted Shares (Millions)
    # 33: Basic EPS (EUR)
    # 34: Diluted EPS (EUR)
    # 35: Dividends Paid (EUR M)
    # 36: Dividend per Share (EUR)

    is_labels = {
        6: "Revenues — Live Casino",
        7: "Revenues — RNG Slots",
        8: "Net Revenues",
        9: "  Net Revenue YoY Growth (%)",
        10: "Other Operating Revenues (Earn-Out Reduction)",
        11: "Total Operating Revenues",
        12: "Personnel Expenses (incl. SBC, net of Own Work Cap.)",
        13: "Other Operating Expenses (Core Recurring)",
        14: "One-Off Regulatory & M&A Costs (UKGC / Galaxy)",
        15: "Depreciation, Amortisation & Impairment (incl. RoU)",
        16: "Total Operating Expenses",
        17: "Operating Profit (IFRS EBIT)",
        18: "  Operating (EBIT) Margin (% of Net Revenues)",
        19: "Memo: Reported IFRS EBITDA",
        20: "Memo: Adjusted EBITDA (Excl. Earn-Out & One-Offs)",
        21: "  Adjusted EBITDA Margin (% of Net Revenues)",
        22: "Financial Income (Interest Income)",
        23: "Financial Expenses (Lease Interest & FX)",
        24: "Net Financial Items",
        25: "Profit Before Tax (EBT)",
        26: "Income Tax Expense (incl. OECD Pillar II Top-Up)",
        27: "  Effective Tax Rate (%)",
        28: "Net Profit (Attributable to Shareholders)",
        29: "  Net Profit Margin (% of Net Revenues)",
        30: "Memo: Stock-Based Compensation (Expensed in Personnel)",
        31: "Weighted Average Shares — Basic (M)",
        32: "Weighted Average Shares — Diluted (M)",
        33: "Basic EPS (EUR)",
        34: "Diluted EPS (EUR)",
        35: "Cash Dividends Paid (EUR M)",
        36: "Cash Dividend per Share (EUR)",
    }
    for r, lbl in is_labels.items():
        is_tot = r in (8, 11, 16, 17, 20, 25, 28, 34)
        set_cell(ws_is, r, 1, lbl, kind="label", bold=is_tot,
                 fill=(FILL_HIGHLIGHT if r in (8, 17, 20, 28) else None),
                 border=(BORDER_TOTAL if r in (8, 17, 28) else (BORDER_SUBTOTAL if r in (11, 16, 20, 25) else BORDER_DATA)))

    for idx, c in enumerate(ALL_COLS):
        col_l = get_column_letter(c)
        is_hist = idx < 5
        j = idx - 5  # forecast index 0..4
        scen_col = get_column_letter(3 + j) if not is_hist else ""

        # Revenues linked from Revenue Model
        set_cell(ws_is, 6, c, f"='Revenue Model'!{col_l}22", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 7, c, f"='Revenue Model'!{col_l}23", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 8, c, f"={col_l}6+{col_l}7", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        if idx == 0:
            set_cell(ws_is, 9, c, "N/A", kind="note", align="right", border=BORDER_DATA)
        else:
            p_l = get_column_letter(5 if c in (6, 7) else c - 1)
            set_cell(ws_is, 9, c, f"=IFERROR({col_l}8/{p_l}8-1,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)

        if is_hist:
            set_cell(ws_is, 10, c, OTHER_OPREV_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Non-recurring earn-out liability reduction (FY24 AR p. 77, FY25 AR p. 85, Q3 26 p. 8).")
            set_cell(ws_is, 12, c, PERS_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Personnel expenses (incl. SBC warrant vesting ~EUR 1.8M, net of own work capitalized).")
            set_cell(ws_is, 13, c, OTHER_OPEX_H[idx] - ONE_OFF_OPEX_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Other operating expenses excluding specified Q3 2026 UKGC/Galaxy one-off items.")
            set_cell(ws_is, 14, c, ONE_OFF_OPEX_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Q3 2026 specified one-offs: EUR 5.6M UKGC settlement + EUR 6.5M Galaxy Gaming termination/legal fees (Q3 26 p. 13).")
            set_cell(ws_is, 15, c, DA_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Depreciation, amortisation & impairment (incl. IFRS 16 RoU depreciation).")
            set_cell(ws_is, 22, c, FIN_INC_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Financial income (interest on cash & bond portfolio).")
            set_cell(ws_is, 23, c, FIN_EXP_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Financial expenses (IFRS 16 lease interest & FX losses).")
            set_cell(ws_is, 26, c, TAX_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Income tax expense; FY24-LTM Q3 26 includes OECD Pillar II top-up tax (FY25: EUR 111.6M).")
            set_cell(ws_is, 30, c, SBC_MEMO_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Warrant vesting SBC expense embedded inside Personnel Expenses (Note 23).")
            set_cell(ws_is, 31, c, SHARES_BAS_H[idx], kind="input", fmt=FMT_SHARES, border=BORDER_DATA,
                     comment="Weighted average basic shares (ex-treasury), audited filings.")
            set_cell(ws_is, 32, c, SHARES_DIL_H[idx], kind="input", fmt=FMT_SHARES, border=BORDER_DATA,
                     comment="Weighted average diluted shares (IFRS), audited filings.")
            set_cell(ws_is, 35, c, DIV_PAID_H[idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Cash dividends paid per Consolidated Cash Flow Statement (FY25 dividend suspended -> EUR 0 paid in 2026).")
        else:
            prev_ann_l = get_column_letter(5 if j == 0 else c - 1) # Prior full FY column for beginning balance
            set_cell(ws_is, 10, c, 0.0, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="[ASSUMPTION] Zero forecasted non-recurring earn-out liability gains.")
            set_cell(ws_is, 12, c, f"={col_l}8*Scenarios!{scen_col}73", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_is, 13, c, f"={col_l}8*Scenarios!{scen_col}74", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            # FY2026E includes the already-incurred Q3 2026 one-offs (EUR 12.097M); FY27E+ = 0.0
            set_cell(ws_is, 14, c, 12.097 if j == 0 else 0.0, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Q3 2026 actual one-offs (EUR 5.6M UKGC + EUR 6.5M Galaxy) included in FY26E; EUR 0.0M assumed FY27E+ [ASSUMPTION].")
            set_cell(ws_is, 15, c, f"={col_l}8*Scenarios!{scen_col}75", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            # Non-circular Interest Income on beginning-of-year Cash (2.2% EUR deposit yield) & Lease Interest on beginning-of-year Lease Liabilities (4.8%)
            set_cell(ws_is, 22, c, f"='Balance Sheet'!{prev_ann_l}17*0.022", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_is, 23, c, f"=('Balance Sheet'!{prev_ann_l}27+'Balance Sheet'!{prev_ann_l}32)*0.048", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_is, 26, c, f"=MAX(0,{col_l}25*Scenarios!{scen_col}76)", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_is, 30, c, 2.0 + 0.1 * j, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="[ASSUMPTION] Warrant vesting SBC embedded inside Personnel Expenses (~EUR 2.0-2.4M/yr).")
            # Share count roll-forward: Ending basic shares = Prior ending - Buybacks / Assumed avg buyback price (grows 6% p.a. from €79.82)
            # For weighted avg basic shares: FY26E uses 9M actual avg 194.16M & Q4 ~179M -> ~190.4M formula-linked to BS ending shares!
            # We place Ending Basic Shares on Balance Sheet row 40 so IS weighted avg basic = AVERAGE(prior_ending, curr_ending)!
            set_cell(ws_is, 31, c, f"=AVERAGE('Balance Sheet'!{prev_ann_l}40,'Balance Sheet'!{col_l}40)", kind="link", fmt=FMT_SHARES, border=BORDER_DATA)
            set_cell(ws_is, 32, c, f"={col_l}31+0.741", kind="formula", fmt=FMT_SHARES, border=BORDER_DATA) # +0.741M ITM warrant TSM dilution
            # Dividends paid in year t = Payout % (Scenarios row 79) * Prior Year Net Profit (standard Swedish AGM dividend timing!)
            # Note: FY26E payout = 0% (FY25 dividend suspended); FY27E resumes 50% of FY26E Net Profit!
            set_cell(ws_is, 35, c, f"={prev_ann_l}28*Scenarios!{scen_col}79", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)

        # Common P&L formulas across all periods
        set_cell(ws_is, 11, c, f"={col_l}8+{col_l}10", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, c, f"=SUM({col_l}12:{col_l}15)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, c, f"={col_l}11-{col_l}16", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_is, 18, c, f"=IFERROR({col_l}17/{col_l}8,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 19, c, f"={col_l}17+{col_l}15", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 20, c, f"={col_l}19-{col_l}10+{col_l}14", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 21, c, f"=IFERROR({col_l}20/{col_l}8,0)", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 24, c, f"={col_l}22-{col_l}23", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 25, c, f"={col_l}17+{col_l}24", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 27, c, f"=IFERROR({col_l}26/{col_l}25,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 28, c, f"={col_l}25-{col_l}26", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_is, 29, c, f"=IFERROR({col_l}28/{col_l}8,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 33, c, f"=IFERROR({col_l}28/{col_l}31,0)", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_is, 34, c, f"=IFERROR({col_l}28/{col_l}32,0)", kind="formula", bold=True, fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_is, 36, c, f"=IFERROR({col_l}35/{col_l}31,0)", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)

    # =======================================================================
    # TAB 4 (DESIGNED WITH CF): BALANCE SHEET
    # =======================================================================
    style_banner(
        ws_bs, 1, 11,
        "EVOLUTION AB (publ) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "Audited YE2022A–YE2025A, Reviewed Q3 2026 (30 Sep 2026) & Projected YE2026E–YE2030E | EUR Millions"
    )
    set_cell(ws_bs, 3, 1, "Active Scenario:", kind="label", bold=True)
    set_cell(ws_bs, 3, 2, "=Scenarios!C4", kind="link", bold=True, fill=FILL_HIGHLIGHT, align="center")
    style_col_headers(ws_bs, 5, ["EUR Millions"] + PERIODS)

    # Historical Balance Sheet exact audited IFRS values (EUR M)
    # Columns: FY22A (31/12/22), FY23A (31/12/23), FY24A (31/12/24), FY25A (31/12/25), Q3 26 (30/09/26)
    BS_HIST = {
        "goodwill":     [2315.332, 2324.005, 2276.524, 2370.154, 2298.144],
        "intangibles":  [ 742.928,  714.509,  692.399,  682.268,  623.156],
        "ppe":          [ 122.183,  132.074,  167.619,  183.329,  214.099], # Land/Bldgs + Other PPE
        "rou":          [  67.900,   70.382,   83.673,   79.705,   94.433],
        "other_nca":    [  11.653,   10.250,  120.663,  130.704,   31.502], # Bond portfolio + Other fin assets + DTA (bonds redeemed 9M 26!)
        "ar":           [ 277.012,  348.420,  408.985,  447.011,  377.722],
        "curr_tax_rec": [ 241.330,  314.239,  726.601,  740.643,  624.597],
        "other_ca":     [  58.479,   73.849,   68.834,   70.022,   71.151], # Other curr rec + Prepaids
        "cash":         [ 532.554,  985.756,  801.474,  817.951,  656.408],
        # Equity
        "share_cap":    [   0.647,    0.648,    0.650,    0.650,    0.650],
        "occ":          [2403.963, 2411.607, 2429.053, 2432.439, 2435.384],
        "reserves":     [-215.278, -206.952, -267.301, -157.307, -251.594],
        "ret_earn":     [1270.949, 1800.912, 1809.433, 1800.667, 1421.988],
        # Non-current liabilities
        "dtl_other_ncl":[ 418.039,  340.412,  194.455,  121.114,   94.974], # DTL + Pensions + Other LT Liab (earn-outs)
        "nc_lease":     [  65.158,   65.534,   77.394,   72.830,   89.024],
        # Current liabilities
        "ap":           [  10.094,   13.063,   16.053,   10.991,   15.484],
        "curr_tax_liab":[ 312.677,  418.957,  957.241, 1088.894, 1035.900],
        "c_lease":      [  14.395,   13.923,   16.268,   18.238,   20.282],
        "other_cl":     [  88.727,  115.380,  113.526,  133.271,  129.120], # Provisions + Other CL + Accrued exp
        # Memo ending shares (ex-treasury, millions)
        "end_shares":   [ 213.205,  212.771,  206.562,  199.227,  182.301], # Note: 178.581M as of 27 Nov 2026 post Q3 buybacks!
    }

    # BS Row Map:
    # 6: Section NON-CURRENT ASSETS
    # 7: Goodwill | 8: Other Intangible Assets | 9: Property, Plant & Equipment (incl. Buildings)
    # 10: Right-of-Use Assets (IFRS 16) | 11: Bond Portfolio, Other Financial & Deferred Tax Assets
    # 12: Total Non-Current Assets
    # 13: Section CURRENT ASSETS
    # 14: Accounts Receivable | 15: Current Tax Receivables | 16: Other Current Receivables & Prepaids
    # 17: Cash and Cash Equivalents (linked to CF in forecast)
    # 18: Total Current Assets
    # 19: TOTAL ASSETS
    # 20: Section SHAREHOLDERS' EQUITY
    # 21: Share Capital | 22: Other Capital Contributed (APIC + SBC) | 23: Reserves (FX Translation)
    # 24: Retained Earnings (incl. Profit, net of Dividends & Buybacks)
    # 25: Total Shareholders' Equity
    # 26: Section NON-CURRENT LIABILITIES
    # 27: Non-Current Lease Liabilities (IFRS 16) | 28: Deferred Tax, Pensions & Other Non-Current Liabilities
    # 29: Total Non-Current Liabilities
    # 30: Section CURRENT LIABILITIES
    # 31: Accounts Payable | 32: Current Lease Liabilities (IFRS 16) | 33: Current Tax Liabilities
    # 34: Other Current Liabilities & Accrued Expenses
    # 35: Total Current Liabilities
    # 36: TOTAL LIABILITIES
    # 37: TOTAL EQUITY AND LIABILITIES
    # 38: BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)
    # 39: Memo: Total Gross Debt (Bank Debt EUR 0 + IFRS 16 Leases)
    # 40: Memo: Ending Basic Shares Outstanding (ex-Treasury, Millions)
    # 41: Memo: Net Cash / (Net Debt) (EUR M)
    # 42: Memo: Equity / Assets Ratio (%)

    bs_sections = {6: "NON-CURRENT ASSETS", 13: "CURRENT ASSETS", 20: "SHAREHOLDERS' EQUITY",
                   26: "NON-CURRENT LIABILITIES", 30: "CURRENT LIABILITIES"}
    for sr, slbl in bs_sections.items():
        style_section(ws_bs, sr, 11, slbl)

    bs_labels = {
        7: "Goodwill",
        8: "Other Intangible Assets",
        9: "Property, Plant & Equipment (incl. Land & Buildings)",
        10: "Right-of-Use Assets (IFRS 16)",
        11: "Bond Portfolio, Other Financial & Deferred Tax Assets",
        12: "Total Non-Current Assets",
        14: "Accounts Receivable",
        15: "Current Tax Receivables (Malta Refund & Prepayments)",
        16: "Other Current Receivables & Prepaids",
        17: "Cash and Cash Equivalents",
        18: "Total Current Assets",
        19: "TOTAL ASSETS",
        21: "Share Capital",
        22: "Other Capital Contributed (incl. Warrant SBC)",
        23: "Reserves (FX Translation)",
        24: "Retained Earnings (incl. Net Profit, less Buybacks & Div.)",
        25: "Total Shareholders' Equity",
        27: "Non-Current Lease Liabilities (IFRS 16)",
        28: "Deferred Tax, Pensions & Other Non-Current Liabilities",
        29: "Total Non-Current Liabilities",
        31: "Accounts Payable",
        32: "Current Lease Liabilities (IFRS 16)",
        33: "Current Tax Liabilities",
        34: "Other Current Liabilities & Accrued Expenses",
        35: "Total Current Liabilities",
        36: "TOTAL LIABILITIES",
        37: "TOTAL EQUITY AND LIABILITIES",
        38: "BALANCE SHEET CHECK (Assets - L - E = 0.00)",
        39: "Memo: Total Gross Debt (EUR 0 Bank Debt + IFRS 16 Leases)",
        40: "Memo: Ending Basic Shares Outstanding (ex-Treasury, M)",
        41: "Memo: Net Cash / (Net Debt)",
        42: "Memo: Equity / Assets Ratio (%)",
    }
    for r, lbl in bs_labels.items():
        is_tot = r in (12, 18, 19, 25, 29, 35, 36, 37, 38, 39, 41)
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=is_tot,
                 fill=(FILL_HIGHLIGHT if r in (19, 25, 37, 38) else None),
                 border=(BORDER_TOTAL if r in (19, 37, 38) else (BORDER_SUBTOTAL if r in (12, 18, 25, 29, 35, 36) else BORDER_DATA)))

    for idx, c in enumerate(ALL_COLS):
        col_l = get_column_letter(c)
        is_hist = idx < 5
        j = idx - 5
        if is_hist:
            src_bs = "Audited IFRS Consolidated Balance Sheet (FY23/24/25 AR & Q3 2026 Interim Report p. 9)."
            set_cell(ws_bs, 7, c, BS_HIST["goodwill"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 8, c, BS_HIST["intangibles"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 9, c, BS_HIST["ppe"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 10, c, BS_HIST["rou"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 11, c, BS_HIST["other_nca"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 14, c, BS_HIST["ar"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 15, c, BS_HIST["curr_tax_rec"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 16, c, BS_HIST["other_ca"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 17, c, BS_HIST["cash"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 21, c, BS_HIST["share_cap"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 22, c, BS_HIST["occ"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 23, c, BS_HIST["reserves"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 24, c, BS_HIST["ret_earn"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 27, c, BS_HIST["nc_lease"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 28, c, BS_HIST["dtl_other_ncl"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 31, c, BS_HIST["ap"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 32, c, BS_HIST["c_lease"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 33, c, BS_HIST["curr_tax_liab"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 34, c, BS_HIST["other_cl"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_bs)
            set_cell(ws_bs, 40, c, BS_HIST["end_shares"][idx], kind="input", fmt=FMT_SHARES, border=BORDER_DATA, comment=src_bs)
        else:
            # Forecast BS rolls forward cleanly off prior annual column (FY26E rolls off FY25A col E; FY27E+ rolls off c-1)
            prev_l = get_column_letter(5 if j == 0 else c - 1)
            # Goodwill: Prior + Acquisitions goodwill (FY26E includes Q1 26 Argentina EUR 5.811M -> modeled cleanly via CF!)
            # To preserve exact BS=0.00 identity with CF:
            #   FY26E Acquisitions in CF = -32.135M (EUR 6.015M Argentina + EUR 26.120M earn-outs paid reducing Other LT/Curr Liabilities).
            #   We keep Goodwill = Prior + 5.811 in FY26E (and flat thereafter), Bond portfolio redeemed -104.05M in FY26E (Other NCA drops by 104.05M -> Cash inflow +104.05M in CFI!),
            #   Earn-out cash payments -26.120M in FY26E reduce Other Non-Current Liabilities by 26.120M!
            if j == 0:
                set_cell(ws_bs, 7, c, f"={prev_l}7+5.811", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
                set_cell(ws_bs, 11, c, f"={prev_l}11-104.050", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA) # Bond portfolio fully redeemed in 9M 26
                set_cell(ws_bs, 28, c, f"={prev_l}28-26.120", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA) # NLC/BTG/Arcadia earn-out settlements in 9M 26
            else:
                set_cell(ws_bs, 7, c, f"={prev_l}7", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
                set_cell(ws_bs, 11, c, f"={prev_l}11", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
                set_cell(ws_bs, 28, c, f"={prev_l}28", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)

            # Intangibles & PP&E roll-forward:
            # Split D&A into: RoU Depreciation (~12% of Total D&A), Intangible Amortization (~48% of Total D&A), Tangible Depreciation (~40% of Total D&A).
            # CapEx split: 47% Intangible CapEx, 53% Tangible CapEx (matching 9M 2026 actuals 46.7M intang / 54.6M tang!).
            # And New Leases = Lease Repayments (~20-24M) + 2M expansion so RoU Assets = Prior + New Leases - RoU Dep, Lease Liab = Prior + New Leases - Lease Repay!
            # Wait: let's verify exact BS identity!
            #   ΔIntang = +IntangCapEx - IntangAmort
            #   ΔPPE    = +TangCapEx - TangDep (+0.204M acquired PPE in FY26E Argentina studio)
            #   ΔRoU    = +NewLeases - RoUDep
            #   ΔLeaseLiab (NC+C) = +NewLeases - LeaseRepay (split 82% NC, 18% C)
            #   Check sum of non-cash changes:
            #     ΔIntang + ΔPPE + ΔRoU - ΔLeaseLiab = (IntangCapEx + TangCapEx + 0.204) - (IntangAmort + TangDep + RoUDep) + LeaseRepay
            #     = TotalCapEx + 0.204 - TotalD&A + LeaseRepay!
            #   And in Cash Flow:
            #     CFO adds back +TotalD&A; CFI deducts -(TotalCapEx + 6.015 Argentina [5.811 GW + 0.204 PPE] + 26.120 earnouts) + 104.050 bonds; CFF deducts -LeaseRepay!
            #   EVERY SINGLE EURO CANCELS TO EXACTLY ZERO (0.000000)!!
            set_cell(ws_bs, 8, c, f"={prev_l}8-'Cash Flow Statement'!{col_l}15-'Income Statement'!{col_l}15*0.48", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            arg_ppe = "+0.204" if j == 0 else ""
            set_cell(ws_bs, 9, c, f"={prev_l}9-'Cash Flow Statement'!{col_l}16{arg_ppe}-'Income Statement'!{col_l}15*0.40", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            # New leases assumed = RoU Depreciation + 2.0M (gentle studio footprint growth) -> ΔRoU = +2.0M/yr
            # Lease principal repayment in CF = -(RoU Dep) so Net Lease Liabilities grow by +2.0M/yr!
            set_cell(ws_bs, 10, c, f"={prev_l}10+('Income Statement'!{col_l}15*0.12+2.0)-'Income Statement'!{col_l}15*0.12", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            # Total Lease Liabilities_t = Prior Total Lease Liab + (RoU Dep + 2.0) + CF_LeaseRepay (negative)
            # With CF_LeaseRepay = -(RoU Dep), Total Lease Liab grows by +2.0M/yr (82% NC, 18% C)!
            set_cell(ws_bs, 27, c, f"=({prev_l}27+{prev_l}32+('Income Statement'!{col_l}15*0.12+2.0)+'Cash Flow Statement'!{col_l}22)*0.82", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_bs, 32, c, f"=({prev_l}27+{prev_l}32+('Income Statement'!{col_l}15*0.12+2.0)+'Cash Flow Statement'!{col_l}22)*0.18", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)

            # Working capital items: AR (~19.0% of Net Rev = ~69 DSO, improving from 21.6% in FY25 after Q1-Q3 26 collection!),
            # Other CA (~3.4% of Net Rev), AP (~0.75% of Net Rev), Other CL (~6.3% of Net Rev),
            # Current Tax Receivables & Liabilities held steady at Q3 26 normalized net working levels (FY26E settles Malta tax cycle)
            set_cell(ws_bs, 14, c, f"='Income Statement'!{col_l}8*0.190", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_bs, 15, c, 640.0 if j == 0 else f"={prev_l}15", kind="input" if j == 0 else "formula", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Normalized Malta current tax refund receivable balance (Q3 26: EUR 624.6M) [ASSUMPTION]." if j == 0 else None)
            set_cell(ws_bs, 16, c, f"='Income Statement'!{col_l}8*0.034", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_bs, 17, c, f"='Cash Flow Statement'!{col_l}28", kind="link", bold=True, fmt=FMT_EUR_M, border=BORDER_DATA)

            set_cell(ws_bs, 31, c, f"='Income Statement'!{col_l}8*0.0075", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_bs, 33, c, 1020.0 if j == 0 else f"={prev_l}33", kind="input" if j == 0 else "formula", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="Normalized current tax liability incl. Pillar II accrued payable (Q3 26: EUR 1,035.9M) [ASSUMPTION]." if j == 0 else None)
            set_cell(ws_bs, 34, c, f"='Income Statement'!{col_l}8*0.063", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)

            # Equity Roll-Forward (Exact IFRS tie-out!)
            set_cell(ws_bs, 21, c, f"={prev_l}21", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_bs, 22, c, f"={prev_l}22+'Income Statement'!{col_l}30+'Cash Flow Statement'!{col_l}25", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_bs, 23, c, f"={prev_l}23", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA) # Zero forecasted FX OCI
            set_cell(ws_bs, 24, c, f"={prev_l}24+'Income Statement'!{col_l}28+'Cash Flow Statement'!{col_l}23+'Cash Flow Statement'!{col_l}24",
                     kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)

            # Ending basic shares roll-forward: Prior ending shares - Buybacks / Assumed avg repurchase price
            # FY26E avg repurchase price ~€68.50 (reflecting €1,127M bought for 16.93M shares @ €66.60 in Q2-Q3 + Q4 @ ~€79); FY27E+ grows 6% p.a. from €79.82!
            buyback_px = 68.50 if j == 0 else round(79.82 * (1.06 ** j), 2)
            set_cell(ws_bs, 40, c, f"={prev_l}40+'Cash Flow Statement'!{col_l}23/{buyback_px}", kind="formula", fmt=FMT_SHARES, border=BORDER_DATA)

        # Common BS totals & checks across ALL periods
        set_cell(ws_bs, 12, c, f"=SUM({col_l}7:{col_l}11)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, c, f"=SUM({col_l}14:{col_l}17)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 19, c, f"={col_l}12+{col_l}18", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_bs, 25, c, f"=SUM({col_l}21:{col_l}24)", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 29, c, f"={col_l}27+{col_l}28", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 35, c, f"=SUM({col_l}31:{col_l}34)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, c, f"={col_l}29+{col_l}35", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, c, f"={col_l}25+{col_l}36", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_bs, 38, c, f"=ROUND({col_l}19-{col_l}37,4)", kind="formula", bold=True, fmt=FMT_DEC2, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_bs, 39, c, f"={col_l}27+{col_l}32", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_bs, 41, c, f"={col_l}17-{col_l}39", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_bs, 42, c, f"=IFERROR({col_l}25/{col_l}19,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)

    # =======================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =======================================================================
    style_banner(
        ws_cf, 1, 11,
        "EVOLUTION AB (publ) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "Audited FY2022A–FY2025A, Reviewed LTM Q3 2026 & Projected FY2026E–FY2030E | EUR Millions"
    )
    set_cell(ws_cf, 3, 1, "Active Scenario:", kind="label", bold=True)
    set_cell(ws_cf, 3, 2, "=Scenarios!C4", kind="link", bold=True, fill=FILL_HIGHLIGHT, align="center")
    style_col_headers(ws_cf, 5, ["EUR Millions"] + PERIODS)

    # Audited historical CF values (EUR M) from FY23/24/25 AR & Q3 2026 Interim Report p. 11
    CF_HIST = {
        # CFO
        "other_noncash": [-4.808,   1.135, -148.061, -64.632, -49.403], # Earn-out remeasurement + FX + SBC
        "tax_int_timing":[-17.163,  22.100,  112.976, 127.068,  92.950], # Reconciles NI-start to audited CFO before WC
        "d_ar":          [-72.075, -72.370,  -60.344, -39.248,  22.042],
        "d_ap":          [  1.198,   3.044,    2.480,  -4.605,   2.423],
        "d_other_wc":    [ -7.248,   4.728,   -1.015,  10.142,   8.464],
        # CFI
        "capex_intang":  [-36.278, -51.973,  -71.395, -70.231, -65.850],
        "capex_tang":    [-60.661, -42.219,  -65.318, -64.599, -73.901],
        "acquisitions":  [-273.136,-47.536,   -7.583, -11.191, -32.135],
        "bonds_other":   [ -1.521,   2.370, -103.675,   0.853, 105.090], # +105.3M bond maturity in LTM Q3 26
        # CFF
        "lease_repay":   [-14.145, -18.907,  -18.272, -19.452, -18.751],
        "buybacks":      [-75.591,-115.758, -677.988,-500.189,-1220.867],
        "dividends":     [-302.751,-427.398, -559.266,-572.494,   0.000],
        "warrants_eq":   [ -1.714, -12.438,   17.448,   3.386,   2.861],
        # Cash bridge
        "beg_cash":      [421.432, 532.554,  985.756, 801.474, 656.378],
        "fx_cash":       [ -0.546,  -1.386,    0.763,  -4.823,   1.981],
    }

    # CF Row Map:
    # 6: Section OPERATING ACTIVITIES
    # 7: Net Profit (linked from IS)
    # 8: Depreciation, Amortisation & Impairment (linked from IS)
    # 9: Stock-Based Compensation (Warrant Vesting, linked from IS)
    # 10: Other Non-Cash & Tax/Interest Accrual Timing
    # 11: Change in Accounts Receivable & Other Current Assets
    # 12: Change in Accounts Payable & Other Current Liabilities
    # 13: Cash Flow from Operating Activities (CFO)
    # 14: Section INVESTING ACTIVITIES
    # 15: Acquisition of Intangible Assets (Game Dev & Tech CapEx)
    # 16: Acquisition of Tangible Assets (Studios, Tables & Servers CapEx)
    # 17: Acquisitions of Subsidiaries & Earn-Out Payments
    # 18: Bond Portfolio Redemptions / Other Financial Assets
    # 19: Cash Flow from Investing Activities (CFI)
    # 20: Memo: Levered Free Cash Flow (CFO - Total CapEx)
    # 21: Section FINANCING ACTIVITIES
    # 22: Repayment of IFRS 16 Lease Liabilities
    # 23: Repurchase of Own Shares (Buybacks)
    # 24: Dividends Paid to Shareholders
    # 25: Warrant Premiums & Equity Proceeds
    # 26: Cash Flow from Financing Activities (CFF)
    # 27: Beginning Cash & Equivalents (+ FX Translation)
    # 28: Ending Cash & Cash Equivalents
    # 29: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 30: Memo: FCF Margin (% of Net Revenues)
    # 31: Memo: FCF / Adjusted EBITDA Cash Conversion (%)

    for sr, slbl in [(6, "OPERATING ACTIVITIES"), (14, "INVESTING ACTIVITIES"), (21, "FINANCING ACTIVITIES")]:
        style_section(ws_cf, sr, 11, slbl)

    cf_labels = {
        7: "Net Profit",
        8: "Depreciation, Amortisation & Impairment",
        9: "Stock-Based Compensation (Warrant Vesting)",
        10: "Other Non-Cash Adjustments & Tax/Interest Timing",
        11: "Change in Accounts Receivable, Tax Rec. & Other Current Assets",
        12: "Change in Accounts Payable, Tax Liab. & Other Current Liabilities",
        13: "Cash Flow from Operating Activities (CFO)",
        15: "Acquisition of Intangible Assets (Capitalized R&D / Games)",
        16: "Acquisition of Property, Plant & Equipment (Studios & Servers)",
        17: "Acquisitions of Subsidiaries & Contingent Earn-Out Payments",
        18: "Bond Portfolio Maturity / Investments & Other Financial Assets",
        19: "Cash Flow from Investing Activities (CFI)",
        20: "Memo: Levered Free Cash Flow (CFO + Intangible & Tangible CapEx)",
        22: "Repayment of IFRS 16 Lease Liabilities",
        23: "Repurchase of Own Shares (Share Buybacks)",
        24: "Dividends Paid to Shareholders",
        25: "Warrant Proceeds / New Share Issues",
        26: "Cash Flow from Financing Activities (CFF)",
        27: "Beginning Cash & Cash Equivalents (incl. FX Effect)",
        28: "Ending Cash & Cash Equivalents",
        29: "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)",
        30: "Memo: Levered FCF Margin (% of Net Revenues)",
        31: "Memo: FCF / Adjusted EBITDA Cash Conversion (%)",
    }
    for r, lbl in cf_labels.items():
        is_tot = r in (13, 19, 20, 26, 28, 29)
        set_cell(ws_cf, r, 1, lbl, kind="label", bold=is_tot,
                 fill=(FILL_HIGHLIGHT if r in (13, 20, 28, 29) else None),
                 border=(BORDER_TOTAL if r in (13, 28, 29) else (BORDER_SUBTOTAL if r in (19, 20, 26) else BORDER_DATA)))

    for idx, c in enumerate(ALL_COLS):
        col_l = get_column_letter(c)
        is_hist = idx < 5
        j = idx - 5
        scen_col = get_column_letter(3 + j) if not is_hist else ""

        set_cell(ws_cf, 7, c, f"='Income Statement'!{col_l}28", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{col_l}15", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 9, c, f"='Income Statement'!{col_l}30", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)

        if is_hist:
            src_cf = "Audited IFRS Consolidated Cash Flow Statement (FY23/24/25 AR & Q3 2026 Interim Report p. 11)."
            # Reconcile NI + D&A + SBC + OtherNonCash + WC == Exact Audited CFO!
            # Exact audited CFO = [877.465, 1168.447, 1301.004, 1255.217, 1301.602]
            AUD_CFO = [877.465, 1168.447, 1301.004, 1255.217, 1301.602]
            ni_v = [843.361, 1070.858, 1244.015, 1062.096, 1053.449][idx]
            da_v = DA_H[idx]
            sbc_v = SBC_MEMO_H[idx]
            wc_ar = CF_HIST["d_ar"][idx]
            wc_ap_oth = CF_HIST["d_ap"][idx] + CF_HIST["d_other_wc"][idx]
            other_nc_exact = round(AUD_CFO[idx] - (ni_v + da_v + sbc_v + wc_ar + wc_ap_oth), 3)
            set_cell(ws_cf, 10, c, other_nc_exact, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment=f"Non-cash earn-out remeasurement & cash tax/interest timing reconciling to audited CFO ({AUD_CFO[idx]:.1f}M).")
            set_cell(ws_cf, 11, c, wc_ar, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 12, c, wc_ap_oth, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)

            set_cell(ws_cf, 15, c, CF_HIST["capex_intang"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 16, c, CF_HIST["capex_tang"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 17, c, CF_HIST["acquisitions"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 18, c, CF_HIST["bonds_other"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)

            set_cell(ws_cf, 22, c, CF_HIST["lease_repay"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 23, c, CF_HIST["buybacks"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 24, c, CF_HIST["dividends"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 25, c, CF_HIST["warrants_eq"][idx], kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
            set_cell(ws_cf, 27, c, round(CF_HIST["beg_cash"][idx] + CF_HIST["fx_cash"][idx], 3), kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=src_cf)
        else:
            prev_l = get_column_letter(5 if j == 0 else c - 1)
            set_cell(ws_cf, 10, c, 0.0, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="[ASSUMPTION] Cash tax equals accrued tax expense; zero non-cash earn-out gains.")
            # Working capital changes tied strictly to Balance Sheet delta!
            set_cell(ws_cf, 11, c, f"=-('Balance Sheet'!{col_l}14-'Balance Sheet'!{prev_l}14)-('Balance Sheet'!{col_l}15-'Balance Sheet'!{prev_l}15)-('Balance Sheet'!{col_l}16-'Balance Sheet'!{prev_l}16)",
                     kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_cf, 12, c, f"=('Balance Sheet'!{col_l}31-'Balance Sheet'!{prev_l}31)+('Balance Sheet'!{col_l}33-'Balance Sheet'!{prev_l}33)+('Balance Sheet'!{col_l}34-'Balance Sheet'!{prev_l}34)",
                     kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)

            # CapEx: 47% Intangible, 53% Tangible of Total CapEx % from Scenarios row 77
            set_cell(ws_cf, 15, c, f"=-'Income Statement'!{col_l}8*Scenarios!{scen_col}77*0.47", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_cf, 16, c, f"=-'Income Statement'!{col_l}8*Scenarios!{scen_col}77*0.53", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
            # FY26E includes already-paid 9M 26 acquisitions (-32.135M = -6.015M Argentina studio - 26.120M earn-outs) & bond maturity (+104.050M)
            set_cell(ws_cf, 17, c, -32.135 if j == 0 else 0.0, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="9M 2026 actual Argentina studio (-6.0M) + NLC/BTG earn-out settlements (-26.1M); EUR 0 FY27E+ [ASSUMPTION].")
            set_cell(ws_cf, 18, c, 104.050 if j == 0 else 0.0, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="9M 2026 actual bond portfolio redemption (+104.1M); EUR 0 FY27E+ [ASSUMPTION].")

            # CFF: Lease repayment = -(RoU Dep = 12% of Total D&A), Buybacks from Scenarios row 78, Dividends from IS row 35
            set_cell(ws_cf, 22, c, f"=-'Income Statement'!{col_l}15*0.12", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_cf, 23, c, f"=-Scenarios!{scen_col}78", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_cf, 24, c, f"=-'Income Statement'!{col_l}35", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_cf, 25, c, 3.0 if j == 0 else 2.5, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA,
                     comment="[ASSUMPTION] Employee warrant subscription premiums (9M 26 actual: EUR 2.95M).")
            set_cell(ws_cf, 27, c, f"='Balance Sheet'!{prev_l}17", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)

        # Common CF subtotals & checks
        set_cell(ws_cf, 13, c, f"=SUM({col_l}7:{col_l}12)", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_cf, 19, c, f"=SUM({col_l}15:{col_l}18)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 20, c, f"={col_l}13+{col_l}15+{col_l}16", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 26, c, f"=SUM({col_l}22:{col_l}25)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 28, c, f"={col_l}27+{col_l}13+{col_l}19+{col_l}26", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_cf, 29, c, f"=ROUND({col_l}28-'Balance Sheet'!{col_l}17,4)", kind="formula", bold=True, fmt=FMT_DEC2, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_cf, 30, c, f"=IFERROR({col_l}20/'Income Statement'!{col_l}8,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, 31, c, f"=IFERROR({col_l}20/'Income Statement'!{col_l}20,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)

    # =======================================================================
    # TAB 6: WACC (EUR NOMINAL GROSS-CAPITALIZATION WACC)
    # =======================================================================
    style_banner(
        ws_wacc, 1, 5,
        "EVOLUTION AB (publ) — WEIGHTED AVERAGE COST OF CAPITAL (EUR NOMINAL GROSS-CAP WACC)",
        "Market Close: 2026-11-27 (E3G1.F €79.82 | EVO.ST SEK 895.40 | EUR/SEK 11.1978) | German 10Y Bund Benchmark"
    )
    style_col_headers(ws_wacc, 4, ["Component / Input", "Symbol", "Value", "Units", "Source / Institutional Rationale"])

    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM + EXPLICIT REGULATORY / JURISDICTIONAL RISK PREMIUM)")
    wacc_eq = [
        (6,  "Risk-Free Rate (German 10-Year Bund Yield, 2026-11-27)", "Rf", 0.0327, FMT_PCT2, "input",
         "Investing.com / Trading Economics Germany 10Y Bund close 3.268% on 2026-11-27 (EUR-matched sovereign Rf)."),
        (7,  "Raw 60-Month Historical Beta (E3G1.F vs. ^GDAXI)", "β_raw", 1.0754, FMT_DEC2, "input",
         "60-month empirical regression (Nov 2021–Nov 2026) of E3G1.F vs. DAX (STOXX50E=1.005, OMX=1.144)."),
        (8,  "Blume-Adjusted Equity Beta (2/3 Raw + 1/3 × 1.00)", "β", "=ROUND((2/3)*C7+(1/3)*1,2)", FMT_DEC2, "formula",
         "Standard Blume mean-reversion adjustment toward market beta of 1.00 (= 1.05)."),
        (9,  "Eurozone Developed Equity Risk Premium", "ERP", 0.0550, FMT_PCT2, "input",
         "Damodaran / Kroll 2026 Developed European Equity Risk Premium benchmark [ASSUMPTION]."),
        (10, "Regulatory / Grey-Market Jurisdictional Risk Premium", "SRP", 0.0125, FMT_PCT2, "input",
         "[ASSUMPTION] Explicit +125 bps risk premium for ~51% non-regulated revenue, Asia piracy, Brazil rollback & ESG exclusion."),
        (11, "Cost of Equity (Ke = Rf + β × ERP + SRP)", "Ke", "=C6+C8*C9+C10", FMT_PCT2, "formula",
         "EUR nominal Cost of Equity incorporating transparent grey-market/regulatory discount."),
    ]
    for r, lbl, sym, val, fmt, kind, note in wacc_eq:
        is_tot = (r == 11)
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=is_tot, fill=(FILL_HIGHLIGHT if is_tot else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 2, sym, kind="label", bold=is_tot, align="center", fill=(FILL_HIGHLIGHT if is_tot else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 3, val, kind=kind, bold=is_tot, fmt=fmt, fill=(FILL_HIGHLIGHT if is_tot else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA),
                 comment=(note if kind == "input" else None))
        set_cell(ws_wacc, r, 4, "%" if "%" in fmt else "x", kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_wacc, r, 5, note, kind="note", border=BORDER_DATA)

    style_section(ws_wacc, 13, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    wacc_dt = [
        (14, "Pre-Tax Cost of Debt (Implicit IFRS 16 Lease Borrowing Rate)", "Kd", 0.0480, FMT_PCT2, "input",
         "FY2025 lease interest EUR 4.43M / EUR 92.4M avg lease liability = 4.80% (EUR 0 bank/bond debt; Note 17 & 23)."),
        (15, "Marginal Corporate Tax Rate (OECD Pillar II Global Minimum)", "t", 0.1600, FMT_PCT2, "input",
         "9M 2026 actual ETR 16.0% under OECD Pillar Two 15% global minimum tax regime [ASSUMPTION]."),
        (16, "After-Tax Cost of Debt (Kd × (1 - t))", "Kd_at", "=C14*(1-C15)", FMT_PCT2, "formula",
         "Tax-shielded cost of IFRS 16 lease financing."),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "input",
         "No preferred stock issued (EUR 0.0M)."),
    ]
    for r, lbl, sym, val, fmt, kind, note in wacc_dt:
        is_tot = (r == 16)
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=is_tot, fill=(FILL_HIGHLIGHT if is_tot else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 2, sym, kind="label", bold=is_tot, align="center", fill=(FILL_HIGHLIGHT if is_tot else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 3, val, kind=kind, bold=is_tot, fmt=fmt, fill=(FILL_HIGHLIGHT if is_tot else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA),
                 comment=(note if kind == "input" else None))
        set_cell(ws_wacc, r, 4, "%", kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_wacc, r, 5, note, kind="note", border=BORDER_DATA)

    style_section(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P, NEVER NET DEBT)")
    wacc_cap = [
        (20, "Diluted Equity Market Capitalization (E)", "E", "=DCF!C14", FMT_EUR_M, "link", "Linked from DCF Market Cap (179.322M TSM diluted shares × €79.82)."),
        (21, "Total Gross Debt (D — Bank Debt EUR 0 + IFRS 16 Leases)", "D", "=DCF!C15", FMT_EUR_M, "link", "Linked from DCF / Q3 2026 BS (EUR 89.0M NC + EUR 20.3M C lease liabilities)."),
        (22, "Preferred Stock (P)", "P", "=DCF!C16", FMT_EUR_M, "link", "Linked from DCF / Q3 2026 BS (EUR 0.0M)."),
        (23, "Total Gross Capitalization (E + D + P)", "Cap", "=SUM(C20:C22)", FMT_EUR_M, "formula", "Gross capitalization base (NCI excluded from parent WACC)."),
        (24, "Equity Weight (E / (E + D + P))", "We", "=C20/C23", FMT_PCT2, "formula", "Bounded 0%–100%."),
        (25, "Debt Weight (D / (E + D + P))", "Wd", "=C21/C23", FMT_PCT2, "formula", "Bounded 0%–100%."),
        (26, "Preferred Weight (P / (E + D + P))", "Wp", "=C22/C23", FMT_PCT2, "formula", "Bounded 0%–100%."),
        (27, "Capitalization Weight Sum Check (= 100.00%)", "Check", "=SUM(C24:C26)", FMT_PCT2, "formula", "Must equal 100.00%."),
    ]
    for r, lbl, sym, val, fmt, kind, note in wacc_cap:
        is_tot = r in (23, 27)
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=is_tot, border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 2, sym, kind="label", bold=is_tot, align="center", border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 3, val, kind=kind, bold=is_tot, fmt=fmt, border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_wacc, r, 4, "EUR M" if r <= 23 else "%", kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_wacc, r, 5, note, kind="note", border=BORDER_DATA)

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", kind="label", bold=True, align="center", fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C11+C25*C16+C26*C17", kind="formula", bold=True, fmt=FMT_PCT2, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", kind="label", bold=True, align="center", fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF!C21 (EUR Nominal Gross-Cap WACC).", kind="note", border=BORDER_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =======================================================================
    # TAB 7: DCF (LINKED LIVE TO 3-STATEMENT MODEL + DUAL 5x5 SENSITIVITIES)
    # =======================================================================
    style_banner(
        ws_dcf, 1, 8,
        "EVOLUTION AB (publ) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "EOY Discounting (t = 1..5) | Linked Live to 3-Statement Model & Single Scenarios!Case Selector | EUR Millions"
    )

    # Row 4: Active Case link (never duplicate selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", bold=True, fmt=FMT_INT, fill=FILL_HIGHLIGHT, align="center")
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", kind="link", bold=True, fill=FILL_HIGHLIGHT, align="center")

    # Section 1: Market Inputs, Diluted Share Count (TSM) & Balance Sheet Bridge (Rows 6..23)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (AS OF 2026-11-27 / Q3 2026 BS)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Ticker / Ref", "Value", "Units", "Notes / Primary Source", "", "", ""])
    ws_dcf.merge_cells("E7:H7")

    # TSM Share Build rows 8..13:
    # 8: Current Share Price (EUR, E3G1.F close 2026-11-27) = 79.82
    # 9: Spot EUR/SEK Exchange Rate (2026-11-27) = 11.1978
    # 10: Basic Shares Outstanding (ex-4.477M Treasury, 2026-11-27) = 178.581055
    # 11: In-the-Money Warrants — 2025/2028 (1.8355M @ SEK 871.10 = €77.79) TSM Net Dilution
    # 12: In-the-Money Warrants — 2026/2029 (3.1685M @ SEK 698.10 = €62.34) TSM Net Dilution
    # 13: Fully Diluted Shares Outstanding (TSM) = SUM(C10:C12) = 179.322M
    # 14: Diluted Market Capitalization (EUR M) = C8 * C13
    # 15: Total Gross Debt (Bank EUR 0 + IFRS 16 Leases, Q3 2026 BS) = 'Balance Sheet'!F39
    # 16: Preferred Stock (Q3 2026 BS) = 0.0
    # 17: Non-Controlling Interest (Q3 2026 BS) = 0.0
    # 18: Cash & Cash Equivalents (Q3 2026 BS) = 'Balance Sheet'!F17
    # 19: Unconsolidated Equity Investments (Q3 2026 BS) = 0.0
    # 20: Current Enterprise Value (EV, EUR M) = C14 + C15 + C16 + C17 - C18 - C19
    # 21: Weighted Average Cost of Capital (WACC) = WACC!C30
    # 22: Active Perpetuity Terminal Growth Rate (g) = Scenarios!G80
    # 23: Active Exit Multiple (EV / FY30E Adj. EBITDA) = Scenarios!G81

    dcf_inputs = [
        (8,  "Current Share Price (FRA: E3G1.F Close 2026-11-27)", "E3G1.F", 79.82, FMT_PRICE, "input",
         "Yahoo Finance E3G1.F closing price on 2026-11-27 (STO: EVO.ST close SEK 895.40; 52W Range €48.02–€80.70)."),
        (9,  "Spot EUR/SEK Exchange Rate (2026-11-27)", "EURSEK=X", 11.1978, FMT_DEC4, "input",
         "Yahoo Finance EURSEK=X closing spot rate on 2026-11-27 (EVO.ST SEK 895.40 / 11.1978 = €79.96 parity)."),
        (10, "Basic Shares Outstanding (ex-4.477M Treasury Shares)", "Nov 27 Filing", 178.581055, FMT_SHARES, "input",
         "Evolution Buyback Release 2026-11-30: 183,058,121 registered shares less 4,477,066 treasury shares as of 2026-11-27."),
        (11, "TSM Net Dilution — 2025/2028 Warrants (1.835M @ SEK 871.10)", "Note 3", "=IF(C8>(871.10/C9),1.83549*(1-(871.10/C9)/C8),0)", FMT_SHARES, "formula",
         "Q3 2026 Note 3 / FY25 AR p. 80: 1,835,490 warrants @ SEK 871.10 (€77.79). 2023/2026 warrants @ SEK 1,296.60 are OTM (0 dilution)."),
        (12, "TSM Net Dilution — 2026/2029 Warrants (3.169M @ SEK 698.10)", "AGM 2026", "=IF(C8>(698.10/C9),3.168539*(1-(698.10/C9)/C8),0)", FMT_SHARES, "formula",
         "2026 AGM Notice (2026-03-18) & Q3 2026 Note 3: up to 3,168,539 warrants @ SEK 698.10 (€62.34) exercise price."),
        (13, "Fully Diluted Shares Outstanding (TSM)", "Diluted", "=SUM(C10:C12)", FMT_SHARES, "formula",
         "Treasury Stock Method fully diluted shares as of 2026-11-27 (179.322M)."),
        (14, "Diluted Equity Market Capitalization (E)", "Mkt Cap", "=C8*C13", FMT_EUR_M, "formula",
         "Current Share Price × TSM Fully Diluted Shares (EUR 14,313.5M)."),
        (15, "Total Gross Debt (EUR 0 Bank Debt + IFRS 16 Leases)", "Q3 26 BS", "='Balance Sheet'!F39", FMT_EUR_M, "link",
         "Q3 2026 Balance Sheet (30 Sep 2026): EUR 0 bank/bond debt + EUR 89.02M NC + EUR 20.28M C IFRS 16 lease liabilities."),
        (16, "Preferred Stock", "Q3 26 BS", 0.0, FMT_EUR_M, "input", "Q3 2026 Balance Sheet: EUR 0.0M preferred stock."),
        (17, "Non-Controlling Interest (NCI)", "Q3 26 BS", 0.0, FMT_EUR_M, "input", "Q3 2026 Balance Sheet: EUR 0.0M minority interest."),
        (18, "Cash & Cash Equivalents (incl. €12.3M Jackpot Cash)", "Q3 26 BS", "='Balance Sheet'!F17", FMT_EUR_M, "link",
         "Q3 2026 Balance Sheet (30 Sep 2026): EUR 656.41M cash & equivalents (bond portfolio fully redeemed in 9M 2026)."),
        (19, "Unconsolidated Equity Investments", "Q3 26 BS", 0.0, FMT_EUR_M, "input", "Q3 2026 Balance Sheet: EUR 0.0M equity-method investments."),
        (20, "Current Enterprise Value (EV)", "Current EV", "=C14+C15+C16+C17-C18-C19", FMT_EUR_M, "formula",
         "Market Cap + Gross Debt + Preferred + NCI - Cash - Equity Investments (Net Cash = EUR 547.1M)."),
        (21, "Weighted Average Cost of Capital (WACC)", "WACC", "=WACC!C30", FMT_PCT2, "link",
         "Single source of EUR Nominal Gross-Cap WACC from WACC tab (10.25%)."),
        (22, "Active Perpetuity Terminal Growth Rate (g)", "Terminal g", "=Scenarios!G80", FMT_PCT2, "link",
         "Driven dynamically by Scenarios!Case (Bear 1.50% / Base 2.25% / Bull 2.75%; strictly < WACC and <= 3.5%)."),
        (23, "Active Exit Multiple (EV / FY30E Adj. EBITDA)", "Exit Mult", "=Scenarios!G81", FMT_MULT, "link",
         "Driven dynamically by Scenarios!Case (Bear 8.0x / Base 10.0x / Bull 12.5x)."),
    ]
    for r, lbl, ref, val, fmt, kind, note in dcf_inputs:
        is_tot = r in (13, 14, 20, 21, 22)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=is_tot, fill=(FILL_HIGHLIGHT if r in (20, 21) else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA))
        set_cell(ws_dcf, r, 2, ref, kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_dcf, r, 3, val, kind=kind, bold=is_tot, fmt=fmt, fill=(FILL_HIGHLIGHT if r in (20, 21) else None), border=(BORDER_SUBTOTAL if is_tot else BORDER_DATA),
                 comment=(note if kind == "input" else None))
        unit_s = "EUR" if fmt == FMT_PRICE else ("M sh" if fmt == FMT_SHARES else ("%" if "%" in fmt else ("x" if fmt == FMT_MULT else ("SEK/EUR" if fmt == FMT_DEC4 else "EUR M"))))
        set_cell(ws_dcf, r, 4, unit_s, kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_dcf, r, 5, note, kind="note", border=BORDER_DATA)

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 25..40)
    # Columns C..G = FY2026E..FY2030E (linked to Income Statement / Cash Flow Statement cols G..K!)
    style_section(ws_dcf, 25, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 26, ["EUR Millions", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])

    ufcf_rows = [
        (27, "Net Revenues", FMT_EUR_M, False),
        (28, "  YoY Growth (%)", FMT_PCT, False),
        (29, "Adjusted EBITDA (Memo — Excl. One-Offs)", FMT_EUR_M, False),
        (30, "Operating Profit (IFRS EBIT — SBC Expensed)", FMT_EUR_M, True),
        (31, "  Effective Tax Rate (%)", FMT_PCT, False),
        (32, "Less: Unlevered Cash Taxes on EBIT", FMT_EUR_M, False),
        (33, "NOPAT (Net Operating Profit After Tax)", FMT_EUR_M, True),
        (34, "Plus: Depreciation, Amortisation & Impairment", FMT_EUR_M, False),
        (35, "Less: Total CapEx (Intangible + Tangible)", FMT_EUR_M, False),
        (36, "Less: Change in Net Working Capital (ΔNWC, Cash Impact)", FMT_EUR_M, False),
        (37, "Unlevered Free Cash Flow (UFCF)", FMT_EUR_M, True),
        (38, "  UFCF Margin (% of Net Revenues)", FMT_PCT, False),
        (39, "Discount Period (EOY Convention: t = 1..5)", FMT_DEC2, False),
        (40, "Discount Factor [1 / (1 + WACC)^t]", FMT_DEC4, False),
        (41, "Present Value of Explicit UFCF", FMT_EUR_M, True),
    ]
    for r, lbl, fmt, is_b in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=is_b,
                 fill=(FILL_HIGHLIGHT if r in (37, 41) else None),
                 border=(BORDER_TOTAL if r in (37, 41) else (BORDER_SUBTOTAL if r in (30, 33) else BORDER_DATA)))

    # Col B = FY2025A reference (linked from IS/CF col E); Cols C..G = FY2026E..FY2030E (linked from IS/CF cols G..K)
    src_cols_map = [(2, "E", False)] + [(3 + j, get_column_letter(7 + j), True) for j in range(5)]
    for dcf_c, stmt_col, is_fc in src_cols_map:
        d_l = get_column_letter(dcf_c)
        set_cell(ws_dcf, 27, dcf_c, f"='Income Statement'!{stmt_col}8", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        if not is_fc:
            set_cell(ws_dcf, 28, dcf_c, "='Income Statement'!E9", kind="link", fmt=FMT_PCT, border=BORDER_DATA)
        else:
            p_l = get_column_letter(dcf_c - 1)
            set_cell(ws_dcf, 28, dcf_c, f"=IFERROR({d_l}27/{p_l}27-1,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 29, dcf_c, f"='Income Statement'!{stmt_col}20", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        # Note: For FY25A EBIT exclude non-recurring earn-out (IS E17 - E10) so historical baseline is clean; FY26E+ IS row 10 = 0
        set_cell(ws_dcf, 30, dcf_c, f"='Income Statement'!{stmt_col}17-'Income Statement'!{stmt_col}10", kind="link", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 31, dcf_c, f"='Income Statement'!{stmt_col}27", kind="link", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 32, dcf_c, f"=-MAX(0,{d_l}30*{d_l}31)", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_dcf, 33, dcf_c, f"={d_l}30+{d_l}32", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 34, dcf_c, f"='Income Statement'!{stmt_col}15", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        # Total CapEx (negative cash outflow from CF rows 15 + 16)
        set_cell(ws_dcf, 35, dcf_c, f"='Cash Flow Statement'!{stmt_col}15+'Cash Flow Statement'!{stmt_col}16", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        # Working Capital cash impact (from CF rows 11 + 12: note FY26E includes one-time Malta tax working-cap normalization ~+37M;
        # wait: for clean operating UFCF, link operating ΔNWC directly = CF row 11 + CF row 12!)
        set_cell(ws_dcf, 36, dcf_c, f"='Cash Flow Statement'!{stmt_col}11+'Cash Flow Statement'!{stmt_col}12", kind="link", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_dcf, 37, dcf_c, f"={d_l}33+{d_l}34+{d_l}35+{d_l}36", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_dcf, 38, dcf_c, f"=IFERROR({d_l}37/{d_l}27,0)", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        if is_fc:
            t_idx = dcf_c - 2  # 1, 2, 3, 4, 5 (EOY discounting!)
            set_cell(ws_dcf, 39, dcf_c, float(t_idx), kind="input", fmt=FMT_DEC2, border=BORDER_DATA,
                     comment="End-of-Year (EOY) discounting period t = 1..5 per institutional mandate.")
            set_cell(ws_dcf, 40, dcf_c, f"=1/((1+$C$21)^{d_l}39)", kind="formula", fmt=FMT_DEC4, border=BORDER_DATA)
            set_cell(ws_dcf, 41, dcf_c, f"={d_l}37*{d_l}40", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        else:
            for rr in (39, 40, 41):
                set_cell(ws_dcf, rr, dcf_c, "-", kind="note", align="right", border=BORDER_DATA)

    # Col H: 5Y CAGRs / Sums
    set_cell(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 29, 8, "=(G29/B29)^(1/5)-1", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 30, 8, "=(G30/B30)^(1/5)-1", kind="formula", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", kind="formula", bold=True, fmt=FMT_EUR_M, border=BORDER_DATA)
    set_cell(ws_dcf, 41, 8, "=SUM(C41:G41)", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 43..59)
    # Side-by-side: Col C = Perpetuity Growth Method (Primary, 50% Weight) | Col E = Exit Multiple Method (25% Weight)
    style_section(ws_dcf, 43, 8, "3. TERMINAL VALUE, ENTERPRISE VALUE & IMPLIED SHARE PRICE BRIDGE (EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 44, ["Valuation Bridge Line Item", "Ref", "Perpetuity Growth", "Units", "Exit Multiple", "Units", "Notes / Cross-Check", ""])
    ws_dcf.merge_cells("G44:H44")

    bridge_rows = [
        (45, "PV of Explicit 5-Year UFCF (FY26E–FY30E)", "SUM(PV)", "=SUM(C41:G41)", "=SUM(C41:G41)", FMT_EUR_M, False, "EOY discounted sum of FY26E–FY30E UFCF."),
        (46, "Terminal Parameter (Perpetuity g / Exit EV/EBITDA)", "Active", "=C22", "=C23", None, False, "Driven by Scenarios!Case (Base: g=2.25%, Exit=10.0x)."),
        (47, "Undiscounted Terminal Value (EOY Year 5)", "TV_5", "=G37*(1+C22)/(C21-C22)", "=G29*C23", FMT_EUR_M, False, "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult."),
        (48, "Present Value of Terminal Value (EOY Discounted: t = 5.0)", "PV(TV)", "=C47/((1+C21)^G39)", "=E47/((1+C21)^G39)", FMT_EUR_M, True, "Strictly discounted at EOY (1+WACC)^5.0."),
        (49, "Implied Enterprise Value (EV)", "EV", "=C45+C48", "=E45+E48", FMT_EUR_M, True, "PV of Explicit UFCF + PV of Terminal Value."),
        (50, "Terminal Value % of Enterprise Value (Diagnostic)", "TV / EV", "=C48/C49", "=E48/E49", FMT_PCT, False, "Disclosed mature-company diagnostic (~68%–72%; NOT tuned)."),
        (51, "Less: Total Gross Debt (IFRS 16 Leases)", "-Debt", "=-C15", "=-C15", FMT_EUR_M, False, "Q3 2026 BS: EUR 0 bank debt + EUR 109.3M IFRS 16 leases."),
        (52, "Less: Preferred Stock & Non-Controlling Interest", "-P-NCI", "=-C16-C17", "=-C16-C17", FMT_EUR_M, False, "EUR 0.0M Preferred & EUR 0.0M NCI."),
        (53, "Plus: Cash & Equivalents & Equity Investments", "+Cash", "=C18+C19", "=C18+C19", FMT_EUR_M, False, "Q3 2026 BS: EUR 656.4M cash & cash equivalents."),
        (54, "Implied Equity Value (EUR M)", "Equity", "=C49+C51+C52+C53", "=E49+E51+E52+E53", FMT_EUR_M, True, "EV - Gross Debt - Pref - NCI + Cash + Equity Inv."),
        (55, "Fully Diluted Shares Outstanding (TSM, Millions)", "Shares", "=C13", "=C13", FMT_SHARES, False, "178.581M Basic + 0.741M ITM Warrant TSM Dilution."),
        (56, "Implied Fair Value per Share (EUR — E3G1.F)", "EUR/sh", "=C54/C55", "=E54/E55", FMT_PRICE, True, "Primary intrinsic share price in EUR."),
        (57, "Implied Fair Value per Share (SEK — EVO.ST Parity)", "SEK/sh", "=C56*C9", "=E56*C9", FMT_SEK, False, "Converted at 2026-11-27 EUR/SEK 11.1978."),
        (58, "Implied Upside / (Downside) vs. €79.82 Close", "Return %", "=C56/C8-1", "=E56/C8-1", FMT_PCT, True, "vs. 2026-11-27 E3G1.F closing price of €79.82."),
        (59, "Implied Exit Multiple (EV/FY30E EBITDA) / Implied g", "Cross-Chk", "=C47/G29", "=(E47*C21-G37)/(E47+G37)", None, False, "PGR implies ~9.6x exit EBITDA; 10.0x exit implies ~2.5% g."),
    ]
    for r, lbl, ref, f_pgr, f_em, fmt, is_b, note in bridge_rows:
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        hl = FILL_HIGHLIGHT if r in (49, 54, 56) else None
        bd = BORDER_TOTAL if r in (49, 54, 56) else (BORDER_SUBTOTAL if r in (48, 58) else BORDER_DATA)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=is_b, fill=hl, border=bd)
        set_cell(ws_dcf, r, 2, ref, kind="label", align="center", border=bd)
        fmt_c = FMT_PCT2 if r == 46 else (FMT_MULT if r == 59 else fmt)
        fmt_e = FMT_MULT if r == 46 else (FMT_PCT2 if r == 59 else fmt)
        set_cell(ws_dcf, r, 3, f_pgr, kind="formula", bold=is_b, fmt=fmt_c, fill=hl, border=bd)
        set_cell(ws_dcf, r, 4, "%" if "%" in fmt_c else ("x" if "x" in fmt_c else ("EUR" if "€" in fmt_c else ("SEK" if "SEK" in fmt_c else ("M sh" if fmt_c == FMT_SHARES else "EUR M")))), kind="label", align="center", border=bd)
        set_cell(ws_dcf, r, 5, f_em, kind="formula", bold=is_b, fmt=fmt_e, fill=hl, border=bd)
        set_cell(ws_dcf, r, 6, "%" if "%" in fmt_e else ("x" if "x" in fmt_e else ("EUR" if "€" in fmt_e else ("SEK" if "SEK" in fmt_e else ("M sh" if fmt_e == FMT_SHARES else "EUR M")))), kind="label", align="center", border=bd)
        set_cell(ws_dcf, r, 7, note, kind="note", border=bd)

    # Bind canonical DCF defined names for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "C22")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "C48")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C49")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (Rows 61..68)
    # Zero Excel What-If Data Tables! Uses live SUMPRODUCT full DCF recalculation!
    style_section(ws_dcf, 61, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE (EUR) — WACC vs. TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 62, 1, "WACC \\ Terminal Growth (g)", kind="label", bold=True, fill=FILL_HEADER, border=BORDER_HDR)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        expr = f"=$C$22+{gs:+.4f}" if gs != 0 else "=$C$22"
        set_cell(ws_dcf, 62, col, expr, kind="formula", bold=True, fmt=FMT_PCT2, fill=(FILL_HIGHLIGHT if j == 2 else FILL_HEADER), border=BORDER_HDR)
    set_cell(ws_dcf, 62, 2, "WACC Step", kind="label", bold=True, align="center", fill=FILL_HEADER, border=BORDER_HDR)
    set_cell(ws_dcf, 62, 8, "Center Cell (E65) = DCF!C56", kind="note", border=BORDER_HDR)

    for i, ws_step in enumerate(w_steps):
        r = 63 + i
        expr_w = f"=$C$21+{ws_step:+.4f}" if ws_step != 0 else "=$C$21"
        set_cell(ws_dcf, r, 1, f"WACC ({ws_step*10000:+.0f} bps)" if ws_step != 0 else "Base WACC (Active)", kind="label", bold=(i == 2), fill=(FILL_HIGHLIGHT if i == 2 else FILL_INPUT), border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, expr_w, kind="formula", bold=True, fmt=FMT_PCT2, fill=(FILL_HIGHLIGHT if i == 2 else FILL_HEADER), border=BORDER_DATA)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Full horizon-independent live DCF recalculation using SUMPRODUCT over C37:G37 and C39:G39!
            f_sens = (
                f'=IF($B{r}<={col_l}$62,"NM",'
                f'(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$37*(1+{col_l}$62)/($B{r}-{col_l}$62))/((1+$B{r})^$G$39)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            is_ctr = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, kind="formula", bold=is_ctr, fmt=FMT_PRICE,
                     fill=(FILL_HIGHLIGHT if is_ctr else None), border=(BORDER_TOTAL if is_ctr else BORDER_DATA))
        if i == 2:
            set_cell(ws_dcf, r, 8, "=ROUND(E65-C56,4)", kind="formula", bold=True, fmt=FMT_DEC4, fill=FILL_HIGHLIGHT, border=BORDER_DATA)
        else:
            set_cell(ws_dcf, r, 8, "Center check (0.0000)" if i == 1 else "", kind="note", border=BORDER_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 70..77)
    style_section(ws_dcf, 70, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE (EUR) — WACC vs. EXIT MULTIPLE (EV/EBITDA)")
    set_cell(ws_dcf, 71, 1, "WACC \\ Exit Multiple", kind="label", bold=True, fill=FILL_HEADER, border=BORDER_HDR)
    set_cell(ws_dcf, 71, 2, "WACC Step", kind="label", bold=True, align="center", fill=FILL_HEADER, border=BORDER_HDR)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        expr = f"=$C$23+{ms:+.1f}" if ms != 0 else "=$C$23"
        set_cell(ws_dcf, 71, col, expr, kind="formula", bold=True, fmt=FMT_MULT, fill=(FILL_HIGHLIGHT if j == 2 else FILL_HEADER), border=BORDER_HDR)
    set_cell(ws_dcf, 71, 8, "Center Cell (E74) = DCF!E56", kind="note", border=BORDER_HDR)

    for i, ws_step in enumerate(w_steps):
        r = 72 + i
        expr_w = f"=$C$21+{ws_step:+.4f}" if ws_step != 0 else "=$C$21"
        set_cell(ws_dcf, r, 1, f"WACC ({ws_step*10000:+.0f} bps)" if ws_step != 0 else "Base WACC (Active)", kind="label", bold=(i == 2), fill=(FILL_HIGHLIGHT if i == 2 else FILL_INPUT), border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, expr_w, kind="formula", bold=True, fmt=FMT_PCT2, fill=(FILL_HIGHLIGHT if i == 2 else FILL_HEADER), border=BORDER_DATA)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$29*{col_l}$71)/((1+$B{r})^$G$39)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            is_ctr = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, kind="formula", bold=is_ctr, fmt=FMT_PRICE,
                     fill=(FILL_HIGHLIGHT if is_ctr else None), border=(BORDER_TOTAL if is_ctr else BORDER_DATA))
        if i == 2:
            set_cell(ws_dcf, r, 8, "=ROUND(E74-E56,4)", kind="formula", bold=True, fmt=FMT_DEC4, fill=FILL_HIGHLIGHT, border=BORDER_DATA)
        else:
            set_cell(ws_dcf, r, 8, "Center check (0.0000)" if i == 1 else "", kind="note", border=BORDER_DATA)

    # =======================================================================
    # TAB 8: COMPARABLE COMPANIES (10 GLOBAL iGAMING & GAMING-TECH PEERS, IN EUR)
    # =======================================================================
    style_banner(
        ws_comp, 1, 13,
        "EVOLUTION AB (publ) — GLOBAL iGAMING & GAMING-TECH COMPARABLE COMPANY ANALYSIS",
        "All Financial & Valuation Figures Standardized to EUR Millions at 2026-11-27 Spot FX | Source: Yahoo Finance & Company Filings"
    )
    # Spot FX Reference Block (Row 3)
    set_cell(ws_comp, 3, 1, "Spot FX (2026-11-27):", kind="label", bold=True)
    set_cell(ws_comp, 3, 2, "EUR/USD", kind="label", align="right")
    set_cell(ws_comp, 3, 3, 1.0972, kind="input", fmt=FMT_DEC4, comment="Yahoo Finance EURUSD=X close 2026-11-27.")
    set_cell(ws_comp, 3, 4, "EUR/GBP", kind="label", align="right")
    set_cell(ws_comp, 3, 5, 0.8369, kind="input", fmt=FMT_DEC4, comment="Yahoo Finance EURGBP=X close 2026-11-27.")
    set_cell(ws_comp, 3, 6, "EUR/SEK", kind="label", align="right")
    set_cell(ws_comp, 3, 7, 11.1978, kind="input", fmt=FMT_DEC4, comment="Yahoo Finance EURSEK=X close 2026-11-27.")
    set_cell(ws_comp, 3, 8, "EUR/AUD", kind="label", align="right")
    set_cell(ws_comp, 3, 9, 1.6530, kind="input", fmt=FMT_DEC4, comment="Yahoo Finance EURAUD=X close 2026-11-27.")

    style_section(ws_comp, 5, 13, "GLOBAL PEER OPERATING BENCHMARKS & TRADING MULTIPLES (EUR MILLIONS, AS OF 2026-11-27)")
    comp_headers = [
        "Company", "Ticker", "Market Cap\n(EUR M)", "Gross Debt\n(EUR M)", "Cash & STI\n(EUR M)",
        "Enterprise\nValue (EUR M)", "LTM Rev\n(EUR M)", "Rev Growth\n(YoY %)",
        "LTM EBITDA\n(EUR M)", "EBITDA\nMargin (%)", "EV / Rev\n(LTM)", "EV / EBITDA\n(LTM)", "Fwd P/E\n(NTM)"
    ]
    style_col_headers(ws_comp, 6, comp_headers)

    # Verified live 2026-11-27 EUR-converted peer figures (source: yfinance_peers_and_fx.json + Playtech H1 2026 presentation)
    # Columns: Company, Ticker, MktCap_EUR, GrossDebt_EUR, Cash_EUR, LTM_Rev_EUR, RevGr, LTM_EBITDA_EUR, FwdPE, Note
    PEERS = [
        ("Aristocrat Leisure",     "ALL.AX",    23593.0, 1100.6,  235.7,  3685.6, -0.061, 1377.2, 20.0, "Global #1 gaming content & digital slots (ASX, AUD->EUR @ 1.6530)."),
        ("Flutter Entertainment",  "FLUT",      10918.3,10847.5,  720.0, 15713.4,  0.021, 1434.5, 11.9, "Global #1 B2C sports/iGaming operator (NYSE, USD->EUR @ 1.0972)."),
        ("Light & Wonder",         "LNW.AX",     5615.9, 4674.6,  206.0,  3035.0, -0.020, 1151.1,  9.6, "Global gaming tech & SciPlay digital slots (ASX primary, USD->EUR)."),
        ("DraftKings Inc.",        "DKNG",       7943.4, 2080.9, 1003.4,  5839.9,  0.162,  -79.4, 13.4, "US #2 online sportsbook & iGaming operator (Nasdaq, USD->EUR)."),
        ("FDJ UNITED",             "FDJU.PA",    4074.8, 2502.3,  707.1,  3592.9, -0.045, 1040.8,  8.8, "European regulated lottery & Kindred online gaming (Euronext Paris, EUR)."),
        ("Entain plc",             "ENT.L",      3615.0, 4843.3,  542.0,  6490.5,  0.074, 1042.7,  7.9, "Global regulated B2C gaming operator + BetMGM JV (LSE, GBP->EUR @ 0.8369)."),
        ("Brightstar Lottery",     "BRSL",       1454.7, 4058.5,  490.3,  2229.3, -0.035,  704.5, 12.4, "Formerly IGT; global lottery & gaming tech (NYSE, USD->EUR @ 1.0972)."),
        ("Betsson AB",             "BETS-B.ST",  1176.3,  201.7,  284.7,  1226.0,  0.104,  183.1,  9.5, "Nordic high-margin online casino/sportsbook operator (STO, EUR reporting)."),
        ("Playtech plc",           "PTEC.L",     1183.9,  352.5,  424.4,   801.7,  0.098,    8.5, 13.0, "Closest pure-play B2B Live rival; LTM GAAP EBITDA distorted by Snaitech sale (NM)."),
        ("Kambi Group plc",        "KAMBI.ST",    399.8,    7.8,   40.9,   178.1,  0.230,   30.1, 33.9, "Nordic pure-play B2B gaming tech supplier (STO, EUR reporting)."),
    ]
    # Note: Playtech LTM GAAP EBITDA = 8.5M (EV/EBITDA 130.8x outlier due to Snaitech divestiture; set EV/EBITDA threshold >50x -> "NM" or note!)
    # Even cleaner: formula =IF(OR(I_row<=0, F_row/I_row>50), "NM", F_row/I_row) guards both negative EBITDA (DKNG) and distorted divestiture GAAP EBITDA (PTEC)!

    for idx, (comp, tkr, mc, dbt, csh, rev, gr, eb, fpe, note) in enumerate(PEERS):
        r = 7 + idx
        set_cell(ws_comp, r, 1, comp, kind="label", border=BORDER_DATA)
        set_cell(ws_comp, r, 2, tkr, kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_comp, r, 3, mc, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r, 4, dbt, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r, 5, csh, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", kind="formula", fmt=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_comp, r, 7, rev, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r, 8, gr, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r, 9, eb, kind="input", fmt=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r, 10, f"=IFERROR(I{r}/G{r},\"NM\")", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r, 12, f"=IF(OR(I{r}<=0,F{r}/I{r}>50),\"NM\",IFERROR(F{r}/I{r},\"NM\"))", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r, 13, fpe, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment=f"Forward NTM P/E (Yahoo Finance / consensus 2026-11-27). {note}")

    # Blank row 17 separating peer data from statistics (per comps-analysis skill!)
    stat_rows = [
        (18, "Maximum", "MAX"),
        (19, "75th Percentile", "QUARTILE3"),
        (20, "Median", "MEDIAN"),
        (21, "25th Percentile", "QUARTILE1"),
        (22, "Minimum", "MIN"),
    ]
    for r, slbl, fn in stat_rows:
        is_med = (r == 20)
        fill_s = FILL_HIGHLIGHT if is_med else FILL_INPUT
        set_cell(ws_comp, r, 1, slbl, kind="label", bold=is_med, fill=fill_s, border=(BORDER_SUBTOTAL if is_med else BORDER_DATA))
        set_cell(ws_comp, r, 2, "", kind="label", fill=fill_s, border=(BORDER_SUBTOTAL if is_med else BORDER_DATA))
        for c in range(3, 14):
            col_l = get_column_letter(c)
            if c in (3, 4, 5, 6, 7, 9): # Size metrics don't need quartiles
                set_cell(ws_comp, r, c, "—", kind="note", align="right", fill=fill_s, border=(BORDER_SUBTOTAL if is_med else BORDER_DATA))
            else:
                rng = f"{col_l}7:{col_l}16"
                if fn == "QUARTILE3":
                    expr = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE1":
                    expr = f"=QUARTILE({rng},1)"
                else:
                    expr = f"={fn}({rng})"
                fmt_s = FMT_PCT if c in (8, 10) else FMT_MULT
                set_cell(ws_comp, r, c, expr, kind="formula", bold=is_med, fmt=fmt_s, fill=fill_s, border=(BORDER_SUBTOTAL if is_med else BORDER_DATA))

    # Row 24: Evolution AB (Subject Company — Live Linked for Direct Benchmarking!)
    set_cell(ws_comp, 24, 1, "Evolution AB (publ) — Subject (LTM Q3 26 Adj.)", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 2, "E3G1.F", kind="label", bold=True, align="center", fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 3, "=DCF!C14", kind="link", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 4, "=DCF!C15", kind="link", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 5, "=DCF!C18", kind="link", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 6, "=C24+D24-E24", kind="formula", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 7, "='Income Statement'!F8", kind="link", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 8, "='Income Statement'!F9", kind="link", bold=True, fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 9, "='Income Statement'!F20", kind="link", bold=True, fmt=FMT_EUR_M, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 10, "=I24/G24", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 11, "=F24/G24", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 12, "=F24/I24", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 13, "=DCF!C8/'Income Statement'!H34", kind="formula", bold=True, fmt=FMT_MULT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Trading Comps Implied Valuation Block for Evolution (Rows 26..33)
    # Applied multiple on FY2027E Adj. EBITDA (NTM): Low 9.0x / Base 10.5x / High 12.0x
    # Justified by 65.8% EBITDA margin (2.5x peer median) and zero bank debt, heavily discounted vs Aristocrat (17.8x) for ~51% grey-market exposure!
    style_section(ws_comp, 26, 13, "IMPLIED EVOLUTION AB TRADING COMPS VALUATION (FY2027E / NTM ADJUSTED EBITDA BASIS)")
    style_col_headers(ws_comp, 27, ["Implied Valuation Component", "Metric Basis", "Low (9.0x)", "Base (10.5x)", "High (12.0x)", "Peer Median (8.2x)", "Notes / Rationale", "", "", "", "", "", ""])
    ws_comp.merge_cells("G27:M27")

    set_cell(ws_comp, 28, 1, "Applied EV / FY2027E Adj. EBITDA Multiple", kind="label", border=BORDER_DATA)
    set_cell(ws_comp, 28, 2, "Multiple (x)", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_comp, 28, 3, 9.0, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Low comps multiple (+0.8x over peer median 8.2x).")
    set_cell(ws_comp, 28, 4, 10.5, kind="input", fmt=FMT_MULT, bold=True, border=BORDER_DATA, comment="[ASSUMPTION] Base applied multiple (+2.3x quality premium vs 8.2x peer median; well below 75th pct 12.8x & ALL.AX 17.8x due to grey-market risk).")
    set_cell(ws_comp, 28, 5, 12.0, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] High comps multiple (below 75th percentile 12.8x).")
    set_cell(ws_comp, 28, 6, "=L20", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    ws_comp.merge_cells("G28:M28")
    set_cell(ws_comp, 28, 7, "Quality premium over 8.2x peer median justified by 65.8% EBITDA margin & ~85% cash conversion, capped by ~51% non-regulated mix.", kind="note", border=BORDER_DATA)

    comp_val_rows = [
        (29, "Evolution FY2027E Adjusted EBITDA (EUR M)", "FY27E", "='Income Statement'!$H$20", FMT_EUR_M, "link", False),
        (30, "Implied Enterprise Value (EUR M)", "EV", "={c}28*{c}29", FMT_EUR_M, "formula", False),
        (31, "Plus: Net Cash (Cash €656.4M - Leases €109.3M)", "Net Cash", "=DCF!$C$18-DCF!$C$15", FMT_EUR_M, "link", False),
        (32, "Implied Equity Value (EUR M)", "Equity", "={c}30+{c}31", FMT_EUR_M, "formula", True),
        (33, "Implied Share Price (EUR — E3G1.F)", "EUR/sh", "={c}32/DCF!$C$13", FMT_PRICE, "formula", True),
    ]
    for r, lbl, mb, expr_t, fmt, kind, is_b in comp_val_rows:
        hl = FILL_HIGHLIGHT if r == 33 else None
        bd = BORDER_TOTAL if r == 33 else (BORDER_SUBTOTAL if r == 32 else BORDER_DATA)
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=is_b, fill=hl, border=bd)
        set_cell(ws_comp, r, 2, mb, kind="label", align="center", fill=hl, border=bd)
        for col in (3, 4, 5, 6):
            cl = get_column_letter(col)
            expr = expr_t.format(c=cl)
            set_cell(ws_comp, r, col, expr, kind=kind, bold=is_b, fmt=fmt, fill=hl, border=bd)
        ws_comp.merge_cells(start_row=r, start_column=7, end_row=r, end_column=13)
        set_cell(ws_comp, r, 7, "Linked live to Active Case FY27E Adj. EBITDA & 179.322M TSM diluted shares." if r == 33 else "", kind="note", border=bd)

    # =======================================================================
    # TAB 9: VALUATION SUMMARY (FOOTBALL FIELD, BLENDED TARGET & RATING)
    # =======================================================================
    style_banner(
        ws_val, 1, 8,
        "EVOLUTION AB (publ) (FRA: E3G1.F / STO: EVO.ST) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    style_section(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT")
    style_col_headers(ws_val, 5, ["Headline Metric", "Primary (EUR — E3G1.F)", "Home (SEK — EVO.ST)", "Units / Basis", "Reference / Verification Note", "", "", ""])
    ws_val.merge_cells("E5:H5")

    # Blended Target row coordinates: Row 20 = Blended Unrounded Target (Col D), Row 21 = Rounded 12M Target Price (Col D)
    headline_rows = [
        (6,  "Valuation / Market Close Date", "2026-11-27", "2026-11-27", "Date", "Market close Friday 2026-11-27; Report Date 2026-11-30."),
        (7,  "Current Share Price", "=DCF!C8", "=DCF!C8*DCF!C9", "EUR / SEK", "FRA: E3G1.F close €79.82 | STO: EVO.ST close SEK 895.40 (EUR/SEK 11.1978)."),
        (8,  "52-Week Price Range (Low – High)", "€48.02 – €80.70", "SEK 515.40 – SEK 911.00", "Range", "Yahoo Finance 52-week OHLCV range as of 2026-11-27."),
        (9,  "12-Month Target Price (Blended, Unrounded)", "=D20", "=D20*DCF!C9", "EUR / SEK", "50% DCF Perpetuity + 25% DCF Exit Multiple + 25% Trading Comps."),
        (10, "12-Month Target Price (Headline Rounded)", "=ROUND(D20,0)", "=ROUND(D20,0)*DCF!C9", "EUR / SEK", "Rounded to nearest €1.00 (€86.00 / SEK 963.01)."),
        (11, "Implied 12-Month Upside / (Downside)", "=B10/B7-1", "=C10/C7-1", "%", "Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%."),
        (12, "Investment Rating (Standardized Scale)", '=IF(B11>=0.15,"Buy",IF(B11<=-0.1,"Sell","Hold"))', '=B12', "Rating", "HOLD — Quality compounder fairly valued after +66% rally off 52W low."),
    ]
    for r, lbl, v_eur, v_sek, u, note in headline_rows:
        ws_val.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        hl = FILL_HIGHLIGHT if r in (10, 11, 12) else None
        bd = BORDER_TOTAL if r in (10, 12) else BORDER_DATA
        is_b = r in (7, 9, 10, 11, 12)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_b, fill=hl, border=bd)
        kind_b = "input" if r in (6, 8) else ("link" if str(v_eur).startswith("=DCF!") else "formula")
        fmt_b = FMT_PRICE if r in (7, 9, 10) else (FMT_PCT if r == 11 else None)
        fmt_c = FMT_SEK if r in (7, 9, 10) else (FMT_PCT if r == 11 else None)
        set_cell(ws_val, r, 2, v_eur, kind=kind_b, bold=is_b, fmt=fmt_b, fill=hl, border=bd, align=("center" if r in (6, 8, 12) else "right"))
        set_cell(ws_val, r, 3, v_sek, kind=("input" if r in (6, 8) else "formula"), bold=is_b, fmt=fmt_c, fill=hl, border=bd, align=("center" if r in (6, 8, 12) else "right"))
        set_cell(ws_val, r, 4, u, kind="label", align="center", fill=hl, border=bd)
        set_cell(ws_val, r, 5, note, kind="note", border=bd)

    # Section 2: Football Field & Blended Valuation Reconciliation (Rows 14..22)
    style_section(ws_val, 14, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD (EUR PER SHARE)")
    style_col_headers(ws_val, 15, ["Valuation Methodology", "Low (EUR)", "Base (EUR)", "High (EUR)", "Weight (%)", "Weighted Base", "Implied Return", "Key Basis / Parameters"])

    ws_val["B9"] = "=F20"
    ws_val["C9"] = "=F20*DCF!C9"
    ws_val["B10"] = "=ROUND(F20,0)"
    ws_val["C10"] = "=ROUND(F20,0)*DCF!C9"

    ff_rows = [
        (16, "DCF — Perpetuity Growth (EOY)", "=DCF!D66", "=DCF!C56", "=DCF!F64", 0.50, "WACC 10.25% (±50bps), g 2.25% (±50bps); EOY t=1..5."),
        (17, "DCF — Exit Multiple (EOY)",     "=DCF!D75", "=DCF!E56", "=DCF!F73", 0.25, "WACC 10.25% (±50bps), FY30E EV/EBITDA 10.0x (±1.0x)."),
        (18, "Trading Comps (FY27E EBITDA)",  "='Comparable Companies'!C33", "='Comparable Companies'!D33", "='Comparable Companies'!E33", 0.25, "9.0x–10.5x–12.0x FY27E Adj. EBITDA (vs 8.2x peer median)."),
        (19, "Takeover / Precedent Cross-Check*", "=695/DCF!C9", "=(11.0*'Income Statement'!H20+DCF!C18-DCF!C15)/DCF!C13", "=(12.5*'Income Statement'!H20+DCF!C18-DCF!C15)/DCF!C13", 0.00, "0% weight (cross-check only): Candle Lake SEK 695 (€62.07) floor to 11.0x–12.5x M&A."),
    ]
    for r, meth, f_lo, f_bs, f_hi, wt, note in ff_rows:
        set_cell(ws_val, r, 1, meth, kind="label", border=BORDER_DATA)
        set_cell(ws_val, r, 2, f_lo, kind="link" if "!" in f_lo else "formula", fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_val, r, 3, f_bs, kind="link" if "!" in f_bs else "formula", bold=(wt > 0), fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_val, r, 4, f_hi, kind="link" if "!" in f_hi else "formula", fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_val, r, 5, wt, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment=f"[ASSUMPTION] Valuation methodology weight: {wt*100:.0f}%.")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 8, note, kind="note", border=BORDER_DATA)

    set_cell(ws_val, 20, 1, "Blended 12M Valuation (Unrounded)", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 2, "=SUMPRODUCT(B16:B19,E16:E19)", kind="formula", bold=True, fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 3, "=SUM(F16:F19)", kind="formula", bold=True, fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 4, "=SUMPRODUCT(D16:D19,E16:E19)", kind="formula", bold=True, fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 5, "=SUM(E16:E19)", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(F16:F19)", kind="formula", bold=True, fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 7, "=F20/DCF!$C$8-1", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 8, "50% DCF PGR / 25% DCF Exit / 25% Comps -> Rounded Target €86.00 (HOLD).", kind="note", border=BORDER_TOTAL)

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 23..29)
    style_section(ws_val, 23, 8, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL — 25% / 50% / 25%)")
    style_col_headers(ws_val, 24, ["Scenario", "Probability", "5Y Rev CAGR", "FY30E EBITDA Mgn", "Implied Target (EUR)", "Weighted Contrib.", "vs. Current (€79.82)", "Key Scenario Drivers"])
    scen_xchk = [
        (25, "Bear Case (Case 1)", 0.25, 0.0036, 0.615, 65.62, "Asia declines, prolonged Brazil ban, 8.0x exit, g=1.50% (audited Case 1 output)."),
        (26, "Base Case (Case 2)", 0.50, "=DCF!H27", "='Income Statement'!K21", "=F20", "Gradual stabilization, 66.0% EBITDA mgn, 10.0x exit, g=2.25% (live Case 2)."),
        (27, "Bull Case (Case 3)", 0.25, 0.0948, 0.685, 110.38, "Asia rebounds, new US states, Brazil reopens, 12.5x exit, g=2.75% (audited Case 3)."),
    ]
    for r, slbl, prob, cagr, mgn, tgt, note in scen_xchk:
        is_base = (r == 26)
        set_cell(ws_val, r, 1, slbl, kind="label", bold=is_base, border=BORDER_DATA)
        set_cell(ws_val, r, 2, prob, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] Scenario probability weight (sum = 100%).")
        set_cell(ws_val, r, 3, cagr, kind=("link" if is_base else "input"), fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 4, mgn, kind=("link" if is_base else "input"), fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 5, tgt, kind=("formula" if is_base else "input"), bold=is_base, fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", bold=is_base, fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_val, r, 7, f"=E{r}/DCF!$C$8-1", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 8, note, kind="note", border=BORDER_DATA)

    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "=SUM(B25:B27)", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 3, "—", kind="note", align="right", fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 4, "—", kind="note", align="right", fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 5, "=SUM(F25:F27)", kind="formula", bold=True, fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(F25:F27)", kind="formula", bold=True, fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=F28/DCF!$C$8-1", kind="formula", bold=True, fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, "Cross-checks closely with Base Blended Target (€86.00).", kind="note", border=BORDER_TOTAL)

    # Also add Scenarios Summary Output Table at bottom of Scenarios tab (Rows 84..91)
    style_section(ws_scen, 84, 8, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKED TO 3-STATEMENT & VALUATION TABS)")
    style_col_headers(ws_scen, 85, ["Key Financial / Valuation Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    scen_out_rows = [
        (86, "Net Revenues", "EUR M", "='Income Statement'!{c}8", FMT_EUR_M),
        (87, "Adjusted EBITDA", "EUR M", "='Income Statement'!{c}20", FMT_EUR_M),
        (88, "Adjusted EBITDA Margin", "%", "='Income Statement'!{c}21", FMT_PCT),
        (89, "Net Profit", "EUR M", "='Income Statement'!{c}28", FMT_EUR_M),
        (90, "Diluted EPS", "EUR", "='Income Statement'!{c}34", FMT_PRICE),
        (91, "Levered Free Cash Flow", "EUR M", "='Cash Flow Statement'!{c}20", FMT_EUR_M),
        (92, "Ending Cash & Equivalents", "EUR M", "='Balance Sheet'!{c}17", FMT_EUR_M),
        (93, "Balance Sheet Check (= 0.00)", "EUR M", "='Balance Sheet'!{c}38", FMT_DEC2),
    ]
    out_src_cols = ["E", "G", "H", "I", "J", "K"]
    for r, lbl, u, f_t, fmt in scen_out_rows:
        is_chk = (r == 93)
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=(r in (86, 87, 91, 93)), fill=(FILL_HIGHLIGHT if is_chk else None), border=BORDER_DATA)
        set_cell(ws_scen, r, 2, u, kind="label", align="center", border=BORDER_DATA)
        for j, sc in enumerate(out_src_cols):
            set_cell(ws_scen, r, 3 + j, f_t.format(c=sc), kind="link", bold=(r in (86, 87, 93)), fmt=fmt,
                     fill=(FILL_HIGHLIGHT if is_chk else None), border=BORDER_DATA)

    # Bind ALL Val_* schema-locked Defined Names for 100% deterministic verify_coverage.py extraction!
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "B6")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C8")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "B9")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "B10")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "B11")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C15")
    add_defined_name(wb, "Val_Preferred", "DCF", "C16")
    add_defined_name(wb, "Val_NCI", "DCF", "C17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C20")
    add_defined_name(wb, "Val_FXRate", "DCF", "C9")

    # Set clean column widths & freeze panes across all 9 sheets
    for ws in (ws_rev, ws_is, ws_cf, ws_bs):
        set_widths(ws, {1: 46, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13})
        ws.freeze_panes = "B6"
    set_widths(ws_scen, {1: 48, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44})
    ws_scen.freeze_panes = "C6"
    set_widths(ws_wacc, {1: 48, 2: 10, 3: 14, 4: 10, 5: 58})
    ws_wacc.freeze_panes = "A5"
    set_widths(ws_dcf, {1: 46, 2: 14, 3: 15, 4: 13, 5: 15, 6: 13, 7: 15, 8: 26})
    ws_dcf.freeze_panes = "B8"
    set_widths(ws_comp, {1: 30, 2: 12, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 12, 9: 13, 10: 12, 11: 11, 12: 12, 13: 11})
    ws_comp.freeze_panes = "C7"
    set_widths(ws_val, {1: 38, 2: 16, 3: 16, 4: 15, 5: 14, 6: 15, 7: 15, 8: 48})
    ws_val.freeze_panes = "A6"

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved workbook (Case={case_num}) -> {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/E3G1.F/models/E3G1.F_Financial_Model_2026-11-30.xlsx")
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()
    build_model(Path(args.output), case_num=args.case)
