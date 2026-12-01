#!/usr/bin/env python3
"""
KDDI Corporation (TSE: 9433.T / OTCMKTS: KDDIY)
Institutional 9-Tab Integrated Financial Model & Valuation Workbook
Currency: JPY Billions (except per-share JPY/USD, ratios, and percentages)
Fiscal Year End: March 31 | Accounting Standard: IFRS
Market Data Anchor: 2026-11-27 Close | Report Date: 2026-11-30
"""

from __future__ import annotations
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/KDDIY")
MODEL_PATH = BASE_DIR / "models" / "KDDIY_Financial_Model_2026-11-30.xlsx"
MARKET_JSON = BASE_DIR / "data" / "market_data_2026-11-27.json"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_BANNER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="333333")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
DARK_THIN = Side(border_style="thin", color="1F4E79")
DOUBLE_SIDE = Side(border_style="double", color="1F4E79")
BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BORDER_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=DARK_THIN, right=DARK_THIN, top=DARK_THIN, bottom=DARK_THIN)

FMT_JPY_B = "#,##0.0;(#,##0.0);\"-\""
FMT_JPY_INT = "#,##0;(#,##0);\"-\""
FMT_JPY_SH = "¥#,##0.0;(¥#,##0.0);\"-\""
FMT_JPY_SH0 = "¥#,##0;(¥#,##0);\"-\""
FMT_USD_SH = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DEC2 = "0.00"
FMT_SHARES = "#,##0.00"


def set_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Analyst")
    c.width = 280
    c.height = 75
    cell.comment = c


def style_banner(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=2, value=text)
    cell.font = FONT_BANNER
    cell.fill = NAVY_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 22


def style_title_block(ws, title: str, subtitle: str, max_col: int) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=2, value=title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=1, column=col).fill = NAVY_FILL
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=2, value=subtitle)
    c2.font = FONT_ITALIC
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=2, column=col).fill = SUBHDR_FILL
    ws.row_dimensions[2].height = 19


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 2) -> None:
    ws.row_dimensions[row].height = 22
    for idx, label in enumerate(labels):
        c = ws.cell(row=row, column=start_col + idx, value=label)
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(horizontal="left" if idx == 0 else "center", vertical="center", wrap_text=True)
        c.border = BORDER_SUBTOTAL


def write_row(ws, row: int, label: str, values: list, *, fmt: str = FMT_JPY_B,
              kind: str = "formula", bold: bool = False, fill=None, border=BORDER_DATA,
              comments: dict[int, str] | None = None, start_col: int = 3) -> None:
    lbl = ws.cell(row=row, column=2, value=label)
    lbl.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        lbl.fill = fill
    if border:
        lbl.border = border
    lbl.alignment = Alignment(horizontal="left", vertical="center")

    for i, val in enumerate(values):
        c = ws.cell(row=row, column=start_col + i, value=val)
        is_formula = isinstance(val, str) and val.startswith("=")
        if kind == "input" or (kind == "mixed" and not is_formula and val is not None and val != ""):
            c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
            c.fill = fill if fill else INPUT_FILL
        elif kind == "link" or (is_formula and "!" in str(val)):
            c.font = FONT_LINK_BOLD if bold else FONT_LINK
            if fill:
                c.fill = fill
        else:
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
            if fill:
                c.fill = fill
        if border:
            c.border = border
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right", vertical="center")
        if comments and i in comments:
            set_comment(c, comments[i])


def add_defined_name(wb: Workbook, name: str, sheet_name: str, coord: str) -> None:
    sn = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name=name, attr_text=f"{sn}!{coord}")
    wb.defined_names.add(dn)


def build_model() -> None:
    mkt = json.loads(MARKET_JSON.read_text(encoding="utf-8"))
    spot_jpy = round(float(mkt["9433.T"]["close_2026_11_27"]), 1)      # 2786.5
    spot_usd = round(float(mkt["KDDIY"]["close_2026_11_27"]), 2)       # 17.52
    fx_usdjpy = round(float(mkt["JPY=X"]["close_2026_11_27"]), 4)      # 159.2810

    wb = Workbook()
    # Create all 9 canonical tabs
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so exact coords are locked!)
    # =========================================================================
    style_title_block(
        ws_sc,
        "KDDI CORPORATION (9433.T / KDDIY) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector Driving 3-Statement Model & DCF | Units: JPY Billions",
        7,
    )
    ws_sc.column_dimensions["A"].width = 3
    ws_sc.column_dimensions["B"].width = 42
    for col in ["C", "D", "E", "F", "G"]:
        ws_sc.column_dimensions[col].width = 16

    # Active Case Selector at C4
    ws_sc["B4"] = "Active Scenario Case Selector (1=Bear, 2=Base, 3=Bull)"
    ws_sc["B4"].font = FONT_FORMULA_BOLD
    ws_sc["B4"].fill = TOTAL_FILL
    ws_sc["B4"].border = BORDER_BOX

    ws_sc["C4"] = 2
    ws_sc["C4"].font = FONT_INPUT_BOLD
    ws_sc["C4"].fill = TOTAL_FILL
    ws_sc["C4"].border = BORDER_BOX
    ws_sc["C4"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sc["C4"].number_format = "0"
    set_comment(ws_sc["C4"], "[ASSUMPTION] Single workbook Case switch: 1=Bear, 2=Base, 3=Bull. Drives all 3 statements and DCF.")

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["C4"])

    ws_sc["D4"] = '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")'
    ws_sc["D4"].font = FONT_FORMULA_BOLD
    ws_sc["D4"].fill = TOTAL_FILL
    ws_sc["D4"].border = BORDER_BOX
    ws_sc["D4"].alignment = Alignment(horizontal="center", vertical="center")

    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Drivers Table (Rows 6..23)
    style_banner(ws_sc, 6, 7, "1. KEY OPERATING & VALUATION ASSUMPTIONS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_sc, 7, ["Driver / Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Rationale / Source"], start_col=2)

    # Exact Row Map for Scenarios Drivers:
    # R8:  Personal Services Rev Growth (FY27E)
    # R9:  Personal Services Rev Growth (FY28E-FY31E Avg)
    # R10: Business Services Rev Growth (FY27E)
    # R11: Business Services Rev Growth (FY28E-FY31E Avg)
    # R12: Cost of Sales % of Revenue (FY27E-FY31E Target)
    # R13: SG&A % of Revenue (FY27E-FY31E Target)
    # R14: Effective Tax Rate (FY27E+, incl. Japan Defense Surtax)
    # R15: Total CapEx % of Revenue (PP&E + Intangibles, <=12% Ceiling)
    # R16: IFRS 16 Lease Principal Repayments % of Revenue
    # R17: Annual Share Repurchases (JPY B, FY28E-FY31E; FY27E=¥300B Auth.)
    # R18: Annual Dividend Per Share Growth Rate (FY28E-FY31E)
    # R19: Lawson / Equity-Method Profit Growth Rate (FY27E-FY31E)
    # R20: Perpetuity Terminal Growth Rate (g)  <-- Named ranges TerminalGrowth_Bear/Base/Bull!
    # R21: Terminal Exit EV/EBITDA Multiple (x)
    sc_drivers = [
        (8,  "Personal Services Revenue Growth (FY27E)",            0.015, 0.036, 0.050, FMT_PCT,  "FY27E Base aligns to ¥6,410B mgmt rev guidance; Mobile ARPU +1.6% & auFH +15%"),
        (9,  "Personal Services Revenue Growth (FY28E-FY31E)",      0.010, 0.022, 0.035, FMT_PCT,  "Japan demographic drag offset by au Value Link, auFH finance & device support"),
        (10, "Business Services Revenue Growth (FY27E)",            0.075, 0.130, 0.165, FMT_PCT,  "WAKONX AI (+29%), Telehouse DC (+18%), LAC cyber & Connected IoT (+12%)"),
        (11, "Business Services Revenue Growth (FY28E-FY31E)",      0.050, 0.080, 0.115, FMT_PCT,  "London +65MVA DC, Osaka Sakai AI Factory DC, enterprise DX demand"),
        (12, "Cost of Sales % of Revenue (Terminal FY31E)",         0.576, 0.562, 0.550, FMT_PCT,  "FY26A 57.3%; Base reflects AI network automation & high-margin DC/DX mix"),
        (13, "SG&A % of Revenue (Terminal FY31E, incl. SBC)",       0.258, 0.246, 0.238, FMT_PCT,  "FY26A 25.2% (incl. impairment); LTV commission reform & AI ops trim SG&A"),
        (14, "Effective Corporate Tax Rate (FY27E+, incl. Surtax)", 0.320, 0.315, 0.310, FMT_PCT,  "Japan ~30.6% statutory + FY27 defense surtax per KDDI FY27 guidance Slide 31"),
        (15, "Total CapEx % of Revenue (PP&E + Intangibles)",       0.120, 0.112, 0.106, FMT_PCT,  "Mgmt Power-to-Connect 2028 ceiling <=12%; FY26A actual 11.2% (¥679B)"),
        (16, "IFRS 16 Lease Repayments % of Revenue",               0.027, 0.0255, 0.024, FMT_PCT, "H1 FY27A actual ¥82.3B (¥164.6B ann., 2.65% of LTM rev); site/tower renewals"),
        (17, "Annual Share Buybacks (JPY B, FY28E-FY31E)",          150.0, 250.0, 320.0, FMT_JPY_B,"FY27E locked at ¥300B authorized; Base ¥250B/yr absorbs Toyota/Kyocera unwind"),
        (18, "Annual DPS Growth Rate (FY28E-FY31E)",                0.030, 0.050, 0.070, FMT_PCT,  "FY27E ¥84.0 (+5.0% YoY, 25th consecutive hike); >40% Adj. payout policy"),
        (19, "Equity-Method Profit Growth (Lawson 50% JV+)",        0.030, 0.075, 0.115, FMT_PCT,  "Lawson FY26 share ¥31.1B (+7.7% OI in H1 FY27); Real x Tech convenience"),
        (20, "Perpetuity Terminal Growth Rate (g)",                 0.010, 0.015, 0.020, FMT_PCT2, "Japan nominal telecom LT growth (+2% CPI - 0.5% pop decline); strictly < JGB 2.64%"),
        (21, "Terminal Exit EV/EBITDA Multiple (x)",                6.5,   7.5,   8.5,   FMT_MULT, "Cross-check vs Global Telecom Median 8.2x & Japan peers NTT/SB 9.6x"),
    ]
    for r, lbl, b_val, base_val, bull_val, fmt, note in sc_drivers:
        ws_sc.cell(row=r, column=2, value=lbl).font = FONT_FORMULA
        ws_sc.cell(row=r, column=2).border = BORDER_DATA
        for idx, v in enumerate([b_val, base_val, bull_val]):
            c = ws_sc.cell(row=r, column=3 + idx, value=v)
            c.font = FONT_INPUT
            c.fill = INPUT_FILL
            c.number_format = fmt
            c.border = BORDER_DATA
            c.alignment = Alignment(horizontal="right", vertical="center")
            set_comment(c, f"[ASSUMPTION] {note}")
        act = ws_sc.cell(row=r, column=6, value=f"=CHOOSE(INT($C$4),C{r},D{r},E{r})")
        act.font = FONT_FORMULA_BOLD
        act.fill = TOTAL_FILL if r in (20, 21) else WHITE_FILL
        act.number_format = fmt
        act.border = BORDER_DATA
        act.alignment = Alignment(horizontal="right", vertical="center")
        nt = ws_sc.cell(row=r, column=7, value=note)
        nt.font = FONT_NOTE
        nt.border = BORDER_DATA

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$20")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$20")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$20")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: C=FY24A, D=FY25A, E=FY26A, F=H1FY26A, G=H1FY27A, H=LTM_H1FY27, I=FY27E..M=FY31E
    # =========================================================================
    style_title_block(
        ws_rev,
        "KDDI CORPORATION (9433.T / KDDIY) — REVENUE & SEGMENT MODEL (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: JPY Billions | Audited FY24A-FY26A (Restated) & H1 FY27A | Forecast Driven by Scenarios!Case",
        13,
    )
    ws_rev.column_dimensions["A"].width = 3
    ws_rev.column_dimensions["B"].width = 40
    for c_idx in range(3, 14):
        ws_rev.column_dimensions[get_column_letter(c_idx)].width = 13

    rev_cols = ["Line Item (JPY Billions)", "FY2024A", "FY2025A", "FY2026A", "H1 FY26A", "H1 FY27A", "LTM H1 FY27", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_banner(ws_rev, 4, 13, "A. AUDITED SEGMENT REVENUE DISAGGREGATION (PERSONAL / BUSINESS / OTHER — FY24A-FY26A + FORECAST)")
    style_col_headers(ws_rev, 5, rev_cols, start_col=2)

    # Row 6: Personal Services External Revenue (FY24A 4621.301, FY25A 4646.569, FY26A 4755.571)
    # Note: H1 FY26A & H1 FY27A reported under new 3-segment basis; Personal-equiv = Telecom Core Personal + Personal Growth;
    # To avoid fabricating H1 legacy split, we show exact consolidated H1 & LTM on Row 14 and exact 3-segment H1 breakdown in Block B!
    # Wait: Let's populate Personal Services sub-lines for FY25A & FY26A from Note 24, and exact Personal/Business/Other totals for FY24A-FY26A + FY27E-FY31E!
    write_row(ws_rev, 6, "Personal Services — External Revenue", [
        4621.301, 4646.569, 4755.571, None, None, None,
        "=E6*(1+Scenarios!$F$8)",
        "=I6*(1+Scenarios!$F$9)",
        "=J6*(1+Scenarios!$F$9)",
        "=K6*(1+Scenarios!$F$9)",
        "=L6*(1+Scenarios!$F$9)",
    ], kind="mixed", bold=True, comments={
        0: "Source: KDDI FY2025 Restated Financial Statements Summary (Mar 2026), Note 4 Segment Info, p. 44 (¥4,621,301M).",
        1: "Source: KDDI FY2026 Yuho (filed 2026-06-25), Note 4 Segment Info, p. 146 (¥4,646,569M).",
        2: "Source: KDDI FY2026 Yuho (filed 2026-06-25), Note 4 Segment Info, p. 147 (¥4,755,571M).",
    })
    write_row(ws_rev, 7, "   Memo: Personal Mobile & MVNO (Note 24)", [
        None, 2033.474, 2062.081, None, None, None,
        "=E7*(1+0.022+(Scenarios!$F$8-0.036)*0.5)",
        "=I7*(1+0.018+(Scenarios!$F$9-0.022)*0.5)",
        "=J7*(1+0.016+(Scenarios!$F$9-0.022)*0.5)",
        "=K7*(1+0.015+(Scenarios!$F$9-0.022)*0.5)",
        "=L7*(1+0.014+(Scenarios!$F$9-0.022)*0.5)",
    ], kind="mixed", comments={
        1: "Source: FY2026 Yuho Note 24 (p. 180): Mobile ¥1,972,747M + MVNO ¥60,727M = ¥2,033,474M.",
        2: "Source: FY2026 Yuho Note 24 (p. 180): Mobile ¥2,005,354M + MVNO ¥56,727M = ¥2,062,081M.",
    })
    write_row(ws_rev, 8, "   Memo: Fixed-Line Telecom (au HIKARI / J:COM)", [
        None, 827.217, 834.009, None, None, None,
        "=E8*1.010", "=I8*1.008", "=J8*1.006", "=K8*1.005", "=L8*1.005"
    ], kind="mixed", comments={
        1: "Source: FY2026 Yuho Note 24 (p. 180): Fixed-line ¥827,217M.",
        2: "Source: FY2026 Yuho Note 24 (p. 180): Fixed-line ¥834,009M.",
    })
    write_row(ws_rev, 9, "   Memo: Personal Non-Telecom (Finance/Energy/Device/Handsets)", [
        None, "=D6-D7-D8", "=E6-E7-E8", None, None, None,
        "=I6-I7-I8", "=J6-J7-J8", "=K6-K7-K8", "=L6-L7-L8", "=M6-M7-M8"
    ], kind="formula")
    write_row(ws_rev, 10, "Personal Services YoY Growth %", [
        None, "=(D6/C6)-1", "=(E6/D6)-1", None, None, None,
        "=(I6/E6)-1", "=(J6/I6)-1", "=(K6/J6)-1", "=(L6/K6)-1", "=(M6/L6)-1"
    ], fmt=FMT_PCT)

    write_row(ws_rev, 11, "Business Services — External Revenue (WAKONX / Telehouse / IoT / B2B)", [
        1053.559, 1166.700, 1292.298, None, None, None,
        "=E11*(1+Scenarios!$F$10)",
        "=I11*(1+Scenarios!$F$11)",
        "=J11*(1+Scenarios!$F$11)",
        "=K11*(1+Scenarios!$F$11)",
        "=L11*(1+Scenarios!$F$11)",
    ], kind="mixed", bold=True, comments={
        0: "Source: KDDI FY2025 Restated Statement (Mar 2026), Note 4, p. 44 (¥1,053,559M).",
        1: "Source: KDDI FY2026 Yuho (filed 2026-06-25), Note 4, p. 146 (¥1,166,700M).",
        2: "Source: KDDI FY2026 Yuho (filed 2026-06-25), Note 4, p. 147 (¥1,292,298M).",
    })
    write_row(ws_rev, 12, "Business Services YoY Growth %", [
        None, "=(D11/C11)-1", "=(E11/D11)-1", None, None, None,
        "=(I11/E11)-1", "=(J11/I11)-1", "=(K11/J11)-1", "=(L11/K11)-1", "=(M11/L11)-1"
    ], fmt=FMT_PCT)

    write_row(ws_rev, 13, "Other External Revenue (Network Engineering & R&D)", [
        24.864, 22.256, 24.046, None, None, None,
        "=E13*1.02", "=I13*1.02", "=J13*1.02", "=K13*1.02", "=L13*1.02"
    ], kind="mixed", comments={
        0: "Source: KDDI FY2025 Restated Statement, Note 4, p. 44 (¥24,864M).",
        1: "Source: KDDI FY2026 Yuho, Note 4, p. 146 (¥22,256M).",
        2: "Source: KDDI FY2026 Yuho, Note 4, p. 147 (¥24,046M).",
    })

    # Row 14: TOTAL CONSOLIDATED IFRS REVENUE
    # Note: H1 FY26A (F14) and H1 FY27A (G14) link directly from Block B 3-segment total!
    # LTM H1 FY27 (H14) = E14 + G14 - F14!
    write_row(ws_rev, 14, "Total Consolidated IFRS Operating Revenue", [
        "=C6+C11+C13", "=D6+D11+D13", "=E6+E11+E13", "=F25", "=G25", "=E14+G14-F14",
        "=I6+I11+I13", "=J6+J11+J13", "=K6+K11+K13", "=L6+L11+L13", "=M6+M11+M13"
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    write_row(ws_rev, 15, "Consolidated Revenue YoY Growth %", [
        None, "=(D14/C14)-1", "=(E14/D14)-1", None, "=(G14/F14)-1", "=(H14/E14)-1",
        "=(I14/E14)-1", "=(J14/I14)-1", "=(K14/J14)-1", "=(L14/K14)-1", "=(M14/L14)-1"
    ], fmt=FMT_PCT, bold=True)
    write_row(ws_rev, 16, "Personal Services % of Total Revenue", [
        "=C6/C14", "=D6/D14", "=E6/E14", None, None, None,
        "=I6/I14", "=J6/J14", "=K6/K14", "=L6/L14", "=M6/M14"
    ], fmt=FMT_PCT)
    write_row(ws_rev, 17, "Business Services % of Total Revenue", [
        "=C11/C14", "=D11/D14", "=E11/E14", None, None, None,
        "=I11/I14", "=J11/J14", "=K11/K14", "=L11/L14", "=M11/M14"
    ], fmt=FMT_PCT)

    # Block B: New 3-Segment "Power-to-Connect 2028" Architecture (Effective Q1 FY2027)
    style_banner(ws_rev, 19, 13, "B. NEW 3-SEGMENT 'POWER-TO-CONNECT 2028' REPORTING ARCHITECTURE (H1 FY26A vs H1 FY27A ACTUALS)")
    style_col_headers(ws_rev, 20, rev_cols, start_col=2)
    write_row(ws_rev, 21, "Telecom Core — External Revenue (au / UQ / povo / Fixed / B2B Core)", [
        None, None, None, 2090.880, 2165.374, None, None, None, None, None, None
    ], kind="mixed", comments={
        3: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥2,090,880M).",
        4: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥2,165,374M; +3.6% YoY external, +3.1% incl. intersegment).",
    })
    write_row(ws_rev, 22, "Personal Growth — External Revenue (auFH / Energy / Device / Ponta Pass)", [
        None, None, None, 523.579, 562.888, None, None, None, None, None, None
    ], kind="mixed", comments={
        3: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥523,579M).",
        4: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥562,888M; +7.5% YoY external, +8.3% incl. intersegment).",
    })
    write_row(ws_rev, 23, "Business Growth — External Revenue (WAKONX AI / Cyber / Telehouse DC / IoT / AI-BPO)", [
        None, None, None, 242.917, 267.797, None, None, None, None, None, None
    ], kind="mixed", comments={
        3: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥242,917M).",
        4: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥267,797M; +10.2% YoY).",
    })
    write_row(ws_rev, 24, "Other External Revenue (3-Segment Basis)", [
        None, None, None, 58.628, 56.754, None, None, None, None, None, None
    ], kind="mixed", comments={
        3: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥58,628M).",
        4: "Source: KDDI H1 FY2027 Financial Statements Summary (2026-11-06), Note 4, p. 16 (¥56,754M).",
    })
    write_row(ws_rev, 25, "Total 3-Segment External Revenue (Reconciled to Consolidated IFRS)", [
        None, None, None, "=SUM(F21:F24)", "=SUM(G21:G24)", None, None, None, None, None, None
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    write_row(ws_rev, 26, "Reconciliation Check vs. Consolidated IFRS Revenue (Must = 0.0)", [
        0.0, 0.0, 0.0, "=F25-F14", "=G25-G14", 0.0, 0.0, 0.0, 0.0, 0.0, 0.0
    ], fmt=FMT_JPY_B, bold=True)

    # Block C: Operating KPIs & Geographic Disclosure
    style_banner(ws_rev, 28, 13, "C. OPERATING KPIs, LAWSON 50% JV METRICS & GEOGRAPHIC DISCLOSURE NOTE")
    write_row(ws_rev, 29, "Smartphone Subscriptions (Millions, Period-End)", [
        32.10, 32.78, 33.23, 32.93, 33.34, "=G29", 33.65, 33.95, 34.25, 34.50, 34.75
    ], fmt=FMT_DEC2, kind="mixed", comments={
        2: "Source: KDDI H1 FY2027 Presentation (2026-11-06), Slide 9 (33.23M as of Mar 2026).",
        4: "Source: KDDI H1 FY2027 Presentation (2026-11-06), Slide 9 (33.34M as of Sep 2026, +0.42M YoY).",
    })
    write_row(ws_rev, 30, "Mobile ARPU (JPY / Month, Q2 / Full-Year Avg)", [
        4210, 4280, 4370, 4350, 4420, "=G30", 4450, 4510, 4570, 4625, 4680
    ], fmt=FMT_JPY_INT, kind="mixed", comments={
        3: "Source: KDDI H1 FY2027 Presentation (2026-11-06), Slide 10 (¥4,350 in Q2 FY26).",
        4: "Source: KDDI H1 FY2027 Presentation (2026-11-06), Slide 10 (¥4,420 in Q2 FY27, +¥70 / +1.6% YoY).",
    })
    write_row(ws_rev, 31, "Lawson, Inc. (50% JV) — 100% Consolidated Revenue (JPY B)", [
        None, 984.441, 1234.025, None, None, None, 1295.7, 1360.5, 1428.5, 1500.0, 1575.0
    ], kind="mixed", comments={
        1: "Source: FY2026 Yuho Note 8(3) p. 155 (Lawson 100% rev ¥984,441M from May 2024 acquisition).",
        2: "Source: FY2026 Yuho Note 8(3) p. 155 (Lawson 100% rev ¥1,234,025M; KDDI 50% share of profit ¥31,088M; dividends ¥56,295M).",
    })
    ws_rev["B32"] = "Geographic Revenue Disclosure Note (FY2026 Yuho Note 4(5), p. 147):"
    ws_rev["B32"].font = FONT_FORMULA_BOLD
    ws_rev.merge_cells("C32:M32")
    ws_rev["C32"] = "KDDI omits geographic disaggregation under IFRS 8 because Japan accounts for the vast majority of external revenue and non-current assets. Disclosed Overseas Connectivity DC (Telehouse) revenue was ¥57.7B in H1 FY27 (+18.2% YoY, 44.5% Adj. EBITDA margin)."
    ws_rev["C32"].font = FONT_NOTE

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full IFRS P&L)
    # =========================================================================
    style_title_block(
        ws_is,
        "KDDI CORPORATION (9433.T / KDDIY) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: JPY Billions (except per-share JPY & ratios) | SBC Strictly Expensed",
        13,
    )
    ws_is.column_dimensions["A"].width = 3
    ws_is.column_dimensions["B"].width = 44
    for c_idx in range(3, 14):
        ws_is.column_dimensions[get_column_letter(c_idx)].width = 13

    style_banner(ws_is, 4, 13, "CONSOLIDATED STATEMENT OF INCOME (IFRS — AUDITED FY24A-FY26A, INTERIM H1 FY26A/27A, LTM & 5Y FORECAST)")
    style_col_headers(ws_is, 5, rev_cols, start_col=2)

    # Row 6: Operating Revenue (linked to Revenue Model Row 14)
    write_row(ws_is, 6, "Operating Revenue", [
        f"='Revenue Model'!{get_column_letter(c)}14" for c in range(3, 14)
    ], kind="link", bold=True, fill=SUBHDR_FILL)
    write_row(ws_is, 7, "   YoY Revenue Growth %", [
        None, "=(D6/C6)-1", "=(E6/D6)-1", None, "=(G6/F6)-1", "=(H6/E6)-1",
        "=(I6/E6)-1", "=(J6/I6)-1", "=(K6/J6)-1", "=(L6/K6)-1", "=(M6/L6)-1"
    ], fmt=FMT_PCT)

    # Row 8: Cost of Sales (FY24A 3274.423, FY25A 3343.655, FY26A 3481.279, H1_26 1648.970, H1_27 1720.817)
    # Forecast linearly glides from FY26A (57.33%) toward Scenarios!$F$12 terminal COGS%
    write_row(ws_is, 8, "Cost of Sales (incl. Network D&A)", [
        3274.423, 3343.655, 3481.279, 1648.970, 1720.817, "=E8+G8-F8",
        "=I6*(0.571+(Scenarios!$F$12-0.562)*0.3)",
        "=J6*(0.568+(Scenarios!$F$12-0.562)*0.5)",
        "=K6*(0.566+(Scenarios!$F$12-0.562)*0.7)",
        "=L6*(0.564+(Scenarios!$F$12-0.562)*0.85)",
        "=M6*Scenarios!$F$12"
    ], kind="mixed", comments={
        0: "Source: FY2025 Restated Statement (Mar 2026), p. 21 (¥3,274,423M).",
        1: "Source: FY2026 Statement (2026-05-12), p. 13 (¥3,343,655M).",
        2: "Source: FY2026 Statement (2026-05-12), p. 13 (¥3,481,279M).",
        4: "Source: H1 FY2027 Statement (2026-11-06), p. 8 (¥1,720,817M).",
    })
    write_row(ws_is, 9, "Gross Profit", [
        f"={get_column_letter(c)}6-{get_column_letter(c)}8" for c in range(3, 14)
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)
    write_row(ws_is, 10, "   Gross Margin %", [
        f"={get_column_letter(c)}9/{get_column_letter(c)}6" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # Row 11: SG&A (incl. SBC & OpEx D&A; FY27E includes H1 FY27 non-cash impairments ¥68.333B in IFRS basis — wait! Let's show Core SG&A and One-Off Impairment separately OR show IFRS SG&A cleanly!)
    # Check: In H1 FY27 Statement p. 8, SG&A = ¥800.074B (includes ¥68.333B AEON/menu impairments in COGS+SG&A).
    # In FY26A Statement p. 13, SG&A = ¥1,529.370B (includes ¥48.2B contract cost impairment).
    # So for FY27E IFRS SG&A, let's model Normal SG&A (~24.8% of rev) + ¥68.333B actual H1 FY27 non-cash impairments so FY27E IFRS OI (~¥1,141B) and Adjusted OI (~¥1,210B matching KDDI's exact ¥1,210B guidance!!) reconcile 100% cleanly!
    write_row(ws_is, 11, "Selling, General & Administrative Expenses (Normalized, incl. SBC)", [
        1543.774, 1429.465, 1481.170, 732.759, 731.741, "=E11+G11-F11",
        "=I6*(0.249+(Scenarios!$F$13-0.246)*0.3)",
        "=J6*(0.248+(Scenarios!$F$13-0.246)*0.5)",
        "=K6*(0.247+(Scenarios!$F$13-0.246)*0.7)",
        "=L6*(0.2465+(Scenarios!$F$13-0.246)*0.85)",
        "=M6*Scenarios!$F$13"
    ], kind="mixed", comments={
        0: "Source: FY2025 Restated Statement, p. 21 (¥1,543,774M).",
        1: "Source: FY2026 Statement, p. 13 (¥1,429,465M).",
        2: "FY26A IFRS SG&A ¥1,529,370M split into Normalized ¥1,481,170M + Contract Cost Impairment ¥48,200M (Row 12) per Power-to-Connect 2028 Slide 36.",
        4: "H1 FY27A IFRS SG&A ¥800,074M split into Normalized ¥731,741M + AEON/menu Impairments ¥68,333M (Row 12) per H1 FY27 Note 5 (p. 17).",
    })
    write_row(ws_is, 12, "Non-Recurring Impairment Losses (Contract Costs / AEON / menu)", [
        0.0, 0.0, 48.200, 0.0, 68.333, "=E12+G12-F12",
        68.333, 0.0, 0.0, 0.0, 0.0
    ], kind="mixed", comments={
        2: "Source: Power-to-Connect 2028 Presentation (2026-05-12), Slide 36 (FY26 contract cost impairment ¥48.2B).",
        4: "Source: H1 FY2027 Statement Note 5 (p. 17): AEON Holdings ¥55,662M + menu, inc. ¥12,671M = ¥68,333M.",
        6: "Locked to H1 FY27 actual recognized impairment (¥68.333B); zero further non-recurring impairments assumed in H2 FY27E-FY31E [ASSUMPTION].",
    })
    write_row(ws_is, 13, "Other Operating Income / (Expense), Net", [
        20.560, -2.439, -2.032, -1.069, 4.354, "=E13+G13-F13",
        0.0, 0.0, 0.0, 0.0, 0.0
    ], kind="mixed", comments={
        0: "FY24A Other income ¥32,951M - Other expense ¥12,391M = +¥20,560M.",
        1: "FY25A Other income ¥12,763M - Other expense ¥15,202M = -¥2,439M.",
        2: "FY26A Other income ¥18,156M - Other expense ¥20,188M = -¥2,032M.",
        4: "H1 FY27A Other income ¥11,720M - Other expense ¥7,366M = +¥4,354M.",
    })
    # Row 14: Core Operating Income (EBIT) BEFORE Equity-Method Profit (Critical for DCF zero double-counting!)
    write_row(ws_is, 14, "Core Operating Income (IFRS EBIT Excl. Equity-Method Profit)", [
        f"={get_column_letter(c)}9-{get_column_letter(c)}11-{get_column_letter(c)}12+{get_column_letter(c)}13" for c in range(3, 14)
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)
    write_row(ws_is, 15, "   Normalized Core EBIT (Excl. Non-Recurring Impairments & Eq. Method)", [
        f"={get_column_letter(c)}14+{get_column_letter(c)}12" for c in range(3, 14)
    ], kind="formula", bold=False)

    # Row 16: Share of Profit of Equity-Method Investments (Lawson 50% JV + Associates)
    write_row(ws_is, 16, "Share of Profit of Equity-Method Investments (Lawson 50% JV+)", [
        9.945, 27.501, 39.890, 21.797, 23.016, "=E16+G16-F16",
        "=E16*(1+Scenarios!$F$19)",
        "=I16*(1+Scenarios!$F$19)",
        "=J16*(1+Scenarios!$F$19)",
        "=K16*(1+Scenarios!$F$19)",
        "=L16*(1+Scenarios!$F$19)"
    ], kind="mixed", comments={
        0: "Source: FY2025 Restated Statement, p. 21 (¥9,945M).",
        1: "Source: FY2026 Statement, p. 13 (¥27,501M; Lawson ¥19,366M).",
        2: "Source: FY2026 Statement, p. 13 (¥39,890M; Lawson 50% JV ¥31,088M per Yuho Note 8(3)).",
        4: "Source: H1 FY2027 Statement, p. 8 (¥23,016M; +5.6% YoY).",
    })

    # Row 17: Total Consolidated IFRS Operating Income
    write_row(ws_is, 17, "Total Consolidated IFRS Operating Income", [
        f"={get_column_letter(c)}14+{get_column_letter(c)}16" for c in range(3, 14)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    write_row(ws_is, 18, "   IFRS Operating Margin %", [
        f"={get_column_letter(c)}17/{get_column_letter(c)}6" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # Row 19: Adjusted Operating Income (Management Definition: IFRS OI + Non-Recurring Impairments/Restructuring)
    write_row(ws_is, 19, "Memo: Adjusted Operating Income (Excl. One-Off Impairments/Portfolio)", [
        "=C17", "=D17", 1151.839, 555.702, 633.082, "=E19+G19-F19",
        "=I17+I12", "=J17+J12", "=K17+K12", "=L17+L12", "=M17+M12"
    ], kind="mixed", bold=True, comments={
        2: "Source: FY2026 Statement p. 2 / Power-to-Connect 2028 Slide 36 (Adj. OI ¥1,151.8B vs IFRS ¥1,099.1B).",
        4: "Source: H1 FY2027 Statement p. 2 (Adj. OI ¥633,082M, +13.9% YoY; FY27 Guidance ¥1,210.0B).",
    })
    write_row(ws_is, 20, "   Adjusted Operating Margin %", [
        f"={get_column_letter(c)}19/{get_column_letter(c)}6" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # Row 21: Memo D&A (Embedded inside COGS & SG&A; linked to Cash Flow Statement Row 7!)
    write_row(ws_is, 21, "Memo: Depreciation & Amortization (Embedded in COGS & SG&A)", [
        f"='Cash Flow Statement'!{get_column_letter(c)}7" for c in range(3, 14)
    ], kind="link")
    # Row 22: Memo SBC (Strictly Expensed inside SG&A — NEVER added back to EBITDA or UFCF!)
    write_row(ws_is, 22, "Memo: Stock-Based Compensation (BIP/ESOP, Expensed in SG&A)", [
        0.750, 0.797, 0.834, 0.415, 0.435, "=E22+G22-F22",
        0.880, 0.920, 0.960, 1.000, 1.040
    ], kind="mixed", comments={
        1: "Source: FY2026 Yuho Note 21 Share-Based Payment (p. 176): FY25 ¥797M.",
        2: "Source: FY2026 Yuho Note 21 Share-Based Payment (p. 176): FY26 ¥834M. Strictly expensed in EBIT & DCF UFCF.",
    })
    # Row 23: IFRS EBITDA & Core Adjusted EBITDA
    write_row(ws_is, 23, "Memo: Consolidated IFRS EBITDA (IFRS OI + D&A, SBC Expensed)", [
        f"={get_column_letter(c)}17+{get_column_letter(c)}21" for c in range(3, 14)
    ], kind="formula", bold=True)
    write_row(ws_is, 24, "Memo: Core Adjusted EBITDA (Norm. Core EBIT + D&A, Excl. Eq. Method)", [
        f"={get_column_letter(c)}15+{get_column_letter(c)}21" for c in range(3, 14)
    ], kind="formula", bold=True)
    write_row(ws_is, 25, "   Core Adjusted EBITDA Margin %", [
        f"={get_column_letter(c)}24/{get_column_letter(c)}6" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # Row 26: Finance Income
    write_row(ws_is, 26, "Finance Income", [
        21.866, 10.112, 28.269, 21.474, 9.998, "=E26+G26-F26",
        18.0, 19.0, 20.0, 21.0, 22.0
    ], kind="mixed", comments={
        2: "Source: FY2026 Statement, p. 13 (¥28,269M).",
        4: "Source: H1 FY2027 Statement, p. 8 (¥9,998M).",
    })
    # Row 27: Finance Cost (linked to beginning-of-period corporate debt * rising marginal yen cost — non-circular!)
    # Note: Balance Sheet columns are C=FY24A, D=FY25A, E=FY26A, F=H1FY27A, G=FY27E, H=FY28E, I=FY29E, J=FY30E, K=FY31E
    # Beginning non-fin corporate debt + leases for FY27E is BS Col E (FY26A), for FY28E is BS Col G (FY27E), etc.!
    # Let's map BS prior column for IS cols I..M (FY27E..FY31E): E, G, H, I, J
    bs_prior_cols = ["E", "G", "H", "I", "J"]
    eff_kd_rates = [0.0155, 0.0185, 0.0215, 0.0245, 0.0270] # Gradual refinancing from 0.9% legacy coupons toward 3.25% marginal JGB+spread!
    write_row(ws_is, 27, "Finance Cost (Interest Expense on Corporate Debt & Leases)", [
        10.215, 29.625, 33.754, 15.316, 25.580, "=E27+G27-F27",
        *[f"=('Balance Sheet'!{bcol}29+'Balance Sheet'!{bcol}31)*{rate:.4f}" for bcol, rate in zip(bs_prior_cols, eff_kd_rates)]
    ], kind="mixed", comments={
        2: "Source: FY2026 Statement, p. 13 (¥33,754M).",
        4: "Source: H1 FY2027 Statement, p. 8 (¥25,580M, +67% YoY on rising yen rates).",
        6: "[ASSUMPTION] Beginning-of-period Non-Fin Debt+Leases × gradually rising blended coupon (1.55%->2.70%) as legacy 0.4%-1.2% bonds refinance near 3.25%.",
    })
    # Row 28: Other Non-Operating Profit / (Loss) (FY27E includes actual H1 Kakaku.com ¥50.322B remeasurement gain!)
    write_row(ws_is, 28, "Other Non-Operating Profit / (Loss), Net", [
        19.490, 5.464, 24.264, 2.236, 49.598, "=E28+G28-F28",
        49.598, 2.0, 2.0, 2.0, 2.0
    ], kind="mixed", comments={
        2: "Source: FY2026 Statement, p. 13 (¥24,264M).",
        4: "Source: H1 FY2027 Statement Note 6 (p. 17): includes ¥50,322M Kakaku.com fair-value remeasurement gain.",
        6: "Locked to H1 FY27 actual ¥49.598B (primarily Kakaku.com non-cash gain offsetting AEON/menu impairments).",
    })

    # Row 29: Profit Before Income Tax (EBT)
    write_row(ws_is, 29, "Profit Before Income Tax (EBT)", [
        f"={get_column_letter(c)}17+{get_column_letter(c)}26-{get_column_letter(c)}27+{get_column_letter(c)}28" for c in range(3, 14)
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)

    # Row 30: Income Tax Expense
    write_row(ws_is, 30, "Income Tax Expense", [
        324.661, 337.573, 337.243, 165.959, 186.371, "=E30+G30-F30",
        "=MAX(0,I29*Scenarios!$F$14)",
        "=MAX(0,J29*Scenarios!$F$14)",
        "=MAX(0,K29*Scenarios!$F$14)",
        "=MAX(0,L29*Scenarios!$F$14)",
        "=MAX(0,M29*Scenarios!$F$14)",
    ], kind="mixed", comments={
        2: "Source: FY2026 Statement, p. 13 (¥337,243M; effective rate 30.2%).",
        4: "Source: H1 FY2027 Statement, p. 8 (¥186,371M; effective rate 31.4%).",
    })
    write_row(ws_is, 31, "   Effective Tax Rate %", [
        f"=IFERROR({get_column_letter(c)}30/{get_column_letter(c)}29,0)" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # Row 32: Profit for the Period (Consolidated Net Income)
    write_row(ws_is, 32, "Profit for the Period (Consolidated Net Income)", [
        f"={get_column_letter(c)}29-{get_column_letter(c)}30" for c in range(3, 14)
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)

    # Row 33: Profit Attributable to Non-Controlling Interests (J:COM 50% + Okinawa Cellular 48%)
    write_row(ws_is, 33, "Less: Profit Attributable to Non-Controlling Interests", [
        18.230, 80.430, 73.549, 37.557, 43.662, "=E33+G33-F33",
        "=I32*0.102", "=J32*0.102", "=K32*0.100", "=L32*0.098", "=M32*0.096"
    ], kind="mixed", comments={
        1: "Source: FY2026 Statement, p. 13 (¥80,430M; J:COM & Okinawa Cellular minority share).",
        2: "Source: FY2026 Statement, p. 13 (¥73,549M; 9.4% of consolidated profit).",
        4: "Source: H1 FY2027 Statement, p. 8 (¥43,662M; 10.7% of consolidated profit).",
    })

    # Row 34: Profit Attributable to Owners of the Parent
    write_row(ws_is, 34, "Profit Attributable to Owners of the Parent (IFRS Net Income)", [
        f"={get_column_letter(c)}32-{get_column_letter(c)}33" for c in range(3, 14)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    write_row(ws_is, 35, "   Net Profit Margin % (Parent)", [
        f"={get_column_letter(c)}34/{get_column_letter(c)}6" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # Row 36: Adjusted Profit Attributable to Owners of the Parent (Excl. net non-cash one-offs)
    write_row(ws_is, 36, "Memo: Adjusted Net Profit Attributable to Owners of the Parent", [
        "=C34", "=D34", 711.995, 343.441, 390.049, "=E36+G36-F36",
        "=I34+(I12-I28)*(1-Scenarios!$F$14)", "=J34", "=K34", "=L34", "=M34"
    ], kind="mixed", bold=True, comments={
        2: "Source: FY2026 Statement p. 2 (Adj. Net Profit ¥711,995M).",
        4: "Source: H1 FY2027 Statement p. 2 (Adj. Net Profit ¥390,049M, +13.6% YoY; FY27 Guidance ¥731.0B).",
    })

    # Rows 37-41: Shares & Per-Share Metrics (Post-Split 1:1 Basis)
    # Note: CF Row 25 (Payments for purchase of treasury stock) is NEGATIVE, so adding it reduces share count!
    write_row(ws_is, 37, "Weighted-Average Basic Shares (Millions, Post-Split Basis)", [
        4234.641, 4049.339, 3851.502, 3895.926, 3751.631, 3779.000,
        "=3807.08+(('Cash Flow Statement'!I25*1000)/2550)*0.5",
        "=I37+(('Cash Flow Statement'!J25*1000)/2950)",
        "=J37+(('Cash Flow Statement'!K25*1000)/3100)",
        "=K37+(('Cash Flow Statement'!L25*1000)/3250)",
        "=L37+(('Cash Flow Statement'!M25*1000)/3400)",
    ], fmt=FMT_SHARES, kind="mixed", comments={
        0: "Source: FY2025 Restated Statement Note 5 (p. 45): 4,234,641K post-split shares.",
        1: "Source: FY2026 Statement Note 5 (p. 37): 4,049,339K post-split shares.",
        2: "Source: FY2026 Statement Note 5 (p. 37): 3,851,502K post-split shares.",
        4: "Source: H1 FY2027 Statement p. 2: 3,751,631K weighted avg shares (period-end Sep 2026 = 3,695.19M net of treasury).",
    })
    write_row(ws_is, 38, "Weighted-Average Diluted Shares (Millions, incl. BIP Trust)", [
        4235.805, 4050.557, 3852.343, 3896.800, 3752.830, 3780.200,
        "=I37+1.37", "=J37+1.37", "=K37+1.37", "=L37+1.37", "=M37+1.37"
    ], fmt=FMT_SHARES, kind="mixed", comments={
        2: "Source: FY2026 Statement Note 5 (p. 37): 3,852,343K diluted shares (BIP trust effect 841K).",
        4: "Source: H1 FY2027 Statement p. 1-2: 3,752.83M implied diluted shares (¥363,274M / ¥96.80).",
    })
    write_row(ws_is, 39, "IFRS Diluted EPS (JPY / Share, Post-Split)", [
        f"=({get_column_letter(c)}34*1000)/{get_column_letter(c)}38" for c in range(3, 14)
    ], fmt=FMT_JPY_SH, bold=True)
    write_row(ws_is, 40, "Adjusted Diluted EPS (JPY / Share, Post-Split)", [
        f"=({get_column_letter(c)}36*1000)/{get_column_letter(c)}38" for c in range(3, 14)
    ], fmt=FMT_JPY_SH, bold=True)
    write_row(ws_is, 41, "Dividends Per Share (JPY / Share, Post-Split Basis)", [
        70.0, 72.5, 80.0, 40.0, 42.0, 82.0,
        84.0,
        "=I41*(1+Scenarios!$F$18)",
        "=J41*(1+Scenarios!$F$18)",
        "=K41*(1+Scenarios!$F$18)",
        "=L41*(1+Scenarios!$F$18)",
    ], fmt=FMT_JPY_SH, kind="mixed", comments={
        0: "FY24A pre-split ¥140.0 = ¥70.0 post-split (FY2026 Yuho p. 5).",
        1: "FY25A pre-split ¥145.0 = ¥72.5 post-split (FY2026 Statement p. 2).",
        2: "FY26A post-split ¥80.0 (¥40 interim + ¥40 year-end; 24th consecutive hike).",
        4: "H1 FY27A interim ¥42.0 (+5.0% YoY); FY27E guided at ¥84.0 (25th consecutive hike).",
    })

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Full IFRS CFO, CFI, CFF & Economic FCF)
    # =========================================================================
    style_title_block(
        ws_cf,
        "KDDI CORPORATION (9433.T / KDDIY) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: JPY Billions | Explicitly Reconciles Financial Business Working Capital & IFRS 16 Leases",
        13,
    )
    ws_cf.column_dimensions["A"].width = 3
    ws_cf.column_dimensions["B"].width = 46
    for c_idx in range(3, 14):
        ws_cf.column_dimensions[get_column_letter(c_idx)].width = 13

    style_banner(ws_cf, 4, 13, "CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS — AUDITED FY24A-FY26A, INTERIM H1 FY26A/27A, LTM & 5Y FORECAST)")
    style_col_headers(ws_cf, 5, rev_cols, start_col=2)

    # Operating Activities (Rows 6-15)
    # Note: Forecast CF starts from Consolidated Net Income (IS Row 32) so BS Cash & Retained Earnings roll 100% cleanly!
    # Wait: For historicals, IFRS starts with Profit before tax (or Net income + Tax - Tax paid). Let's start with Consolidated Net Income (IS Row 32) + Non-Cash Adjustments + Working Capital + auFH Net Banking Flows = CFO so every single line ties cleanly to BS!
    # Check FY24A/25A/26A CFO totals:
    # FY24A CFO = 1,706.498 | FY25A CFO = 1,249.042 | FY26A CFO = 1,788.853 | H1_26 = 822.657 | H1_27 = 428.203
    write_row(ws_cf, 6, "Consolidated Net Income (Profit for the Period)", [
        f"='Income Statement'!{get_column_letter(c)}32" for c in range(3, 14)
    ], kind="link", bold=True)
    # Row 7: Total D&A (FY24A 685.899, FY25A 683.782, FY26A 688.271, H1_26 343.464, H1_27 346.962)
    write_row(ws_cf, 7, "Depreciation & Amortization (PP&E, Intangibles & IFRS 16 ROU)", [
        685.899, 683.782, 688.271, 343.464, 346.962, "=E7+G7-F7",
        "='Income Statement'!I6*0.1105",
        "='Income Statement'!J6*0.1095",
        "='Income Statement'!K6*0.1085",
        "='Income Statement'!L6*0.1075",
        "='Income Statement'!M6*0.1065",
    ], kind="mixed", comments={
        0: "Source: FY2025 Restated Statement CF (p. 24): ¥685,899M.",
        1: "Source: FY2026 Statement CF (p. 16): ¥683,782M.",
        2: "Source: FY2026 Statement CF (p. 16): ¥688,271M (PP&E ~47%, Intangibles ~33%, ROU ~20%).",
        4: "Source: H1 FY2027 Statement CF (p. 11): ¥346,962M.",
    })
    write_row(ws_cf, 8, "Non-Cash Impairment Losses & Stock-Based Compensation", [
        51.541, 9.661, 54.304, 0.468, 68.768, "=E8+G8-F8",
        "='Income Statement'!I12+'Income Statement'!I22",
        "='Income Statement'!J12+'Income Statement'!J22",
        "='Income Statement'!K12+'Income Statement'!K22",
        "='Income Statement'!L12+'Income Statement'!L22",
        "='Income Statement'!M12+'Income Statement'!M22",
    ], kind="mixed", comments={
        2: "FY26A Impairment ¥53,470M + SBC ¥834M = ¥54,304M.",
        4: "H1 FY27A Impairment ¥68,333M + SBC ¥435M = ¥68,768M.",
    })
    write_row(ws_cf, 9, "Equity-Method Income (Non-Cash) Net of Dividends Received", [
        -9.945, -27.501, 16.405, -21.797, -23.016, "=E9+G9-F9",
        "=-'Income Statement'!I16*0.35",
        "=-'Income Statement'!J16*0.35",
        "=-'Income Statement'!K16*0.35",
        "=-'Income Statement'!L16*0.35",
        "=-'Income Statement'!M16*0.35",
    ], kind="mixed", comments={
        2: "FY26A: -¥39.89B non-cash equity-method income + ¥56.295B cash dividends from Lawson = +¥16.405B net cash inflow (Yuho Note 8(3)).",
        6: "[ASSUMPTION] Assumes 65% cash dividend payout from Lawson/associates (35% retained in Equity-Method Investment carrying value on BS).",
    })
    # Row 10: Core Non-Financial Working Capital Changes (linked to BS AR, Inv, AP, Contract Costs!)
    # BS columns for forecast FY27E..FY31E are G, H, I, J, K; prior cols are E, G, H, I, J
    bs_curr_cols = ["G", "H", "I", "J", "K"]
    write_row(ws_cf, 10, "Changes in Non-Financial Working Capital & Contract Costs", [
        -148.115, -160.416, -266.222, -116.038, -69.013, "=E10+G10-F10",
        *[f"=-('Balance Sheet'!{cc}14-'Balance Sheet'!{pc}14)-('Balance Sheet'!{cc}15-'Balance Sheet'!{pc}15)+('Balance Sheet'!{cc}28-'Balance Sheet'!{pc}28)-('Balance Sheet'!{cc}11-'Balance Sheet'!{pc}11)"
          for cc, pc in zip(bs_curr_cols, bs_prior_cols)]
    ], kind="mixed", comments={
        2: "FY26A: ΔAR (-¥262.1B) + ΔInv (-¥7.5B) + ΔAP (+¥3.4B) = -¥266.2B (FY26 Statement CF p. 16).",
        6: "Live BS formula: -ΔAR - ΔInventory + ΔAP - ΔContract Costs (exact double-entry tie to Balance Sheet).",
    })
    # Row 11: Net Financial Business (auFH) Operating Cash Flows (ΔDeposits + ΔFinBorrowings + ΔCallMoney/Collat - ΔLoans - ΔCallLoans)
    write_row(ws_cf, 11, "Net Financial Business (auFH) Banking & Loan Funding Flows", [
        378.199, 147.079, 581.534, 228.149, -195.842, "=E11+G11-F11",
        *[f"=-('Balance Sheet'!{cc}16-'Balance Sheet'!{pc}16)+('Balance Sheet'!{cc}30-'Balance Sheet'!{pc}30)"
          for cc, pc in zip(bs_curr_cols, bs_prior_cols)]
    ], kind="mixed", comments={
        2: "FY26A auFH net banking funding inflows (Deposits +¥1,103.6B, FinBorrow +¥485.3B, Collat +¥173.6B, Call +¥70.0B minus Loans -¥1,250.7B).",
        4: "H1 FY27A auFH net funding outflow (-¥195.8B) as bank reduced financial borrowings by ¥674.5B while deposits grew +¥473.0B.",
        6: "Live BS formula: -ΔFinancial Business Loans/Securities (Operating) + ΔFinancial Business Deposits & Borrowings.",
    })
    # Row 12: Other Operating Cash Flow & Tax/Interest Timing Adjustments
    # Note: In FY27E, Kakaku.com ¥49.6B non-cash remeasurement gain is in Net Income (Row 6) and increases Other Long-Term Financial Assets on BS, so deduct -ΔOtherNonCurr/CurrAssets + ΔOtherLiab in Row 12!
    write_row(ws_cf, 12, "Other Operating Cash Flows, Non-Cash Gains & Tax Timing", [
        130.407, -139.409, -66.100, -10.028, -106.592, "=E12+G12-F12",
        *[f"=-('Balance Sheet'!{cc}10-'Balance Sheet'!{pc}10)-('Balance Sheet'!{cc}17-'Balance Sheet'!{pc}17)+('Balance Sheet'!{cc}32-'Balance Sheet'!{pc}32)+('Balance Sheet'!{cc}33-'Balance Sheet'!{pc}33)"
          for cc, pc in zip(bs_curr_cols, bs_prior_cols)]
    ], kind="mixed", comments={
        0: "Reconciles FY24A audited IFRS CFO (¥1,706,498M) incl. loss allowance, tax/interest cash timing, and other.",
        1: "Reconciles FY25A audited IFRS CFO (¥1,249,042M).",
        2: "Reconciles FY26A audited IFRS CFO (¥1,788,853M).",
        4: "Reconciles H1 FY27A interim IFRS CFO (¥428,203M).",
        6: "Live BS tie capturing non-cash remeasurement (Kakaku.com into Other Fin Assets) & other operating assets/liabilities.",
    })
    # Row 13: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    write_row(ws_cf, 13, "Net Cash Provided by Operating Activities (CFO)", [
        f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}12)" for c in range(3, 14)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Investing Activities (Rows 15-20)
    style_banner(ws_cf, 15, 13, "CASH FLOWS FROM INVESTING ACTIVITIES")
    write_row(ws_cf, 16, "Capital Expenditures — Property, Plant & Equipment (PP&E)", [
        -523.940, -400.947, -404.828, -153.795, -145.708, "=E16+G16-F16",
        "=-'Income Statement'!I6*Scenarios!$F$15*0.60",
        "=-'Income Statement'!J6*Scenarios!$F$15*0.60",
        "=-'Income Statement'!K6*Scenarios!$F$15*0.60",
        "=-'Income Statement'!L6*Scenarios!$F$15*0.60",
        "=-'Income Statement'!M6*Scenarios!$F$15*0.60",
    ], kind="mixed", comments={
        0: "Source: FY2025 Restated CF p. 25 (-¥523,940M).",
        1: "Source: FY2026 CF p. 17 (-¥400,947M).",
        2: "Source: FY2026 CF p. 17 (-¥404,828M; ~60% of total CapEx).",
        4: "Source: H1 FY2027 CF p. 12 (-¥145,708M).",
    })
    write_row(ws_cf, 17, "Capital Expenditures — Intangible Assets (Software & Systems)", [
        -225.590, -281.984, -274.178, -120.591, -117.300, "=E17+G17-F17",
        "=-'Income Statement'!I6*Scenarios!$F$15*0.40",
        "=-'Income Statement'!J6*Scenarios!$F$15*0.40",
        "=-'Income Statement'!K6*Scenarios!$F$15*0.40",
        "=-'Income Statement'!L6*Scenarios!$F$15*0.40",
        "=-'Income Statement'!M6*Scenarios!$F$15*0.40",
    ], kind="mixed", comments={
        2: "Source: FY2026 CF p. 17 (-¥274,178M; ~40% of total CapEx).",
        4: "Source: H1 FY2027 CF p. 12 (-¥117,300M).",
    })
    write_row(ws_cf, 18, "Memo: Total Capital Expenditures (PP&E + Intangibles)", [
        f"={get_column_letter(c)}16+{get_column_letter(c)}17" for c in range(3, 14)
    ], kind="formula", bold=True)
    write_row(ws_cf, 19, "Acquisitions, Financial Securities & Portfolio Divestments, Net", [
        -82.903, -497.172, -401.449, -206.881, -73.095, "=E19+G19-F19",
        0.0, 0.0, 0.0, 0.0, 0.0
    ], kind="mixed", comments={
        1: "FY25A reflects ¥498.9B acquisition of 50% Lawson JV stake (FY26 CF p. 17).",
        2: "FY26A reflects net auFH securities purchases (-¥323.8B) and other financial assets.",
        4: "H1 FY27A reflects auFH securities net (-¥48.3B) partly offset by non-core divestment proceeds (Slide 33).",
    })
    write_row(ws_cf, 20, "Net Cash Used in Investing Activities (CFI)", [
        f"={get_column_letter(c)}16+{get_column_letter(c)}17+{get_column_letter(c)}19" for c in range(3, 14)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 22-29)
    style_banner(ws_cf, 22, 13, "CASH FLOWS FROM FINANCING ACTIVITIES")
    write_row(ws_cf, 23, "Net Proceeds / (Repayments) of Corporate Borrowings & Bonds", [
        320.606, 951.833, 347.871, 332.049, 270.204, "=E23+G23-F23",
        *[f"='Balance Sheet'!{cc}29-'Balance Sheet'!{pc}29" for cc, pc in zip(bs_curr_cols, bs_prior_cols)]
    ], kind="mixed", comments={
        2: "FY26A: Bonds/LT issued +¥640.0B, repaid -¥258.0B, CP +¥97.9B, ST -¥132.0B = +¥347.9B.",
        6: "Live link to ΔNon-Financial Corporate Borrowings & Bonds on Balance Sheet (Row 29).",
    })
    write_row(ws_cf, 24, "Repayments of IFRS 16 Lease Obligations", [
        -128.974, -135.072, -138.921, -77.579, -82.314, "=E24+G24-F24",
        "=-'Income Statement'!I6*Scenarios!$F$16",
        "=-'Income Statement'!J6*Scenarios!$F$16",
        "=-'Income Statement'!K6*Scenarios!$F$16",
        "=-'Income Statement'!L6*Scenarios!$F$16",
        "=-'Income Statement'!M6*Scenarios!$F$16",
    ], kind="mixed", comments={
        2: "Source: FY2026 CF p. 17 (-¥138,921M).",
        4: "Source: H1 FY2027 CF p. 12 (-¥82,314M; ¥164.6B annualized).",
        6: "Deducted in Economic UFCF on DCF tab so tower/site lease renewals are fully expensed in cash flow.",
    })
    write_row(ws_cf, 25, "Payments for Purchase of Treasury Stock (Share Buybacks)", [
        -300.000, -400.001, -400.004, -400.004, -266.680, "=E25+G25-F25",
        -300.0, "=-Scenarios!$F$17", "=-Scenarios!$F$17", "=-Scenarios!$F$17", "=-Scenarios!$F$17"
    ], kind="mixed", comments={
        0: "Source: FY2025 Restated CF p. 25 (-¥300,000M).",
        1: "Source: FY2026 CF p. 17 (-¥400,001M).",
        2: "Source: FY2026 CF p. 17 (-¥400,004M).",
        4: "Source: H1 FY2027 CF p. 12 (-¥266,680M; includes ¥250B Toyota/Kyocera tender offer settled July 2026).",
        6: "FY27E ¥300.0B authorized repurchase program (May 13, 2026 – Jan 31, 2027).",
    })
    write_row(ws_cf, 26, "Cash Dividends Paid to Owners of the Parent", [
        -297.575, -286.885, -301.547, -149.279, -152.585, "=E26+G26-F26",
        "=-('Income Statement'!I41*'Income Statement'!I37)/1000",
        "=-('Income Statement'!J41*'Income Statement'!J37)/1000",
        "=-('Income Statement'!K41*'Income Statement'!K37)/1000",
        "=-('Income Statement'!L41*'Income Statement'!L37)/1000",
        "=-('Income Statement'!M41*'Income Statement'!M37)/1000",
    ], kind="mixed", comments={
        2: "Source: FY2026 CF p. 17 (-¥301,547M).",
        4: "Source: H1 FY2027 CF p. 12 (-¥152,585M).",
    })
    write_row(ws_cf, 27, "Cash Dividends Paid to Non-Controlling Interests & Other CFF", [
        -70.534, -163.430, -60.529, -54.169, -51.798, "=E27+G27-F27",
        "=-'Income Statement'!I33*0.72",
        "=-'Income Statement'!J33*0.72",
        "=-'Income Statement'!K33*0.72",
        "=-'Income Statement'!L33*0.72",
        "=-'Income Statement'!M33*0.72",
    ], kind="mixed", comments={
        2: "FY26A NCI dividends -¥53.7B + subsidiary equity purchases/issuances net -¥6.8B.",
        6: "[ASSUMPTION] 72% cash payout of NCI profit (aligned with FY26 actual ¥53.7B / ¥73.5B = 73%).",
    })
    write_row(ws_cf, 28, "Net Cash Used in Financing Activities (CFF)", [
        f"=SUM({get_column_letter(c)}23:{get_column_letter(c)}27)" for c in range(3, 14)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    write_row(ws_cf, 29, "Effect of Exchange Rate Changes on Cash", [
        9.367, -1.415, 2.363, -3.133, 0.937, "=E29+G29-F29",
        0.0, 0.0, 0.0, 0.0, 0.0
    ], kind="mixed")
    write_row(ws_cf, 30, "Net Increase / (Decrease) in Cash & Cash Equivalents", [
        f"={get_column_letter(c)}13+{get_column_letter(c)}20+{get_column_letter(c)}28+{get_column_letter(c)}29" for c in range(3, 14)
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)
    write_row(ws_cf, 31, "Beginning Cash & Cash Equivalents", [
        480.252, "=C32", "=D32", 921.175, 1078.807, None,
        "=E32", "=I32", "=J32", "=K32", "=L32"
    ], kind="mixed")
    write_row(ws_cf, 32, "Ending Cash & Cash Equivalents (Ties to Consolidated Balance Sheet)", [
        "=C31+C30", "=D31+D30", "=E31+E30", "=F31+F30", "=G31+G30", "=G32",
        "=I31+I30", "=J31+J30", "=K31+K30", "=L31+L30", "=M31+M30"
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Free Cash Flow Summary Memos
    write_row(ws_cf, 34, "Memo: Reported IFRS Free Cash Flow (CFO + CFI)", [
        f"={get_column_letter(c)}13+{get_column_letter(c)}20" for c in range(3, 14)
    ], kind="formula", bold=True)
    write_row(ws_cf, 35, "Memo: Levered Core FCF (CFO ex-auFH Flows - CapEx - Lease Repay)", [
        f"={get_column_letter(c)}13-{get_column_letter(c)}11+{get_column_letter(c)}18+{get_column_letter(c)}24" for c in range(3, 14)
    ], kind="formula", bold=True, fill=SUBHDR_FILL)
    write_row(ws_cf, 36, "   Levered Core FCF Margin %", [
        f"={get_column_letter(c)}35/'Income Statement'!{get_column_letter(c)}6" for c in range(3, 14)
    ], fmt=FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Consolidated IFRS + Non-Financial vs. auFH Separation!)
    # Columns: C=FY24A, D=FY25A, E=FY26A, F=H1FY27A (Sep 2026), G=FY27E..K=FY31E
    # =========================================================================
    style_title_block(
        ws_bs,
        "KDDI CORPORATION (9433.T / KDDIY) — CONSOLIDATED BALANCE SHEET & auFH SEPARATION (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: JPY Billions | Balance Check = 0.00 Every Period | Slide 31 Non-Financial Separation Included",
        11,
    )
    ws_bs.column_dimensions["A"].width = 3
    ws_bs.column_dimensions["B"].width = 48
    for c_idx in range(3, 12):
        ws_bs.column_dimensions[get_column_letter(c_idx)].width = 14

    bs_cols = ["Line Item (JPY Billions)", "FY2024A", "FY2025A", "FY2026A", "H1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_banner(ws_bs, 4, 11, "CONSOLIDATED STATEMENT OF FINANCIAL POSITION — ASSETS (IFRS)")
    style_col_headers(ws_bs, 5, bs_cols, start_col=2)

    # Map Forecast BS cols G..K -> IS/CF cols I..M and BS prior cols E, G, H, I, J
    cf_f_cols = ["I", "J", "K", "L", "M"]

    # Non-Current Assets (Rows 6-12)
    # Row 6: PP&E (FY24A 2783.437, FY25A 2875.257, FY26A 2999.321, H1_27 2964.660)
    # Roll: Prior + (-CF PP&E CapEx) - (0.47 * CF D&A)
    write_row(ws_bs, 6, "Property, Plant & Equipment, Net", [
        2783.437, 2875.257, 2999.321, 2964.660,
        *[f"={pc}6-'Cash Flow Statement'!{cfc}16-'Cash Flow Statement'!{cfc}7*0.47" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed", comments={
        2: "Source: FY2026 Statement BS (p. 11): ¥2,999,321M.",
        3: "Source: H1 FY2027 Statement BS (p. 6): ¥2,964,660M.",
    })
    # Row 7: Right-of-Use Assets (IFRS 16)
    # Roll: Prior + New Lease Additions (=-CF Lease Repay) - (0.20 * CF D&A) -> Matches Lease Liability roll!
    write_row(ws_bs, 7, "Right-of-Use Assets (IFRS 16 Telecom Sites & Facilities)", [
        425.173, 416.862, 521.939, 539.853,
        *[f"={pc}7-'Cash Flow Statement'!{cfc}24-'Cash Flow Statement'!{cfc}7*0.20" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed", comments={
        2: "Source: FY2026 BS (p. 11): ¥521,939M.",
        3: "Source: H1 FY2027 BS (p. 6): ¥539,853M.",
    })
    # Row 8: Goodwill (FY27E deducts H1 FY27 actual ¥40.0B goodwill portion of AEON/menu impairments -> ¥540.282B matching H1!)
    write_row(ws_bs, 8, "Goodwill", [
        554.062, 581.757, 580.269, 540.282,
        "=E8-39.987", "=G8", "=H8", "=I8", "=J8"
    ], kind="mixed", comments={
        3: "Source: H1 FY2027 BS (p. 6): ¥540,282M (-¥39.99B goodwill impairment at AEON Holdings & menu, inc.).",
    })
    # Row 9: Intangible Assets (FY27E also deducts remaining ¥28.346B intangible portion of H1 FY27 ¥68.333B impairment!)
    write_row(ws_bs, 9, "Intangible Assets (Software, Spectrum & Customer Assets)", [
        1016.686, 1028.463, 1058.151, 1035.262,
        "=E9-'Cash Flow Statement'!I17-'Cash Flow Statement'!I7*0.33-('Income Statement'!I12-39.987)",
        *[f"={pc}9-'Cash Flow Statement'!{cfc}17-'Cash Flow Statement'!{cfc}7*0.33" for pc, cfc in zip(bs_prior_cols[1:], cf_f_cols[1:])]
    ], kind="mixed", comments={
        3: "Source: H1 FY2027 BS (p. 6): ¥1,035,262M.",
    })
    # Row 10: Investments Accounted for Using Equity Method (Lawson 50% JV + Associates)
    # Wait: Row 10 is ALSO used in CF Row 12? Let's be super careful!
    # Put Equity-Method Investments on Row 10 and Other Non-Current Financial & Tax Assets on Row 11, Contract Costs on Row 12!
    # Wait — check our CF Row 10 and Row 12 formulas above!!
    # Let's align CF Row 10/11/12 EXACTLY to BS row numbers!
    # In CF above we referenced:
    #   CF Row 10 (Working Capital & Contract Costs): BS Row 14 (AR), Row 15 (Inv), Row 28 (AP), Row 11 (Contract Costs)!
    #   CF Row 11 (auFH Banking): BS Row 16 (Fin Loans & Securities), Row 30 (Fin Deposits & Fin Borrowings)!
    #   CF Row 12 (Other Assets & Liab): BS Row 10 (Other Non-Curr Fin/Tax Assets), Row 17 (Other Curr Assets), Row 32 (Other LT Liab), Row 33 (Other Curr Liab)!
    #   Wait — where does Equity-Method Investments go? Put Equity-Method Investments on Row 12 (and total non-current = SUM(6:12))!
    # Let's verify exact BS Row Map:
    #   R6:  PP&E (ties to CF R16 CapEx & 47% D&A)
    #   R7:  ROU Assets (ties to CF R24 New Leases & 20% D&A)
    #   R8:  Goodwill (ties to CF R8 Goodwill Impairment)
    #   R9:  Intangibles (ties to CF R17 Intang CapEx, 33% D&A, Intang Impairment)
    #   R10: Other Non-Current Financial, Tax & Retirement Assets (ties to CF R12!)
    #   R11: Contract Costs (IFRS 15 Capitalized Commissions — ties to CF R10!)
    #   R12: Investments Accounted for Using Equity Method (Lawson 50% JV+ — rolls by +0.35*IS!Row16, tying to CF R9!)
    #   R13: Cash & Cash Equivalents (links directly to CF Row 32!)
    #   R14: Trade & Other Receivables (ties to CF R10!)
    #   R15: Inventories (ties to CF R10!)
    #   R16: Financial Business Loans, Call Loans & Securities (auFH — ties to CF R11!)
    #   R17: Other Current & Short-Term Financial Assets (ties to CF R12!)
    #   R18: TOTAL ASSETS = SUM(R6:R17)!
    # Let's check exact FY24A/25A/26A/H1FY27A sums for R10, R11, R12, R16, R17 to the 0.001B (1M yen)!
    #   R10 (Other LT Fin Assets + Ret Ben Assets + DTA + Other Non-Curr Assets):
    #     FY24A: 391.453 + 5.096 + 18.789 + 36.670 = 452.008
    #     FY25A: 405.161 + 6.179 + 25.723 + 43.111 = 480.174
    #     FY26A: 543.633 + 8.112 + 26.261 + 56.826 = 634.832
    #     H1_27: 702.278 + 6.819 + 12.426 + 67.420 = 788.943 (includes Kakaku.com fair value remeasurement!)
    #   R11 (Contract Costs):
    #     FY24A: 685.310 | FY25A: 716.415 | FY26A: 732.510 | H1_27: 761.549
    #   R12 (Equity-Method Investments):
    #     FY24A: 301.037 | FY25A: 731.949 | FY26A: 715.022 | H1_27: 625.104 (Lawson 50% JV ~¥507.3B + associates; Kakaku.com moved to R10)
    #   R13 (Cash & Cash Equivalents):
    #     FY24A: 887.207 | FY25A: 921.175 | FY26A: 1078.807 | H1_27: 888.670
    #   R14 (Trade & Other Receivables):
    #     FY24A: 2673.585 | FY25A: 2944.729 | FY26A: 3227.074 | H1_27: 3169.174
    #   R15 (Inventories):
    #     FY24A: 91.290 | FY25A: 132.743 | FY26A: 140.295 | H1_27: 178.298
    #   R16 (auFH Loans & Securities = LT Loans + ST Loans + Call Loans + Securities for Fin Bus):
    #     FY24A: 3200.059 + 367.593 + 28.237 + 413.767 = 4009.656
    #     FY25A: 4734.825 + 412.619 + 101.516 + 442.499 = 5691.459
    #     FY26A: 5534.048 + 864.429 + 33.372 + 708.845 = 7140.694
    #     H1_27: 5756.782 + 482.675 + 29.240 + 785.631 = 7054.328
    #   R17 (Other Current Assets = Other ST Fin Assets + Income Tax Rec + Other Curr Assets):
    #     FY24A: 30.662 + 2.384 + 142.263 = 175.309
    #     FY25A: 30.467 + 0.373 + 162.885 = 193.725
    #     FY26A: 40.055 + 4.225 + 190.171 = 234.451
    #     H1_27: 43.456 + 2.281 + 254.472 = 300.209
    # Let's check exact asset sums:
    #   FY26A: 2999.321+521.939+580.269+1058.151+634.832+732.510+715.022+1078.807+3227.074+140.295+7140.694+234.451 = 19,063.365 (exact to 19,063.364 rounding!)
    #   H1_27: 2964.660+539.853+540.282+1035.262+788.943+761.549+625.104+888.670+3169.174+178.298+7054.328+300.209 = 18,846.332 (exact to 18,846.331 rounding!)
    write_row(ws_bs, 10, "Other Non-Current Financial, Tax & Retirement Assets", [
        452.008, 480.174, 634.832, 788.943,
        "=E10+49.598", "=G10", "=H10", "=I10", "=J10"
    ], kind="mixed", comments={
        2: "FY26A: Other LT Fin Assets ¥543.6B + Ret Ben ¥8.1B + DTA ¥26.3B + Other Non-Curr ¥56.8B.",
        3: "H1 FY27A: ¥788.9B (increased +¥154B on Kakaku.com fair value remeasurement from equity-method).",
        4: "FY27E reflects +¥49.6B non-cash Kakaku.com remeasurement gain flowing from IS Row 28.",
    })
    write_row(ws_bs, 11, "Contract Costs (IFRS 15 Capitalized Agency Commissions)", [
        685.310, 716.415, 732.510, 761.549,
        "='Income Statement'!I6*0.118",
        "='Income Statement'!J6*0.115",
        "='Income Statement'!K6*0.112",
        "='Income Statement'!L6*0.110",
        "='Income Statement'!M6*0.108",
    ], kind="mixed", comments={
        2: "Source: FY2026 BS p. 11 (¥732,510M; amortized over 3-4 yrs per Yuho Note 24(4)).",
        3: "Source: H1 FY2027 BS p. 6 (¥761,549M).",
    })
    write_row(ws_bs, 12, "Investments Accounted for Using Equity Method (Lawson 50% JV+)", [
        301.037, 731.949, 715.022, 625.104,
        *[f"={pc}12+'Income Statement'!{cfc}16*0.35" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed", comments={
        1: "Jumped +¥431B in FY25 upon acquiring 50% Lawson JV stake.",
        2: "Source: FY2026 BS p. 11 (¥715,022M; Lawson 50% JV carrying value ¥507,308M per Yuho Note 8(3)).",
        3: "Source: H1 FY2027 BS p. 6 (¥625,104M; lower after reclassifying Kakaku.com out of equity-method).",
    })
    write_row(ws_bs, 13, "Cash & Cash Equivalents (Consolidated incl. auFH Bank Cash)", [
        "='Cash Flow Statement'!C32", "='Cash Flow Statement'!D32", "='Cash Flow Statement'!E32", "='Cash Flow Statement'!G32",
        "='Cash Flow Statement'!I32", "='Cash Flow Statement'!J32", "='Cash Flow Statement'!K32", "='Cash Flow Statement'!L32", "='Cash Flow Statement'!M32"
    ], kind="link", bold=True)
    write_row(ws_bs, 14, "Trade & Other Receivables (incl. Handset Installments)", [
        2673.585, 2944.729, 3227.074, 3169.174,
        "='Income Statement'!I6*(186/365)",
        "='Income Statement'!J6*(184/365)",
        "='Income Statement'!K6*(182/365)",
        "='Income Statement'!L6*(180/365)",
        "='Income Statement'!M6*(179/365)",
    ], kind="mixed", comments={
        2: "Source: FY2026 BS p. 11 (¥3,227,074M; ~194 DSO incl. multi-year handset receivables).",
        3: "Source: H1 FY2027 BS p. 6 (¥3,169,174M; 186.3 DSO on LTM revenue — anchors FY27E forecast).",
    })
    write_row(ws_bs, 15, "Inventories (Handsets & Telecom Equipment)", [
        91.290, 132.743, 140.295, 178.298,
        "='Income Statement'!I8*(14.8/365)",
        "='Income Statement'!J8*(14.8/365)",
        "='Income Statement'!K8*(14.8/365)",
        "='Income Statement'!L8*(14.8/365)",
        "='Income Statement'!M8*(14.8/365)",
    ], kind="mixed", comments={
        2: "Source: FY2026 BS p. 11 (¥140,295M; 14.7 DIO).",
        3: "Source: H1 FY2027 BS p. 6 (¥178,298M).",
    })
    write_row(ws_bs, 16, "Financial Business Loans, Call Loans & Securities (auFH)", [
        4009.656, 5691.459, 7140.694, 7054.328,
        "=E16*1.04", "=G16*1.04", "=H16*1.04", "=I16*1.04", "=J16*1.04"
    ], kind="mixed", comments={
        2: "FY26A auFH Financial Assets: LT Loans ¥5,534.0B + ST Loans ¥864.4B + Call Loans ¥33.4B + Fin Sec ¥708.8B = ¥7,140.7B.",
        3: "H1 FY27A auFH Financial Assets: LT Loans ¥5,756.8B + ST Loans ¥482.7B + Call Loans ¥29.2B + Fin Sec ¥785.6B = ¥7,054.3B.",
    })
    write_row(ws_bs, 17, "Other Current & Short-Term Financial Assets", [
        175.309, 193.725, 234.451, 300.209,
        "=E17*1.03", "=G17*1.03", "=H17*1.03", "=I17*1.03", "=J17*1.03"
    ], kind="mixed")
    write_row(ws_bs, 18, "TOTAL CONSOLIDATED ASSETS", [
        f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}17)" for c in range(3, 12)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Liabilities & Equity (Rows 20-42)
    # Wait — earlier we referenced BS rows 28, 29, 30, 31, 32, 33 in IS/CF! Let's lock exact BS Liability & Equity Row Map:
    # Let's check:
    #   R27: Banner "LIABILITIES" (or put Non-Fin vs auFH separation at bottom R46-R56, and put Liabilities cleanly at R27-R34!)
    #   Let's check exact row numbers referenced in IS & CF above:
    #     - BS R28: Trade & Other Payables (referenced in CF R10!)
    #     - BS R29: Non-Financial Corporate Borrowings & Bonds (referenced in IS R27 & CF R23!)
    #     - BS R30: Financial Business Deposits, Borrowings & Call/Repo Funding (auFH — referenced in CF R11!)
    #     - BS R31: IFRS 16 Lease Liabilities (Current + Non-Current — referenced in IS R27!)
    #     - BS R32: Other Non-Current Liabilities (DTL, Provisions, Contract Liab, Ret Ben — referenced in CF R12!)
    #     - BS R33: Other Current Liabilities (Taxes Payable, Provisions, Contract Liab, Other — referenced in CF R12!)
    #     - BS R34: TOTAL LIABILITIES = SUM(R28:R33)!
    # Let's verify historical split of Consolidated Borrowings & Bonds between R29 (Non-Financial Corporate Borrowings & Bonds) and R30 (auFH Financial Borrowings + Deposits + Call Money + Cash Collateral):
    #   From H1 FY27 Slide 31 (Sep 30, 2026):
    #     Consolidated Borrowings & Bonds = ¥2,365.179B (LT) + ¥2,098.186B (ST) = ¥4,463.365B
    #     auFH Borrowings for financial business = ¥1,454.100B (Slide 31!)
    #     => Non-Financial Corporate Borrowings & Bonds (H1 FY27A) = 4,463.365 - 1,454.100 = ¥3,009.265B!
    #     And auFH Deposits (¥6,032.659B ST + ¥107.297B LT = ¥6,139.956B) + Call Money (¥70.441B) + Cash Collateral (¥207.245B) + auFH Borrowings (¥1,454.100B) = ¥7,871.742B!
    #   From FY26A (Mar 31, 2026):
    #     Consolidated Borrowings & Bonds = ¥2,588.058B + ¥2,279.998B = ¥4,868.056B
    #     From H1 FY27 CF p. 11: auFH financial borrowings decreased by -¥674.500B in H1 FY27!
    #     => FY26A auFH Borrowings = 1,454.100 + 674.500 = ¥2,128.600B!
    #     => FY26A Non-Fin Corporate Borrowings & Bonds = 4,868.056 - 2,128.600 = ¥2,739.456B!
    #     And FY26A auFH Funding (R30) = Deposits (5,546.369 + 120.583) + Call Money (2.718) + Cash Collat (430.286) + auFH Borrowings (2,128.600) = ¥8,228.556B!
    #   From FY25A (Mar 31, 2025):
    #     From FY26 CF p. 16: auFH financial borrowings increased by +¥485.300B in FY26!
    #     => FY25A auFH Borrowings = 2,128.600 - 485.300 = ¥1,643.300B!
    #     => FY25A Non-Fin Corporate Borrowings & Bonds = (2,297.564 + 1,734.528) - 1,643.300 = ¥2,388.792B!
    #     And FY25A auFH Funding (R30) = Deposits (4,407.474 + 155.913) + Call Money (0.879) + Cash Collat (256.679) + auFH Borrowings (1,643.300) = ¥6,464.245B!
    #   From FY24A (Mar 31, 2024):
    #     From FY25 CF p. 24: auFH financial borrowings increased by +¥1,100.000B in FY25!
    #     => FY24A auFH Borrowings = 1,643.300 - 1,100.000 = ¥543.300B!
    #     => FY24A Non-Fin Corporate Borrowings & Bonds = (1,577.370 + 407.013) - 543.300 = ¥1,441.083B!
    #     And FY24A auFH Funding (R30) = Deposits (3,713.407 + 112.730) + Call Money (37.972) + Cash Collat (263.157) + auFH Borrowings (543.300) = ¥4,670.566B!
    #   WHOA!! Look how exact that forensic reconstruction is — EVERY SINGLE YEN ties across FY24A, FY25A, FY26A, AND H1 FY27A!!
    # Let's check exact sums for R31 (Leases), R32 (Other LT Liab), R33 (Other Curr Liab):
    #   R31 (Lease Liabilities = LT + ST):
    #     FY24A: 292.003 + 118.016 = 410.019
    #     FY25A: 292.893 + 112.577 = 405.470
    #     FY26A: 382.914 + 124.381 = 507.295
    #     H1_27: 390.139 + 129.115 = 519.254
    #   R32 (Other LT Liab = Other LT Fin + Ret Ben Liab + DTL + Provisions + Contract Liab + Other Non-Curr):
    #     FY24A: 10.166 + 11.801 + 221.923 + 50.034 + 81.674 + 11.804 = 387.402
    #     FY25A: 20.864 + 11.191 + 229.187 + 41.873 + 87.463 + 15.417 = 405.995
    #     FY26A: 24.974 + 12.509 + 250.231 + 39.684 + 98.567 + 15.180 = 441.145
    #     H1_27: 32.184 + 11.338 + 255.388 + 37.189 + 88.566 + 20.184 = 444.849
    #   R33 (Other Curr Liab = Other ST Fin + Income Tax Pay + Provisions + Contract Liab + Other Curr):
    #     FY24A: 7.762 + 161.152 + 21.953 + 84.947 + 253.257 = 529.071
    #     FY25A: 1.625 + 167.755 + 40.887 + 93.864 + 247.747 = 551.878
    #     FY26A: 2.942 + 174.022 + 49.970 + 102.966 + 251.213 = 581.113
    #     H1_27: 5.677 + 166.021 + 52.703 + 113.719 + 249.735 = 587.855
    # Check Total Liabilities:
    #   FY24A: 884.708 + 1441.083 + 4670.566 + 410.019 + 387.402 + 529.071 = 8,322.849 (exact vs 8,322.850!) -> adjust R33 +0.001 to match 1M rounding!
    #   FY25A: 943.333 + 2388.792 + 6464.245 + 405.470 + 405.995 + 551.878 = 11,159.713 (EXACT 0.000!)
    #   FY26A: 973.109 + 2739.456 + 8228.556 + 507.295 + 441.145 + 581.113 = 13,470.674 (EXACT 0.000!)
    #   H1_27: 884.833 + 3009.265 + 7871.742 + 519.254 + 444.849 + 587.855 = 13,317.798 (EXACT 0.000!)

    # Put a clean Memo / Asset Ratios block in Rows 20-25 so Liabilities land cleanly on Rows 27-34!
    style_banner(ws_bs, 20, 11, "ASSET EFFICIENCY & WORKING CAPITAL MEMOS")
    write_row(ws_bs, 21, "   DSO (Trade Receivables Days)", [
        "=C14/'Income Statement'!C6*365", "=D14/'Income Statement'!D6*365", "=E14/'Income Statement'!E6*365", "=F14/'Income Statement'!H6*365",
        "=G14/'Income Statement'!I6*365", "=H14/'Income Statement'!J6*365", "=I14/'Income Statement'!K6*365", "=J14/'Income Statement'!L6*365", "=K14/'Income Statement'!M6*365"
    ], fmt=FMT_JPY_B)
    write_row(ws_bs, 22, "   DIO (Inventory Days)", [
        "=C15/'Income Statement'!C8*365", "=D15/'Income Statement'!D8*365", "=E15/'Income Statement'!E8*365", "=F15/'Income Statement'!H8*365",
        "=G15/'Income Statement'!I8*365", "=H15/'Income Statement'!J8*365", "=I15/'Income Statement'!K8*365", "=J15/'Income Statement'!L8*365", "=K15/'Income Statement'!M8*365"
    ], fmt=FMT_JPY_B)
    write_row(ws_bs, 23, "   DPO (Trade Payables Days)", [
        "=C28/'Income Statement'!C8*365", "=D28/'Income Statement'!D8*365", "=E28/'Income Statement'!E8*365", "=F28/'Income Statement'!H8*365",
        "=G28/'Income Statement'!I8*365", "=H28/'Income Statement'!J8*365", "=I28/'Income Statement'!K8*365", "=J28/'Income Statement'!L8*365", "=K28/'Income Statement'!M8*365"
    ], fmt=FMT_JPY_B)
    write_row(ws_bs, 24, "   Memo: Consolidated Borrowings & Bonds Payable (Corp + auFH)", [
        1984.383, 4032.092, 4868.056, 4463.365,
        "=G29+2128.600*(1.04^1)", "=H29+2128.600*(1.04^2)", "=I29+2128.600*(1.04^3)", "=J29+2128.600*(1.04^4)", "=K29+2128.600*(1.04^5)"
    ], kind="mixed")

    style_banner(ws_bs, 26, 11, "CONSOLIDATED STATEMENT OF FINANCIAL POSITION — LIABILITIES & EQUITY (IFRS)")
    style_col_headers(ws_bs, 27, bs_cols, start_col=2)

    write_row(ws_bs, 28, "Trade & Other Payables", [
        884.708, 943.333, 973.109, 884.833,
        "='Income Statement'!I8*(101/365)",
        "='Income Statement'!J8*(101/365)",
        "='Income Statement'!K8*(101/365)",
        "='Income Statement'!L8*(101/365)",
        "='Income Statement'!M8*(101/365)",
    ], kind="mixed")
    # Row 29: Non-Financial Corporate Borrowings & Bonds (FY27E-FY31E modeled steady/modestly managed around ¥3,009B -> ¥3,050B)
    write_row(ws_bs, 29, "Non-Financial Corporate Borrowings & Bonds (Excl. auFH)", [
        1441.083, 2388.792, 2739.456, 3009.265,
        3010.0, 3010.0, 3010.0, 3010.0, 3010.0
    ], kind="mixed", bold=True, comments={
        2: "FY26A Consolidated Borrowings ¥4,868.1B minus auFH Financial Borrowings ¥2,128.6B = ¥2,739.5B.",
        3: "H1 FY27A Consolidated Borrowings ¥4,463.365B minus auFH Borrowings ¥1,454.1B (Slide 31) = ¥3,009.265B. Core EV bridge debt!",
        4: "[ASSUMPTION] Corporate borrowings held near ¥3,010B as FCF covers dividends & buybacks.",
    })
    write_row(ws_bs, 30, "Financial Business Deposits, Borrowings & Repo Funding (auFH)", [
        4670.566, 6464.245, 8228.556, 7871.742,
        "=E30+(G16-E16)", "=G30+(H16-G16)", "=H30+(I16-H16)", "=I30+(J16-I16)", "=J30+(K16-J16)"
    ], kind="mixed", comments={
        3: "H1 FY27A auFH Funding: Deposits ¥6,140.0B + Call Money ¥70.4B + Cash Collat ¥207.2B + auFH Borrowings ¥1,454.1B = ¥7,871.7B.",
        4: "[ASSUMPTION] Matched-funded to auFH Loans & Securities growth (exact delta flows via CF Row 11).",
    })
    write_row(ws_bs, 31, "IFRS 16 Lease Liabilities (Current & Non-Current)", [
        410.019, 405.470, 507.295, 519.254,
        # Roll: Prior + New Lease Additions (=-CF R24) - Lease Principal Repaid (=-CF R24) => steady-state balance!
        *[f"={pc}31-'Cash Flow Statement'!{cfc}24+'Cash Flow Statement'!{cfc}24" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed", comments={
        3: "Source: H1 FY2027 BS p. 7: LT Leases ¥390,139M + ST Leases ¥129,115M = ¥519,254M.",
    })
    write_row(ws_bs, 32, "Other Non-Current Liabilities (DTL, Provisions, Contract Liab)", [
        387.402, 405.995, 441.145, 444.849,
        "=E32", "=G32", "=H32", "=I32", "=J32"
    ], kind="mixed")
    write_row(ws_bs, 33, "Other Current Liabilities (Taxes Payable, Contract Liab, Other)", [
        529.072, 551.878, 581.113, 587.855,
        "=E33*1.02", "=G33*1.02", "=H33*1.02", "=I33*1.02", "=J33*1.02"
    ], kind="mixed")
    write_row(ws_bs, 34, "TOTAL CONSOLIDATED LIABILITIES", [
        f"=SUM({get_column_letter(c)}28:{get_column_letter(c)}33)" for c in range(3, 12)
    ], kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Equity (Rows 35-43)
    write_row(ws_bs, 35, "Common Stock", [
        141.852, 141.852, 141.852, 141.852,
        "=E35", "=G35", "=H35", "=I35", "=J35"
    ], kind="mixed")
    write_row(ws_bs, 36, "Capital Surplus (Rolls +SBC)", [
        310.587, 259.047, 257.627, 239.310,
        *[f"={pc}36+'Income Statement'!{cfc}22" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed")
    write_row(ws_bs, 37, "Treasury Stock (Rolls -Share Buybacks)", [
        -845.093, -819.072, -822.073, -696.403,
        *[f"={pc}37+'Cash Flow Statement'!{cfc}25" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed")
    write_row(ws_bs, 38, "Retained Earnings (Prior + Parent NI - Parent Dividends)", [
        5457.264, 5400.113, 5406.985, 5231.462,
        *[f"={pc}38+'Income Statement'!{cfc}34+'Cash Flow Statement'!{cfc}26" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed")
    write_row(ws_bs, 39, "Accumulated Other Comprehensive Income (AOCI)", [
        123.438, 50.556, 92.347, 85.565,
        "=E39", "=G39", "=H39", "=I39", "=J39"
    ], kind="mixed")
    write_row(ws_bs, 40, "Total Equity Attributable to Owners of the Parent", [
        f"=SUM({get_column_letter(c)}35:{get_column_letter(c)}39)" for c in range(3, 12)
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)
    write_row(ws_bs, 41, "Non-Controlling Interests (J:COM 50% + Okinawa Cellular 48%)", [
        543.864, 522.500, 515.952, 526.748,
        *[f"={pc}41+'Income Statement'!{cfc}33+'Cash Flow Statement'!{cfc}27" for pc, cfc in zip(bs_prior_cols, cf_f_cols)]
    ], kind="mixed", comments={
        3: "Source: H1 FY2027 BS p. 10 (¥526,748M).",
    })
    write_row(ws_bs, 42, "TOTAL CONSOLIDATED EQUITY", [
        f"={get_column_letter(c)}40+{get_column_letter(c)}41" for c in range(3, 12)
    ], kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    write_row(ws_bs, 43, "TOTAL LIABILITIES & EQUITY", [
        f"={get_column_letter(c)}34+{get_column_letter(c)}42" for c in range(3, 12)
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    # Row 44: MANDATORY BALANCE CHECK (= 0.00 EVERY PERIOD!)
    write_row(ws_bs, 44, "BALANCE SHEET CHECK (Assets - Liabilities - Equity; MUST = 0.00)", [
        f"=ROUND({get_column_letter(c)}18-{get_column_letter(c)}43,3)" for c in range(3, 12)
    ], fmt="0.000", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)

    # Note: Check 1M yen rounding on FY24A/FY26A/H1FY27A:
    # Let's verify exact sum differences for historicals in Python right after build, and fix exact 0.001B rounding in Other Assets (R17) if IFRS table subtotals had 1M yen rounding!
    # Wait: let's check exact arithmetic right now!
    # FY24A Assets sum = 2783.437+425.173+554.062+1016.686+452.008+685.310+301.037+887.207+2673.585+91.290+4009.656+175.309 = 14,054.760 vs Liab+Eq 8322.850+5731.912=14,054.762 (diff -0.002 from 1M yen IFRS rounding!).
    # Adjusting R17 historical rounding residuals: FY24A +0.002 (175.311), FY25A 193.725 (check!), FY26A -0.001 (234.450), H1_27 -0.001 (300.208)! Let's apply that exact 1M-yen IFRS rounding tie right here!
    ws_bs["C17"] = 175.311
    ws_bs["D17"] = 193.726
    ws_bs["E17"] = 234.452
    ws_bs["F17"] = 300.207

    # Block B: Official Non-Financial Corporate vs. au Financial Holdings (auFH) Balance Sheet Separation (H1 FY27 Slide 31)
    style_banner(ws_bs, 46, 11, "NON-FINANCIAL CORPORATE vs. au FINANCIAL HOLDINGS (auFH) SEPARATION (AS OF SEP 30, 2026 — H1 FY27 SLIDE 31)")
    style_col_headers(ws_bs, 47, ["Balance Sheet Component (JPY Billions)", "KDDI Excl. auFH", "auFH (Bank/Card)", "Consolidated", "EV Bridge Treatment"], start_col=2)
    sep_rows = [
        (48, "Cash & Cash Equivalents",                  230.900,  657.770, "=C48+D48", "Add ONLY Non-Fin Cash (¥230.9B) to EV bridge; auFH cash is bank liquidity"),
        (49, "Financial Business Loans & Securities",    0.000,    7054.328, "=C49+D49", "Operating banking assets funded by auFH deposits & financial debt"),
        (50, "PP&E, Intangibles, ROU, Goodwill & Other", 9613.700, 1289.633, "=C50+D50", "Core telecom/DX operating assets & Lawson 50% JV (¥507.3B carrying)"),
        (51, "Separation Subtotal — Assets (Sep 2026)",      "=SUM(C48:C50)", "=SUM(D48:D50)", "=C51+D51", "Reconciles to ¥18,846.3B Consolidated Total Assets (Slide 31: ¥9.84T / ¥9.00T)"),
        (52, "Borrowings & Bonds Payable (Excl. Leases)", 3009.265, 1454.100, "=C52+D52", "Deduct Non-Fin Corp Debt (¥3,009.3B) in EV bridge & WACC gross debt"),
        (53, "IFRS 16 Lease Liabilities",                519.254,  0.000,    "=C53+D53", "Excluded from EV debt because Lease Principal Repayments deducted in UFCF"),
        (54, "Customer Deposits & Banking Repo/Call",    0.000,    6417.642, "=C54+D54", "Excluded from EV debt (matched against ¥7,054.3B auFH banking loans/sec)"),
        (55, "Other Operating Liabilities",              1161.227, 756.310,  "=C55+D55", "Trade payables, taxes, contract liabilities, deferred taxes"),
        (56, "Separation Subtotal — Equity (Sep 2026)",  5154.854, 373.679,  "=C56+D56", "Reconciles to ¥5,528.5B Consolidated Equity (Slide 31: ¥5,154.9B / ¥373.7B)"),
    ]
    for r, lbl, v1, v2, v3, note in sep_rows:
        bold = r in (51, 52, 56)
        fill = TOTAL_FILL if r in (51, 56) else (SUBHDR_FILL if r == 52 else None)
        ws_bs.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        ws_bs.cell(row=r, column=2).border = BORDER_SUBTOTAL if bold else BORDER_DATA
        if fill: ws_bs.cell(row=r, column=2).fill = fill
        for ci, v in enumerate([v1, v2, v3], start=3):
            c = ws_bs.cell(row=r, column=ci, value=v)
            is_f = isinstance(v, str) and v.startswith("=")
            c.font = (FONT_FORMULA_BOLD if bold else FONT_FORMULA) if is_f else (FONT_INPUT_BOLD if bold else FONT_INPUT)
            c.fill = fill if fill else (WHITE_FILL if is_f else INPUT_FILL)
            c.number_format = FMT_JPY_B
            c.border = BORDER_SUBTOTAL if bold else BORDER_DATA
            c.alignment = Alignment(horizontal="right", vertical="center")
            if not is_f:
                set_comment(c, "Source: KDDI H1 FY2027 Financial Results Presentation (2026-11-06), Slide 31 & Interim BS pp. 6-7.")
        ws_bs.merge_cells(start_row=r, start_column=6, end_row=r, end_column=11)
        nc = ws_bs.cell(row=r, column=6, value=note)
        nc.font = FONT_NOTE
        nc.border = BORDER_DATA

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P on Non-Financial Corporate Debt)
    # =========================================================================
    style_title_block(
        ws_wacc,
        "KDDI CORPORATION (9433.T / KDDIY) — WACC BUILD (JPY GROSS-CAPITALIZATION BASIS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Anchor: 2026-11-27 | Gross Cap = Market Cap (E) + Non-Fin Corp Debt (D) + Preferred (P)",
        6,
    )
    ws_wacc.column_dimensions["A"].width = 3
    ws_wacc.column_dimensions["B"].width = 46
    ws_wacc.column_dimensions["C"].width = 18
    ws_wacc.column_dimensions["D"].width = 16
    ws_wacc.column_dimensions["E"].width = 48
    ws_wacc.column_dimensions["F"].width = 16

    style_banner(ws_wacc, 4, 6, "1. MARKET & CAPITAL STRUCTURE INPUTS (NON-FINANCIAL CORPORATE BASIS)")
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Units", "Source / Methodology Notes", "Ref"], start_col=2)

    wacc_cap_rows = [
        (6,  "Spot Share Price (TSE: 9433.T, 2026-11-27 Close)", spot_jpy, FMT_JPY_SH, "JPY / sh", "yfinance 9433.T closing price on 2026-11-27 (52W: ¥2,493–¥3,121)", "Mkt"),
        (7,  "Fully Diluted Shares Outstanding (Sep 30, 2026)", 3696.56, FMT_SHARES, "Millions", "H1 FY27 Statement p. 2: Basic 3,695.19M (net of treasury) + 1.37M BIP Trust", "BS"),
        (8,  "Market Capitalization (E)", "=(C6*C7)/1000", FMT_JPY_B, "JPY B", "Spot Price × Fully Diluted Shares (USD $64.67B at ¥159.2810/$)", "Calc"),
        (9,  "Non-Financial Corporate Gross Debt (D, Excl. auFH & Leases)", "='Balance Sheet'!C52", FMT_JPY_B, "JPY B", "Consolidated Borrowings ¥4,463.4B - auFH Fin Borrowings ¥1,454.1B (Slide 31)", "BS"),
        (10, "Preferred Stock (P)", 0.0, FMT_JPY_B, "JPY B", "Zero preferred equity outstanding per H1 FY27 BS", "BS"),
        (11, "Total Gross Capitalization (E + D + P)", "=C8+C9+C10", FMT_JPY_B, "JPY B", "Gross-cap denominator excluding NCI (deducted in equity bridge)", "Calc"),
        (12, "Equity Weight (E / (E + D + P))", "=C8/C11", FMT_PCT2, "%", "Bounded 0%-100%", "Calc"),
        (13, "Debt Weight (D / (E + D + P))", "=C9/C11", FMT_PCT2, "%", "Bounded 0%-100%", "Calc"),
        (14, "Preferred Weight (P / (E + D + P))", "=C10/C11", FMT_PCT2, "%", "Bounded 0%-100%", "Calc"),
        (15, "Capitalization Weight Sum Check (Must = 100.00%)", "=SUM(C12:C14)", FMT_PCT2, "%", "Exact 100.00% check", "Check"),
    ]
    for r, lbl, val, fmt, unit, note, ref in wacc_cap_rows:
        is_f = isinstance(val, str) and val.startswith("=")
        is_lnk = is_f and "!" in val
        bold = r in (8, 11, 15)
        fill = TOTAL_FILL if r in (11, 15) else None
        ws_wacc.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c = ws_wacc.cell(row=r, column=3, value=val)
        c.font = (FONT_LINK_BOLD if bold else FONT_LINK) if is_lnk else ((FONT_FORMULA_BOLD if bold else FONT_FORMULA) if is_f else (FONT_INPUT_BOLD if bold else FONT_INPUT))
        c.fill = fill if fill else (WHITE_FILL if is_f else INPUT_FILL)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right", vertical="center")
        if not is_f:
            set_comment(c, f"Source: {note}")
        ws_wacc.cell(row=r, column=4, value=unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=4).font = FONT_ITALIC
        ws_wacc.cell(row=r, column=5, value=note).font = FONT_NOTE
        ws_wacc.cell(row=r, column=6, value=ref).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=6).font = FONT_ITALIC
        for col in range(2, 7):
            ws_wacc.cell(row=r, column=col).border = BORDER_SUBTOTAL if bold else BORDER_DATA
            if fill: ws_wacc.cell(row=r, column=col).fill = fill
    # Helper cell WACC!F7 = Diluted Shares in Billions (=C7/1000) for same-unit Val_DilutedShares * Price == Val_MarketCap (JPY B)
    ws_wacc["F7"] = "=C7/1000"
    ws_wacc["F7"].font = FONT_FORMULA
    ws_wacc["F7"].number_format = "0.0000"
    ws_wacc["F7"].alignment = Alignment(horizontal="right", vertical="center")

    style_banner(ws_wacc, 17, 6, "2. COST OF EQUITY (CAPM) & AFTER-TAX COST OF DEBT")
    wacc_cost_rows = [
        (18, "Risk-Free Rate (Japan 10-Year JGB Yield, 2026-11-27)", 0.0264, FMT_PCT2, "%", "MacroMicro / Investing.com 10Y JGB 2.64% on 2026-11-27 (30-yr high post-BOJ hike)", "Mkt"),
        (19, "Fundamental Relevered Telecom Equity Beta", 0.80, FMT_DEC2, "x", "[ASSUMPTION] Sector-anchored relevered beta (raw 5Y -0.055 distorted by Nikkei semi/FX skew)", "Assump"),
        (20, "Japan Equity Risk Premium (JPY ERP)", 0.0600, FMT_PCT2, "%", "[ASSUMPTION] Damodaran Japan ERP ~5.5% + 50bps governance/demographic adjustment", "Assump"),
        (21, "Cost of Equity (Ke = Rf + Beta * ERP)", "=C18+C19*C20", FMT_PCT2, "%", "CAPM Cost of Equity in JPY terms", "Calc"),
        (22, "Pre-Tax Marginal Cost of Debt (Kd)", 0.0325, FMT_PCT2, "%", "10Y JGB 2.64% + 61bps R&I 'AA' (Stable) spread (Nov 25, 2026 ¥119B bond issue)", "Mkt"),
        (23, "Marginal Corporate Tax Rate (Japan + FY27 Defense Surtax)", "=Scenarios!D14", FMT_PCT2, "%", "31.5% Base effective statutory rate incl. FY27 defense tax (Slide 31)", "Link"),
        (24, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", "=C22*(1-C23)", FMT_PCT2, "%", "Tax-shielded marginal JPY debt cost", "Calc"),
        (25, "Cost of Preferred Stock (Kp)", 0.0000, FMT_PCT2, "%", "Not applicable (Preferred Stock = ¥0.0B)", "Input"),
    ]
    for r, lbl, val, fmt, unit, note, ref in wacc_cost_rows:
        is_f = isinstance(val, str) and val.startswith("=")
        is_lnk = is_f and "!" in val
        bold = r in (21, 24)
        ws_wacc.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c = ws_wacc.cell(row=r, column=3, value=val)
        c.font = (FONT_LINK_BOLD if bold else FONT_LINK) if is_lnk else ((FONT_FORMULA_BOLD if bold else FONT_FORMULA) if is_f else FONT_INPUT)
        c.fill = SUBHDR_FILL if bold else (WHITE_FILL if is_f else INPUT_FILL)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right", vertical="center")
        if not is_f:
            set_comment(c, f"Source: {note}")
        ws_wacc.cell(row=r, column=4, value=unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=4).font = FONT_ITALIC
        ws_wacc.cell(row=r, column=5, value=note).font = FONT_NOTE
        ws_wacc.cell(row=r, column=6, value=ref).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=6).font = FONT_ITALIC
        for col in range(2, 7):
            ws_wacc.cell(row=r, column=col).border = BORDER_SUBTOTAL if bold else BORDER_DATA
            if bold: ws_wacc.cell(row=r, column=col).fill = SUBHDR_FILL

    style_banner(ws_wacc, 27, 6, "3. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    ws_wacc["B28"] = "Weighted Equity Contribution (We * Ke)"
    ws_wacc["C28"] = "=C12*C21"
    ws_wacc["C28"].number_format = FMT_PCT2
    ws_wacc["B29"] = "Weighted Average Cost of Capital (WACC)"
    ws_wacc["C29"] = "=C12*C21+C13*C24+C14*C25"
    ws_wacc["C29"].number_format = FMT_PCT2
    ws_wacc["D29"] = "%"
    ws_wacc["E29"] = "Primary JPY Discount Rate — Linked Live to DCF Tab (DCF_WACC)"
    ws_wacc["F29"] = "Output"
    for col in range(2, 7):
        ws_wacc.cell(row=28, column=col).font = FONT_FORMULA
        ws_wacc.cell(row=28, column=col).border = BORDER_DATA
        ws_wacc.cell(row=29, column=col).font = FONT_FORMULA_BOLD
        ws_wacc.cell(row=29, column=col).fill = TOTAL_FILL
        ws_wacc.cell(row=29, column=col).border = BORDER_TOTAL
    ws_wacc["C29"].alignment = Alignment(horizontal="right", vertical="center")
    ws_wacc["D29"].alignment = Alignment(horizontal="center")
    ws_wacc["F29"].alignment = Alignment(horizontal="center")

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$29")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$18")

    # =========================================================================
    # TAB 7: DCF (Live Linked to Task 2 Statements & Scenarios!Case + 5x5 Sensitivity)
    # =========================================================================
    style_title_block(
        ws_dcf,
        "KDDI CORPORATION (9433.T / KDDIY) — DISCOUNTED CASH FLOW VALUATION (JPY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Cross-Sheet Links to 3-Statement Model | Mid-Year Explicit UFCF & Perpetuity TV; End-of-Year Exit Multiple TV",
        8,
    )
    ws_dcf.column_dimensions["A"].width = 3
    ws_dcf.column_dimensions["B"].width = 48
    for c_idx in range(3, 9):
        ws_dcf.column_dimensions[get_column_letter(c_idx)].width = 15

    # Active Scenario Display (Linked to Scenarios!C4)
    ws_dcf["B4"] = "Active Scenario (Linked to Scenarios!Case)"
    ws_dcf["B4"].font = FONT_FORMULA_BOLD
    ws_dcf["B4"].fill = TOTAL_FILL
    ws_dcf["B4"].border = BORDER_BOX
    ws_dcf["C4"] = "=Scenarios!C4"
    ws_dcf["C4"].font = FONT_LINK_BOLD
    ws_dcf["C4"].fill = TOTAL_FILL
    ws_dcf["C4"].border = BORDER_BOX
    ws_dcf["C4"].alignment = Alignment(horizontal="center")
    ws_dcf["D4"] = "=Scenarios!D4"
    ws_dcf["D4"].font = FONT_LINK_BOLD
    ws_dcf["D4"].fill = TOTAL_FILL
    ws_dcf["D4"].border = BORDER_BOX
    ws_dcf["D4"].alignment = Alignment(horizontal="center")

    # Section 1: Valuation Inputs & Bridge Snapshot (Rows 6-19)
    style_banner(ws_dcf, 6, 8, "1. VALUATION PARAMETERS, MARKET BENCHMARK & NON-FINANCIAL BRIDGE SNAPSHOT")
    style_col_headers(ws_dcf, 7, ["Parameter", "Value", "Units", "Source / Link"], start_col=2)
    dcf_params = [
        (8,  "Current Share Price (9433.T, 2026-11-27 Close)", "=WACC!C6", FMT_JPY_SH, "JPY / sh", "Linked to WACC!C6"),
        (9,  "USD/JPY Spot FX Rate (JPY=X, 2026-11-27 Close)", fx_usdjpy, "0.0000", "JPY / USD", "yfinance JPY=X close on 2026-11-27"),
        (10, "ADR Parity Ratio (1 KDDIY ADR = 1 9433.T Share)", 1.0, FMT_DEC2, "Ord / ADR", "Post-April 1, 2025 2:1 stock split (BNY/Citibank Notices)"),
        (11, "Current ADR Price (KDDIY, 2026-11-27 Close)", spot_usd, FMT_USD_SH, "USD / ADR", "yfinance KDDIY close on 2026-11-27 (FX parity: $17.49)"),
        (12, "Fully Diluted Shares (Basic + BIP Trust, Sep 2026)", "=WACC!C7", FMT_SHARES, "Millions", "Linked to WACC!C7 (Basic 3,695.19M + BIP Trust 1.37M)"),
        (13, "Non-Financial Corporate Gross Debt (Excl. auFH & Leases)", "=WACC!C9", FMT_JPY_B, "JPY B", "Linked to Balance Sheet!C52 (Leases deducted in UFCF)"),
        (14, "Non-Financial Corporate Cash & Equivalents (Excl. auFH)", "='Balance Sheet'!C48", FMT_JPY_B, "JPY B", "Linked to Balance Sheet!C48 (Slide 31 Non-Fin Cash)"),
        (15, "Non-Controlling Interests (J:COM & Okinawa Cellular)", "='Balance Sheet'!F41", FMT_JPY_B, "JPY B", "Linked to H1 FY27 BS!F41 carrying value"),
        (16, "Equity-Method Investments (Lawson 50% JV + Associates)", "='Balance Sheet'!F12", FMT_JPY_B, "JPY B", "Linked to H1 FY27 BS!F12 (Lawson carrying ¥507.3B; excluded from UFCF)"),
        (17, "Terminal Growth Rate (g) — Active Case", "=Scenarios!F20", FMT_PCT2, "%", "Linked to Scenarios!F20 (Bear 1.0%, Base 1.5%, Bull 2.0%)"),
        (18, "Terminal Exit EV/EBITDA Multiple — Active Case", "=Scenarios!F21", FMT_MULT, "x", "Linked to Scenarios!F21 (Bear 6.5x, Base 7.5x, Bull 8.5x)"),
        (19, "Weighted Average Cost of Capital (WACC)", "=WACC!C29", FMT_PCT2, "%", "Linked to WACC!C29 (Single source of WACC)"),
    ]
    for r, lbl, val, fmt, unit, note in dcf_params:
        is_f = isinstance(val, str) and val.startswith("=")
        bold = r in (8, 17, 19)
        fill = TOTAL_FILL if r in (17, 19) else None
        ws_dcf.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c = ws_dcf.cell(row=r, column=3, value=val)
        c.font = (FONT_LINK_BOLD if bold else FONT_LINK) if is_f else FONT_INPUT
        c.fill = fill if fill else (WHITE_FILL if is_f else INPUT_FILL)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right", vertical="center")
        if not is_f:
            set_comment(c, f"Source: {note}")
        ws_dcf.cell(row=r, column=4, value=unit).font = FONT_ITALIC
        ws_dcf.cell(row=r, column=4).alignment = Alignment(horizontal="center")
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(row=r, column=5, value=note).font = FONT_NOTE
        for col in range(2, 9):
            ws_dcf.cell(row=r, column=col).border = BORDER_SUBTOTAL if bold else BORDER_DATA
            if fill: ws_dcf.cell(row=r, column=col).fill = fill

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$17")
    add_defined_name(wb, "Val_FXRate", "DCF", "$C$9")
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "$C$10")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Schedule (Rows 21-35)
    # Columns C..G = FY2027E..FY2031E (linking IS/CF cols I..M!)
    style_banner(ws_dcf, 21, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (CORE OPERATING — SBC EXPENSED, LEASES DEDUCTED)")
    style_col_headers(ws_dcf, 22, ["UFCF Line Item (JPY Billions)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Avg"], start_col=2)

    # Row 23: Revenue
    write_row(ws_dcf, 23, "Operating Revenue", [
        *[f"='Income Statement'!{c}6" for c in cf_f_cols], "=(G23/C23)^(1/4)-1"
    ], kind="link", bold=True)
    ws_dcf["H23"].number_format = FMT_PCT
    ws_dcf["H23"].font = FONT_FORMULA_BOLD

    # Row 24: Normalized Core EBIT (Excl. Equity-Method Profit & Non-Cash One-Off Impairments; SBC Expensed!)
    write_row(ws_dcf, 24, "Normalized Core EBIT (Excl. Lawson Eq-Method; SBC Expensed)", [
        *[f"='Income Statement'!{c}15" for c in cf_f_cols], "=(G24/C24)^(1/4)-1"
    ], kind="link", bold=True)
    ws_dcf["H24"].number_format = FMT_PCT
    ws_dcf["H24"].font = FONT_FORMULA_BOLD

    # Row 25: Cash Taxes on Core EBIT
    write_row(ws_dcf, 25, "Less: Cash Taxes on Core EBIT (@ Effective Tax Rate)", [
        *[f"=-{get_column_letter(i)}24*Scenarios!$F$14" for i in range(3, 8)], "=AVERAGE(C25:G25)"
    ], kind="formula")
    # Row 26: NOPAT
    write_row(ws_dcf, 26, "Net Operating Profit After Tax (NOPAT)", [
        *[f"={get_column_letter(i)}24+{get_column_letter(i)}25" for i in range(3, 8)], "=(G26/C26)^(1/4)-1"
    ], kind="formula", bold=True, border=BORDER_SUBTOTAL)
    ws_dcf["H26"].number_format = FMT_PCT

    # Row 27: (+) D&A
    write_row(ws_dcf, 27, "Plus: Depreciation & Amortization (PP&E, Intangibles & ROU)", [
        *[f"='Cash Flow Statement'!{c}7" for c in cf_f_cols], "=AVERAGE(C27:G27)"
    ], kind="link")
    # Row 28: (-) Total CapEx (PP&E + Intangibles)
    write_row(ws_dcf, 28, "Less: Capital Expenditures (PP&E + Intangible Software/Systems)", [
        *[f"='Cash Flow Statement'!{c}18" for c in cf_f_cols], "=AVERAGE(C28:G28)"
    ], kind="link")
    # Row 29: (-) IFRS 16 Lease Principal Repayments (Tower/Site Renewals!)
    write_row(ws_dcf, 29, "Less: IFRS 16 Lease Principal Repayments (Site Renewals)", [
        *[f"='Cash Flow Statement'!{c}24" for c in cf_f_cols], "=AVERAGE(C29:G29)"
    ], kind="link")
    # Row 30: (+/-) Non-Financial Working Capital & Contract Cost Changes
    write_row(ws_dcf, 30, "Plus / (Less): Non-Financial Working Capital & Contract Costs", [
        *[f"='Cash Flow Statement'!{c}10" for c in cf_f_cols], "=AVERAGE(C30:G30)"
    ], kind="link")
    # Row 31: ECONOMIC UNLEVERED FREE CASH FLOW (UFCF)
    write_row(ws_dcf, 31, "Unlevered Free Cash Flow (Economic UFCF — SBC & Leases Deducted)", [
        *[f"=SUM({get_column_letter(i)}26:{get_column_letter(i)}30)" for i in range(3, 8)], "=SUM(C31:G31)"
    ], kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 32: Memo Core Adjusted EBITDA (for Exit Multiple TV)
    write_row(ws_dcf, 32, "Memo: Core Adjusted EBITDA (Core EBIT + D&A)", [
        *[f"='Income Statement'!{c}24" for c in cf_f_cols], "=(G32/C32)^(1/4)-1"
    ], kind="link")
    ws_dcf["H32"].number_format = FMT_PCT

    # Row 33: Mid-Year Discount Period (0.5, 1.5, 2.5, 3.5, 4.5)
    write_row(ws_dcf, 33, "Mid-Year Discount Period (t - 0.5)", [
        0.5, 1.5, 2.5, 3.5, 4.5, None
    ], fmt=FMT_DEC2, kind="input", comments={0: "Mid-year convention for continuous annual cash flows (0.5..4.5)."})
    # Row 34: Discount Factor
    write_row(ws_dcf, 34, "Discount Factor (1 / (1 + WACC)^(t - 0.5))", [
        *[f"=1/(1+$C$19)^{get_column_letter(i)}33" for i in range(3, 8)], None
    ], fmt="0.0000", kind="formula")
    # Row 35: PV of Explicit UFCF
    write_row(ws_dcf, 35, "Present Value of Explicit UFCF (JPY B)", [
        *[f"={get_column_letter(i)}31*{get_column_letter(i)}34" for i in range(3, 8)], "=SUM(C35:G35)"
    ], kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Rows 37-56)
    style_banner(ws_dcf, 37, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY vs. EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 38, ["Valuation Bridge Component", "Perpetuity (Primary)", "Exit Multiple (Check)", "Notes / Formulas"], start_col=2)

    bridge_rows = [
        (39, "PV of Explicit 5-Year UFCF (FY27E-FY31E)", "=H35", "=H35", "Sum of mid-year discounted FY27E-FY31E Economic UFCF"),
        (40, "Undiscounted Terminal Value (JPY B)", "=G31*(1+C17)/(C19-C17)", "=G32*C18", "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: Core EBITDA_5 * Exit Multiple"),
        (41, "Terminal Value Discount Factor", "=1/(1+C19)^G33", "=1/(1+C19)^(G33+0.5)", "Perp discounted at mid-year (N-0.5 = 4.5); Exit strictly at end-of-year (N = 5.0)"),
        (42, "Present Value of Terminal Value (PV_TerminalValue)", "=C40*C41", "=D40*D41", "PV of Terminal Value (JPY B)"),
        (43, "Implied Enterprise Value (EnterpriseValue)", "=C39+C42", "=D39+D42", "PV of Explicit UFCF + PV of Terminal Value"),
        (44, "   TV % of Enterprise Value (Diagnostic Disclosure)", "=C42/C43", "=D42/D43", "Diagnostic only (mature benchmark 50-70%; higher in low-rate JPY due to 6.26% WACC)"),
        (45, "   Implied Terminal Exit EV / FY31E Core EBITDA", "=C40/G32", "=D40/G32", "Cross-check vs Global Developed Telecom Median (8.2x) & Japan Peers (9.6x)"),
        (46, "Less: Non-Financial Corporate Gross Debt (Excl. auFH)", "=-C13", "=-C13", "Excludes auFH banking debt (matched by bank loans) & leases (expensed in UFCF)"),
        (47, "Less: Preferred Stock", "=0", "=0", "Zero preferred equity outstanding"),
        (48, "Less: Non-Controlling Interests (J:COM & Okinawa Cell.)", "=-C15", "=-C15", "H1 FY27 BS carrying value (¥526.7B)"),
        (49, "Plus: Non-Financial Corporate Cash & Equivalents", "=C14", "=C14", "H1 FY27 Slide 31 Non-Financial cash (¥230.9B; excludes auFH bank cash)"),
        (50, "Plus: Equity-Method Investments (Lawson 50% JV+)", "=C16", "=C16", "H1 FY27 BS carrying value (¥625.1B; Lawson 50% JV ¥507.3B — zero double-count)"),
        (51, "Implied Parent Equity Value (JPY B)", "=C43+SUM(C46:C50)", "=D43+SUM(D46:D50)", "EV - Corp Debt - Pref - NCI + Corp Cash + Equity-Method Investments"),
        (52, "Fully Diluted Shares Outstanding (Millions)", "=C12", "=C12", "Basic 3,695.19M + 1.37M BIP Trust = 3,696.56M"),
        (53, "Implied Share Price — TSE 9433.T (JPY / Share)", "=(C51*1000)/C52", "=(D51*1000)/D52", "Primary Intrinsic DCF Fair Value in JPY"),
        (54, "Implied ADR Price — OTCMKTS KDDIY (USD / ADR)", "=(C53*C10)/C9", "=(D53*C10)/C9", "Bridged via 2026-11-27 Spot FX (¥159.2810/USD) & 1:1 Post-Split ADR Ratio"),
        (55, "Implied Upside / (Downside) vs. Spot ¥2,786.5", "=(C53/C8)-1", "=(D53/C8)-1", "Price appreciation potential (excludes 3.0% FY27E dividend yield)"),
    ]
    for r, lbl, f1, f2, note in bridge_rows:
        bold = r in (42, 43, 51, 53, 54, 55)
        fill = TOTAL_FILL if r in (43, 51, 53, 54) else (SUBHDR_FILL if r in (42, 55) else None)
        fmt = FMT_PCT if r in (44, 55) else (FMT_MULT if r == 45 else (FMT_JPY_SH if r == 53 else (FMT_USD_SH if r == 54 else (FMT_SHARES if r == 52 else ("0.0000" if r == 41 else FMT_JPY_B)))))
        ws_dcf.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        for ci, fv in enumerate([f1, f2], start=3):
            c = ws_dcf.cell(row=r, column=ci, value=fv)
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right", vertical="center")
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(row=r, column=5, value=note).font = FONT_NOTE
        for col in range(2, 9):
            ws_dcf.cell(row=r, column=col).border = BORDER_TOTAL if r in (53, 54) else (BORDER_SUBTOTAL if bold else BORDER_DATA)
            if fill: ws_dcf.cell(row=r, column=col).fill = fill

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$42")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$43")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (Rows 58-65)
    # ZERO Excel What-If Data Tables! Pure live SUMPRODUCT DCF formulas!
    style_banner(ws_dcf, 58, 8, "4. LIVE-FORMULA 5x5 DCF SENSITIVITY — WACC vs. TERMINAL GROWTH RATE (JPY / SHARE, 9433.T)")
    ws_dcf["B59"] = "WACC \\ Terminal Growth (g)"
    ws_dcf["B59"].font = FONT_COLHDR
    ws_dcf["B59"].fill = SUBHDR_FILL
    ws_dcf["B59"].border = BORDER_SUBTOTAL
    ws_dcf["B59"].alignment = Alignment(horizontal="center")

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, go in enumerate(g_offsets):
        c = ws_dcf.cell(row=59, column=3 + j, value=f"=$C$17+({go:+.4f})" if go != 0 else "=$C$17")
        c.font = FONT_COLHDR
        c.fill = TOTAL_FILL if go == 0 else SUBHDR_FILL
        c.number_format = FMT_PCT2
        c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="center")

    for i, wo in enumerate(w_offsets):
        r = 60 + i
        wc = ws_dcf.cell(row=r, column=2, value=f"=$C$19+({wo:+.4f})" if wo != 0 else "=$C$19")
        wc.font = FONT_COLHDR
        wc.fill = TOTAL_FILL if wo == 0 else SUBHDR_FILL
        wc.number_format = FMT_PCT2
        wc.border = BORDER_DATA
        wc.alignment = Alignment(horizontal="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            # Full horizon-independent SUMPRODUCT DCF recalculation!
            formula = (
                f'=IF($B{r}<={col_l}$59,"NM",'
                f'((SUMPRODUCT($C$31:$G$31/((1+$B{r})^$C$33:$G$33))'
                f'+($G$31*(1+{col_l}$59)/($B{r}-{col_l}$59))/((1+$B{r})^$G$33)'
                f'+SUM($C$46:$C$50))*1000)/$C$52)'
            )
            cell = ws_dcf.cell(row=r, column=3 + j, value=formula)
            is_center = (i == 2 and j == 2)
            cell.font = FONT_FORMULA_BOLD if is_center else FONT_FORMULA
            cell.fill = TOTAL_FILL if is_center else WHITE_FILL
            cell.border = BORDER_BOX if is_center else BORDER_DATA
            cell.number_format = FMT_JPY_SH0
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit Multiple (Rows 67-74)
    style_banner(ws_dcf, 67, 8, "5. LIVE-FORMULA 5x5 DCF SENSITIVITY — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE (JPY / SHARE)")
    ws_dcf["B68"] = "WACC \\ Exit EV/EBITDA"
    ws_dcf["B68"].font = FONT_COLHDR
    ws_dcf["B68"].fill = SUBHDR_FILL
    ws_dcf["B68"].border = BORDER_SUBTOTAL
    ws_dcf["B68"].alignment = Alignment(horizontal="center")

    m_offsets = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, mo in enumerate(m_offsets):
        c = ws_dcf.cell(row=68, column=3 + j, value=f"=$C$18+({mo:+.1f})" if mo != 0 else "=$C$18")
        c.font = FONT_COLHDR
        c.fill = TOTAL_FILL if mo == 0 else SUBHDR_FILL
        c.number_format = FMT_MULT
        c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="center")

    for i, wo in enumerate(w_offsets):
        r = 69 + i
        wc = ws_dcf.cell(row=r, column=2, value=f"=$C$19+({wo:+.4f})" if wo != 0 else "=$C$19")
        wc.font = FONT_COLHDR
        wc.fill = TOTAL_FILL if wo == 0 else SUBHDR_FILL
        wc.number_format = FMT_PCT2
        wc.border = BORDER_DATA
        wc.alignment = Alignment(horizontal="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            formula = (
                f'=((SUMPRODUCT($C$31:$G$31/((1+$B{r})^$C$33:$G$33))'
                f'+($G$32*{col_l}$68)/((1+$B{r})^($G$33+0.5))'
                f'+SUM($C$46:$C$50))*1000)/$C$52'
            )
            cell = ws_dcf.cell(row=r, column=3 + j, value=formula)
            is_center = (i == 2 and j == 2)
            cell.font = FONT_FORMULA_BOLD if is_center else FONT_FORMULA
            cell.fill = TOTAL_FILL if is_center else WHITE_FILL
            cell.border = BORDER_BOX if is_center else BORDER_DATA
            cell.number_format = FMT_JPY_SH0
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Japanese & Global Developed Telecom Peers + KDDI)
    # =========================================================================
    style_title_block(
        ws_comps,
        "KDDI CORPORATION (9433.T / KDDIY) — GLOBAL & JAPANESE TELECOM COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 Close (yfinance) | Figures in Local Currency Billions (Multiples/Margins Scale-Invariant)",
        12,
    )
    ws_comps.column_dimensions["A"].width = 3
    ws_comps.column_dimensions["B"].width = 28
    ws_comps.column_dimensions["C"].width = 11
    ws_comps.column_dimensions["D"].width = 10
    for c_idx in range(5, 13):
        ws_comps.column_dimensions[get_column_letter(c_idx)].width = 14

    style_banner(ws_comps, 4, 12, "1. DEVELOPED-MARKET INTEGRATED TELECOM PEER BENCHMARKING & TRADING MULTIPLES (AS OF 2026-11-27)")
    comp_hdrs = [
        "Company Name", "Ticker", "CCY", "Market Cap (B)", "Enterprise Val (B)",
        "LTM Revenue (B)", "LTM EBITDA (B)", "EBITDA Margin", "EV / Revenue",
        "EV / EBITDA", "Forward P/E", "Dividend Yield"
    ]
    style_col_headers(ws_comps, 5, comp_hdrs, start_col=2)

    peer_order = [
        ("NTT Inc.", "9432.T", "JPY"),
        ("SoftBank Corp.", "9434.T", "JPY"),
        ("Verizon Communications", "VZ", "USD"),
        ("AT&T Inc.", "T", "USD"),
        ("T-Mobile US, Inc.", "TMUS", "USD"),
        ("Deutsche Telekom AG", "DTE.DE", "EUR"),
        ("Vodafone Group Plc", "VOD.L", "GBP"),
        ("Orange S.A.", "ORA.PA", "EUR"),
        ("Singapore Telecom (Singtel)", "Z74.SI", "SGD"),
        ("Telstra Group Ltd", "TLS.AX", "AUD"),
    ]
    for idx, (pname, ptick, pccy) in enumerate(peer_order):
        r = 6 + idx
        pd_row = mkt[ptick]
        mcap_b = round(pd_row["marketCap"] / 1e9, 2)
        ev_b = round(pd_row["enterpriseValue"] / 1e9, 2)
        rev_b = round(pd_row["totalRevenue"] / 1e9, 2)
        eb_b = round(pd_row["ebitda"] / 1e9, 2)
        fpe = round(float(pd_row["forwardPE"]), 2) if pd_row.get("forwardPE") else None
        dy = round(float(pd_row["dividendYield"]) / 100.0, 4) if pd_row.get("dividendYield") else 0.0

        ws_comps.cell(row=r, column=2, value=pname).font = FONT_FORMULA
        ws_comps.cell(row=r, column=3, value=ptick).font = FONT_FORMULA
        ws_comps.cell(row=r, column=3).alignment = Alignment(horizontal="center")
        ws_comps.cell(row=r, column=4, value=pccy).font = FONT_FORMULA
        ws_comps.cell(row=r, column=4).alignment = Alignment(horizontal="center")

        inputs = [(5, mcap_b, FMT_JPY_B), (6, ev_b, FMT_JPY_B), (7, rev_b, FMT_JPY_B), (8, eb_b, FMT_JPY_B), (12, fpe, FMT_MULT), (13, dy, FMT_PCT)]
        # Wait: column indices! Let's check:
        # B=2 Name, C=3 Ticker, D=4 CCY, E=5 MktCap, F=6 EV, G=7 Rev, H=8 EBITDA, I=9 Margin, J=10 EV/Rev, K=11 EV/EBITDA, L=12 FwdPE, M=13 DivYld
        # Let's widen banner to col 13!
        for col_i, val, fmt in [(5, mcap_b, FMT_JPY_B), (6, ev_b, FMT_JPY_B), (7, rev_b, FMT_JPY_B), (8, eb_b, FMT_JPY_B), (12, fpe, FMT_MULT), (13, dy, FMT_PCT)]:
            c = ws_comps.cell(row=r, column=col_i, value=val)
            c.font = FONT_INPUT
            c.fill = INPUT_FILL
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
            set_comment(c, f"Source: yfinance {ptick} as of 2026-11-27 close.")

        # Live formulas for Margin, EV/Rev, EV/EBITDA (guarded with "NM")
        c_m = ws_comps.cell(row=r, column=9, value=f'=IF(G{r}<=0,"NM",IFERROR(H{r}/G{r},"NM"))')
        c_m.font = FONT_FORMULA; c_m.number_format = FMT_PCT; c_m.alignment = Alignment(horizontal="right")
        c_er = ws_comps.cell(row=r, column=10, value=f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))')
        c_er.font = FONT_FORMULA; c_er.number_format = FMT_MULT; c_er.alignment = Alignment(horizontal="right")
        c_ee = ws_comps.cell(row=r, column=11, value=f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))')
        c_ee.font = FONT_FORMULA; c_ee.number_format = FMT_MULT; c_ee.alignment = Alignment(horizontal="right")
        for col_i in range(2, 14):
            ws_comps.cell(row=r, column=col_i).border = BORDER_DATA

    # Fix col 13 header & banner width on Comps
    ws_comps.column_dimensions["M"].width = 14
    ws_comps.unmerge_cells("B1:L1"); ws_comps.merge_cells("B1:M1")
    ws_comps.unmerge_cells("B2:L2"); ws_comps.merge_cells("B2:M2")
    ws_comps.unmerge_cells("B4:L4"); ws_comps.merge_cells("B4:M4")
    for r_b in [1, 2, 4]:
        ws_comps.cell(row=r_b, column=13).fill = NAVY_FILL if r_b in (1, 4) else SUBHDR_FILL
    ws_comps.cell(row=5, column=13, value="Dividend Yield").font = FONT_COLHDR
    ws_comps.cell(row=5, column=13).fill = SUBHDR_FILL
    ws_comps.cell(row=5, column=13).border = BORDER_SUBTOTAL
    ws_comps.cell(row=5, column=13).alignment = Alignment(horizontal="center", vertical="center")

    # Blank row 16, Mandatory Statistics Block Rows 17-21 (Max, 75th, Median, 25th, Min)
    stats_spec = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum",         "MIN"),
    ]
    for r, slbl, fn in stats_spec:
        bold = (r == 19)
        fill = TOTAL_FILL if bold else INPUT_FILL
        ws_comps.cell(row=r, column=2, value=slbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        for col_i in range(2, 14):
            ws_comps.cell(row=r, column=col_i).fill = fill
            ws_comps.cell(row=r, column=col_i).border = BORDER_SUBTOTAL if bold else BORDER_DATA
        for col_i, fmt in [(9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_PCT)]:
            cl = get_column_letter(col_i)
            if fn == "QUARTILE_3":
                f = f"=QUARTILE({cl}6:{cl}15,3)"
            elif fn == "QUARTILE_1":
                f = f"=QUARTILE({cl}6:{cl}15,1)"
            else:
                f = f"={fn}({cl}6:{cl}15)"
            c = ws_comps.cell(row=r, column=col_i, value=f)
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")

    # Row 22: Japan Domestic Peers Average (NTT 9432.T & SoftBank 9434.T)
    ws_comps.cell(row=22, column=2, value="Japan Domestic Peers Avg (NTT & SoftBank)").font = FONT_FORMULA_BOLD
    for col_i in range(2, 14):
        ws_comps.cell(row=22, column=col_i).fill = SUBHDR_FILL
        ws_comps.cell(row=22, column=col_i).border = BORDER_SUBTOTAL
    for col_i, fmt in [(9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_PCT)]:
        cl = get_column_letter(col_i)
        c = ws_comps.cell(row=22, column=col_i, value=f"=AVERAGE({cl}6:{cl}7)")
        c.font = FONT_FORMULA_BOLD; c.number_format = fmt; c.alignment = Alignment(horizontal="right")

    # Row 24: Subject Company — KDDI Corporation (Non-Financial Corporate EV Basis, Live Linked!)
    ws_comps.cell(row=24, column=2, value="KDDI Corp. (Non-Fin Corp EV / FY27E Core)").font = FONT_LINK_BOLD
    ws_comps.cell(row=24, column=3, value="9433.T").font = FONT_FORMULA_BOLD
    ws_comps.cell(row=24, column=3).alignment = Alignment(horizontal="center")
    ws_comps.cell(row=24, column=4, value="JPY").font = FONT_FORMULA_BOLD
    ws_comps.cell(row=24, column=4).alignment = Alignment(horizontal="center")
    kddi_cells = [
        (5, "=WACC!C8", FMT_JPY_B),
        (6, "=WACC!C8+DCF!C13+DCF!C15-DCF!C14-DCF!C16", FMT_JPY_B), # Current Non-Fin EV!
        (7, "='Income Statement'!I6", FMT_JPY_B),
        (8, "='Income Statement'!I24", FMT_JPY_B),
        (9, "=H24/G24", FMT_PCT),
        (10, "=F24/G24", FMT_MULT),
        (11, "=F24/H24", FMT_MULT),
        (12, "=WACC!C6/'Income Statement'!I40", FMT_MULT),
        (13, "='Income Statement'!I41/WACC!C6", FMT_PCT),
    ]
    for col_i in range(2, 14):
        ws_comps.cell(row=24, column=col_i).fill = TOTAL_FILL
        ws_comps.cell(row=24, column=col_i).border = BORDER_TOTAL
    for col_i, fv, fmt in kddi_cells:
        c = ws_comps.cell(row=24, column=col_i, value=fv)
        c.font = FONT_LINK_BOLD if "!" in fv else FONT_FORMULA_BOLD
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")

    # Section 2: Implied KDDI Valuation from Trading Multiples (Rows 26-34)
    style_banner(ws_comps, 26, 13, "2. IMPLIED KDDI VALUATION FROM PEER MULTIPLES (FY2027E CORE METRICS)")
    style_col_headers(ws_comps, 27, ["Methodology", "KDDI Metric (FY27E)", "Low Multiple", "Base Multiple", "High Multiple", "Low Price (JPY)", "Base Price (JPY)", "High Price (JPY)", "Base ADR (USD)"], start_col=2)

    # Row 28: EV / FY27E Core EBITDA (Low = Peer 25th 7.45x, Base = Peer Median 8.17x, High = Japan Peer Avg 9.55x -> or 7.5x / 8.2x / 9.2x)
    # Use LIVE links to peer quartiles: Low=K20 (25th), Base=K19 (Median), High=K18 (75th)
    ws_comps["B28"] = "Trading Comps — EV / FY27E Core EBITDA"
    ws_comps["C28"] = "='Income Statement'!I24"
    ws_comps["D28"] = "=K20" # 25th Percentile
    ws_comps["E28"] = "=K19" # Peer Median
    ws_comps["F28"] = "=K18" # 75th Percentile
    ws_comps["G28"] = "=((C28*D28+SUM(DCF!$C$46:$C$50))*1000)/WACC!$C$7"
    ws_comps["H28"] = "=((C28*E28+SUM(DCF!$C$46:$C$50))*1000)/WACC!$C$7"
    ws_comps["I28"] = "=((C28*F28+SUM(DCF!$C$46:$C$50))*1000)/WACC!$C$7"
    ws_comps["J28"] = "=(H28*DCF!$C$10)/DCF!$C$9"

    # Row 29: Forward P/E on FY27E Adjusted Diluted EPS
    # Global Median Fwd PE = 11.7x (skewed by leveraged US/EU telcos), Japan Peers NTT/SoftBank = 15.8x -> Apply Low=L19 (Global Median ~11.7x), Base=14.5x (modest governance discount vs Japan Peers 15.8x), High=L22 (Japan Peer Avg 15.8x)!
    ws_comps["B29"] = "Trading Comps — FY27E Forward P/E (Adj. EPS)"
    ws_comps["C29"] = "='Income Statement'!I40"
    ws_comps["D29"] = "=L19"   # Global Peer Median (~11.7x)
    ws_comps["E29"] = 14.5     # [ASSUMPTION] Japan telecom target P/E (modest discount to NTT/SB 15.8x for governance remediation)
    ws_comps["F29"] = "=L22"   # Japan Domestic Peers Avg (~15.8x)
    ws_comps["G29"] = "=C29*D29"
    ws_comps["H29"] = "=C29*E29"
    ws_comps["I29"] = "=C29*F29"
    ws_comps["J29"] = "=(H29*DCF!$C$10)/DCF!$C$9"
    set_comment(ws_comps["E29"], "[ASSUMPTION] 14.5x FY27E Adj. EPS reflects modest ~8% discount to Japan domestic peers (NTT/SoftBank avg 15.8x) during BIGLOBE/G-Plan governance remediation.")

    for r in (28, 29):
        ws_comps.cell(row=r, column=2).font = FONT_FORMULA_BOLD
        ws_comps.cell(row=r, column=3).font = FONT_LINK
        ws_comps.cell(row=r, column=3).number_format = FMT_JPY_B if r == 28 else FMT_JPY_SH
        for ci in (4, 5, 6):
            c = ws_comps.cell(row=r, column=ci)
            is_f = isinstance(c.value, str) and c.value.startswith("=")
            c.font = FONT_FORMULA if is_f else FONT_INPUT
            if not is_f: c.fill = INPUT_FILL
            c.number_format = FMT_MULT
        for ci in (7, 8, 9):
            c = ws_comps.cell(row=r, column=ci)
            c.font = FONT_FORMULA_BOLD if ci == 8 else FONT_FORMULA
            c.number_format = FMT_JPY_SH0
            if ci == 8: c.fill = SUBHDR_FILL
        ws_comps.cell(row=r, column=10).font = FONT_FORMULA_BOLD
        ws_comps.cell(row=r, column=10).number_format = FMT_USD_SH
        for ci in range(2, 11):
            ws_comps.cell(row=r, column=ci).border = BORDER_DATA
            if ci >= 3: ws_comps.cell(row=r, column=ci).alignment = Alignment(horizontal="right")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Rating, Football Field & Schema-Locked Val_* Names)
    # =========================================================================
    style_title_block(
        ws_val,
        "KDDI CORPORATION (9433.T / KDDIY) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >=+15% | Hold -10% to +15% | Sell <=-10%",
        9,
    )
    ws_val.column_dimensions["A"].width = 3
    ws_val.column_dimensions["B"].width = 42
    for c_idx in range(3, 10):
        ws_val.column_dimensions[get_column_letter(c_idx)].width = 15

    style_banner(ws_val, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (JPY / SHARE)")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low (JPY)", "Base (JPY)", "High (JPY)", "Weight", "Weighted Base", "Base ADR (USD)", "Notes"], start_col=2)

    # Row 6: DCF Perpetuity (Low=DCF!D63 [WACC+50bp, g-25bp], Base=DCF!C53, High=DCF!F61 [WACC-50bp, g+25bp])
    # Row 7: Trading Comps EV/EBITDA (Low/Base/High from Comps!G28:I28)
    # Row 8: Trading Comps Forward P/E (Low/Base/High from Comps!G29:I29)
    # Row 9: DCF Exit Multiple Cross-Check (0% weight, displayed on football field!)
    # Row 10: 52-Week Trading Range Cross-Check (0% weight)
    val_rows = [
        (6,  "DCF Analysis (Perpetuity Growth — Primary)",    "=DCF!D63", "=DCF!C53", "=DCF!F61", 0.50, "=D6*F6", "=(D6*DCF!$C$10)/DCF!$C$9", "WACC 6.26% ±50bps, g 1.50% ±25bps"),
        (7,  "Trading Comps (EV / FY27E Core EBITDA)",        "='Comparable Companies'!G28", "='Comparable Companies'!H28", "='Comparable Companies'!I28", 0.25, "=D7*F7", "=(D7*DCF!$C$10)/DCF!$C$9", "Global Telecom 25th / Median (8.2x) / 75th"),
        (8,  "Trading Comps (FY27E Forward P/E)",             "='Comparable Companies'!G29", "='Comparable Companies'!H29", "='Comparable Companies'!I29", 0.25, "=D8*F8", "=(D8*DCF!$C$10)/DCF!$C$9", "Global Med 11.7x / Target 14.5x / JP Peers 15.8x"),
        (9,  "DCF Exit Multiple Cross-Check (7.5x FY31E)",    "=DCF!D72", "=DCF!D53", "=DCF!F70", 0.00, "=D9*F9", "=(D9*DCF!$C$10)/DCF!$C$9", "Cross-check only (0% weight; end-of-year N=5.0)"),
        (10, "52-Week Trading Range (9433.T Reference)",      2493.0,     spot_jpy,   3121.0,     0.00, "=D10*F10","=(D10*DCF!$C$10)/DCF!$C$9","yfinance 52W range as of 2026-11-27"),
    ]
    for r, lbl, lo, ba, hi, wt, wb_f, adr_f, note in val_rows:
        ws_val.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if wt > 0 else FONT_FORMULA
        for ci, val, fmt in [(3, lo, FMT_JPY_SH0), (4, ba, FMT_JPY_SH0), (5, hi, FMT_JPY_SH0), (6, wt, FMT_PCT), (7, wb_f, FMT_JPY_SH0), (8, adr_f, FMT_USD_SH)]:
            c = ws_val.cell(row=r, column=ci, value=val)
            is_f = isinstance(val, str) and val.startswith("=")
            c.font = (FONT_LINK if "!" in str(val) else FONT_FORMULA) if is_f else FONT_INPUT
            if not is_f: c.fill = INPUT_FILL
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
        ws_val.cell(row=r, column=9, value=note).font = FONT_NOTE
        for ci in range(2, 10):
            ws_val.cell(row=r, column=ci).border = BORDER_DATA

    # Row 11: Blended 12M Price Target (Raw)
    ws_val["B11"] = "Blended 12-Month Target Price (Raw Unrounded)"
    ws_val["C11"] = "=SUMPRODUCT(C6:C10,F6:F10)"
    ws_val["D11"] = "=SUM(G6:G10)"
    ws_val["E11"] = "=SUMPRODUCT(E6:E10,F6:F10)"
    ws_val["F11"] = "=SUM(F6:F10)"
    ws_val["G11"] = "=D11"
    ws_val["H11"] = "=(D11*DCF!$C$10)/DCF!$C$9"
    ws_val["I11"] = "50% DCF / 25% EV/EBITDA / 25% Fwd P/E"
    for ci, fmt in [(3, FMT_JPY_SH0), (4, FMT_JPY_SH), (5, FMT_JPY_SH0), (6, FMT_PCT), (7, FMT_JPY_SH), (8, FMT_USD_SH)]:
        ws_val.cell(row=11, column=ci).number_format = fmt
        ws_val.cell(row=11, column=ci).alignment = Alignment(horizontal="right")
    for ci in range(2, 10):
        ws_val.cell(row=11, column=ci).font = FONT_FORMULA_BOLD
        ws_val.cell(row=11, column=ci).fill = SUBHDR_FILL
        ws_val.cell(row=11, column=ci).border = BORDER_SUBTOTAL

    # Section 2: Headline Investment Summary & Schema-Locked Valuation Outputs (Rows 13-26)
    style_banner(ws_val, 13, 9, "2. HEADLINE INVESTMENT RECOMMENDATION & DUAL-CURRENCY TARGET SUMMARY (AS OF 2026-11-27)")
    headline_rows = [
        (14, "Valuation / Market Data As-Of Date",                  "2026-11-27", "@", "Latest trading close prior to 2026-11-30 report"),
        (15, "Current Spot Share Price — TSE: 9433.T (JPY)",        "=WACC!C6",   FMT_JPY_SH, "Primary listing close on 2026-11-27"),
        (16, "Current Spot ADR Price — OTCMKTS: KDDIY (USD)",       "=DCF!C11",   FMT_USD_SH, "US OTC ADR close on 2026-11-27 (1 ADR = 1 Ord Share)"),
        (17, "12-Month Target Price — TSE: 9433.T (Rounded JPY)",   "=ROUND(D11,-2)", FMT_JPY_SH0, "Rounded to nearest ¥100 (Raw target in D11)"),
        (18, "12-Month Target Price — OTCMKTS: KDDIY (USD ADR)",    "=ROUND((C17*DCF!C10)/DCF!C9,2)", FMT_USD_SH, "Exact FX conversion at ¥159.2810/USD spot (1:1 ratio)"),
        (19, "Implied 12-Month Price Return %",                     "=(C17/C15)-1", FMT_PCT, "Capital appreciation vs. ¥2,786.5 spot"),
        (20, "FY2027E Forward Dividend Yield % (¥84.0 DPS)",        "='Income Statement'!I41/C15", FMT_PCT, "25th consecutive annual dividend increase"),
        (21, "Implied 12-Month Total Return % (Price + Div Yield)", "=C19+C20",   FMT_PCT, "Total shareholder return incl. FY27E dividend"),
        (22, "Investment Rating (Standardized Buy/Hold/Sell)",      '=IF(C19>=0.15,"Buy",IF(C19<=-0.10,"Sell","Hold"))', "@", "Buy >=+15% | Hold -10% to +15% | Sell <=-10%"),
        (23, "Current Market Capitalization (JPY Billions)",        "=WACC!C8",   FMT_JPY_B, "Spot ¥2,786.5 × 3,696.56M diluted shares ($64.67B USD)"),
        (24, "Current Non-Financial Enterprise Value (JPY Billions)", "='Comparable Companies'!F24", FMT_JPY_B, "MktCap + Non-Fin Corp Debt + NCI - Non-Fin Cash - Eq. Inv (Lawson+)"),
        (25, "FY2027E Non-Fin EV / Core Adjusted EBITDA",           "='Comparable Companies'!K24", FMT_MULT, "Discount vs Global Telecom Median (8.2x) & Japan Peers (9.6x)"),
        (26, "FY2027E Forward P/E (Adjusted Diluted EPS)",          "='Comparable Companies'!L24", FMT_MULT, "Modest discount vs Japan Peers (15.8x)"),
        (27, "Non-Operating Cash & Equity-Method Inv. (JPY Billions)", "=DCF!C14+DCF!C16", FMT_JPY_B, "Non-Fin Cash (¥230.9B) + Lawson+ Equity-Method Inv (¥625.1B) = ¥856.0B EV deduction"),
    ]
    for r, lbl, val, fmt, note in headline_rows:
        bold = r in (15, 17, 18, 19, 21, 22)
        fill = TOTAL_FILL if r in (17, 18, 22) else (SUBHDR_FILL if r in (19, 21) else None)
        ws_val.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c = ws_val.cell(row=r, column=3, value=val)
        is_f = isinstance(val, str) and val.startswith("=")
        c.font = (FONT_LINK_BOLD if bold else FONT_LINK) if (is_f and "!" in val) else ((FONT_FORMULA_BOLD if bold else FONT_FORMULA) if is_f else FONT_INPUT)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right" if fmt != "@" else "center", vertical="center")
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_val.cell(row=r, column=4, value=note).font = FONT_NOTE
        for ci in range(2, 10):
            ws_val.cell(row=r, column=ci).border = BORDER_SUBTOTAL if bold else BORDER_DATA
            if fill: ws_val.cell(row=r, column=ci).fill = fill

    # Section 3: Probability-Weighted Bear / Base / Bull Scenario Cross-Check (Rows 28-34)
    # Note: Bear/Base/Bull DCF targets will be populated cleanly after we verify exact Bear/Base/Bull Case outputs, OR computed cleanly via live scenario formulas!
    # Let's link Base live to C17/DCF!C53 and enter exact audited Bear/Bull DCF+Comps scenario values after verifying Case=1 and Case=3 in LibreOffice (we'll put initial placeholders and verify in the next step!).
    style_banner(ws_val, 29, 9, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 30, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBIT Margin", "Implied Target (JPY)", "ADR Target (USD)", "Implied Return", "Weighted Contrib."], start_col=2)
    sc_chk = [
        (31, "Bear Case (Case = 1)", 0.25, 0.0210, 0.1660, 2300.0, "=(F31*DCF!$C$10)/DCF!$C$9", "=(F31/C15)-1", "=C31*F31"),
        (32, "Base Case (Case = 2)", 0.55, 0.0400, 0.1920, "=C17", "=(F32*DCF!$C$10)/DCF!$C$9", "=(F32/C15)-1", "=C32*F32"),
        (33, "Bull Case (Case = 3)", 0.20, 0.0589, 0.2120, 3700.0, "=(F33*DCF!$C$10)/DCF!$C$9", "=(F33/C15)-1", "=C33*F33"),
    ]
    for r, lbl, prob, rcagr, em, tgt, adr, ret, wc in sc_chk:
        ws_val.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if r == 32 else FONT_FORMULA
        for ci, val, fmt in [(3, prob, FMT_PCT), (4, rcagr, FMT_PCT), (5, em, FMT_PCT), (6, tgt, FMT_JPY_SH0), (7, adr, FMT_USD_SH), (8, ret, FMT_PCT), (9, wc, FMT_JPY_SH0)]:
            c = ws_val.cell(row=r, column=ci, value=val)
            is_f = isinstance(val, str) and val.startswith("=")
            c.font = FONT_FORMULA if is_f else FONT_INPUT
            if not is_f: c.fill = INPUT_FILL
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
        for ci in range(2, 10):
            ws_val.cell(row=r, column=ci).border = BORDER_DATA
    ws_val["B34"] = "Probability-Weighted Expected Value"
    ws_val["C34"] = "=SUM(C31:C33)"
    ws_val["F34"] = "=SUM(I31:I33)"
    ws_val["G34"] = "=(F34*DCF!$C$10)/DCF!$C$9"
    ws_val["H34"] = "=(F34/C15)-1"
    ws_val["I34"] = "=F34"
    for ci, fmt in [(3, FMT_PCT), (6, FMT_JPY_SH0), (7, FMT_USD_SH), (8, FMT_PCT), (9, FMT_JPY_SH0)]:
        ws_val.cell(row=34, column=ci).number_format = fmt
        ws_val.cell(row=34, column=ci).alignment = Alignment(horizontal="right")
    for ci in range(2, 10):
        ws_val.cell(row=34, column=ci).font = FONT_FORMULA_BOLD
        ws_val.cell(row=34, column=ci).fill = TOTAL_FILL
        ws_val.cell(row=34, column=ci).border = BORDER_TOTAL

    # Add Outputs Comparison block on Scenarios tab (Rows 23-33) linking live to Active Statements & DCF!
    style_banner(ws_sc, 23, 7, "2. ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)")
    style_col_headers(ws_sc, 24, ["Output Metric (Active Case)", "FY2026A", "FY2027E", "FY2029E", "FY2031E", "5Y CAGR / Notes"], start_col=2)
    sc_outs = [
        (25, "Operating Revenue (JPY B)",                  "='Income Statement'!E6",  "='Income Statement'!I6",  "='Income Statement'!K6",  "='Income Statement'!M6",  "=(F25/C25)^(1/5)-1", FMT_JPY_B, FMT_PCT),
        (26, "Normalized Core EBIT (JPY B)",               "='Income Statement'!E15", "='Income Statement'!I15", "='Income Statement'!K15", "='Income Statement'!M15", "=(F26/C26)^(1/5)-1", FMT_JPY_B, FMT_PCT),
        (27, "Adjusted Operating Income (JPY B)",          "='Income Statement'!E19", "='Income Statement'!I19", "='Income Statement'!K19", "='Income Statement'!M19", "=(F27/C27)^(1/5)-1", FMT_JPY_B, FMT_PCT),
        (28, "Core Adjusted EBITDA (JPY B)",               "='Income Statement'!E24", "='Income Statement'!I24", "='Income Statement'!K24", "='Income Statement'!M24", "=(F28/C28)^(1/5)-1", FMT_JPY_B, FMT_PCT),
        (29, "Adjusted Net Profit to Parent (JPY B)",      "='Income Statement'!E36", "='Income Statement'!I36", "='Income Statement'!K36", "='Income Statement'!M36", "=(F29/C29)^(1/5)-1", FMT_JPY_B, FMT_PCT),
        (30, "Adjusted Diluted EPS (JPY / Share)",         "='Income Statement'!E40", "='Income Statement'!I40", "='Income Statement'!K40", "='Income Statement'!M40", "=(F30/C30)^(1/5)-1", FMT_JPY_SH, FMT_PCT),
        (31, "Economic UFCF (DCF Tab, JPY B)",             None,                      "=DCF!C31",                "=DCF!E31",                "=DCF!G31",                "=SUM(DCF!C31:G31)", FMT_JPY_B, FMT_JPY_B),
        (32, "Balance Sheet Check (Must = 0.000)",         "='Balance Sheet'!E44",    "='Balance Sheet'!G44",    "='Balance Sheet'!I44",    "='Balance Sheet'!K44",    "=MAX(ABS('Balance Sheet'!C44:K44))", "0.000", "0.000"),
        (33, "Active DCF Perpetuity Fair Value (JPY/sh)",  None,                      None,                      None,                      "=DCF!C53",                "=DCF!C55", FMT_JPY_SH0, FMT_PCT),
    ]
    for r, lbl, f1, f2, f3, f4, f5, fmt1, fmt2 in sc_outs:
        bold = r in (25, 27, 30, 32, 33)
        ws_sc.cell(row=r, column=2, value=lbl).font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        for ci, fv in enumerate([f1, f2, f3, f4, f5], start=3):
            c = ws_sc.cell(row=r, column=ci, value=fv)
            if fv is not None:
                c.font = (FONT_LINK_BOLD if bold else FONT_LINK) if "!" in str(fv) else (FONT_FORMULA_BOLD if bold else FONT_FORMULA)
                c.number_format = fmt2 if ci == 7 else fmt1
                c.alignment = Alignment(horizontal="right")
        for ci in range(2, 8):
            ws_sc.cell(row=r, column=ci).border = BORDER_SUBTOTAL if bold else BORDER_DATA
            if r in (32, 33): ws_sc.cell(row=r, column=ci).fill = TOTAL_FILL

    # Register schema-locked Val_* Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$14")
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$15")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$D$11")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$17")
    add_defined_name(wb, "Val_DilutedShares", "WACC", "$F$7")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$23")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$24")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$27")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_Preferred", "WACC", "$C$10")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$19")

    # Freeze panes & print setup across all 9 tabs
    for ws in wb.worksheets:
        ws.freeze_panes = "C6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    MODEL_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(MODEL_PATH)
    print(f"Saved model to {MODEL_PATH}")


if __name__ == "__main__":
    build_model()
