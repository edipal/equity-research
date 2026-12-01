#!/usr/bin/env python3
"""Verified primary-source historical financials, peer comps, and scenario assumptions for Capital One (NYSE: COF)."""

# Market Anchor (Yahoo Finance NYSE Close 2026-11-30)
MARKET = {
    "ticker": "COF",
    "company": "Capital One Financial Corporation",
    "as_of_date": "2026-11-30",
    "price": 183.87,
    "week52_low": 174.24,
    "week52_high": 259.64,
    "shares_basic_q326": 601.533,   # Q3 2026 10-Q period-end common shares (M)
    "shares_diluted_q326": 609.5,   # Q3 2026 10-Q Q3 weighted-avg diluted shares (M)
    "shares_tsm_current": 603.8,    # 601.533M period-end + ~2.27M unvested RSUs/dilutive awards [ASSUMPTION]
    "beta": 1.09,                   # 5Y monthly beta (yfinance 1.088)
    "rf": 0.0492,                   # 10Y US Treasury yield (^TNX 2026-11-30: 4.923%)
    "erp": 0.0550,                  # Institutional U.S. ERP reflecting card-cycle & policy risk [ASSUMPTION]
    "div_rate": 3.20,               # $0.80/qtr annualized (raised Nov 2025)
    "street_target_mean": 252.61,   # Yahoo Finance 22 analysts ($213.36 - $290.00)
}

# Historical Periods: FY2021A, FY2022A, FY2023A, FY2024A, FY2025A, LTM 3Q26
HIST_COLS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26"]
PROJ_COLS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
ALL_COLS = HIST_COLS + PROJ_COLS

# Verified Primary SEC Filing Historicals ($ Millions except per-share & ratios)
# Sources: FY2023 10-K (2024-02-23), FY2025 10-K (2026-02-19), Q3 2026 10-Q (2026-11-03), Q3 2026 Supplement (2026-10-20)
HIST_IS = {
    # Segment Net Revenue (exact to Consolidated Total Net Revenue)
    "rev_cc_dom":   [17448.0, 20979.0, 24282.0, 26692.0, 37322.0, 44330.0],  # Domestic Card
    "rev_cc_other": [1432.0,  1376.0,  1387.0,  1472.0,  2238.0,  2664.0],   # Personal Loans + Intl Card (UK/Canada)
    "rev_cons_nii": [8448.0,  8965.0,  8713.0,  8023.0,  8758.0,  9487.0],   # Consumer Banking NII
    "rev_cons_fee": [554.0,   469.0,   589.0,   695.0,   1675.0,  2853.0],   # Consumer Banking Non-II (incl. Global Payment Network!)
    "rev_comm":     [3301.0,  3590.0,  3520.0,  3601.0,  3655.0,  3590.0],   # Commercial Banking Total Net Rev
    "rev_other":    [-748.0,  -1129.0, -1704.0, -1371.0, -214.0,  84.0],     # Corporate Treasury / Other
    # Consolidated IS Lines
    "int_income":   [25769.0, 31237.0, 41938.0, 46034.0, 58696.0, 66202.0],
    "int_expense":  [1598.0,  4123.0,  12697.0, 14826.0, 15818.0, 16331.0],
    "nii":          [24171.0, 27114.0, 29241.0, 31208.0, 42878.0, 49871.0],
    "nonii_inter":  [3860.0,  4606.0,  4793.0,  4882.0,  6443.0,  8485.0],   # Discount & Interchange fees, net
    "nonii_svc":    [1578.0,  1625.0,  1667.0,  1976.0,  2849.0,  3257.0],   # Service charges & customer fees
    "nonii_other":  [826.0,   905.0,   1086.0,  1046.0,  1264.0,  1395.0],   # Net securities gains/(losses) + Other
    "provision":    [-1944.0, 5847.0,  10426.0, 11716.0, 20655.0, 14115.0],  # FY25 includes $8,767M Discover non-PCD Day-2 build
    "nie_mktg":     [2871.0,  4017.0,  4009.0,  4562.0,  5884.0,  6686.0],   # Marketing expense
    "nie_sal":      [7421.0,  8425.0,  9302.0,  9398.0,  12471.0, 14603.0],  # Salaries & benefits (incl. SBC!)
    "nie_amort":    [29.0,    70.0,    82.0,    77.0,    1326.0,  2032.0],   # Amortization of intangibles
    "nie_other_op": [6249.0,  6651.0,  6923.0,  7449.0,  10817.0, 12384.0],  # Occupancy, Prof Svcs, Comms/Data, Other (incl. integration)
    "tax":          [3415.0,  1880.0,  1158.0,  1163.0,  193.0,   2694.0],
    "disc_ops":     [-4.0,    0.0,     0.0,     3.0,     365.0,   373.0],
    "pref_div":     [274.0,   228.0,   228.0,   228.0,   252.0,   260.0],    # Preferred stock dividends
    "part_other":   [151.0,   88.0,    77.0,    77.0,    20.0,    112.0],    # Participating securities + pref redemption impact
    "dil_shares":   [444.2,   393.2,   383.4,   383.6,   541.3,   621.4],
    "sbc_memo":     [331.0,   314.0,   513.0,   569.0,   776.0,   721.0],
    "integ_memo":   [0.0,     0.0,     0.0,     234.0,   1109.0,  1546.0],   # Discover + Brex integration costs (in OpEx)
    "adj_ni_comm":  [11965.0, 7044.0,  4799.0,  5356.0,  10608.0, 12868.0],  # Reconciled Non-GAAP Adj NI to Common
    "avg_iea":      [389336.0,406646.0,441238.0,453481.0,546685.0,612738.0], # Average Interest-Earning Assets
    "avg_loans":    [257328.0,293839.0,312173.0,318096.0,397219.0,449774.0], # Average Loans
    "nco_dollars":  [2234.0,  3973.0,  8414.0,  10748.0, 13102.0, 14451.0],  # Net Charge-Offs ($)
    "dps":          [2.40,    2.40,    2.40,    2.40,    2.60,    3.20],     # Annualized DPS (Q4 25 raised to $0.80/qtr)
    # Geographic Revenue Split (U.S. vs International [U.K. & Canada]; International Card rev from 10-K/10-Q)
    "geo_intl":     [1432.0,  1376.0,  1387.0,  1472.0,  1483.0,  1618.0],   # U.K. & Canada Card Net Revenue
}

# Verified Primary SEC Filing Balance Sheet ($ Millions, Period-End; LTM 3Q26 = Sept 30, 2026)
HIST_BS = {
    "cash_equiv":   [21746.0, 30856.0, 43297.0, 43230.0, 57434.0, 48889.0],  # Cash & due from banks + IB deposits
    "restr_cash":   [308.0,   400.0,   458.0,   441.0,   4659.0,  442.0],    # Restricted cash for securitization
    "inv_sec":      [95261.0, 76919.0, 79117.0, 83013.0, 91051.0, 89771.0],  # AFS + HTM Investment Securities
    "loans_hfi":    [277340.0,312331.0,320472.0,327775.0,453622.0,462530.0], # Gross Loans HFI
    "acl":          [11430.0, 13240.0, 15296.0, 16258.0, 23409.0, 22739.0],  # Allowance for Credit Losses (positive magnitude, subtracted)
    "loans_hfs":    [5888.0,  203.0,   854.0,   202.0,   760.0,   636.0],    # Loans Held for Sale
    "ppe":          [4257.0,  4351.0,  4375.0,  4511.0,  5602.0,  6158.0],   # Premises & equipment, net
    "goodwill":     [14782.0, 14777.0, 15065.0, 15059.0, 28509.0, 31880.0],  # Goodwill (Discover +$13.4B; Brex +$3.1B)
    "intangibles":  [111.0,   159.0,   310.0,   233.0,   16578.0, 15569.0],  # Other intangible assets
    "other_assets": [24118.0, 28493.0, 29812.0, 31938.0, 34203.0, 39731.0],  # Interest rec + Other assets (exact plug to Total Assets)
    # Liabilities
    "deposits":     [310980.0,332992.0,348413.0,362707.0,475771.0,480697.0], # Total Deposits
    "sec_debt":     [14994.0, 16973.0, 18043.0, 14264.0, 12853.0, 11280.0],  # Securitized debt obligations
    "other_debt":   [28092.0, 31742.0, 31813.0, 31287.0, 38147.0, 38494.0],  # Senior/sub notes + fed funds + other borrowings
    "other_liab":   [17286.0, 20960.0, 22106.0, 21102.0, 28622.0, 32740.0],  # Interest payable + Other liabilities
    # Stockholders' Equity (separating Preferred carrying value from Common APIC for institutional bank clarity!)
    "pref_stock":   [4845.0,  4845.0,  4845.0,  4845.0,  5407.0,  4419.0],   # Noncumulative perpetual preferred carrying value
    "comm_apic":    [29274.0, 29887.0, 30703.0, 31590.0, 58631.0, 59985.0],  # Common Stock + APIC ex-Preferred carrying value
    "ret_earn":     [51006.0, 57184.0, 60945.0, 64505.0, 65192.0, 72213.0],  # Retained Earnings
    "aoci":         [374.0,   -9916.0, -8268.0, -9286.0, -5468.0, -10008.0], # AOCI
    "treasury":     [-24470.0,-29418.0,-30136.0,-30870.0,-10146.0,-16953.0], # Treasury Stock
    # Regulatory Capital & Share Data
    "eop_shares":   [413.9,   381.3,   380.4,   381.2,   625.1,   601.533],  # Period-end common shares (M)
    "cet1_cap":     [43501.0, 44731.0, 47615.0, 50807.0, 73048.0, 71745.0],  # Basel III Standardized CET1 ($M)
    "rwa":          [332069.0,357920.0,369206.0,377145.0,511794.0,520429.0], # Basel III Standardized RWA ($M)
    "dtl_intang":   [300.0,   350.0,   380.0,   400.0,   4211.0,  4003.0],   # DTL on goodwill/intangibles (reconciles COF reported TCE!)
    # Loan Sub-Portfolios (Period-End)
    "loans_cc":     [114612.0,137730.0,154547.0,162508.0,279570.0,276360.0],
    "loans_cons":   [78273.0, 79925.0, 75437.0, 78092.0, 84790.0, 94043.0],
    "loans_comm":   [84455.0, 94676.0, 90488.0, 87175.0, 89262.0, 92127.0],
}

# Verified Historical Cash Flow Summary ($ Millions; LTM 3Q26 = FY25 + 9M26 - 9M25)
HIST_CF = {
    "cfo":          [12310.0, 13809.0, 20575.0, 18159.0, 27718.0, 28010.0],
    "da":           [3481.0,  3210.0,  3226.0,  3237.0,  5260.0,  6266.0],
    "capex":        [-698.0,  -934.0,  -961.0,  -1204.0, -1578.0, -1756.0],
    "cfi":          [-31501.0,-29738.0,-21920.0,-26410.0,-444.0,  -34512.0],
    "cff":          [474.0,   25131.0, 13844.0, 8167.0,  -8852.0, -2694.0],
    "comm_div_pd":  [-1148.0, -950.0,  -931.0,  -932.0,  -1516.0, -2000.0],
    "pref_div_pd":  [-274.0,  -228.0,  -228.0,  -228.0,  -252.0,  -260.0],
    "buybacks":     [-7605.0, -4948.0, -718.0,  -734.0,  -4099.0, -10744.0],
}

# Scenario Drivers (FY2026E..FY2031E) — [Bear (Case 1), Base (Case 2), Bull (Case 3)]
# Institutionally calibrated through-cycle credit card bank underwriting:
# - Historical FY24 Prov/Avg Loans = 3.68%, FY23 = 3.34%, LTM 3Q26 = 3.14% (incl. $657M reserve releases)
# - Base Case models realistic 3.30%-3.40% through-cycle Provision rate (NCOs + CECL loan-growth reserve builds),
#   NIM moderating gradually from 8.15% -> 7.80%, higher 2027 marketing (11.2% per Q3 call), 51.2% steady-state GAAP Efficiency,
#   and 11.5% Target CET1 floor (250 bps above 9.0% Fed SCB minimum).
SCENARIOS = {
    # 1 = Bear (U.S. consumer slowdown / card NCO spike / APR/interchange pressure / 12.0% CET1 floor)
    1: {
        "name": "Bear Case",
        "cc_loan_gr":    [0.005, 0.010, 0.018, 0.022, 0.025, 0.025],
        "cons_loan_gr":  [0.105, 0.020, 0.025, 0.025, 0.025, 0.025],
        "comm_loan_gr":  [0.035, 0.010, 0.015, 0.020, 0.020, 0.020],
        "nim":           [0.0805,0.0765,0.0745,0.0735,0.0730,0.0725],
        "nonii_gr":      [0.240, 0.015, 0.020, 0.025, 0.025, 0.025],
        "prov_rate":     [0.0315,0.0395,0.0385,0.0365,0.0355,0.0350],
        "opex_ex_mkt_r": [0.455, 0.450, 0.442, 0.438, 0.435, 0.432],
        "mktg_r":        [0.105, 0.105, 0.102, 0.100, 0.100, 0.100],
        "tax_rate":      [0.215, 0.230, 0.230, 0.230, 0.230, 0.230],
        "target_cet1":   0.1200,                                      # 12.00% Target CET1 floor (300bps stress cushion)
        "dps_growth":    0.020,
        "beta":          1.18,                                        # Ke = 4.92% + 1.18*5.50% = 11.41%
        "term_g":        0.0225,                                      # 2.25% Perpetuity growth
        "exit_pe":       8.0,
        "fwd_pe_mult":   8.0,
    },
    # 2 = Base (Soft landing / $2.7B Discover synergies realized / normalized 3.30%-3.40% prov / 11.5% CET1 floor)
    2: {
        "name": "Base Case",
        "cc_loan_gr":    [0.010, 0.025, 0.035, 0.038, 0.038, 0.035],  # FY26E +1.0% (legacy Discover runoff), then 2.5%-3.8%
        "cons_loan_gr":  [0.120, 0.045, 0.040, 0.038, 0.035, 0.035],  # Auto +12% in FY26E, moderating to 3.5%-4.5%
        "comm_loan_gr":  [0.038, 0.030, 0.032, 0.032, 0.030, 0.030],
        "nim":           [0.0815,0.0805,0.0795,0.0788,0.0785,0.0780], # Structural ~7.8%-8.1% NIM (down from 8.41% Q3 peak)
        "nonii_gr":      [0.275, 0.075, 0.060, 0.050, 0.045, 0.042],  # Durbin-exempt debit + credit network + Brex, partly offset by V/MA settlement
        "prov_rate":     [0.0305,0.0335,0.0335,0.0330,0.0330,0.0328], # Through-cycle NCO (~3.10%) + CECL growth reserve build (~0.20%)
        "opex_ex_mkt_r": [0.448, 0.425, 0.415, 0.408, 0.405, 0.402],  # Discover $1.5B expense synergy + integration roll-off
        "mktg_r":        [0.105, 0.112, 0.108, 0.105, 0.104, 0.103],  # Models management's flagged 2027 marketing step-up!
        "tax_rate":      [0.215, 0.230, 0.230, 0.230, 0.230, 0.230],
        "target_cet1":   0.1150,                                      # 11.50% Target CET1 floor (250bps buffer over 9.0% Fed min+SCB)
        "dps_growth":    0.060,                                       # 6% annual DPS growth ($3.20 -> $3.39 -> $3.60...)
        "beta":          1.09,                                        # Live 5Y beta 1.09 -> Ke = 4.92% + 1.09*5.50% = 10.92%
        "term_g":        0.0275,                                      # 2.75% Perpetuity growth (<= 3.5%, < Ke)
        "exit_pe":       10.0,                                        # 10.0x Exit P/E (aligned with 10.0x bank peer median)
        "fwd_pe_mult":   10.0,                                        # 10.0x FY27E GAAP P/E (inline with bank peer median)
    },
    # 3 = Bull (Closed-loop network share gains + Brex B2B breakout + benign 2.9% prov + 11.0% CET1 floor)
    3: {
        "name": "Bull Case",
        "cc_loan_gr":    [0.015, 0.045, 0.055, 0.055, 0.050, 0.045],
        "cons_loan_gr":  [0.130, 0.060, 0.055, 0.050, 0.045, 0.045],
        "comm_loan_gr":  [0.042, 0.045, 0.045, 0.045, 0.040, 0.040],
        "nim":           [0.0822,0.0830,0.0825,0.0820,0.0815,0.0810],
        "nonii_gr":      [0.290, 0.115, 0.095, 0.080, 0.070, 0.065],
        "prov_rate":     [0.0295,0.0295,0.0290,0.0290,0.0288,0.0285],
        "opex_ex_mkt_r": [0.442, 0.410, 0.392, 0.382, 0.376, 0.372],
        "mktg_r":        [0.105, 0.110, 0.104, 0.100, 0.098, 0.096],
        "tax_rate":      [0.215, 0.225, 0.225, 0.225, 0.225, 0.225],
        "target_cet1":   0.1100,                                      # 11.00% Target CET1 floor (200bps buffer)
        "dps_growth":    0.080,
        "beta":          1.00,                                        # Closed-loop network re-rating -> Ke = 10.42%
        "term_g":        0.0300,                                      # 3.00% Perpetuity growth
        "exit_pe":       11.5,
        "fwd_pe_mult":   11.5,
    },
}

# Verified 10-Peer Bank & Credit Card Comparable Universe (SEC Q3 2026 10-Q/8-K & Yahoo Finance 2026-11-30)
# Format: (Name, Ticker, Subsector, Price, MktCap_B, Assets_B, TBVPS, BVPS, ROTCE, EffRatio, CET1, FwdPE, DivYield)
PEERS = [
    ("American Express Co.",     "AXP",  "Card / Network",    315.85, 211.8, 295.0,  45.95,  48.72, 0.395, 0.720, 0.106, 15.62, 0.011),
    ("Synchrony Financial",      "SYF",  "Consumer Card",      68.20,  21.2, 121.0,  42.84,  47.70, 0.243, 0.359, 0.129,  6.51, 0.018),
    ("Bread Financial Holdings", "BFH",  "Consumer Card",      92.32,   3.5,  22.5,  71.61,  90.45, 0.197, 0.475, 0.125,  6.64, 0.011),
    ("Ally Financial Inc.",      "ALLY", "Auto / Digital",     38.38,  11.5, 192.0,  42.60,  43.24, 0.106, 0.620, 0.102,  6.39, 0.036),
    ("JPMorgan Chase & Co.",     "JPM",  "Universal Bank",    322.31, 855.9,5091.5, 112.39, 132.24, 0.216, 0.519, 0.148, 12.60, 0.020),
    ("Bank of America Corp.",    "BAC",  "Universal Bank",     48.64, 335.6,3427.7,  32.64,  42.87, 0.136, 0.619, 0.118,  9.39, 0.026),
    ("Wells Fargo & Company",    "WFC",  "Universal Bank",     81.39, 244.3,2253.3,  44.54,  52.91, 0.164, 0.636, 0.112, 10.18, 0.025),
    ("Citigroup Inc.",           "C",    "Universal Bank",    117.12, 193.9,2657.2, 101.59, 115.61, 0.115, 0.585, 0.128,  8.97, 0.023),
    ("U.S. Bancorp",             "USB",  "Super-Regional",     58.68,  91.4, 703.0,  26.22,  38.12, 0.196, 0.574, 0.108, 10.01, 0.036),
    ("PNC Financial Services",   "PNC",  "Super-Regional",    220.03,  87.3, 627.8, 123.59, 157.15, 0.154, 0.593, 0.106, 10.31, 0.036),
]
