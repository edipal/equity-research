# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: The Toronto-Dominion Bank (`NYSE: TD` / `TSX: TD.TO`)**
- **Report Date:** November 30, 2026 | **Valuation / Spot Price As-Of Date:** November 27, 2026
- **Reporting & Primary Modeling Currency:** Canadian Dollars (CAD, IFRS) | **Dual-Listing FX Parity:** `1.4245` CAD/USD (`CAD=X`, 1:1 ratio)
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Model Reference:** `research/companies/TD/models/TD_Financial_Model_2026-11-30.xlsx` (Audited via `recalc_xlsx.py` — 1,456 formulas, 0 errors, 0 uncached; `validate_dcf.py` — `PASS`, 0 errors)

---

## 1. EXECUTIVE VALUATION SUMMARY & HEADLINE CALL

We initiate coverage of **The Toronto-Dominion Bank (`TSX: TD.TO` / `NYSE: TD`)** with a **`HOLD`** rating and a **12-Month Target Price of C$172.00** (unrounded `C$171.92`) on the TSX and **US$120.74** (unrounded `US$120.69` at spot FX `1.4245`) on the NYSE. Against the November 27, 2026 closing prices of **C$166.23** (`TD.TO`) and **US$116.90** (`TD`), our target implies **`+3.5%` price upside in CAD (`+3.3%` in USD)** and **`+6.2%` 12-month total return in CAD (`+6.1%` in USD)** inclusive of TD's **2.8% FY2027E dividend yield** (projected DPS of **C$4.60**). Under our standardized rating framework (`Buy >= +15.0%`, `Hold -10.0% to +15.0%`, `Sell <= -10.0%`), TD's risk/reward is evenly balanced.

| Headline Valuation Metric | TSX (`TD.TO`, CAD) | NYSE (`TD`, USD) | Notes / Source |
|---|---:|---:|---|
| **Standardized Investment Rating** | **HOLD** | **HOLD** | `-10.0%` to `+15.0%` 12M expected return band |
| **Current Share Price (2026-11-27 Close)** | **C$166.23** | **US$116.90** | Yahoo Finance (`CAD=X = 1.4245`, 1:1 ratio) |
| **12-Month Target Price (Rounded)** | **C$172.00** | **US$120.74** | Unrounded: `C$171.92` / `US$120.69` |
| **Implied 12-Month Price Return** | **+3.5%** | **+3.3%** | `C$172.00 / C$166.23 - 1` (`+3.47%`) |
| **FY2027E Dividend Yield** | **+2.8%** | **+2.8%** | Projected FY27E DPS `C$4.60` (`41.5%` payout) |
| **Implied 12-Month Total Return** | **+6.2%** | **+6.1%** | Price return + dividend yield |
| **Fully Diluted Shares / Market Cap** | **1,644.6M / C$273.4B** | **1,644.6M / US$191.9B** | Q3 FY26 diluted basis (`Val_DilutedShares`) |
| **Implied Target FY2027E P/E** | **15.5x** | **15.5x** | vs. FY27E IFRS Diluted EPS `C$11.08` |
| **Implied Target P/TBV (FY27E EOP)** | **3.01x** | **3.01x** | vs. FY27E Ending TBVPS `C$57.22` |
| **Cost of Equity (`Ke` / Equity WACC) / `g`** | **8.72% / 3.25%** | **8.72% / 3.25%** | CAD CAPM WACC = Ke (`3.65% Rf + 0.868×5.50% + 0.30% AML`) |
| **Probability-Weighted Expected Value** | **C$169.20 (+1.8%)** | **US$118.78 (+1.6%)** | 20% Bear (`C$110.78`) / 60% Base (`C$171.92`) / 20% Bull (`C$219.45`) |

### Core Valuation Conclusion

TD's strategic reset under CEO Raymond Chun has been extraordinarily well executed: monetizing the Schwab stake for **C$21.0 billion** (`+238 bps` CET1), redeploying surplus capital into **C$22.7 billion** of cumulative buybacks across FY2026E–FY2027E, restoring U.S. Banking ROE to **10.2%** (Q3 FY2026), and generating record earnings across Canadian P&C, Wealth Management & Insurance, and Wholesale Banking. However, with `TD.TO` having rallied **+45.5%** off its 52-week low (`C$114.21`) to **C$166.23** (**2.98x** Q3 FY26 P/TBV; **15.0x** FY27E IFRS EPS — matching unencumbered domestic leader Royal Bank of Canada's `15.0x` forward P/E), the market has already priced in full realization of TD's ~16% medium-term ROE trajectory and substantial buyback accretion while assigning minimal residual discount for the active OCC **US$434 billion** U.S. asset cap and 2027 SAR lookback execution risk.

---

## 2. BANK VALUATION METHODOLOGY: WHY EQUITY-LEVEL `Ke` IS MANDATORY

Industrial enterprise-value frameworks (**Corporate WACC** and **EV/EBITDA**) are **structurally invalid** for regulated deposit-taking financial institutions like TD:
1. **Liabilities Are Operating Raw Materials, Not Financing Debt:** TD's **C$1,260.7 billion** of deposits, **C$229 billion** of repurchase agreements, and wholesale funding are direct earning-asset funding inputs whose interest cost is already captured inside Net Interest Income (NII). Adding deposits or funding debt into "Enterprise Value" or weighting them in WACC produces economically meaningless capital structures.
2. **Regulatory Capital Governs Distributable Cash Flow:** A bank's true free cash flow to common shareholders is NOT industrial `NOPAT + D&A - CapEx - ΔNWC`, but rather **Excess-Capital Distributable Equity Cash Flow**: common net income minus the incremental Common Equity Tier 1 (CET1) capital required to fund Risk-Weighted Asset (RWA) growth at management's target regulatory CET1 floor (**13.0%** per TD's Q3 FY2026 guidance).
3. **100% Equity-Level Currency-Matched Valuation:** Accordingly, our model values TD strictly at the **common equity level (`100%` equity weight, `Net Debt = 0`)** in Canadian Dollars (CAD), blending three institutional bank valuation methodologies — **50% Excess-Capital Equity DDM**, **25% Justified P/TBV vs. ROTCE**, and **25% Forward P/E Trading Comps** — cross-checked independently by **Residual Income (Excess Return on Equity)** and **Exit P/E DDM** (`0%` weight each).

---

## 3. COST OF EQUITY (`Ke`) BUILD (CAD CAPM)

All cash flows and discount rates are currency-matched in **Canadian Dollars (CAD)** (`WACC` tab):

| CAPM Component | Value | Source / Analytical Basis |
|---|---:|---|
| **Risk-Free Rate (`Rf`) — Canada 10-Year GoC Yield** | **3.65%** | Bank of Canada 10Y benchmark yield verified Nov 26–27, 2026 (`Val_RiskFreeRate`) |
| **Raw Equity Beta (`β`, 5-Year Monthly)** | **0.868** | Yahoo Finance 5Y monthly beta for `TD.TO` / `TD` (as of Nov 27, 2026) |
| **Canada Equity Risk Premium (`ERP`)** | **5.50%** | Institutional CAD implied ERP `[ASSUMPTION]` |
| **Beta × ERP** | **4.77%** | `0.868 × 5.50% = 4.774%` |
| **U.S. OCC Asset-Cap & AML Remediation Risk Premium** | **+0.30%** | `+30 bps` idiosyncratic regulatory/monitorship overhang `[ASSUMPTION]` |
| **Base Case Cost of Equity (`Ke`)** | **8.72%** | `3.65% + 4.774% + 0.30% = 8.724%` (bound to `DCF_WACC`) |
| **Bear / Bull Scenario `Ke` Spread** | **+60 bps / -45 bps** | Bear `Ke = 9.32%` (cap extension) / Bull `Ke = 8.27%` (early cap lift) |

---

## 4. INTRINSIC VALUATION: EXCESS-CAPITAL EQUITY DDM (50% WEIGHT)

### 5-Year Distributable Equity Cash Flow Build (FY2027E–FY2031E, CAD Millions)

Using strict End-of-Year (`t = 1..5`) equity-level discounting at **`Ke = 8.724%`** (`DCF` tab, linked live to `Income Statement` and `Balance Sheet`):

| Line Item (CAD Millions, Base Case `[ASSUMPTION]`) | FY26E Anchor | FY27E (`t=1`) | FY28E (`t=2`) | FY29E (`t=3`) | FY30E (`t=4`) | FY31E (`t=5`) | 5-Yr Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| IFRS Net Income Available to Common | C$16,830 | C$17,703 | C$19,230 | C$20,684 | C$21,610 | C$22,579 | C$101,806 |
| Annual Change in RWA (`ΔRWA`, +4.2%/yr) | C$27,076 | C$27,867 | C$29,037 | C$30,257 | C$31,528 | C$32,852 | C$151,541 |
| Less: Required CET1 Retention (`13.0% × ΔRWA`) | (C$3,520) | (C$3,623) | (C$3,775) | (C$3,933) | (C$4,099) | (C$4,271) | (C$19,700) |
| Plus: Non-Cash Intangibles Amortization | C$140 | C$180 | C$180 | C$180 | C$180 | C$180 | C$900 |
| **Excess-Capital Distributable Equity CF** | **C$13,450** | **C$14,261** | **C$15,635** | **C$16,930** | **C$17,691** | **C$18,488** | **C$83,006** |
| Implied Distributable Payout Ratio (% of NI) | 79.9% | 80.6% | 81.3% | 81.9% | 81.9% | 81.9% | — |
| EOY Discount Factor (`1 / (1 + 8.724%)^t`) | — | 0.9198 | 0.8460 | 0.7781 | 0.7156 | 0.6582 | — |
| **Present Value of Distributable Equity CF** | — | **C$13,116** | **C$13,227** | **C$13,173** | **C$12,661** | **C$12,169** | **C$64,346** |

### Equity Value Bridge & Terminal Value Disclosure

| Equity Valuation Bridge Component | CAD Millions | CAD / Share | USD / Share | % of Total |
|---|---:|---:|---:|---:|
| PV of 5-Year Explicit Distributable Equity CF (`t = 1..5`) | C$64,346.3 | C$39.13 | US$27.47 | 21.3% |
| Terminal Value at EOY FY2031E (`C$18,488 × 1.0325 / (8.724% - 3.25%)`) | C$348,718.3 | — | — | *(Implied 15.4x FY31E P/E)* |
| **PV of Terminal Value (`EOY t = 5.0` at `Ke = 8.724%`)** | **C$229,534.3** | **C$139.57** | **US$97.98** | **76.1%** |
| Plus: Initial Excess CET1 Capital Above 13.0% Floor (FY26E EOP) | C$7,874.0 | C$4.79 | US$3.36 | 2.6% |
| **Total Implied Common Equity Value (Base DDM)** | **C$301,754.6** | **C$183.48** | **US$128.80** | **100.0%** |

> **Terminal Value Concentration Disclosure (`validate_dcf.py` Diagnostic):** Present Value of Terminal Value represents **76.1%** of total implied common equity value — above the 50%–70% mature industrial diagnostic benchmark. We intentionally retain our fundamental `Ke = 8.72%` and `g = 3.25%` (`< 3.65%` Canada 10Y GoC Rf) rather than tuning assumptions to clear a mechanical warning: for perpetual G-SIB banks with ~80%+ steady-state distributable payout ratios and multi-decade deposit franchises, 73%–78% TV concentration over a 5-year explicit horizon is economically expected. We rigorously cross-check this intrinsic result against Exit P/E DDM (**C$165.91**), Residual Income (**C$189.90**), Justified P/TBV (**C$163.41**), and Forward P/E (**C$157.31**).

### Centered 5×5 Live-Formula Sensitivity Matrix (`Ke` vs. `g`, CAD / Share)

| Cost of Equity (`Ke`) \ Terminal Growth (`g`) | 2.25% | 2.75% | **3.25% (Base)** | 3.75% | 4.25% |
|---|---:|---:|---:|---:|---:|
| **7.72%** (`-100 bps`) | C$189.75 | C$205.08 | C$223.84 | C$247.32 | C$277.55 |
| **8.22%** (`-50 bps`) | C$174.05 | C$186.58 | C$201.63 | **C$220.04** *(High)* | C$243.09 |
| **8.72% (Base)** | C$160.78 | C$171.18 | **C$183.48** *(Center)* | C$198.26 | C$216.33 |
| **9.22%** (`+50 bps`) | C$149.41 | **C$158.16** *(Low)* | C$168.37 | C$180.45 | C$194.95 |
| **9.72%** (`+100 bps`) | C$139.57 | C$147.01 | C$155.60 | C$165.63 | C$177.48 |

*Source: Audited Excel model (`DCF` tab, rows 68–73, live formulas). ±50 bps `Ke` & `g` DDM Range: **C$158.16 – C$183.48 – C$220.04** (`US$111.03 – US$128.80 – US$154.47`).*

### Independent Intrinsic Cross-Checks (`0%` Weight in Headline Target)

1. **Residual Income (Excess Return on Tangible Common Equity):** Anchored on FY26E ending TCE of **C$92,187M** (`C$56.56/sh`), annual excess returns (`Net Income to Common - Ke × Beginning TCE`) total **C$47,131M** in PV across FY27E–FY31E (`C$9,661M` to `C$13,934M`/yr as ROTCE expands from 19.6% to 22.3%), yielding an implied equity value of **C$312,315M** or **C$189.90/sh** (**US$133.31**; range `C$174.71–C$205.10`).
2. **Exit P/E DDM Cross-Check:** Applying a conservative **13.5x** terminal P/E multiple to FY31E Common Net Income (**C$22,579M** → `C$304,813M` terminal value), discounted strictly at EOY `t = 5.0` (`Ke = 8.724%`), plus PV explicit CFs (`C$64,346M`) and initial excess CET1 (`C$7,874M`) yields **C$272,855M** or **C$165.91/sh** (**US$116.47**; range `C$149.32–C$182.50`) — virtually identical to TD's current spot price (`C$166.23`).

---

## 5. RELATIVE VALUATION: JUSTIFIED P/TBV (25%) & FORWARD P/E (25%)

### North American 11-Bank Trading Comparables Summary (As of November 27, 2026)

| Peer Group Summary (`Comparable Companies` Tab) | P / B | P / TBV | LTM ROE | LTM ROTCE | Fwd P/E |
|---|---:|---:|---:|---:|---:|
| **Maximum (All 11 Peers)** | 2.77x | 3.47x | 18.0% | 22.1% | 15.0x |
| **75th Percentile (All 11 Peers)** | 2.30x | 2.68x | 14.9% | 18.4% | 13.4x |
| **Median (All 11 Peers)** | 1.85x | 2.33x | 12.9% | 16.7% | 12.6x |
| **25th Percentile (All 11 Peers)** | 1.48x | 1.95x | 11.1% | 14.4% | 10.2x |
| **Minimum (All 11 Peers)** | 1.04x | 1.68x | 8.2% | 14.0% | 9.5x |
| **Canadian Big-5 Peer Median (`RY, BMO, BNS, CM, NA`)** | **2.27x** | **2.64x** | **14.3%** | **16.7%** | **13.7x** |
| **U.S. 6-Bank Peer Median (`JPM, BAC, WFC, USB, PNC, TFC`)** | **1.48x** | **1.95x** | **12.9%** | **17.1%** | **10.2x** |
| **TD Bank Group (Current Spot at C$166.23)** | **2.39x** | **2.98x** | **15.6%*** | **19.6%*** | **15.0x*** |

*Source: Yahoo Finance as of November 27, 2026 (`verified_peers.json`); *TD figures show model FY27E ROE (15.6%), FY27E ROTCE (19.6%), and FY27E IFRS P/E (15.0x) on Q3 FY26 BVPS/TBVPS.*

### Methodology 2: Justified P/TBV vs. ROTCE Blend (25% Weight)

We synthesize empirical peer pricing with theoretical Gordon Growth bank economics:
1. **11-Bank Cross-Sectional OLS Regression (50% weight):** Regressing `P/TBV` against `LTM ROTCE` across all 11 North American peers (`SLOPE = 13.66`, `INTERCEPT = 0.06`, `R² = 46.3%`) implies **`2.73x` P/TBV** at TD's projected FY2027E ROTCE of **19.55%**.
2. **Theoretical Gordon Growth P/TBV (50% weight):** `(ROTCE - g) / (Ke - g) = (19.55% - 3.25%) / (8.724% - 3.25%)` = **`2.98x` P/TBV**.
3. **Blended Justified P/TBV (`2.86x`):** Applying **`2.86x`** (`2.8556x`) to TD's FY2027E Ending TBVPS of **C$57.22** yields **C$163.41/sh** (**US$114.71**; range `C$156.41–C$170.40` at ±0.12x multiple sensitivity).

### Methodology 3: Forward P/E Trading Comps (25% Weight)

We apply a **`14.2x`** Base Case target P/E multiple (`[ASSUMPTION]`) to TD's FY2027E IFRS Diluted EPS of **C$11.08** (`C$11.0785`), yielding **C$157.31/sh** (**US$110.44**; range `C$135.16–C$175.04` from `12.2x` Bear to `15.8x` Bull). Our **14.2x** target represents a disciplined **+0.5x premium** over the Canadian Big-5 median (**13.7x**) — justified by TD's superior 14.26% CET1 capital surplus, #1 Canadian deposit/wealth franchise, and 11%+ FY27E–FY28E EPS CAGR — while maintaining a warranted **-0.8x discount** to unencumbered market leader Royal Bank of Canada (**15.0x**) until the OCC US$434B asset cap is formally lifted.

---

## 6. WEIGHTED VALUATION RECONCILIATION & SCENARIO ANALYSIS

### Weighted Blended Valuation Table (`Valuation Summary` Tab)

| Valuation Methodology | Weight | Low (CAD) | Base (CAD) | Weighted (CAD) | High (CAD) | Base (USD) |
|---|---:|---:|---:|---:|---:|---:|
| **Excess-Capital Equity DDM** (`Ke 8.72%`, `g 3.25%`) | **50%** | C$158.16 | **C$183.48** | C$91.74 | C$220.04 | US$128.80 |
| **Justified P/TBV vs. ROTCE** (`2.86x` FY27E TBVPS) | **25%** | C$156.41 | **C$163.41** | C$40.85 | C$170.40 | US$114.71 |
| **Forward P/E Trading Comps** (`14.2x` FY27E EPS) | **25%** | C$135.16 | **C$157.31** | C$39.33 | C$175.04 | US$110.44 |
| *Cross-Check: Residual Income (Excess Return)* | *0%* | *C$174.71* | *C$189.90* | *C$0.00* | *C$205.10* | *US$133.31* |
| *Cross-Check: Exit P/E DDM (`13.5x` FY31E NI)* | *0%* | *C$149.32* | *C$165.91* | *C$0.00* | *C$182.50* | *US$116.47* |
| **Blended 12-Month Target Price (Unrounded)** | **100%** | **C$151.97** | **C$171.92** | **C$171.92** | **C$196.38** | **US$120.69** |
| **Headline 12-Month Target Price (Rounded)** | — | — | **C$172.00** | — | — | **US$120.74** |

### Bear / Base / Bull Scenario Analysis (`Scenarios` & `Valuation Summary` Tabs)

| Scenario | Prob. | Key Operating & Regulatory Assumptions `[ASSUMPTION]` | FY27E EPS | FY27E ROE | Target (CAD) | Target (USD) | Return vs. Spot |
|---|---:|---|---:|---:|---:|---:|---:|
| **Bear Case** | **20%** | OCC cap lingers past 2029; AML spend C$850M; PCL 56 bps; NIM 3.35%; `Ke 9.32%`, `g 2.50%`, `12.2x` P/E | C$8.99 | 12.3% | **C$110.78** | **US$77.76** | **-33.4%** |
| **Base Case** | **60%** | 2027 SAR lookback complete; 13% CET1 NCIB; PCL 42 bps -> 38 bps; NIM 3.62%; `Ke 8.72%`, `g 3.25%`, `14.2x` P/E | C$11.08 | 15.6% | **C$171.92** | **US$120.69** | **+3.4%** |
| **Bull Case** | **20%** | Early OCC cap lift in FY28; AI savings lift eff. to 46.8%; PCL 35 bps; NIM 3.82%; `Ke 8.27%`, `g 3.50%`, `15.8x` P/E | C$12.76 | 17.3% | **C$219.45** | **US$154.05** | **+32.0%** |
| **Prob.-Weighted** | **100%** | `SUMPRODUCT(Prob, Target)` exact cross-check | **C$11.00** | **15.3%** | **C$169.20** | **US$118.78** | **+1.8%** |

---

## 7. KEY CATALYSTS & UPSIDE / DOWNSIDE TRIGGERS

1. **Q4 FY2026 Earnings & FY2027 Guidance (Early December 2026):** Confirmation of FY2026E EPS (~C$10.13 IFRS / C$10.23 Adj.), dividend raise cadence, FY2027 NCIB authorization, and updated U.S. BSA/AML spend trajectory.
2. **2027 OCC SAR Lookback & Internal Audit Validation Milestones (CY2027):** Clean completion of lookback reviews without scope expansion is the prerequisite for narrowing TD's `+30 bps` AML cost-of-equity spread and unlocking a re-rating toward `C$200+`.
3. **CET1 Glidepath Execution Toward 13.0% (Oct 31, 2027):** Deploying **~C$13.6B** in FY2027E buybacks drives ~4.7% share-count reduction, supporting **+9.4% FY27E** and **+12.8% FY28E** IFRS EPS growth.
4. **Canadian Mortgage Renewal Credit Prints (FY2026–FY2027):** Quarterly PCL stability around **38–42 bps** (vs. Bear 56 bps) validates our 15.6%–18.1% ROE expansion path.
5. **Upside / Downside Re-Rating Triggers:** We would revisit our **HOLD** rating toward **BUY** upon a pullback below **~C$148** (`~13.4x` FY27E P/E, `>= +15%` upside) or concrete OCC/Monitor signaling of an accelerated FY2028 asset-cap removal; conversely, any SAR lookback scope expansion or Canadian credit spike above `55 bps` PCL would bias valuation toward our **C$110.78** Bear Case.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]`.*
