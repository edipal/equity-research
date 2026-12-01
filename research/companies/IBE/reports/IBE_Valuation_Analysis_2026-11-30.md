# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Iberdrola, S.A. (`BME: IBE.MC` | Workspace Ticker: `IBE`)**  
**Date:** `2026-11-30` *(Latest Market Close: `2026-11-27`)*  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Currency & Accounting Basis:** EUR (€ Millions, IFRS-EU; GAAP/IFRS & Adjusted Metrics Explicitly Separated)  
**Source Model:** `research/companies/IBE/models/IBE_Financial_Model_2026-11-30.xlsx` (1,383 live formulas; `recalc_xlsx.py` & `validate_dcf.py` PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

| Headline Valuation Metric | Value | Notes / Reconciliation |
|---|---|---|
| **Investment Rating** | **HOLD** | Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0% |
| **Current Share Price (BME: IBE.MC)** | **€23.21** | Official Bolsa de Madrid close on 2026-11-27 (52W: €17.54 – €23.71) |
| **12-Month Target Price** | **€24.50** | Rounded to nearest €0.50 from **€24.60** unrounded weighted blend |
| **Implied 12-Month Price Return** | **+5.6%** | `+5.56%` (`€24.50 / €23.21 - 1`) |
| **Implied 12-Month Total Return** | **+8.7%** | `+8.66%` (+5.56% price return + 3.11% FY2026E dividend yield of €0.72/sh) |
| **Market Capitalization** | **€154,071.3M** | `6,638.144M` fully diluted shares × `€23.21` |
| **Current Enterprise Value (EV)** | **€220,157.3M** | MCap + €63,837M Debt + €8,250M Hybrids + €4,378M NCI - €8,727M Cash - €1,652M EqInv |
| **EUR 3-Tranche WACC** | **5.95%** | `Rf` 3.27% (German 10Y Bund), `β` 0.70, `ERP` 5.50%, `Kd` 4.30% (22% tax), `Kp` 4.25% |
| **Terminal Growth (`g`) / Exit Multiple** | **2.50% / 12.0x** | Strictly `< WACC` & `<= 3.5%`; EOY Terminal Value discounting (`t = 5.0`) |
| **Bear / Base / Bull Implied Value** | **€16.90 / €24.60 / €31.57** | Probability-Weighted Expected Value (25%/50%/25%): **€24.42** (+5.2%) |

We initiate coverage on **Iberdrola, S.A.** with a **HOLD** rating and a **€24.50** 12-month Target Price (+5.6% price upside; +8.7% total return). Our valuation integrates four standalone methodologies — **Perpetuity Growth DCF (35%)**, **Terminal Exit Multiple DCF (35%)**, **FY2027E EV/EBITDA Trading Comps (20%)**, and **FY2027E Forward P/E Trading Comps (10%)** — cross-checked against a **Sum-of-the-Parts (SOTP) EV/RAB & EV/EBITDA** framework (0% weight). Every standalone methodology clusters tightly between **€22.43 and €25.22**, confirming that while Iberdrola's strategic transformation into a ~60% regulated networks compounder is best-in-class, the stock's +32.3% rally off its 52-week low to **20.2x FY2027E Adjusted EPS** leaves modest near-term margin of safety at current Eurozone sovereign yields (German 10Y Bund 3.27%).

---

## 2. CAPITAL STRUCTURE, HYBRID BONDS & ENTERPRISE-TO-EQUITY BRIDGE

Accurate institutional valuation of European utilities requires disciplined treatment of **perpetual subordinated hybrid bonds**, **IFRS 16 lease liabilities**, and **non-controlling interests (NCI)**. Our bridge anchors to Iberdrola's latest reported **Q3 2026 (9M 2026) IFRS Balance Sheet** (September 30, 2026) and November 27, 2026 market close:

| EV-to-Equity Bridge Component (EUR Millions) | Amount (€M) | % of EV | Primary Source & Analytical Rationale |
|---|---|---|---|
| **Common Equity Market Capitalization (`E`)** | **154,071.3** | 70.0% | `6,638.144M` shares × `€23.21` (2026-11-27 BME close) |
| (+) Total Gross Financial Debt incl. IFRS 16 Leases (`D`) | 63,837.0 | 29.0% | Q3 2026 IFRS BS (ST €14,567M + LT €46,415M + Leases €2,855M); consistent with IFRS EBITDA |
| (+) Perpetual Subordinated Hybrid Bonds (`P`) | 8,250.0 | 3.7% | Iberdrola IR & S&P Nov 26, 2026; IAS 32 equity treated as senior claim ahead of common equity |
| (+) Non-Controlling Interests (`NCI`) | 4,378.0 | 2.0% | Q3 2026 IFRS BS post-May 2026 100% Neoenergia delisting (12% ENW Kansai + JV minorities) |
| (-) Cash, Cash Equivalents & Short-Term Investments | (8,727.0) | (4.0%) | Q3 2026 IFRS BS (Cash €6,634M + ST Financial Investments €2,093M) |
| (-) Non-Operating Equity-Method Investments | (1,652.0) | (0.8%) | FY2025 IFRS BS Associates & Joint Ventures (deducted so EV/EBITDA is apples-to-apples) |
| **Current Enterprise Value (`EV0`)** | **220,157.3** | **100.0%** | **Aligns within 0.1% of S&P Global (~€220B, Nov 26, 2026) & Yahoo Finance (€220.0B)** |
| **Total Non-Common Bridge Deduction (`EV - Equity`)** | **66,086.0** | **30.0%** | Deducted from DCF & Comps Implied EV to isolate Common Equity Value |

- **Accounting Integrity on Perpetual Hybrids (€8,250M):** Under IAS 32, Iberdrola's perpetual subordinated green hybrid bonds sit within Total Equity rather than Financial Debt, and S&P/Moody's assign 50% intermediate equity credit. Economically, however, hybrid holders hold a senior perpetual coupon claim ahead of common shareholders. We therefore **(1)** model Perpetual Hybrids as an explicit 3rd tranche (`3.65%` weight, `4.25%` cost) in WACC, **(2)** deduct the full **€8,250M** face value in the EV-to-Common-Equity bridge, and **(3)** deduct annual hybrid coupons (€220M FY25A → €255M–€315M FY26E–FY30E) from Net Profit to Parent to arrive at **Diluted EPS** (explaining Iberdrola's exact FY2025 IFRS Diluted EPS of €0.899 on €6,285M parent profit).
- **IFRS 16 Lease Consistency:** Under IFRS 16, operating lease payments are capitalized on the Balance Sheet (€2,855M) and recognized below EBITDA as depreciation and finance expense. Including lease liabilities inside Gross Debt (€63,837M) ensures 100% consistency with IFRS EBITDA and IFRS UFCF (no double-counting).
- **Share-Based Compensation (SBC):** All employee share-based compensation remains strictly expensed inside Net Operating Expenses, IFRS EBIT, and DCF Unlevered Free Cash Flow (zero SBC add-backs).

---

## 3. EUR 3-TRANCHE GROSS-CAPITALIZATION WACC BUILD

We compute WACC strictly on **3-tranche gross capitalization (`E + D + P = €226,158.3M`)**, excluding NCI from parent WACC (since consolidated UFCF is discounted at consolidated WACC and NCI is deducted in the equity bridge).

| WACC Component | Symbol | Input / Output | Source / Justification |
|---|---|---|---|
| Risk-Free Rate (German 10-Year Bund) | `Rf` | **3.27%** | LSEG / Trading Economics close 2026-11-27 (Spanish 10Y Bono 3.84%, +57 bps) |
| Equity Beta (Blume / Peer-Calibrated) | `β` | **0.70** | Raw 5Y `IBE.MC` beta 0.45 (Blume 0.63); calibrated to 0.70 vs. utility peer median 0.60 |
| Equity Risk Premium (Geographic Blend) | `ERP` | **5.50%** | `[ASSUMPTION]` Developed EU/US/UK ERP (~5.0%) + ~50 bps Spain/Brazil blend |
| **Cost of Common Equity (`Rf + β × ERP`)** | **`Ke`** | **7.12%** | `3.27% + 0.70 × 5.50%` |
| Pre-Tax Marginal Cost of Debt (BBB+/Baa1) | `Kd` | **4.30%** | FY25 all-in 4.75% (ex-Brazil 3.55%); Jun 2026 10Y EUR bond 3.375%; S&P marginal ~4.0% |
| Blended Marginal Corporate Tax Rate | `t` | **22.00%** | `[ASSUMPTION]` Spain 25%, UK 25%, US 21%, Brazil 34% blended tax shield |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **`Kd(1-t)`** | **3.35%** | `4.30% × (1 - 0.22)` |
| **Cost of Perpetual Subordinated Hybrids** | **`Kp`** | **4.25%** | 2024–2026 replacement green hybrid coupons (3.75%–4.25%); un-tax-effected conservative |
| Common Equity Weight (`E / (E+D+P)`) | `We` | **68.13%** | `€154,071.3M / €226,158.3M` |
| Gross Debt Weight (`D / (E+D+P)`) | `Wd` | **28.23%** | `€63,837.0M / €226,158.3M` |
| Perpetual Hybrid Weight (`P / (E+D+P)`) | `Wp` | **3.65%** | `€8,250.0M / €226,158.3M` |
| **EUR Weighted Average Cost of Capital** | **`WACC`** | **5.95%** | `68.13%×7.12% + 28.23%×3.35% + 3.65%×4.25%` (`5.9523%`) |

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION & SENSITIVITIES

### Base Case Financial Projections Summary (FY2024A–FY2030E, EUR Millions)

| Line Item (EUR Millions, except EPS/DPS/RAB) | FY2024A | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---|---|---|---|---|---|---|
| **Total Revenue (IFRS)** | 42,988.0 | 44,076.0 | 45,793.5 | 48,946.8 | 51,875.6 | 54,816.8 | 57,804.7 |
| **Adjusted EBITDA** | 15,155.0 | 15,684.0 | 16,943.6 | 18,550.8 | 20,127.7 | 21,762.3 | 23,468.7 |
| *Adjusted EBITDA Margin (%)* | *35.3%* | *35.6%* | *37.0%* | *37.9%* | *38.8%* | *39.7%* | *40.6%* |
| **Recurring Operating Income (EBIT)** | 9,672.0 | 10,677.0 | 11,305.8 | 12,610.9 | 13,686.1 | 15,003.6 | 16,467.2 |
| **Net Income Attributable to Parent (IFRS)** | 5,612.0 | 6,285.0 | 7,652.5 | 7,915.9 | 8,445.0 | 9,353.9 | 10,385.5 |
| **Adjusted Net Profit (Ex-Specials/Disc Ops)** | 5,530.0 | 6,231.0 | 6,993.5 | 7,915.9 | 8,445.0 | 9,353.9 | 10,385.5 |
| **Adjusted Diluted EPS (€/share)** | €0.80 | €0.89 | €1.02 | €1.15 | €1.23 | €1.36 | €1.52 |
| **Dividend Per Share — DPS (€/share)** | €0.64 | €0.68 | €0.72 | €0.81 | €0.86 | €0.95 | €1.06 |
| **Regulated Asset Base — RAB (€ Billions)** | 49.0 | 51.0 | 58.0 | 66.5 | 73.0 | 81.5 | 90.5 |
| **Operating Cash Flow — CFO** | 11,925.0 | 11,635.0 | 13,050.9 | 14,143.5 | 15,192.1 | 16,436.8 | 17,571.9 |
| **Organic Net Capital Expenditures** | (8,375.0) | (8,318.0) | (11,540.0) | (12,432.5) | (12,657.7) | (12,059.7) | (10,751.7) |
| **Free Cash Flow (FCF = CFO - CapEx)** | 3,550.0 | 3,317.0 | 1,511.0 | 1,711.0 | 2,534.5 | 4,377.1 | 6,820.2 |
| **Net Financial Debt / Adjusted EBITDA (x)** | 3.5x | 3.3x | 3.1x | 3.2x | 3.2x | 3.1x | 2.9x |
| **FFO / Net Financial Debt (%)** | 24.5% | 28.3% | 24.5% | 23.5% | 23.8% | 24.4% | 26.1% |

*Source: `IBE_Financial_Model_2026-11-30.xlsx` (Base Case = Case 2). FY2026E Reported Net Profit includes €659M net gain on the April 24, 2026 Mexico divestiture; FY2026E Adjusted Net Profit of €6,993.5M (+12.2% YoY) tracks Iberdrola's Oct 21, 2026 raised guidance (>= +10%). All forward figures tagged `[ASSUMPTION]`.*

### 5-Year Unlevered Free Cash Flow (UFCF) & Terminal Value Bridge (EOY Discounting, `t = 5.0`)

| DCF Schedule (EUR Millions) | FY2026E (`t=1.0`) | FY2027E (`t=2.0`) | FY2028E (`t=3.0`) | FY2029E (`t=4.0`) | FY2030E (`t=5.0`) | 5-Year Total |
|---|---|---|---|---|---|---|
| Recurring EBIT (SBC Expensed) | 11,305.8 | 12,593.5 | 13,661.3 | 14,915.7 | 16,320.5 | 68,796.8 |
| Less: Cash Taxes on EBIT (19.8%–20.5%) | (2,238.5) | (2,543.9) | (2,800.6) | (3,057.7) | (3,345.7) | (13,986.4) |
| **NOPAT** | **9,067.3** | **10,049.6** | **10,860.7** | **11,858.0** | **12,974.8** | **54,810.4** |
| (+) Depreciation & Amortization | 5,637.8 | 5,957.3 | 6,466.4 | 6,846.6 | 7,148.2 | 32,056.3 |
| (-) Organic Net Capital Expenditures | (11,540.0) | (12,432.5) | (12,657.6) | (12,059.7) | (10,751.7) | (59,441.5) |
| (+/-) Change in Operating Working Capital | 209.6 | 39.1 | 40.4 | 31.2 | (135.2) | 185.1 |
| **Unlevered Free Cash Flow (UFCF)** | **3,374.7** | **3,613.5** | **4,709.9** | **6,676.1** | **9,236.1** | **27,610.3** |
| EOY Discount Factor (`WACC = 5.95%`) | 0.9438 | 0.8908 | 0.8408 | 0.7935 | 0.7490 | — |
| **Present Value of Explicit UFCF** | **3,185.1** | **3,218.9** | **3,959.9** | **5,297.7** | **6,917.4** | **22,579.0** |

| Enterprise-to-Equity Valuation Bridge (EUR Millions) | Perpetuity Growth DCF (`g = 2.50%`) | Exit Multiple DCF (`12.0x FY30E EBITDA`) |
|---|---|---|
| PV of Explicit Period UFCFs (FY2026E–FY2030E) | €22,579.0M | €22,579.0M |
| Undiscounted Terminal Value (EOY Year 5) | €274,218.0M | €281,624.4M |
| PV of Terminal Value (Discounted at EOY `t = 5.0`) | €205,378.8M | €210,926.1M |
| **Implied Enterprise Value (EV)** | **€227,957.8M** | **€233,505.1M** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *90.1%* | *90.3%* |
| Less: Net Debt, Perpetual Hybrids & NCI + Eq. Investments | (€66,086.0M) | (€66,086.0M) |
| **Implied Common Equity Value** | **€161,871.8M** | **€167,419.1M** |
| Divided by: Fully Diluted Shares (Millions) | 6,638.144 | 6,638.144 |
| **Implied Value per Share (€)** | **€24.38** | **€25.22** |
| **Implied Upside / (Downside) vs. €23.21 Close** | **+5.0%** | **+8.7%** |
| Cross-Check Implied Multiple / Implied `g` | `11.7x` FY30E EBITDA | `2.59%` Implied Perpetual `g` |

> **Terminal Value Concentration Disclosure (No Artificial Assumption Tuning):** Terminal Value represents **90.1%** of Perpetuity DCF EV (above the `50%–70%` mature-company diagnostic benchmark). We intentionally retain our fundamental operating, CapEx, and WACC assumptions without tuning to clear this diagnostic. For a regulated electric utility deploying **€59.4 billion** of organic net CapEx during FY2026E–FY2030E (`1.85x` explicit-period D&A) to expand its Regulated Asset Base from €51B to €90.5B, explicit-period UFCF is structurally reinvested into 30–50 year regulated grid assets whose cash harvest occurs predominantly beyond Year 5. Crucially, the Perpetuity TV implies **11.7x FY2030E EBITDA**, tightly corroborated by our Exit Multiple DCF (**€25.22** at 12.0x), Trading Comps (**€24.98** at 12.5x FY27E), and SOTP EV/RAB (**€23.47**).

### Live 5×5 DCF Sensitivity Tables (Implied Share Price in EUR)

**Table A: Perpetuity Growth DCF — WACC (`±25 bps`) vs. Terminal Growth Rate `g` (`±25 bps`)**

| WACC \ Terminal Growth (`g`) | 2.00% | 2.25% | **2.50% (Base)** | 2.75% | 3.00% |
|---|---|---|---|---|---|
| **5.45% (-50 bps)** | €25.03 | €27.57 | €30.55 | €34.07 | €38.32 |
| **5.70% (-25 bps)** | €22.52 | €24.70 | €27.22 | €30.17 | €33.66 |
| **5.95% (Base WACC)** | €20.34 | €22.23 | **[€24.38]** *(Center)* | €26.88 | €29.80 |
| **6.20% (+25 bps)** | €18.42 | €20.06 | €21.93 | €24.07 | €26.54 |
| **6.45% (+50 bps)** | €16.71 | €18.16 | €19.79 | €21.64 | €23.76 |

*(Note: Center cell `DCF!E56 = €24.38` matches `DCF!C48` identically to €0.0000; inner ±25 bps box spans €20.06 – €30.17.)*

**Table B: Exit Multiple DCF — WACC (`±25 bps`) vs. FY2030E Exit EV/EBITDA Multiple (`±1.0x`)**

| WACC \ FY30E Exit Multiple | 10.0x | 11.0x | **12.0x (Base)** | 13.0x | 14.0x |
|---|---|---|---|---|---|
| **5.45% (-50 bps)** | €20.61 | €23.32 | €26.04 | €28.75 | €31.46 |
| **5.70% (-25 bps)** | €20.27 | €22.95 | €25.63 | €28.30 | €30.98 |
| **5.95% (Base WACC)** | €19.92 | €22.57 | **[€25.22]** *(Center)* | €27.87 | €30.52 |
| **6.20% (+25 bps)** | €19.59 | €22.20 | €24.82 | €27.44 | €30.05 |
| **6.45% (+50 bps)** | €19.25 | €21.84 | €24.43 | €27.01 | €29.60 |

---

## 5. COMPARABLE COMPANY ANALYSIS & SOTP EV/RAB CROSS-CHECK

### Utility Peer Multiples Summary (EUR Normalized, Close 2026-11-27)

Across our 8-company European and US regulated utility peer set (`ENEL.MI`, `ENGI.PA`, `EOAN.DE`, `RWE.DE`, `NG.L`, `SSE.L`, `EDP.LS`, `NEE`):
- **EV / EBITDA:** Min `8.8x` | 25th Percentile `9.3x` | **Median `12.3x`** | 75th Percentile `14.5x` | Max `22.3x` (`NEE`)
- **Forward P/E (NTM):** Min `11.7x` | 25th Percentile `12.6x` | **Median `14.0x`** | 75th Percentile `15.9x` | Max `19.4x` (`NEE`)
- **Dividend Yield:** Min `2.1%` | 25th Percentile `2.8%` | **Median `3.5%`** | 75th Percentile `4.4%` | Max `5.4%` (`ENGI.PA`)
- **Iberdrola Current Multiples:** **11.9x FY2027E EV/EBITDA**, **20.2x FY2027E Adjusted P/E**, **3.1% FY2026E Dividend Yield**.

### Applied Trading Multiples & Justification

1. **EV / FY2027E Adjusted EBITDA (`€18,550.8M`) — Base Multiple `12.5x` (Range `11.5x–13.5x`):** We apply a modest +0.2x premium above the 12.3x peer median, reflecting Iberdrola's superior 37.9% FY27E EBITDA margin (vs. 25.6% peer median), BBB+/Stable credit upgrade in business risk profile, and 56%→60% regulated network mix — while staying disciplined well below pure-play UK grid National Grid (14.4x) and US bellwether NextEra (22.3x). Implied value: **€22.18 (Low) – €24.98 (Base) – €27.77 (High)**.
2. **Price / FY2027E Adjusted Diluted EPS (`€1.15`) — Base Multiple `19.5x` (Range `17.5x–21.5x`):** We anchor Iberdrola's P/E directly to global clean-utility benchmark NextEra Energy (19.4x) given comparable double-digit EPS compounding (~10% CAGR) and AA/A-rated regulated visibility, representing a justified ~39% premium to slower-growing European peers (14.0x median). Implied value: **€20.13 (Low) – €22.43 (Base) – €24.73 (High)**.

### Sum-of-the-Parts (SOTP) EV/RAB & EV/EBITDA Cross-Check (0% Weight)

| SOTP Segment (FY2027E) | FY27E EBITDA (€M) | Applied EV/EBITDA | Base Implied EV (€M) | Implied EV/RAB | Peer Anchor |
|---|---|---|---|---|---|
| **Regulated Networks (5 Countries)** | 10,398.1 | 13.5x (12.5x–14.5x) | €140,374M (63.3%) | **2.11x FY27E RAB** *(1.55x FY30E RAB)* | NG.L (14.4x) / SSE (14.6x) |
| **Energy Production & Customers** | 8,152.7 | 10.0x (9.0x–11.0x) | €81,527M (36.7%) | — | Enel (8.8x) / Engie (9.5x) / EDP (12.1x) |
| **Total SOTP Enterprise Value** | **18,550.8** | **11.96x Blended** | **€221,902M** | — | Less €66,086M Bridge -> **€23.47/sh** (+1.1%) |

*(SOTP range: €20.68 Low – €23.47 Base – €26.27 High; displayed on the Valuation Football Field as a cross-check.)*

---

## 6. VALUATION RECONCILIATION, FOOTBALL FIELD & SCENARIO ANALYSIS

### Weighted Blended 12-Month Target Price

| Valuation Methodology | Low (€) | Base (€) | High (€) | Weight | Weighted Base (€) | Implied Return |
|---|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (WACC 5.95%, `g` 2.50%)** | €20.06 | €24.38 | €30.17 | **35%** | €8.53 | +5.0% |
| **DCF — Exit Multiple (WACC 5.95%, 12.0x FY30E)** | €22.20 | €25.22 | €28.30 | **35%** | €8.83 | +8.7% |
| **Trading Comps — FY2027E EV/EBITDA (12.5x)** | €22.18 | €24.98 | €27.77 | **20%** | €5.00 | +7.6% |
| **Trading Comps — FY2027E Forward P/E (19.5x)** | €20.13 | €22.43 | €24.73 | **10%** | €2.24 | -3.4% |
| *SOTP (Networks EV/RAB + Power & Customers)* | *€20.68* | *€23.47* | *€26.27* | *0%* | *€0.00* | *+1.1%* |
| *52-Week Trading Range (Reference Only)* | *€17.54* | *€23.21* | *€23.71* | *0%* | *€0.00* | *0.0%* |
| **Blended 12-Month Target Price (Unrounded)** | **€21.24** | **€24.60** | **€28.49** | **100%** | **€24.60** | **+6.0%** |
| **Headline 12-Month Price Target (Rounded)** | — | **€24.50** | — | — | **HOLD** | **+5.6%** *(+8.7% TR)* |

### Bear / Base / Bull Probability-Weighted Scenario Cross-Check

| Scenario | Prob. | FY25A–30E Rev CAGR | FY30E Adj. EBITDA | FY30E RAB (€B) | Implied Value (€) | vs. €23.21 | Weighted Contrib. |
|---|---|---|---|---|---|---|---|
| **Bear Case (Case = 1)** | 25% | +3.3% | €19,119M | €80.2B | **€16.90** | -27.2% | €4.23 |
| **Base Case (Case = 2)** | 50% | +5.6% | €23,469M | €90.5B | **€24.60** | +6.0% | €12.30 |
| **Bull Case (Case = 3)** | 25% | +7.0% | €26,225M | €95.2B | **€31.57** | +36.0% | €7.89 |
| **Probability-Weighted Value** | **100%** | **+5.4%** | **€23,070M** | **€89.1B** | **€24.42** | **+5.2%** | **€24.42** |

*Exact arithmetic check: `0.25 × €16.90 + 0.50 × €24.60 + 0.25 × €31.57 = €24.42`, aligning within €0.08 of our €24.50 headline target!*

---

## 7. INVESTMENT CATALYSTS & KEY VALUATION RISKS

### Near-Term Catalysts (Next 12–18 Months)
1. **January 2027 — Caruna (Finland) Acquisition Closing:** Formal consolidation of €364M regulated Nordic EBITDA and ~€3.5B AA+ RAB following November 2026 EC FSR clearance.
2. **February 2027 — FY2026 Full-Year Results & Supplementary Dividend:** Confirmation of >= +10% Adjusted Net Profit growth (our estimate: €6,994M, +12.2%) and FY2026 total DPS stepping up to €0.72/sh.
3. **March 2027 — Capital Markets Day (CMD 2027):** Detailed 2027–2030+ financial roadmap outlining how RAB surpasses €90B, UK RIIO-T3/ED3 returns, US transmission/data-center load growth, and 10% Adjusted Net Profit CAGR trajectory.
4. **H1 2027 — East Anglia THREE & Vineyard Wind 1 Commissioning:** De-risks the €8B offshore wind construction backlog and unlocks UK OFTO asset sale and US tax-credit cash inflows.
5. **2027–2028 — UK RIIO-ED3 Regulatory Determination:** Clarity on UK electricity distribution allowed ROE for ScottishPower and ENW starting April 2028.

### Quantified Valuation Risks
- **Interest-Rate Shock (+50 bps WACC):** Reduces Perpetuity DCF fair value by **-€4.59/sh (-18.8%)** to **€19.79**.
- **Regulatory ROE Reset (-100 bps across Networks):** Reduces FY2030E EBITDA by ~€900M and drives valuation toward Bear Case (**€16.90**, -27.2%).
- **Power & Customers Margin Recovery / AI Data-Center Grid Upside (Bull Case):** Faster UK/US transmission RAB compounding (€95.2B by FY30E) and 13.0x exit re-rating drive upside to **€31.57** (+36.0%).
