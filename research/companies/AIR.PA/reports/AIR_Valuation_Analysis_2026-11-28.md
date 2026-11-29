# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS REPORT: Airbus SE (Euronext Paris: AIR.PA)**  
**Date:** 2026-11-28  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Standardized Investment Rating:** **BUY** *(Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Current Share Price (2026-11-27 close):** €195.72 | **12-Month Price Target:** **€246.00** (**+25.7%** price return; **+27.5%** total return incl. 1.8% FY26E dividend yield)  
**Model Reference:** `research/companies/AIR.PA/models/AIR_Financial_Model_2026-11-28.xlsx` *(verified via `recalc_xlsx.py` — 1,471 live formulas, 0 errors, 0 uncached; `validate_dcf.py` — `PASS`)*

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage of **Airbus SE (`AIR.PA`)** with a **BUY** rating and a **12-month blended Price Target of €246.00**, representing **+25.7% upside** from the 27 November 2026 Euronext Paris closing price of €195.72 (and **+27.5% expected total return** including a projected €3.46 FY2026E regular dividend). At €195.72, Airbus trades at **14.0x LTM EV/EBITDA** and **11.6x FY2027E EV/EBITDA** on its true net-cash Enterprise Value of **€147.6B** — a **20%–34% discount** to global Aerospace & Defence peers (LTM median **17.5x EV/EBITDA** and **24.4x Forward P/E**) despite holding an unrivaled 9,310-aircraft (~11-year) backlog, a dominant ~60%+ narrowbody delivery share, a €7.04B net-cash balance sheet, an active €5.0B share buyback launched on 9 November 2026, and a clear path to ~€12.6B EBIT Adjusted by FY2029E `[ASSUMPTION]`.

### Multi-Methodology Valuation Reconciliation

| Valuation Methodology | Low (€) | Base (€) | High (€) | Weight | Weighted Base (€) | Implied Upside (Base) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** *(WACC 8.03% ±50bps / g 2.50% ±50bps)* | €214.24 | **€248.41** | €297.59 | **40%** | €99.36 | +26.9% |
| **DCF — Exit EV/EBITDA Multiple** *(12.5x / 13.5x / 14.5x FY30E EBITDA)* | €248.45 | **€269.35** | €291.12 | **20%** | €53.87 | +37.6% |
| **Trading Comps — FY2027E EV/EBITDA** *(13.5x / 15.0x / 16.5x)* | €225.47 | **€249.54** | €273.61 | **25%** | €62.38 | +27.5% |
| **Trading Comps — FY2027E P/E** *(19.5x / 22.0x / 24.5x)* | €180.01 | **€203.09** | €226.17 | **15%** | €30.46 | +3.8% |
| *52-Week Trading Range (Reference Only)* | *€157.42* | *€195.72* | *€221.30* | *0%* | *€0.00* | *—* |
| **Blended 12-Month Target Price** | **€218.76** | **€246.08** | **€279.59** | **100%** | **€246.08 → €246.00** | **+25.7%** |

*Source: Internal draft financial model (`AIR_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab); market data as of 2026-11-27. Precedent M&A transactions are assigned 0% weight (cross-check N/A) because Airbus's 25.7% combined French, German, and Spanish sovereign shareholding renders an acquisition highly improbable.*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. Gross-Capitalization WACC Build (EUR Basis — `8.03%`)

We discount euro-denominated unlevered free cash flows using a **gross-capitalization WACC** (`E + D + P`, excluding Non-Controlling Interest from parent WACC and deducting NCI in the equity bridge) anchored to the **10-Year German Bund yield (3.28%)** as of 27 November 2026:

| WACC Component | Value | Basis / Citation |
|---|---:|---|
| Risk-Free Rate (`Rf` — Germany 10Y Bund) | **3.28%** | TradingEconomics Germany 10Y Bund yield, 2026-11-27 |
| Forward Equity Beta (`β`) | **0.95** | Raw 5Y beta `0.861` (Yahoo Finance, 2026-11-27), Blume-adjusted & rounded conservatively `[ASSUMPTION]` |
| Mature-Market Equity Risk Premium (`ERP`) | **5.50%** | Institutional European/Global large-cap ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **8.51%** | Live CAPM calculation (`WACC!C9`) |
| Pre-Tax Cost of Debt (`Kd`) | **4.10%** | 10Y Bund `3.28%` + ~82 bps IG credit spread (A2/A profile) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate (`t`) | **25.00%** | Blended France/Germany/Spain/Netherlands statutory rate `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **3.08%** | Tax-shielded EUR debt cost (`WACC!C15`) |
| Market Cap (`E`) / Gross Debt (`D`) / Preferred (`P`) | €154,513M / €14,812M / €0M | **91.25% Equity / 8.75% Debt / 0.00% Preferred** (Sum = 100.00%) |
| **Weighted Average Cost of Capital (WACC)** | **8.03%** | `(91.25% × 8.51%) + (8.75% × 3.08%)` (`WACC!C30`) |

### B. 5-Year Unlevered Free Cash Flow (UFCF) Projections (`Base Case`, EUR Millions)

Explicit UFCFs link live from the 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), treating Stock-Based Compensation (~€230–270M/yr) as a real operating expense (no add-back to EBIT/UFCF) and applying **mid-year discounting (`t - 0.5`: `0.5, 1.5, 2.5, 3.5, 4.5`)**:

| Line Item (EUR M) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Revenue** | 73,420 | 81,198 | 90,497 | 100,359 | 108,485 | 114,682 | **+9.3% CAGR** |
| **EBIT (IFRS Reported)** | 6,082 | 7,308 | 8,959 | 10,839 | 12,584 | 13,647 | **+17.5% CAGR** |
| *Memo: EBIT Adjusted (APM)* | *7,128* | *7,508* | *9,059* | *10,839* | *12,584* | *13,647* | *+13.9% CAGR* |
| Less: Cash Taxes on EBIT (~24.5%) | (1,332) | (1,790) | (2,195) | (2,655) | (3,083) | (3,344) | — |
| **NOPAT (EBIAT)** | **4,750** | **5,517** | **6,764** | **8,183** | **9,501** | **10,304** | — |
| Plus: Depreciation & Amortization | 3,133 | 3,410 | 3,710 | 4,115 | 4,448 | 4,702 | — |
| Less: Capital Expenditures | (3,964) | (3,898) | (4,163) | (4,416) | (4,556) | (4,702) | — |
| Less: ΔNet Working Capital (`+` = cash inflow) | 100 | 36 | 1,776 | 1,978 | 2,306 | 1,292 | — |
| **Unlevered Free Cash Flow (UFCF)** | **4,019** | **5,066** | **8,088** | **9,860** | **11,699** | **11,596** | **€46,309M** |
| *Memo: IFRS EBITDA* | *9,215* | *10,718* | *12,670* | *14,953* | *17,032* | *18,349* | *+14.8% CAGR* |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.50 | 1.50 | 2.50 | 3.50 | 4.50 | — |
| **PV of Explicit UFCF (at 8.03% WACC)** | — | **4,874** | **7,203** | **8,128** | **8,927** | **8,192** | **€37,325M** |

*Note: All FY2026E–FY2030E figures are `[ASSUMPTION]` analyst projections linked live to `AIR_Financial_Model_2026-11-28.xlsx`. FY2026E EBIT Adjusted (€7,508M) aligns with Airbus's reaffirmed FY2026 guidance (~€7.5B), and FY2029E EBIT Adjusted (€12,584M) sits at the midpoint of management's July 2026 Business Update target (€12B–€13B).*

### C. Terminal Value, Full Enterprise-to-Equity Bridge & TV Concentration Disclosure

- **Primary Perpetuity Growth Method (`g = 2.50%`, mid-year `t = 4.5` discounting):** Undiscounted TV = `€11,596M × 1.025 / (8.03% - 2.50%) = €214,931M`. Discounted at `(1.0803)^4.5`, **PV of Terminal Value = €151,833M**, yielding **Implied Enterprise Value = €189,158M**.
  - **TV `%` of EV Diagnostic Disclosure (`80.3%`):** Terminal Value accounts for **80.3%** of Implied EV, above the `50%–70%` mature-company diagnostic benchmark. Consistent with institutional valuation discipline, we **do not** artificially tune WACC or `g` to force TV/EV below 70%. The elevated terminal share reflects Airbus's multi-year industrial ramp economics: explicit UFCF more than doubles from FY2026E (€5.07B) to FY2029E–FY2030E (~€11.6B) as A320neo reaches rate 75, A350 reaches rate 12, and A220 crosses breakeven. Crucially, the perpetuity TV implies an exit multiple of only **11.7x FY2030E EBITDA** — a substantial discount to global A&D peers (17.5x LTM median), confirming the terminal valuation is conservative rather than aggressive.
- **Cross-Check Exit Multiple Method (`13.5x` FY30E EBITDA, strict end-of-year `t = 5.0` discounting):** Undiscounted TV = `€18,349M × 13.5x = €247,714M`. Discounted strictly at EOY `(1.0803)^5.0`, **PV of Terminal Value = €168,356M**, yielding **Implied EV = €205,681M** and **€269.35/share** (+37.6%).
- **Complete Enterprise-to-Equity Bridge (30 Sep 2026 Official Treasury Basis):**
  - Implied EV (Perpetuity): **€189,158M** (Exit Multiple: **€205,681M**)
  - Less: Total Gross Debt (Official Financing Liabilities incl. IFRS 16 leases): **€(14,812)M**
  - Less: Preferred Stock: **€0M** | Less: Non-Controlling Interest (NCI): **€(85)M**
  - Plus: Official Gross Cash & Treasury Securities (Cash €8,026M + ST/LT Securities €13,828M): **€+21,854M**
  - Plus: Non-Operating Equity Investments: **€0M** *(operating JV stakes in MBDA, ArianeGroup, and ATR — €2,703M book value — are already valued through their recurring income in consolidated EBIT/UFCF to prevent double-counting)*
  - **Implied Equity Value:** **€196,115M** (Perpetuity) / **€212,638M** (Exit Multiple)
  - Divided by **789.46M Fully Diluted Shares (TSM)** (`787.66M` net voting shares at 31 Oct 2026 + `1.80M` unvested performance share units) → **€248.41/share** (Perpetuity) / **€269.35/share** (Exit Multiple).

### D. 5×5 Live-Formula DCF Sensitivity Matrix (Implied Share Price, EUR)

| WACC \ Terminal `g` | 1.50% | 2.00% | **2.50% (Base)** | 3.00% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.03%** | €255.89 | €276.71 | €302.12 | €333.83 | €374.53 |
| **7.53%** | €235.03 | €252.11 | €272.59 | €297.59 | €328.79 |
| **8.03% (Base)** | €217.37 | €231.60 | **[€248.41]** | €268.56 | €293.16 |
| **8.53%** | €202.23 | €214.24 | €228.25 | €244.78 | €264.61 |
| **9.03%** | €189.10 | €199.35 | €211.18 | €224.96 | €241.23 |

*Note: Center cell (`8.03% WACC / 2.50% g`) equals €248.41 identically (`DCF!E65 - DCF!C57 = 0.00`). Even at `WACC = 8.53%` and `g = 2.00%` (+50 bps WACC, -50 bps g), intrinsic value stands at €214.24 (+9.5% above current market price).*

---

## 3. COMPARABLE COMPANY ANALYSIS (AEROSPACE & DEFENCE PEERS)

All 8 global Aerospace & Defence peers are converted to **EUR Millions** using 27 November 2026 spot FX (`EUR/USD = 1.0984`, `GBP/EUR = 1.1950`). Distressed Boeing multiples (`79.7x` LTM EV/EBITDA, `80.8x` Fwd P/E) are guarded as `"NM"` so quartile benchmarks remain undistorted:

| Company (Ticker) | Market Cap (€M) | EV (€M) | LTM Rev (€M) | EBITDA Margin | Rev Growth | EV/LTM Rev | EV/LTM EBITDA | Trailing P/E | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Boeing (`BA`) | 120,657 | 145,958 | 86,410 | 2.1% | 3.9% | 1.7x | NM | 17.0x | NM |
| Safran (`SAF.PA`) | 126,054 | 124,492 | 33,569 | 18.2% | 16.0% | 3.7x | 20.3x | 32.8x | 24.4x |
| Rolls-Royce (`RR.L`) | 127,892 | 125,370 | 27,682 | 22.0% | 20.6% | 4.5x | 20.6x | 36.4x | 25.8x |
| GE Aerospace (`GE`) | 304,756 | 314,576 | 47,866 | 22.1% | 15.9% | 6.6x | 29.7x | 36.2x | 34.8x |
| RTX Corp (`RTX`) | 243,843 | 270,883 | 87,388 | 17.7% | 11.1% | 3.1x | 17.5x | 32.3x | 24.5x |
| BAE Systems (`BA.L`) | 67,364 | 73,282 | 35,109 | 12.8% | 7.7% | 2.1x | 16.3x | 27.6x | 20.2x |
| Thales (`HO.PA`) | 49,167 | 49,686 | 22,821 | 13.4% | 6.7% | 2.2x | 16.2x | 32.9x | 19.3x |
| Lockheed Martin (`LMT`) | 127,423 | 140,658 | 72,028 | 12.5% | 11.3% | 2.0x | 15.7x | 21.3x | 18.2x |
| **Maximum** | — | — | — | **22.1%** | **20.6%** | **6.6x** | **29.7x** | **36.4x** | **34.8x** |
| **75th Percentile** | — | — | — | **19.2%** | **15.9%** | **3.9x** | **20.5x** | **33.7x** | **25.2x** |
| **Peer Median** | — | — | — | **15.6%** | **11.2%** | **2.6x** | **17.5x** | **32.6x** | **24.4x** |
| **25th Percentile** | — | — | — | **12.7%** | **7.5%** | **2.1x** | **16.3x** | **26.0x** | **19.8x** |
| **Minimum** | — | — | — | **2.1%** | **3.9%** | **1.7x** | **15.7x** | **17.0x** | **18.2x** |
| **Airbus SE (LTM 9M26A)** | **154,513** | **147,556** | **76,629** | **13.7%** | **4.4%** | **1.9x** | **14.0x** | **25.1x** | **21.2x** |
| **Airbus SE (FY2027E Base)** | **154,513** | **147,556** | **90,497** | **14.0%** | **11.5%** | **1.6x** | **11.6x** | **—** | **21.2x** |

*Source: Yahoo Finance (2026-11-27), Airbus 9M 2026 Release (2026-10-28), internal model (`Comparable Companies` tab). Note: Airbus EV uses official net cash of €7,042M (€21,854M gross cash incl. non-current treasury securities less €14,812M financing liabilities) plus €85M NCI.*

**Multiple Application Rationale:** Engine OEMs (`GE`, `RR.L`, `SAF.PA`) earn higher aftermarket-driven margins (18%–22%) and trade at 20x–30x EV/EBITDA, while defence primes (`LMT`, `BA.L`, `HO.PA`) earn 12.5%–13.4% margins and trade at 15.7x–16.3x EV/EBITDA. Applying a conservative **15.0x FY2027E EV/EBITDA** (`13.5x–16.5x` range, well below the 17.5x LTM peer median) to Airbus's €12,670M FY2027E EBITDA yields **€249.54/share** (`€225.47–€273.61`). Applying **22.0x FY2027E P/E** (`19.5x–24.5x`, below the 24.4x peer median) to €9.23 FY2027E Diluted EPS yields **€203.09/share** (`€180.01–€226.17`).

---

## 4. SCENARIO ANALYSIS (PROBABILITY-WEIGHTED CROSS-CHECK)

| Scenario | Prob. | 5Y Rev CAGR | FY29E EBIT (€M) | FY30E EBITDA Margin | Blended Target (€) | Weighted Value (€) | Key Operational Drivers |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (`Case = 1`)** | 20% | 5.3% | 8,142 | 13.3% | **€155.64** (`-20.5%`) | €31.13 | P&W engine & ex-Spirit bottlenecks cap A320 at ~64/mo; A350 rate 12 slips to 2030; tariffs weigh on margins |
| **Base Case (`Case = 2`)** | 60% | 9.3% | 12,584 | 16.0% | **€246.08** (`+25.7%`) | €147.65 | FY26 guidance achieved (~865–870 jets, ~€7.5B EBIT Adj); A320 rate 75 / A350 rate 12 / A220 BE by 2028–29; €5B buyback |
| **Bull Case (`Case = 3`)** | 20% | 11.5% | 15,403 | 17.5% | **€320.69** (`+63.9%`) | €64.14 | Seamless rate 75+ execution, A321XLR/A350F pricing power, European NATO defence surge & Project Bromo synergies |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **€242.92** | **Closely corroborates €246.00 12M Target Price (within 1.3%)** |

---

## 5. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming 12–18 Month Catalysts
1. **FY2026 Commercial Delivery Print & Full-Year Results (Jan–Feb 2027):** Confirming ~865–870 deliveries, ~€7.5B EBIT Adjusted, and ~€4.5B+ FCF before customer financing after Q4's massive ~320-aircraft handover surge — plus initial FY2027 guidance (~950+ jets).
2. **€5 Billion Share Buyback Execution (Nov 2026 – Jul 2029):** Completion of Tranche 1 (€800M through 23 Dec 2026) and launch of FY2027 tranches (~€1.5B), providing continuous technical demand and EPS accretion.
3. **A350F Certification & Entry into Service (H2 2027):** Following the 29 September 2026 maiden flight, commercial entry of the A350F unlocks Airbus's penetration of the high-margin large widebody freighter duopoly.
4. **EU Competition Clearance of "Project Bromo" Space JV (H1 2027):** Deconsolidating or pooling Space Systems with Thales and Leonardo removes Airbus's primary historical earnings-volatility drag.
5. **A320neo Monthly Production Passing 70/Month (H2 2027):** Tangible evidence of Pratt & Whitney GTF and CFM LEAP supply stabilization unlocking the core operating-leverage bridge to €12–13B FY2029 EBIT.

### Primary Downside Risks to Target Price
- **Q4 2026 Delivery Miss:** Slipping below ~840 deliveries in FY2026 would revive 2024-style guidance-cut skepticism and push the stock toward the 52-week low (€157) / Bear valuation (€156).
- **Ex-Spirit Kinston / Belfast Restructuring Overruns:** Higher-than-expected integration costs beyond the €235M 9M 2026 charge or A350 fuselage quality bottlenecks delaying rate 12.
- **Sustained EUR/USD Appreciation above 1.22–1.25 or New Transatlantic Tariffs:** Eroding post-hedge euro margins and compressing unhedged FY2028–FY2030 EBIT by ~€100–130M per cent of euro appreciation `[ASSUMPTION]`.
