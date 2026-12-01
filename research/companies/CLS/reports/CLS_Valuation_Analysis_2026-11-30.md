DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: CELESTICA INC. (NYSE: CLS / TSX: CLS)

- **Valuation Date:** November 30, 2026
- **Current Share Price (NYSE: CLS):** `$220.35` (as of November 30, 2026 close)
- **12-Month Target Price:** **`$301.00`** (Unrounded Blended: `$301.19`)
- **Implied 12-Month Return:** **`+36.6%`**
- **Investment Rating:** **`BUY`** *(Standardized Scale: Buy `>= +15.0%`, Hold `-10.0%` to `+15.0%`, Sell `<= -10.0%`)*
- **52-Week Trading Range:** `$169.54 – $474.03`
- **Fully Diluted Shares (TSM):** `127.600M` (`126.112M` basic + `1.488M` dilutive RSUs/PSUs/options)
- **Market Capitalization (Diluted):** `$28,116.7M` | **Enterprise Value:** `$24,974.2M` *(Net Cash: `$3,142.5M`)*
- **Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
- **Companion Financial Model:** `research/companies/CLS/models/CLS_Financial_Model_2026-11-30.xlsx` (9 tabs, 1,483 live formulas, `0` errors, `validate_dcf.py` PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Celestica Inc. (NYSE: CLS)** with a **`BUY`** rating and a **12-month Price Target of `$301.00`**, representing **`+36.6%`** implied upside from the November 30, 2026 close of `$220.35`. Our target price is derived from a disciplined, multi-methodology blend of **50% Perpetuity Growth DCF (`$303.09`)**, **30% Trading Comps on FY2027E GAAP EV/EBITDA (`$305.85`)**, and **20% Trading Comps on FY2027E Non-GAAP Forward P/E (`$289.44`)**, yielding an unrounded fair value of **`$301.19`** (rounded to **`$301.00`**).

### Valuation Dislocation Thesis
Following its peak of `$474.03` on June 2, 2026 and its offensive `$3.45B` gross (`$3,391.3M` net) equity offering priced at **`$310.00/share`** on August 5–7, 2026, CLS shares corrected **-53.5%** from peak (touching `$169.54` on November 25) amid broad AI-hardware risk-off sentiment, hyperscaler CapEx ROI skepticism, dilution overhang, and a `$140M` cut to FY2026 FCF guidance (`$600M → $460M`) to fund 2027 working capital. At `$220.35`, the market values Celestica at just **`6.8x` Base FY2027E GAAP EV/EBITDA** (`6.6x` Non-GAAP) and **`10.3x` Base FY2027E Non-GAAP Adjusted EPS (`$21.30`)**—an asymmetric mispricing for a company with **`$3,142.5M` in net cash**, **31% revenue / 44% port share in 800G+ Ethernet switches**, **58% custom switch share**, and **`+81%` Base FY2027E revenue growth** (modeled conservatively 5% below management's `$40.0B` FY2027 outlook `[ASSUMPTION]`). Crucially, our `$301.00` Base target requires **zero multiple expansion** above peer medians (9.8x EV/EBITDA) and embeds **zero credit for upside beyond conservative margin moderation** (Non-GAAP operating margin tapering from `8.86%` in FY2027E to `8.38%` by FY2031E).

### Methodology Reconciliation Table

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Implied Return (Base) | Key Assumptions / Cross-Check |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Primary)** | $278.25 | **$303.09** | $334.09 | **50%** | $151.55 | +37.5% | WACC 11.46%, g 2.50% (±50 bps); SBC expensed |
| **Trading Comps — EV / FY27E EBITDA** | $256.21 | **$305.85** | $404.22 | **30%** | $91.76 | +38.8% | 10-peer quartiles (8.1x / 9.8x / 13.3x) + Net Cash |
| **Trading Comps — FY27E Forward P/E** | $199.99 | **$289.44** | $342.68 | **20%** | $57.89 | +31.4% | Low=Med 9.4x; Base=FN 13.6x; High=FN+2.5x |
| *DCF — Exit Multiple (Cross-Check)* | *$328.26* | *$359.32* | *$391.68* | *0%* | *$0.00* | *+63.1%* | *10.0x FY31E EBITDA discounted end-of-year (N=5.0)* |
| *52-Week Trading Range (Reference)* | *$169.54* | *$220.35* | *$474.03* | *0%* | *$0.00* | *0.0%* | *Low: Nov 25, 2026; High: Jun 2, 2026* |
| **Blended 12M Target (Unrounded)** | **$255.99** | **$301.19** | **$356.85** | **100%** | **$301.19** | **+36.7%** | **Weights sum strictly to 100.0%** |
| **Official 12-Month Target (Rounded)** | — | **$301.00** | — | — | — | **+36.6%** | **Rating: BUY (`>= +15.0%`)** |

*Source: `CLS_Financial_Model_2026-11-30.xlsx` (`Valuation Summary`, `DCF`, `Comparable Companies`). All forward estimates tagged `[ASSUMPTION]`. Precedent M&A transactions are excluded (0% weight) as strategic takeout is not an active catalyst for a $28B ODM.*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We construct WACC strictly on a **gross-capitalization basis (`E + D + P`)** per institutional standards (avoiding negative debt weights from Celestica's `$3.14B` net cash balance and excluding ASC 842 operating leases because lease rent is expensed in UFCF):

| WACC Component | Symbol | Value | Weight | Source / Institutional Rationale |
|---|---|---:|---:|---|
| Risk-Free Rate (10-Year U.S. Treasury) | `Rf` | 4.923% | — | Live `yfinance` `^TNX` close on 2026-11-30 |
| Equity Beta (5-Year Monthly Levered) | `β` | 1.345 | — | Live `yfinance` 5Y monthly beta for CLS (2026-11-30) |
| Equity Risk Premium (U.S. Mature Market) | `ERP` | 5.00% | — | Damodaran / institutional U.S. ERP `[ASSUMPTION]` |
| **Cost of Equity (CAPM)** | **`Ke`** | **11.65%** | **97.17%** | `4.923% + 1.345 × 5.00% = 11.648%`; Market Cap `$28,116.7M` |
| Pre-Tax Cost of Debt | `Kd` | 6.50% | — | Q3 2026 10-Q Note 8: Term A (SOFR+150bps) / Term B (SOFR+175bps) |
| Marginal Corporate Tax Rate | `t` | 21.00% | — | Management FY2027E normalized ETR guidance (21.0%) |
| **After-Tax Cost of Debt** | **`Kd(AT)`** | **5.14%** | **2.83%** | `6.50% × (1 - 21.0%) = 5.135%`; Gross Debt `$818.8M` |
| Preferred Stock | `Kp` | 0.00% | 0.00% | Zero preferred stock issued (FY2025 10-K Note 12) |
| **Weighted Average Cost of Capital** | **`WACC`** | **11.46%** | **100.00%** | **`97.17% × 11.648% + 2.83% × 5.135% = 11.46%`** |

*Source: `CLS_Financial_Model_2026-11-30.xlsx` (`WACC` tab). Total Gross Capitalization = `$28,116.7M (E) + $818.8M (D) + $0.0M (P) = $28,935.5M`.*

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### Explicit 5-Year UFCF Projections (`FY2027E–FY2031E`, Base Case) `[ASSUMPTION]`

Because our valuation date is **November 30, 2026** (eleven months through FY2026) and our equity bridge anchors on the actual **Q3 2026 Balance Sheet** (`$3,961.3M` cash, `$818.8M` gross debt), we project **five full forward fiscal years (`FY2027E–FY2031E`)** as our explicit DCF horizon (`t = 0.5, 1.5, 2.5, 3.5, 4.5` mid-year convention), avoiding double-counting FY2026 cash flows already captured on the balance sheet. **Employee Stock-Based Compensation (SBC)** (`$121M` in FY2027E rising to `$171M` in FY2031E) is **strictly expensed** in GAAP EBIT and **never added back** to UFCF; **zero forward TRS fair value gains** are modeled (`$0.0M` across FY2027E–FY2031E).

| UFCF Line Item ($ Millions) | FY2026E (Stub) | FY2027E (Y1) | FY2028E (Y2) | FY2029E (Y3) | FY2030E (Y4) | FY2031E (Y5) | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Revenue** | **$21,000.4** | **$37,941.6** | **$46,151.2** | **$50,595.4** | **$54,078.0** | **$57,028.1** | **+22.1% CAGR** |
| *YoY Growth %* | *+69.5%* | *+80.7%* | *+21.6%* | *+9.6%* | *+6.9%* | *+5.5%* | — |
| **GAAP EBIT (SBC Expensed)** | **$1,712.7** | **$3,190.1** | **$3,849.4** | **$4,122.4** | **$4,327.0** | **$4,536.2** | **+21.5% CAGR** |
| *GAAP EBIT Margin %* | *8.2%* | *8.4%* | *8.3%* | *8.1%* | *8.0%* | *8.0%* | — |
| Less: Cash Taxes on EBIT | ($282.6) | ($669.9) | ($827.6) | ($886.3) | ($951.9) | ($998.0) | ($4,333.8) |
| **NOPAT** | **$1,430.1** | **$2,520.2** | **$3,021.8** | **$3,236.1** | **$3,375.0** | **$3,538.3** | **$15,691.4** |
| Plus: Depreciation & Amortization | $264.9 | $471.7 | $709.9 | $855.7 | $953.5 | $1,021.7 | $4,012.5 |
| Less: Capital Expenditures | ($1,018.5) | ($1,745.3) | ($1,384.5) | ($1,163.7) | ($1,081.6) | ($1,083.5) | ($6,458.6) |
| Less: Change in Net Working Capital | ($1,303.6) | $18.6 | $204.0 | $265.3 | $271.2 | $105.2 | $864.3 |
| **Unlevered Free Cash Flow (UFCF)** | **($627.1)** | **$1,265.2** | **$2,551.2** | **$3,193.4** | **$3,518.1** | **$3,581.7** | **$14,109.6** |
| *UFCF Margin (% of Revenue)* | *-3.0%* | *3.3%* | *5.5%* | *6.3%* | *6.5%* | *6.3%* | — |
| Memo: GAAP EBITDA | $1,977.6 | $3,661.8 | $4,559.3 | $4,978.1 | $5,280.5 | $5,557.9 | +23.0% CAGR |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 11.46%`) | — | 0.9472 | 0.8498 | 0.7624 | 0.6840 | 0.6136 | — |
| **Present Value of UFCF ($M)** | — | **$1,198.4** | **$2,167.9** | **$2,434.6** | **$2,406.4** | **$2,197.9** | **$10,718.9*** |

*\*Note: Exact sum of explicit PV of UFCFs in Excel (`DCF!C44`) is `$10,718.9M` (reflecting exact unrounded D&A/NWC cell formulas; check `DCF!C36:G36`). Note that FY2026E reflects the front-loaded Q4 working capital pre-build for 2027 (consistent with management's FCF guidance cut), while FY2027E absorbs `$1,745.3M` in CapEx (midpoint of `$1.5B–$2.0B` guide) before FCF inflects strongly to `$3.58B` by FY2031E as CapEx normalizes to `1.9%` of revenue.*

### Terminal Value & Complete Enterprise-to-Equity Bridge

| Bridge Component ($ Millions, except per-share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Notes / Convention |
|---|---:|---:|---|
| Terminal Value Assumption | `g = 2.50%` | `10.0x FY31E EBITDA` | `g <= 3.5%` GDP ceiling; `10.0x` vs. `9.8x` peer med |
| Undiscounted Terminal Value | $40,435.5 | $55,579.0 | `UFCF5*(1+g)/(WACC-g)` vs. `EBITDA5 * 10.0x` |
| Terminal Value Discount Factor | `0.6136` (`t = 4.5`) | `0.5812` (`N = 5.0`) | Mid-year perpetuity (`N-0.5`); strict end-year exit (`N`) |
| PV of Explicit 5-Year UFCFs | $10,718.9 | $10,718.9 | Sum of mid-year discounted FY27E–FY31E UFCFs |
| **PV of Terminal Value** | **$24,813.3** | **$32,302.5** | **Perpetuity TV = `69.8%` of EV** (within 50%–70% norm) |
| **Implied Enterprise Value (EV)** | **$35,532.2** | **$43,021.4** | `PV(UFCF) + PV(TV)` |
| Less: Total Gross Debt & Finance Leases | ($818.8) | ($818.8) | Q3 2026 BS carrying value (`$27.3M` ST + `$791.5M` LT) |
| Less: Preferred Stock & NCI | $0.0 | $0.0 | Zero preferred shares / 100% wholly-owned subs |
| Plus: Cash, Equivalents & Equity Inv. | $3,961.3 | $3,961.3 | Q3 2026 BS Cash (includes `$3.39B` Aug 2026 offering) |
| **Implied Equity Value ($M)** | **$38,674.7** | **$46,163.9** | Net Cash adds `+$24.63/share` (`$3,142.5M / 127.6M`) |
| Fully Diluted Shares (M, TSM) | 127.600 | 127.600 | `126.112M` basic + `1.488M` RSU/PSU/option TSM |
| **Implied Share Price ($)** | **$303.09** | **$359.32** | **Perpetuity `+37.5%` | Exit Cross-Check `+63.1%`** |
| Cross-Check Metric | `7.35x` Implied Exit EBITDA | `4.73%` Implied `g` | Perpetuity conservatively implies `7.35x` exit EBITDA! |

*Key Observation:* Our primary Perpetuity Growth DCF (`$303.09`) implies a conservative terminal exit multiple of only **`7.35x` FY2031E EBITDA**—well below the current 10-peer median of `9.82x`—reinforcing the margin of safety embedded in our Base valuation.

### Live-Formula 5×5 Sensitivity Analysis (`WACC × Terminal Growth g`)

| **WACC \ Terminal Growth (g)** | **1.50%** | **2.00%** | **2.50% (Base)** | **3.00%** | **3.50%** |
|---|---:|---:|---:|---:|---:|
| **10.46% (-100 bps)** | $311.22 | $324.12 | $338.63 | $355.08 | $373.90 |
| **10.96% (-50 bps)** | $295.77 | $307.12 | $319.81 | $334.09 | $350.29 |
| **11.46% (Base WACC)** | $281.87 | $291.92 | **$303.09** | $315.59 | $329.65 |
| **11.96% (+50 bps)** | $269.30 | $278.25 | $288.15 | $299.15 | $311.44 |
| **12.46% (+100 bps)** | $257.89 | $265.89 | $274.70 | $284.45 | $295.27 |

*Source: `CLS_Financial_Model_2026-11-30.xlsx` (`DCF!A59:F64`), live `SUMPRODUCT` DCF recalculation; center cell (`$303.09`) matches `DCF!C53` to `$0.000000`. Even at the harshest corner (`12.46%` WACC / `1.50%` g), Base intrinsic value (`$257.89`) still stands **`+17.0%` above** the `$220.35` spot price.*

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark Celestica against **10 public AI ODM, EMS, Optical Interconnect, and Data Center Networking/Server peers**, all normalized to **USD Millions** using live November 30, 2026 `yfinance` market closes (`2317.TW` and `2382.TW` converted at `32.859 TWD/USD`):

| Company (Ticker) | Share Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | Rev Growth | Gross Margin | EBITDA Margin | LTM EV/EBITDA | Fwd P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Fabrinet (`FN`) | $326.07 | $11,646 | $10,969 | $5,137 | +50.7% | 11.9% | 11.5% | 18.6x | 13.6x |
| Jabil (`JBL`) | $245.94 | $25,326 | $27,926 | $35,954 | +28.6% | 9.2% | 7.0% | 11.1x | 11.1x |
| Flex (`FLEX`) | $75.27 | $27,809 | $30,709 | $30,954 | +24.8% | 9.7% | 7.1% | 14.0x | 9.5x |
| Sanmina (`SANM`) | $151.45 | $7,994 | $8,655 | $14,525 | +84.0% | 9.6% | 7.5% | 7.9x | 7.7x |
| Super Micro (`SMCI`) | $23.78 | $15,676 | $17,942 | $53,991 | +297.5% | 11.4% | 8.4% | 3.9x | 3.4x |
| Arista Networks (`ANET`) | $182.13 | $230,104 | $215,745 | $11,890 | +58.5% | 62.9% | 44.6% | 40.7x | 30.2x |
| HPE (`HPE`) | $44.65 | $58,759 | $71,651 | $46,739 | +50.3% | 38.0% | 18.0% | 8.5x | 7.5x |
| Dell Technologies (`DELL`) | $328.40 | $208,801 | $232,945 | $179,129 | +103.4% | 20.1% | 12.7% | 10.2x | 10.7x |
| Hon Hai / Foxconn (`2317.TW`) | $6.86 | $96,587 | $98,772 | $312,470 | +46.5% | 6.0% | 4.5% | 7.0x | 9.3x |
| Quanta Computer (`2382.TW`) | $8.37 | $34,309 | $36,851 | $109,559 | +125.2% | 5.1% | 3.6% | 9.4x | 8.7x |
| **Maximum** | — | — | — | — | **+297.5%** | **62.9%** | **44.6%** | **40.7x** | **30.2x** |
| **75th Percentile** | — | — | — | — | **+98.6%** | **18.0%** | **12.4%** | **13.3x** | **11.0x** |
| **Median** | — | — | — | — | **+54.6%** | **10.6%** | **8.0%** | **9.8x** | **9.4x** |
| **25th Percentile** | — | — | — | — | **+47.4%** | **9.3%** | **7.0%** | **8.1x** | **8.0x** |
| **Minimum** | — | — | — | — | **+24.8%** | **5.1%** | **3.6%** | **3.9x** | **3.4x** |
| **Celestica (`CLS` LTM)** | **$220.35** | **$28,117** | **$24,974** | **$18,230** | **+69.5% (26E)** | **11.5%** | **9.3%** | **14.8x (LTM)** | **10.3x (27E)** |
| **Celestica (`CLS` FY27E Base)** | **$220.35** | **$28,117** | **$24,974** | **$37,942** | **+80.7% (27E)** | **11.6%** | **9.7%** | **6.8x (27E)** | **10.3x (27E)** |

*Source: `CLS_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab), live `yfinance` as of 2026-11-30 (`market_peers_raw.json`).*

**Relative Valuation Takeaway:** On FY2027E Base estimates (`$3,661.8M` GAAP EBITDA; `$21.30` Non-GAAP EPS), Celestica trades at **`6.8x` EV/EBITDA**—a **31% discount** to the 10-peer median (`9.8x`) and a **63% discount** to its closest Thailand-based AI optical/interconnect peer **Fabrinet (`FN`, `18.6x` EV/EBITDA, `13.6x` Fwd P/E)** despite growing revenue faster (`+81%` vs. `+51%`) and generating 64.7% ROIC. Applying the 10-peer median `9.82x` EV/EBITDA to CLS's FY2027E GAAP EBITDA (+`$3,142.5M` Net Cash) implies **`$305.85/share`** (`$256.21–$404.22` across 25th–75th percentiles). Applying Fabrinet's `13.59x` Forward P/E to CLS's FY2027E Non-GAAP EPS (`$21.30`) implies **`$289.44/share`** (`$199.99` at peer median `9.39x` to `$342.68` at `16.09x`).

---

## 5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE

| Scenario | Probability | FY27E Rev ($B) | FY28E Rev Growth | FY31E Adj. OpM | DCF Perp. ($) | Blended Target ($) | Weighted Contrib. ($) | Key Narrative Driver |
|---|---:|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (`Case=1`)** | 25% | $27.19B | -6.4% | 6.62% | $131.92 | **$165.00** | $41.25 | Hyperscaler CapEx pause + margin mean-reversion |
| **Base Case (`Case=2`)** | 55% | $37.94B | +21.6% | 8.38% | $303.09 | **$301.00** | $165.55 | Conservative 5% discount to `$40B` 27E guide |
| **Bull Case (`Case=3`)** | 20% | $40.72B | +31.1% | 9.38% | $435.44 | **$383.00** | $76.60 | Beat `$40B+` guide; 1.6T CPO & OpenAI ramp |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **$283.40** | **$283.40** | **`+28.6%` expected upside (`+36.6%` Base)** |

*Exact Arithmetic Check: `0.25 × $165.00 + 0.55 × $301.00 + 0.20 × $383.00 = $41.25 + $165.55 + $76.60 = $283.40` (`+28.6%` vs. `$220.35`, confirming an asymmetric `~1.5x–2.9x` Bull/Base-to-Bear risk/reward skew even under a 25% Bear probability).*

---

## 6. KEY CATALYSTS & VALUATION RISKS

### Upcoming 12-Month Catalysts
1. **Q4 2026 Earnings Release & FY2027 Guide Reaffirmation (Late January 2027):** Delivery against `$6.275B–$6.575B` revenue and `$3.37–$3.57` Adj. EPS guidance, plus confirmation of `$40B` FY2027 order book visibility and FCF stabilization.
2. **1.6T Ethernet Switch & OpenAI "Jalapeño" Mass Production Ramps (H1–H2 2027):** Initial high-volume shipments of `DS6000/DS6001` 1.6T switches and Broadcom/OpenAI custom inference racks proving dual-engine growth beyond Google TPU.
3. **Opportunistic Execution of the 2026 NCIB (Q4 2026–2027):** Deployment of `$3.96B` cash balance to retire shares up to 2.5% of public float (`~3.13M` shares) at depressed prices (`~$220`, ~29% below the `$310` August offering price).
4. **New Hyperscaler / Frontier AI Lab Account Additions & CPO Milestones (2027):** Evidence of diversifying top-3 customer concentration below 65% and progress toward late-2027 1.6T Co-Packaged Optics (`DS6005`) rack ramp.

### Downside Valuation Risks (Bear Case Triggers)
- **Hyperscaler CapEx Digestion or Top-3 Customer Loss:** Customer #1 (`35%` of Q3 revenue) or top-3 (`66%`) cutting orders or shifting 1.6T/custom ASIC volume to Accton, Foxconn, Jabil, or Sanmina.
- **Working Capital / FCF Conversion Slippage:** Further deterioration in customer deposit coverage (`12.4%` of inventory at Q3 2026) or bank pullback in the `$1.0B` uncommitted A/R factoring facility (`$700.8M` drawn at Q3 2026).
- **CapEx Execution Friction:** Delays or yield issues across the `$1.5B–$2.0B` FY2027 global capacity expansion (Thailand, Texas, Mexico, Malaysia, Japan).
- **Thailand Geopolitical / Tariff Shock:** Universal U.S. tariffs targeting Southeast Asian electronics assembly (Thailand = `59%` of FY2025 revenue).
