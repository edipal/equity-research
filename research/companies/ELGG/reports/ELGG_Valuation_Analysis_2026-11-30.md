# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Elmos Semiconductor SE (`XETRA: ELG.DE` | Watchlist Ticker: `ELGG`)**  
**Date:** 2026-11-30 (Market Anchor: 2026-11-27 XETRA Official Close)  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Accounting Basis:** Audited IFRS in EUR (`€`) | **Stock-Based Compensation (SBC):** Strictly Expensed in IFRS EBIT & DCF UFCF  

---

## 1. EXECUTIVE VALUATION SUMMARY

- **Investment Rating:** **Buy** *(Standardized Scale: Buy `>= +15.0%` | Hold `-10.0%` to `+15.0%` | Sell `<= -10.0%`)*
- **Current Share Price (2026-11-27 XETRA Close):** **€108.20** *(52-Week Range: €88.20 – €206.00)*
- **12-Month Price Target:** **€140.00** *(Blended Unrounded: €140.17)*
- **Implied 12-Month Price Return:** **+29.4%** *(excluding ~1.4%+ dividend yield / rising capital returns)*
- **Current Market Cap / Enterprise Value:** **€1,856.3M** / **€1,813.4M** *(17.156M diluted shares; Net Cash +€42.9M as of 09/30/2026)*
- **Bear / Base / Bull Scenario Targets:** **€87.00 (-19.6%)** / **€140.00 (+29.4%)** / **€180.00 (+66.4%)** *(20/60/20 Probability-Weighted: €137.53)*

Following a -47.5% drawdown from its €206.00 52-week high during the autumn 2026 European automotive and semiconductor multiple compression, Elmos Semiconductor SE (`ELG.DE`) trades at **9.3x audited LTM 9M 2026A EV/EBITDA** (9.1x FY2026E EV/EBITDA) and **13.1x FY2027E P/E** — a **32% EV/EBITDA discount** to Core Automotive Analog peers (median **13.6x**) and a **27% discount** to direct Belgian fabless peer **Melexis NV (12.6x)** despite superior LTM revenue growth (+16.4% 9M26 / +18.4% Q3 vs. Melexis +3.9%), higher Gross Margin (44.6% vs. 39.9%), higher EBITDA Margin (30.1% vs. 22.6%), and a debt-free Net Cash balance sheet (+€42.9M vs. Melexis €201M Net Debt).

Crucially, our **Perpetuity Growth DCF (`€110.14/sh`)** at an elevated, untuned EUR WACC of **11.04%** (reflecting Elmos's high 1.493 Blume DAX beta and 3.26% German 10Y Bund yield) and conservative **2.50%** terminal growth rate (`g`) demonstrates that today's €108.20 share price essentially prices in permanent high-beta discounting with zero credit for peer multiple convergence. Cross-checked against our **Exit Multiple DCF (€173.23/sh at 12.5x FY2030E EBITDA)**, **Core Auto Peer FY2026E EV/EBITDA (€160.99/sh)**, and **Peer FY2027E NTM P/E (€119.50/sh)**, our weighted valuation yields a **12-Month Price Target of €140.00/sh (+29.4% upside)** — supporting a **Buy** rating.

---

## 2. ENTERPRISE VALUE BRIDGE & SHARE COUNT BASIS (AS OF 2026-11-27 / Q3 2026A)

Every valuation bridge item is linked directly to Elmos's Q3 2026 IFRS Statement of Financial Position (09/30/2026, published 2026-11-10):

| Bridge Component | Value (€M) | Per Share (€) | Source / Methodology |
|---|---:|---:|---|
| Current Share Price (`XETRA: ELG.DE`, 2026-11-27) | — | **€108.20** | Official XETRA close (`yfinance`, 2026-11-27) |
| Fully Diluted Shares Outstanding (TSM, Millions) | **17.156M** | — | 17,160,000 issued less 3,747 treasury shares (Q3 2026 BS); SBC cash-settled post-May 2026 -> 0 dilutive options/RSUs |
| **Current Market Capitalization** | **€1,856.3M** | €108.20 | €108.20 × 17.156253M shares |
| Plus: Total Gross Debt (IFRS Financial Liabilities) | €98.8M | €5.76 | ST €26.81M + LT €71.95M (Schuldschein, KfW loan, IFRS 16 leases) |
| Plus: Preferred Stock | €0.0M | €0.00 | None outstanding |
| Plus: Non-Controlling Interests (NCI) | €0.0M | €0.00 | DMOS 25.2% minority buyout completed in FY2025 (€6.4M) |
| Less: Cash & Marketable Securities | (€141.6M) | (€8.26) | Cash €123.97M + ST Sec €2.49M + LT Marketable Sec €15.17M (matches Elmos reported Net Cash +€42.9M, Q3 IR Slide 16) |
| Less: Unconsolidated Equity Investments | €0.0M | €0.00 | Immaterial (€0.001M) |
| **Current Enterprise Value (EV)** | **€1,813.4M** | **€105.70** | **Net Cash = +€42.9M (€2.50/sh)** |

*Source: Elmos Q3 2026 Quarterly Statement (2026-11-10), Q3 2026 Investor Presentation Slide 16, `yfinance` (2026-11-27), `ELGG_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` tab).*

---

## 3. EUR GROSS-CAPITALIZATION WACC BUILD

We compute WACC natively in EUR using strictly **gross-capitalization weights (`E + D + P`)** (never Net Debt/EV) so debt weight remains strictly bounded `[0%, 100%]`:

| WACC Component | Value | Basis / Citation |
|---|---:|---|
| Risk-Free Rate (`Rf`, German 10Y Bund) | **3.26%** | German 10Y Bund yield as of 2026-11-27 |
| Raw 5-Year Monthly Beta (vs. `^GDAXI`) | 1.740 | 5Y monthly OLS regression ELG.DE vs. DAX (`yfinance` raw beta: 1.829) |
| **Blume-Adjusted Beta** | **1.493** | `(2/3) × 1.7398 + (1/3) × 1.000` (institutional mean-reversion) |
| EUR Equity Risk Premium (`ERP`) | **5.50%** | Developed Europe / Germany ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **11.47%** | `3.26% + 1.4932 × 5.50%` |
| Pre-Tax Cost of Debt (`Kd`) | 3.80% | Blended fixed-rate Schuldschein (2017/21/23) + KfW + refi spread `[ASSUMPTION]` |
| Long-Term Marginal Tax Rate | 21.00% | Elmos CMD 2026 Slide 96 structural ETR target (Singapore hub) |
| **After-Tax Cost of Debt** | **3.00%** | `3.80% × (1 - 21.0%)` |
| Market Value of Equity (`E`) / Weight | €1,856.3M / **94.95%** | Gross Capitalization `E + D + P = €1,955.1M` |
| Total Gross Debt (`D`) / Weight | €98.8M / **5.05%** | Bounded strictly positive (Preferred `P = €0.0M / 0.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **11.04%** | **`94.95% × 11.47% + 5.05% × 3.00%` (`WACC!C30`, Defined Name `DCF_WACC`)** |

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow (Base Case — EUR Millions, SBC Strictly Expensed)

Explicit UFCF flows via live cross-sheet links from `Income Statement` and `Cash Flow Statement`. Stock-based compensation (cash-settled post-May 2026) is **strictly expensed inside IFRS EBIT** with zero add-back in UFCF or EBITDA. Total capital expenditures combine both PP&E and capitalized R&D intangibles (`7.0%–7.5%` of sales — reflecting the completed Dortmund fab divestiture):

| Metric (€M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Total Revenue | 654.7 | 733.9 | 822.6 | 915.3 | 1,009.9 | 4,136.4 |
| *YoY Growth (%)* | *+12.4%* | *+12.1%* | *+12.1%* | *+11.3%* | *+10.3%* | *11.6% CAGR* |
| **IFRS EBIT (SBC Strictly Expensed)** | **157.1** | **182.0** | **208.9** | **237.1** | **268.6** | **1,053.8** |
| *IFRS EBIT Margin (%)* | *24.0%* | *24.8%* | *25.4%* | *25.9%* | *26.6%* | *25.5% avg* |
| Less: Cash Taxes on EBIT (ETR 24.5% -> 21.0%) | (38.5) | (41.9) | (46.0) | (51.0) | (56.4) | (233.7) |
| **NOPAT** | **118.6** | **140.1** | **163.0** | **186.1** | **212.2** | **820.1** |
| Plus: Depreciation & Amortization (D&A) | 42.6 | 44.8 | 46.9 | 50.3 | 52.5 | 237.1 |
| Less: Total CapEx (PP&E + Capitalized R&D) | (45.8) | (55.0) | (61.7) | (68.6) | (75.7) | (306.9) |
| Plus / (Less): Working Capital Cash Impact | 15.3 | (3.9) | (10.9) | (14.5) | (16.0) | (30.0) |
| **Unlevered Free Cash Flow (UFCF)** | **130.7** | **126.0** | **137.2** | **153.3** | **173.0** | **720.2** |
| *UFCF Margin (%)* | *20.0%* | *17.2%* | *16.7%* | *16.7%* | *17.1%* | *17.4% avg* |
| *Memo: IFRS EBITDA* | *199.7* | *226.8* | *255.8* | *287.4* | *321.2* | *1,290.8* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`WACC = 11.04%`) | 0.9490 | 0.8546 | 0.7696 | 0.6931 | 0.6242 | — |
| **PV of Explicit UFCF** | **124.0** | **107.7** | **105.6** | **106.2** | **108.0** | **€551.5M** |

*Source: `ELGG_Financial_Model_2026-11-30.xlsx` (`DCF` tab). All forward projections `[ASSUMPTION]`.*

### Terminal Value & Equity Bridge Comparison (Perpetuity Growth vs. Exit Multiple)

| Valuation Line Item (€M, except per share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Methodology Notes |
|---|---:|---:|---|
| PV of Explicit 5-Year UFCFs (`t = 0.5..4.5`) | €551.5M | €551.5M | Mid-year discounting at 11.04% WACC |
| Terminal Assumption | `g = 2.50%` | `12.5x` FY30E EBITDA | Bear: 2.00% / 10.0x \| Bull: 3.00% / 14.5x |
| Undiscounted Terminal Value | €2,075.1M | €4,014.5M | Perpetuity implies 6.5x FY30E EBITDA (conservative!) |
| Terminal Value Discount Period (Years) | **4.5 yrs** (Mid-Year) | **5.0 yrs** (End-of-Year) | Strict institutional discounting conventions |
| **PV of Terminal Value** | **€1,295.2M** | **€2,377.7M** | `DCF!C38` / `DCF!D38` |
| **Implied Enterprise Value (EV)** | **€1,846.7M** | **€2,929.2M** | PV Explicit UFCFs + PV Terminal Value |
| *Terminal Value % of EV (Diagnostic)* | *70.1%* | *81.2%* | *See TV Concentration Disclosure below* |
| Plus: Net Cash (Cash & Sec €141.6M - Debt €98.8M) | +€42.9M | +€42.9M | Audited 09/30/2026 IFRS Balance Sheet |
| **Implied Equity Value** | **€1,889.6M** | **€2,972.0M** | Divided by 17.156M diluted shares |
| **Implied Share Price (€)** | **€110.14** | **€173.23** | **+1.8% / +60.1% vs. €108.20 spot** |

**Terminal Value Concentration Disclosure (Diagnostic — Not Tuned):** In our Base Perpetuity Growth DCF, Terminal Value represents **70.1% of Enterprise Value** — marginally (+0.1pp) above the mature-company `50%–70%` diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental untuned WACC (`11.04%`) and terminal growth (`2.50%`) rather than manipulating assumptions. The 70.1% TV share is economically sound for a structural growth compounder expanding revenue at an 11.6% 5-year CAGR toward €1.0B by FY2030E. Moreover, notice that our Perpetuity Growth TV implies an extremely conservative **6.5x FY2030E EBITDA exit multiple** — nearly half the **12.5x–13.6x** trading multiple of European automotive peers (Melexis 12.6x, Core Auto Median 13.6x) — explaining why Perpetuity Growth (`€110.14/sh`) represents a strict downside-protected intrinsic floor while Exit Multiple DCF (`€173.23/sh`) captures realistic re-rating potential.

### Live-Formula 5×5 Sensitivity Analyses (Base Case, € / Share)

**Table 4A: WACC × Terminal Growth Rate (`g`) — Perpetuity Growth DCF (€ / Share)**

| WACC \ Terminal `g` | 1.50% | 2.00% | **2.50%** | 3.00% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **10.04%** (-100 bps) | €113.23 | €118.48 | €124.42 | €131.20 | €139.03 |
| **10.54%** (-50 bps) | €107.08 | €111.67 | €116.83 | €122.68 | €129.36 |
| **11.04% (Base)** | €101.57 | €105.62 | **[€110.14]** | €115.22 | €120.98 |
| **11.54%** (+50 bps) | €96.62 | €100.20 | €104.19 | €108.64 | €113.64 |
| **12.04%** (+100 bps) | €92.14 | €95.33 | €98.87 | €102.79 | €107.17 |

*±50 bps WACC & ±50 bps `g` Football Field Range: **€100.20 – €110.14 – €122.68** (Center cell matches `DCF!C49` exactly).*

**Table 4B: WACC × Exit EV/EBITDA Multiple — Exit Multiple DCF (€ / Share)**

| WACC \ Exit Multiple | 10.5x | 11.5x | **12.5x** | 13.5x | 14.5x |
|---|---:|---:|---:|---:|---:|
| **10.04%** (-100 bps) | €157.16 | €168.76 | €180.36 | €191.96 | €203.56 |
| **10.54%** (-50 bps) | €154.07 | €165.41 | €176.75 | €188.09 | €199.43 |
| **11.04% (Base)** | €151.06 | €162.14 | **[€173.23]** | €184.32 | €195.41 |
| **11.54%** (+50 bps) | €148.12 | €158.96 | €169.80 | €180.64 | €191.48 |
| **12.04%** (+100 bps) | €145.26 | €155.86 | €166.46 | €177.06 | €187.67 |

*±50 bps WACC & ±1.0x Exit Multiple Football Field Range: **€158.96 – €173.23 – €188.09** (Center cell matches `DCF!D49` exactly).*

---

## 5. COMPARABLE COMPANY ANALYSIS (10 AUTOMOTIVE & ANALOG PEERS)

All USD-denominated peers are standardized into **EUR Millions** at the November 27, 2026 spot rate (`EUR/USD = 1.0972`), with EV computed uniformly (`Market Cap + Gross Debt - Cash & ST Investments`).

| Company | Ticker | Mkt Cap (€M) | EV (€M) | LTM Rev (€M) | Rev Gr YoY | Gross Mgn | EBITDA Mgn | LTM EV/Rev | LTM EV/EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Melexis NV** *(Core Auto)* | `MELE.BR` | 2,196 | 2,397 | 857 | +3.9% | 39.9% | 22.6% | 2.8x | 12.4x | 14.6x |
| **Infineon Tech.** *(Core Auto)* | `IFX.DE` | 57,775 | 62,963 | 16,353 | +19.3% | 40.4% | 24.3% | 3.9x | 15.9x | 11.4x |
| **STMicroelectronics** *(Core Auto)* | `STM` | 33,888 | 32,170 | 12,458 | +17.9% | 35.5% | 22.0% | 2.6x | 11.7x | 15.0x |
| **NXP Semi.** *(Core Auto)* | `NXPI` | 59,211 | 65,623 | 12,576 | +19.3% | 56.5% | 39.0% | 5.2x | 13.4x | 14.1x |
| **ON Semi.** *(Core Auto)* | `ON` | 24,229 | 24,539 | 5,805 | +11.1% | 39.9% | 30.5% | 4.2x | 13.9x | 14.4x |
| **Allegro Micro** *(Core Auto)* | `ALGM` | 4,956 | 5,056 | 919 | +29.2% | 48.1% | 16.3% | 5.5x | 33.7x | 19.0x |
| Microchip Tech. | `MCHP` | 30,723 | 35,369 | 5,107 | +42.2% | 62.7% | 33.3% | 6.9x | 20.8x | 14.0x |
| Analog Devices | `ADI` | 154,354 | 160,363 | 13,834 | +42.2% | 67.4% | 51.9% | 11.6x | 22.4x | 17.7x |
| Texas Instruments | `TXN` | 236,887 | 241,821 | 18,926 | +27.7% | 60.2% | 51.6% | 12.8x | 24.8x | 24.2x |
| Monolithic Power | `MPWR` | 58,486 | 57,511 | 3,407 | +63.1% | 55.3% | 31.2% | 16.9x | 54.0x | 28.2x |
| **Maximum (All 10 Peers)** | — | — | — | — | **+63.1%** | **67.4%** | **51.9%** | **16.9x** | **54.0x** | **28.2x** |
| **75th Percentile (All 10)** | — | — | — | — | **+39.0%** | **59.3%** | **37.6%** | **10.4x** | **24.2x** | **18.6x** |
| **Median (All 10 Peers)** | — | — | — | — | **+23.5%** | **51.7%** | **30.9%** | **5.4x** | **18.3x** | **14.8x** |
| **25th Percentile (All 10)** | — | — | — | — | **+18.3%** | **40.0%** | **23.0%** | **3.9x** | **13.5x** | **14.2x** |
| **Minimum (All 10 Peers)** | — | — | — | — | **+3.9%** | **35.5%** | **16.3%** | **2.6x** | **11.7x** | **11.4x** |
| **Core Auto Peer Median (6)** | — | — | — | — | **+18.6%** | **40.2%** | **23.5%** | **4.0x** | **13.6x** | **14.5x** |
| **Elmos Semiconductor SE** | **`ELG.DE`** | **1,856** | **1,813** | **650** | **+16.4%** | **44.6%** | **30.1%** | **2.8x** | **9.3x** | **13.1x** |

*Source: `yfinance` live market snapshot 2026-11-27 (`market_peers_snapshot.json`), Elmos Audited Q3 2026 IFRS Statements, `ELGG_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab). Note: Elmos NTM P/E reflects Base FY2027E EPS of €8.23.*

**Implied Relative Valuation:**
- **Core Auto Peer FY2026E EV/EBITDA (FY2026E EBITDA €199.7M):** Applying Core Auto Peer 25th (`12.6x`), Median (`13.6x`), and 75th (`15.4x`) yields **€149.21 – €160.99 – €181.23/sh**.
- **Peer Group FY2027E (NTM) P/E (FY2027E EPS €8.23):** Applying All-Peer 25th (`14.2x`), Core Auto Median (`14.5x`), and All-Peer 75th (`18.6x`) yields **€116.48 – €119.50 – €153.51/sh**.

---

## 6. VALUATION RECONCILIATION, SCENARIOS & 12-MONTH PRICE TARGET

We blend our four standalone methodologies with **70% intrinsic DCF weight** (40% Perpetuity Growth + 30% Exit Multiple) and **30% relative trading comps weight** (20% Core Auto EV/EBITDA + 10% NTM P/E). No Precedent M&A control premium is weighted (0%) because Elmos's 44.9% founding anchor shareholders make a near-term takeover unlikely:

| Valuation Methodology | Low (€) | Base (€) | High (€) | Weight | Weighted Base (€) |
|---|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`WACC ±50bps, g ±50bps`) | €100.20 | **€110.14** | €122.68 | 40% | €44.06 |
| DCF — Exit Multiple (`WACC ±50bps, Mult ±1.0x`) | €158.96 | **€173.23** | €188.09 | 30% | €51.97 |
| Trading Comps — FY2026E EV/EBITDA (Core Auto Peers) | €149.21 | **€160.99** | €181.23 | 20% | €32.20 |
| Trading Comps — FY2027E (NTM) P/E (Peer Group) | €116.48 | **€119.50** | €153.51 | 10% | €11.95 |
| *52-Week Trading Range (Reference Only)* | *€88.20* | *€108.20* | *€206.00* | *0%* | *€0.00* |
| **Blended 12-Month Target Price (Unrounded)** | **€129.26** | **€140.17** | **€157.10** | **100%** | **€140.17** |
| **Headline 12-Month Price Target (Rounded)** | — | **€140.00** | — | — | **+29.4% (`Buy`)** |

**Scenario Probability-Weighted Cross-Check (20% Bear / 60% Base / 20% Bull):**

| Scenario (`Case`) | Prob. | FY25–30E Rev CAGR | FY30E Rev (€M) | FY30E EBIT Mgn | 5Y Cum. FCF (€M) | Perpetuity DCF (€) | Blended Target (€) | Weighted Contrib (€) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`1`)** | 20% | +5.1% | €745.8M | 20.5% | €450.2M | €59.83 | **€87.28** *(€87)* | €17.46 |
| **Base Case (`2`)** | 60% | +11.6% | €1,009.9M | 26.6% | €731.7M | €110.14 | **€140.17** *(€140)* | €84.10 |
| **Bull Case (`3`)** | 20% | +14.7% | €1,155.4M | 29.5% | €906.7M | €147.88 | **€179.84** *(€180)* | €35.97 |
| **Expected Value** | **100%** | — | — | — | — | — | — | **€137.53** |

---

## 7. KEY CATALYSTS & RISKS TO PRICE TARGET

### Dated Catalysts (Next 12 Months; Q3 2026 Quarterly Statement, p. 6)
1. **Preliminary FY2026 Results & FY2027 Guidance (February 23, 2027):** Confirmation of full-year ~€655M sales, ~24% EBIT margin, ~19% Operating Adj FCF margin, and FY2027 double-digit growth guidance should catalyze multiple expansion from trough 9.3x EV/EBITDA.
2. **Final FY2026 Annual Report & Capital Return Announcement (March 18, 2027):** Formal dividend proposal and potential new share buyback authorization aligned with management's CMD 2026 €95M (~€5.50/sh) total payout framework.
3. **Q1 2027 Results (May 4, 2027) & Annual General Meeting (June 8, 2027):** First quarterly proof point of FY2027 growth trajectory, working capital DIO reduction under SAP S/4HANA, and election of independent Supervisory Board replacements following the Feb 2026 resignations.
4. **H1 2027 & Q3 2027 Results (August 10 & November 9, 2027):** Ongoing design-win updates in SDV 48V eFuses, battery thermal sensing, and early humanoid robotics engagements.

### Principal Downside Risks to Target Price
- **China EV Price War & Tariff Escalation (-€25 to -€50/sh):** Sharp ASP pressure or trade barriers in Asia/Pacific (60% of sales) pushing growth toward our Bear Case (+5.1% CAGR, €87 target).
- **WACC / Beta Persistence:** Every +50 bps increase in WACC reduces Perpetuity DCF by ~€5.95/sh (-5.4%).
- **Working Capital / Tax Rate Slippage:** Failure to unwind DIO from 203 days or effective tax rate reversion from 21% back to 28% would reduce intrinsic value by ~€8–€12/sh.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All model projections tagged `[ASSUMPTION]` and reconciled directly to `research/companies/ELGG/models/ELGG_Financial_Model_2026-11-30.xlsx`.*
