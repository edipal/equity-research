**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Broadcom Inc. (`AVGO`)

- **Date:** November 28, 2026 | **Exchange / Ticker:** NASDAQ: `AVGO` (USD)
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Rating:** **`HOLD`** *(Standardized Scale: Buy `>= +15.0%`, Hold `-10.0%` to `+15.0%`, Sell `<= -10.0%`)*
- **Current Share Price:** `$312.34` (NASDAQ close, November 27, 2026)
- **12-Month Target Price:** **`$333.00`** (`+6.6%` price upside; **`+7.4%` expected total return** incl. `0.83%` dividend yield)
- **Scenario Range (Blended):** Bear **`$219.47`** (`-29.7%`) | Base **`$333.00`** (`+6.6%`) | Bull **`$415.07`** (`+32.9%`)
- **Primary Model File:** [`AVGO_Financial_Model_2026-11-28.xlsx`](../models/AVGO_Financial_Model_2026-11-28.xlsx) *(recalculated via LibreOffice, `0` formula errors, `validate_dcf.py`: `PASS`)*

---

## 1. Executive Valuation Conclusion

We initiate coverage on **Broadcom Inc. (`AVGO`)** with a **`HOLD`** rating and a **12-month target price of `$333.00`**, representing `+6.6%` price upside and `+7.4%` total return (including the `$2.60/share` annualized dividend, `0.83%` yield) from the November 27, 2026 closing price of `$312.34`.

Broadcom is unquestionably one of the highest-quality infrastructure franchises in global technology — combining a commanding `~70%–80%` co-design share in custom AI accelerators (`XPUs`), a near-monopoly in merchant high-radix AI Ethernet switching (`Tomahawk`/`Jericho`), and an `80%+` operating-margin recurring software anchor in VMware Cloud Foundation (`VCF`). Its `$179.2 billion` Remaining Performance Obligations (`RPO`) and `$126.8 billion` unconditional supply commitments as of Q3 FY2026 provide exceptional near-term revenue visibility toward `$105.9B` in FY2026E and `$165.9B` in FY2027E `[ASSUMPTION]`.

However, even after pulling back `37%` from its June 2026 intraday high of `$495.00` (including the `12.2%` November 20, 2026 drop following supply-chain reports that Google trimmed 2027 TPU 8i orders by `~20%` in favor of MediaTek), our disciplined fundamental valuation shows **balanced risk/reward at `$312.34`**:
1. **Intrinsic Perpetuity DCF (`$312.64/sh`, `+0.1%`, `50%` weight):** Under an elevated `4.94%` 10-year U.S. Treasury yield (`10.56%` WACC), strictly treating Broadcom's `$8.5B+` Stock-Based Compensation (`SBC`) as a real economic expense (never added back to UFCF) and incorporating HBM-driven gross-margin dilution (`75.5% → 70.5%` cash GM), our 5-year Base Case DCF values `AVGO` right at its current market price.
2. **Relative Trading Comparables (`$367.66/sh` EV/EBITDA, `30%` weight; `$332.06/sh` Forward P/E, `20%` weight):** Applying our 7-peer median multiples (`18.8x` EV/EBITDA and `18.6x` Forward P/E as of November 27, 2026) to Broadcom's FY2027E GAAP EBITDA (`$98.2B`) and Non-GAAP EPS (`$17.82`) yields modest valuation support (`+6%` to `+18%` upside).
3. **Asymmetric Risk Overhangs Ahead of December 9, 2026 Q4 Earnings:** Rising customer concentration (`top 5 end customers ~50%` of 9M FY2026 revenue), Google TPU dual-sourcing risk, and `$72.5B+` in cumulative off-balance-sheet AI XPV / SPV lease backstop & residual value support agreements (`$29B` Q3 10-Q + `$43.5B` Oct 26 8-K, plus `$42B` undrawn convertible note commitment) warrant valuation discipline. **We view pullbacks toward `$265–$280/share` (`~19%–26%` upside to our `$333` target) as a compelling `BUY` entry zone.**

---

## 2. Discounted Cash Flow (DCF) Valuation

### 2.1 WACC Build (`WACC` Tab — Gross-Capitalization Basis `E + D + P`)

| Component | Value | Methodology & Primary Source |
|---|---|---|
| **Risk-Free Rate (`Rf`)** | `4.94%` | 10-Year U.S. Treasury Yield, Nov 27, 2026 (FRED / Trading Economics) |
| **Levered Equity Beta (`β`)** | `1.30` | Blume-adjusted forward beta: `0.67 × 1.45` (5Y raw beta, S&P Global Nov 2026) `+ 0.33 × 1.00` `[ASSUMPTION]` |
| **Equity Risk Premium (`ERP`)** | `4.50%` | Institutional US implied ERP in ~5% rate regime (Damodaran implied ERP) `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **`10.79%`** | `= 4.94% + 1.30 × 4.50%` |
| **Pre-Tax Cost of Debt (`Kd`)** | `5.65%` | `4.94%` 10Y UST `+ 71 bps` A-/A3 10Y IG spread (Fitch `A-` Positive Oct 27, 2026) |
| **Marginal / Cash Tax Rate (`t`)** | `17.50%` | Normalized blended U.S./foreign rate above Pillar Two 15% floor `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **`4.66%`** | `= 5.65% × (1 - 17.50%)` |
| **Market Value of Equity (`E`)** | `$1,542,647M` | `$312.34 × 4,939.0M` TSM fully diluted shares (`4,774M` basic + `165M` unvested RSUs) |
| **Total Gross Debt (`D`)** | `$59,419M` | Q3 FY2026 Form 10-Q carrying debt (`$2,252M` ST + `$57,167M` LT; principal `$61,079M`) |
| **Preferred Stock (`P`)** | `$0M` | Zero preferred stock outstanding (`Kp = 0.00%`) |
| **Gross-Cap Weights (`E / D / P`)** | `96.29% / 3.71% / 0.00%` | Strictly gross capitalization (`E+D+P = $1,602,066M`; cash in equity bridge) |
| **Weighted Average Cost of Capital** | **`10.56%`** | `= 96.29% × 10.79% + 3.71% × 4.66%` *(cf. S&P Global WACC `12.26%` using raw 1.51 beta)* |

### 2.2 Explicit 5-Year Unlevered FCF Projections (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)

Because Broadcom's FY2026 fiscal year ended November 1, 2026 (with Q4 results scheduled December 9, 2026), our explicit DCF projection window captures the five future fiscal years **`FY2027E–FY2031E`**, anchored on FY2026E revenue of `$105,889M` (9M actuals `$71,089M` + Q4 guidance `$34,800M`). Crucially, **SBC (`$9.1B` FY27E rising to `$12.5B` FY31E) remains fully expensed in GAAP EBIT and is NOT added back to UFCF**, while VMware acquisition intangible amortization tapers cleanly from `$6.8B` (FY27E) to `$1.8B` (FY31E) as the `$26.3B` net intangible balance runs off.

| Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|
| Consolidated Net Revenue | `$165,879` | `$213,321` | `$242,462` | `$262,587` | `$277,756` |
| *YoY Revenue Growth (%)* | *+56.7%* | *+28.6%* | *+13.7%* | *+8.3%* | *+5.8%* |
| GAAP EBIT *(SBC Expensed)* | `$90,115` | `$118,081` | `$136,428` | `$149,336` | `$159,168` |
| *GAAP EBIT Margin (%)* | *54.3%* | *55.4%* | *56.3%* | *56.9%* | *57.3%* |
| Less: Cash Taxes on EBIT (`17.5%`) | `($15,770)` | `($20,664)` | `($23,875)` | `($26,134)` | `($27,854)` |
| **NOPAT** | **`$74,345`** | **`$97,417`** | **`$112,553`** | **`$123,202`** | **`$131,314`** |
| Plus: D&A *(Depr. + Intang. Amort.; Excl. SBC)* | `$8,127` | `$7,213` | `$6,182` | `$5,295` | `$4,578` |
| Less: Capital Expenditures | `($3,318)` | `($4,053)` | `($4,364)` | `($4,727)` | `($5,000)` |
| Less: Change in Net Working Capital (`ΔNWC`) | `($4,199)` | `($3,321)` | `($1,748)` | `($1,208)` | `($910)` |
| **Unlevered Free Cash Flow (UFCF)** | **`$74,955`** | **`$97,256`** | **`$112,622`** | **`$122,562`** | **`$129,982`** |
| *Mid-Year Discount Period (`t - 0.5`)* | *0.5* | *1.5* | *2.5* | *3.5* | *4.5* |
| **PV of Unlevered FCF (at `10.56%` WACC)** | **`$71,284`** | **`$83,654`** | **`$87,604`** | **`$86,225`** | **`$82,765`** |

### 2.3 Terminal Value, Complete Equity Bridge & Diagnostic Cross-Checks

- **Primary Method — Perpetuity Growth (`g = 3.25%` `[ASSUMPTION]`, strictly `<= 3.5%` GDP ceiling and `< WACC`):**
  - Sum of PV of Explicit UFCFs (`FY2027E–FY2031E`): **`$411,532M`**
  - Undiscounted Perpetuity TV (`$129,982M × 1.0325 / (10.56% - 3.25%)`): `$1,834,365M`
  - PV of Terminal Value (consistent mid-year perpetuity discounting at `1 / (1 + 10.56%)^4.5`): **`$1,168,037M`**
  - **Implied Enterprise Value (`EV`):** **`$1,579,569M`**
  - Less: Total Gross Debt (`-$59,419M`, Q3 FY26 10-Q; ASC 842 operating leases excluded since lease rent is expensed in EBIT) | Less: Preferred (`$0`) | Less: NCI (`$0`) | Plus: Cash & Equivalents (`+$23,975M`) | Plus: Equity Investments (`$0`)
  - **Implied Equity Value:** **`$1,544,125M`** ÷ **`4,939.0M`** TSM Fully Diluted Shares = **`$312.64 / share`** (`+0.1%` vs. `$312.34`).
- **TV `%` of EV Diagnostic Disclosure:** PV of Terminal Value represents **`73.9%` of EV** — modestly above the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` informational warning). We intentionally **do not** tune WACC or `g` to force TV/EV below `70%`; rather, `73.9%` is the natural mathematical consequence of Broadcom's multi-year AI XPU ramp pushing Year 5 UFCF (`$130.0B`) to `1.73x` Year 1 UFCF (`$75.0B`). The Perpetuity TV implies an end-of-year equivalent exit multiple of just **`11.8x` FY2031E GAAP EBITDA** (`16.1x` FY2027E EBITDA) — a conservative terminal multiple well below current peer medians.
- **Cross-Check — Exit Multiple Method (`17.5x` FY2031E GAAP EBITDA, strictly end-of-year `(1 + WACC)^5.0` discounting):**
  - Undiscounted Exit TV (`$163,746M × 17.5x`): `$2,865,552M` → PV at `(1.1056)^5.0`: `$1,734,474M` → Implied EV: `$2,146,006M` → Implied Equity Value: `$2,110,562M` → **`$427.32 / share`** (`+36.8%` upside).

### 2.4 DCF 5×5 Live Sensitivity Table (`WACC × Terminal Growth g`, Implied Share Price `$`)

| WACC \ Terminal `g` | `2.25%` | `2.75%` | **`3.25%` (Base)** | `3.75%` | `4.25%` |
|---|---:|---:|---:|---:|---:|
| **`9.56%`** (`-100 bps`) | `$322.09` | `$341.28` | `$363.50` | `$389.55` | `$420.51` |
| **`10.06%`** (`-50 bps`) | `$300.85` | `$317.32` | `$336.20` | `$358.08` | `$383.71` |
| **`10.56%` (Base)** | `$282.17` | `$296.43` | **`$312.64`** | `$331.23` | `$352.76` |
| **`11.06%`** (`+50 bps`) | `$265.62` | `$278.06` | `$292.10` | `$308.05` | `$326.35` |
| **`11.56%`** (`+100 bps`) | `$250.86` | `$261.79` | `$274.03` | `$287.85` | `$303.55` |

*DCF Core Range (`±50 bps` WACC / `±50 bps` g): **`$278.06 – $312.64 – $358.08`**.*

---

## 3. Comparable Company Analysis (`Comparable Companies` Tab)

We benchmark Broadcom against **7 liquid U.S.-listed semiconductor, AI networking, and enterprise infrastructure software peers** (`NVDA`, `AMD`, `MRVL`, `QCOM`, `ANET`, `CSCO`, `ORCL`; market data as of November 27, 2026 via S&P Global Market Intelligence / StockAnalysis):

| Company | Ticker | Price | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | LTM EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E | 3Y Rev CAGR |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| NVIDIA Corp. | `NVDA` | `$150.49` | `$3,630,000` | `$3,570,420` | `$361,810` | `67.2%` | `9.9x` | `14.7x` | `10.4x` | `62.3%` |
| AMD | `AMD` | `$424.54` | `$703,170` | `$696,600` | `$45,440` | `24.5%` | `15.3x` | `62.5x` | `28.2x` | `57.1%` |
| Marvell Tech. | `MRVL` | `$130.93` | `$114,950` | `$116,310` | `$9,450` | `30.2%` | `12.3x` | `40.8x` | `23.2x` | `57.0%` |
| Qualcomm | `QCOM` | `$179.27` | `$191,820` | `$200,130` | `$43,120` | `24.6%` | `4.6x` | `18.8x` | `18.6x` | `13.2%` |
| Arista Networks | `ANET` | `$174.73` | `$220,750` | `$206,390` | `$11,890` | `44.6%` | `17.4x` | `38.9x` | `30.9x` | `28.0%` |
| Cisco Systems | `CSCO` | `$96.80` | `$371,380` | `$386,990` | `$66,960` | `30.9%` | `5.8x` | `18.7x` | `16.9x` | `11.1%` |
| Oracle Corp. | `ORCL` | `$107.13` | `$334,000` | `$466,060` | `$71,780` | `48.0%` | `6.5x` | `13.5x` | `12.6x` | `39.8%` |
| **Maximum** | | | `$3,630,000` | `$3,570,420` | `$361,810` | `67.2%` | `17.4x` | `62.5x` | `30.9x` | `62.3%` |
| **75th Percentile** | | | `$537,275` | `$581,330` | `$69,370` | `46.3%` | `13.8x` | `39.9x` | `25.7x` | `57.0%` |
| **Peer Median** | | | **`$334,000`** | **`$386,990`** | **`$45,440`** | **`30.9%`** | **`9.9x`** | **`18.8x`** | **`18.6x`** | **`39.8%`** |
| **25th Percentile** | | | `$206,285` | `$203,260` | `$27,505` | `27.4%` | `6.1x` | `16.7x` | `14.7x` | `20.6%` |
| **Minimum** | | | `$114,950` | `$116,310` | `$9,450` | `24.5%` | `4.6x` | `13.5x` | `10.4x` | `11.1%` |
| **Broadcom (LTM Q3)** | **`AVGO`** | **`$312.34`** | **`$1,542,647`** | **`$1,578,091`** | **`$89,104`** | **`57.7%`** | **`17.7x`** | **`30.7x`** | **`17.5x`** | **`31.8%`** |

*Note: Broadcom's `17.5x` Forward P/E uses our FY2027E Non-GAAP Diluted EPS of `$17.82` (consistent with S&P Global's `17.97x` Street Forward P/E); on FY2027E GAAP EBITDA (`$98.2B`), Broadcom trades at `16.1x` EV/NTM EBITDA vs. the peer LTM median of `18.8x`.*

- **EV / FY2027E GAAP EBITDA (`$98,242M`):** Applying Peer 25th (`16.7x`) → **`$324.72`**; Peer Median (`18.8x`) → **`$367.66`**; Disciplined Premium Cap (`22.0x`, avoiding distortion from `39.9x` LTM 75th outliers `AMD`/`MRVL`/`ANET`) → **`$430.43`**.
- **Forward P/E on FY2027E Non-GAAP EPS (`$17.82`):** Applying Peer 25th (`14.8x`) → **`$262.81`**; Peer Median (`18.6x`) → **`$332.06`**; Peer 75th (`25.7x`) → **`$457.72`**.
- **Precedent M&A Transactions:** Assigned **`0%` weight** because Broadcom (`$1.49T` market cap) is not an acquisition target; M&A control premiums are inapplicable to standalone valuation.

---

## 4. Blended Target Price, Scenario Cross-Check & Catalysts

| Valuation Methodology | Low | Base | High | Weight | Weighted Base | Implied Upside |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`10.56%` WACC, `3.25%` g)** | `$278.06` | `$312.64` | `$358.08` | `50%` | `$156.32` | `+0.1%` |
| **Trading Comps — EV / FY2027E GAAP EBITDA (`18.8x` Med)** | `$324.72` | `$367.66` | `$430.43` | `30%` | `$110.30` | `+17.7%` |
| **Trading Comps — Forward P/E (`18.6x` Med, Non-GAAP)** | `$262.81` | `$332.06` | `$457.72` | `20%` | `$66.41` | `+6.3%` |
| *DCF — Exit Multiple (`17.5x` FY31E EBITDA, Cross-Check)* | *`$379.29`* | *`$427.32`* | *`$477.40`* | *`0%`* | *`$0.00`* | *`+36.8%`* |
| *52-Week Trading Range (Reference Only)* | *`$278.00`* | *`$312.34`* | *`$495.00`* | *`0%`* | *`$0.00`* | *`0.0%`* |
| **Blended 12-Month Target Price** | **`$289.01`** | **`$333.03`** | **`$399.71`** | **`100%`** | **`$333.03 → $333.00`** | **`+6.6%` (`+7.4%` TR)** |

### Probability-Weighted Scenario Cross-Check
- **Bear Case (`25%` probability, `Case = 1`):** FY26E–FY31E Revenue CAGR `8.6%`, FY31E EBIT Margin `52.2%`, Perpetuity DCF `$158.00`, Blended Target **`$219.47`** (`-29.7%`) → Weighted Contribution `$54.87`.
- **Base Case (`50%` probability, `Case = 2`):** FY26E–FY31E Revenue CAGR `21.3%`, FY31E EBIT Margin `57.3%`, Perpetuity DCF `$312.64`, Blended Target **`$333.00`** (`+6.6%`) → Weighted Contribution `$166.50`.
- **Bull Case (`25%` probability, `Case = 3`):** FY26E–FY31E Revenue CAGR `27.7%`, FY31E EBIT Margin `60.5%`, Perpetuity DCF `$433.08`, Blended Target **`$415.07`** (`+32.9%`) → Weighted Contribution `$103.77`.
- **Probability-Weighted Expected Value:** **`$325.14`** (`+4.1%` upside; aligns closely with our `$333.00` target and reinforces our **`HOLD`** rating).

### Key 12-Month Catalysts & Risks to Rating
1. **December 9, 2026 — Q4 & FY2026 Earnings Release:** Crucial test of management's `$34.8B` Q4 revenue / `$21.7B` AI semiconductor guidance, FY2027 AI commentary, direct response to the Nov 20 Google TPU 8i / MediaTek order-cut report, and disclosure around the Oct 26 `$43.5B` SPV residual value support agreement.
2. **H1 2027 — OpenAI (1.3 GW) & Anthropic (3.5 GW) Multi-GW Ramps:** Execution milestones validating FY2027E `$112.3B` AI semiconductor forecast and `$52.7B` purchase commitments.
3. **FY2027 Gross Margin Trajectory & AI Ethernet `Tomahawk 6` (102.4T) Ramp:** Whether networking attach rates offset HBM pass-through margin dilution (`73% → 70.5%` cash GM).
4. **Macro Rates & AI Credit Sentiment:** A 50 bps decline in 10Y Treasury yields (`4.94% → 4.44%`) lifts Perpetuity DCF fair value by `+$24/share` (`$312.64 → $336.20`); conversely, widening AI lab credit stress could force a deeper valuation discount on Broadcom's off-balance-sheet backstops.
