# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: LOWE'S COMPANIES, INC. (NYSE: LOW)

**Date:** November 30, 2026 (Market Data as of November 27, 2026 Official Close)  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Linked Financial Model:** `research/companies/LOW/models/LOW_Financial_Model_2026-11-30.xlsx` (1,243 live formulas; 0 errors; LibreOffice recalculated)

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage of **Lowe's Companies, Inc. (`NYSE: LOW`)** with a **HOLD** rating and a **12-Month Price Target of `$255.00`** (blended raw value **`$254.87`**), implying **`+7.8%` price upside** from the November 27, 2026 official NYSE closing price of **`$236.46`** (and **`~+10.0%` expected total return** inclusive of Lowe's **`~2.1%`** forward dividend yield). On our standardized institutional rating scale (`BUY >= +15.0%`, `HOLD -10.0% to +15.0%`, `SELL <= -10.0%`), Lowe's risk/reward is evenly balanced: valuation sits at a compelling **`4.2x` EV/EBITDA discount** to Home Depot (`12.8x` vs. `17.0x`), yet elevated **`4.94%` 10-Year U.S. Treasury yields**, near-term FBM/ADG integration and margin dilution, non-recurring FY2026 IEEPA tariff refunds (`$331M` in 9M FY26), and a temporary share-repurchase pause cap near-term re-rating upside until housing turnover improves and leverage approaches management's `2.75x` Lease-Adjusted Debt/EBITDAR target in H2 FY2027E.

| Headline Valuation Metric | Value | Source / Basis |
|---|---:|---|
| **Investment Rating** | **HOLD** | Standardized Scale: `BUY >= +15%` \| `HOLD -10% to +15%` \| `SELL <= -10%` |
| **Current Share Price** | **`$236.46`** | Official NYSE close, November 27, 2026 (`yfinance`) |
| **12-Month Price Target (Rounded)** | **`$255.00`** | Blended raw `$254.87` (60% Intrinsic DCF / 40% Relative Trading Comps) |
| **Implied 12M Price Return** | **`+7.8%`** | Plus `~2.1%` forward dividend yield (`$4.96`–`$5.19` DPS) = `~+10.0%` total return |
| **52-Week Trading Range** | **`$177.33 – $288.04`** | Yahoo Finance (Nov 27, 2025 – Nov 27, 2026) |
| **Fully Diluted Shares (TSM)** | **`562.47M`** | `561.05M` basic (Q3 10-Q) + `0.92M` RSUs/PSUs + `0.50M` ITM option TSM dilution |
| **Diluted Market Capitalization** | **`$133,002M`** (`$133.0B`) | `$236.46 × 562.47M` diluted shares |
| **Total Gross Financial Debt** | **`$37,548M`** | Q3 FY26 10-Q (`$3,070M` current + `$34,478M` LT); **excludes `$4,467M` ASC 842 leases** |
| **Less: Cash & Short-Term Investments** | **`$3,735M`** | Q3 FY26 10-Q (`$3,428M` Cash + `$307M` ST Inv; excludes `$138M` restricted LT collateral) |
| **Net Financial Debt** | **`$33,813M`** (`$33.8B`) | `$37,548M - $3,735M` (Preferred `$0M`; NCI `$0M`) |
| **Current Enterprise Value (EV)** | **`$166,815M`** (`$166.8B`) | Market Cap + Gross Financial Debt - Cash & ST Investments |
| **Current Multiples (LTM Q3 FY26A)** | **`1.81x` Rev \| `12.8x` EBITDA \| `19.8x` P/E** | LTM Rev `$92,375M`, GAAP EBITDA `$12,985M`, GAAP Diluted EPS `$11.92` |
| **Forward Multiples (FY26E / FY27E)** | **`12.9x / 12.4x` EBITDA \| `20.2x / 18.3x` P/E** | Base Case FY26E GAAP EPS `$11.72` (Adj. `$12.25`); FY27E GAAP EPS `$12.89` (Adj. `$13.34`) |

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We compute Lowe's discount rate on a **gross-capitalization basis (`E + D + P`)** per institutional DCF standards, explicitly excluding ASC 842 operating lease liabilities (`$4,467M`) because operating lease rent is already fully expensed inside GAAP EBIT and Unlevered Free Cash Flow (`WACC` tab):

| WACC Component | Value | Methodology & Primary Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury closing yield (`^TNX` = `4.936%` on 2026-11-27) |
| Equity Risk Premium (`ERP`) | **4.50%** | Implied U.S. equity risk premium (Damodaran / Kroll benchmark) `[ASSUMPTION]` |
| Levered Equity Beta (`β`) | **0.90** | Raw 5Y monthly beta `0.81` (`yfinance`); Blume-adjusted `0.87` → conservatively `0.90` reflecting `~2.9x` Gross Debt/EBITDA `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **8.99%** | `4.94% + (0.90 × 4.50%)` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.69%** | `Rf 4.94% + 75 bps` 10Y `BBB+ / Baa1` Stable spread (Q3 FY26 10-Q credit ratings) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | **24.50%** | Anchored to FY2026E effective tax rate guidance (`24.5%`; FY23–25 actual `23.9%–24.1%`) |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **4.30%** | `5.69% × (1 - 24.50%)` |
| Equity Weight (`E / (E + D + P)`) | **77.98%** | `$133,002M / $170,550M` gross capitalization |
| Gross Debt Weight (`D / (E + D + P)`) | **22.02%** | `$37,548M / $170,550M` gross capitalization |
| Preferred Weight (`P / (E + D + P)`) | **0.00%** | Zero preferred stock issued or outstanding (Q3 FY26 10-Q) |
| **Weighted Average Cost of Capital (WACC)** | **7.96%** | `(77.98% × 8.99%) + (22.02% × 4.30%)` (Weight Sum `= 100.00%`) |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Operating Forecast & Unlevered Free Cash Flow (FY2026E–FY2030E) `[ASSUMPTION]`

All explicit cash flows flow via live cross-sheet links from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), keeping **Stock-Based Compensation (`$268M–$287M/yr`) strictly expensed in GAAP EBIT and UFCF** (never added back). Both explicit annual UFCFs (`t = 1.0, 2.0, 3.0, 4.0, 5.0`) and Terminal Values (`t = 5.0`) are discounted using **strict end-of-year (EOY) discounting** at `WACC = 7.96%`:

| DCF Line Item ($M, except per share) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5-Year Total |
|---|---:|---:|---:|---:|---:|---:|
| **Consolidated Net Sales** | **$92,542** | **$95,239** | **$99,008** | **$102,755** | **$106,198** | **$495,742** |
| *YoY Revenue Growth (%)* | *+7.3%* | *+2.9%* | *+4.0%* | *+3.8%* | *+3.4%* | *4.2% CAGR* |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$10,282** | **$10,852** | **$11,760** | **$12,557** | **$13,281** | **$58,732** |
| *GAAP EBIT Margin (%)* | *11.1%* | *11.4%* | *11.9%* | *12.2%* | *12.5%* | *11.8% Avg* |
| Less: Cash Taxes on EBIT (`24.5%`) | (2,519) | (2,659) | (2,881) | (3,077) | (3,254) | (14,390) |
| **NOPAT** | **$7,763** | **$8,193** | **$8,879** | **$9,481** | **$10,027** | **$44,342** |
| Plus: Total D&A (CF Basis, incl. COGS Depr.) | 2,637 | 2,634 | 2,695 | 2,754 | 2,797 | 13,517 |
| Less: Capital Expenditures (`2.6% → 2.4%` of sales) | (2,406) | (2,429) | (2,475) | (2,518) | (2,549) | (12,376) |
| Plus/(Less): Net Working Capital Cash Flow | 211 | 185 | 175 | 97 | 210 | 878 |
| **Unlevered Free Cash Flow (UFCF)** | **$8,205** | **$8,583** | **$9,274** | **$9,814** | **$10,485** | **$46,361** |
| *UFCF Margin (%)* | *8.9%* | *9.0%* | *9.4%* | *9.6%* | *9.9%* | *9.4% Avg* |
| Memo: GAAP EBITDA (`EBIT + Total CF D&A`) | $12,919 | $13,486 | $14,455 | $15,311 | $16,078 | $72,249 |
| EOY Discount Period (`t`) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | EOY |
| Discount Factor (`1 / (1 + 7.96%)^t`) | 0.926 | 0.858 | 0.795 | 0.736 | 0.682 | — |
| **Present Value of Explicit UFCF** | **$7,600** | **$7,364** | **$7,371** | **$7,225** | **$7,151** | **$36,711** |

*Source: Internal Base Case 3-statement & DCF model (`DCF!C25:H38`, LibreOffice recalculated).*

### Terminal Value & Enterprise-to-Equity Bridge (EOY `t = 5.0`)

| Valuation Bridge Component ($M, except per share) | Perpetuity Growth (`g = 2.50%`) | Exit Multiple (`13.0x` FY30E EBITDA) |
|---|---:|---:|
| Sum of PV of Explicit UFCF (FY26E–FY30E) | `$36,711` | `$36,711` |
| Terminal Assumption (`g` / Exit EV/EBITDA) | `2.50%` | `13.0x` |
| Undiscounted Terminal Value (EOY Year 5) | `$196,967` | `$209,018` |
| Terminal Discount Period (`t`) | `5.0 Years` | `5.0 Years` |
| **Present Value of Terminal Value (PV of TV)** | **`$134,322`** | **`$142,541`** |
| **Implied Enterprise Value (EV)** | **`$171,033`** | **`$179,252`** |
| *Diagnostic: Terminal Value % of Implied EV* | *`78.5%`* | *`79.5%`* |
| *Cross-Check: Implied Exit Multiple / Implied `g`* | *`12.3x` FY30E EBITDA* | *`2.80%` Implied `g`* |
| Less: Total Gross Financial Debt (Excl. ASC 842 Leases) | `$(37,548)` | `$(37,548)` |
| Less: Preferred Stock & Non-Controlling Interest | `$0` | `$0` |
| Plus: Cash & Short-Term Investments (`$3,428M + $307M`) | `$3,735` | `$3,735` |
| **Implied Equity Value** | **`$137,220`** | **`$145,439`** |
| Fully Diluted Shares Outstanding (TSM) | `562.47M` | `562.47M` |
| **Implied Intrinsic Share Price** | **`$243.96`** | **`$258.57`** |
| **Implied Upside vs. Current Price (`$236.46`)** | **`+3.2%`** | **`+9.4%`** |

**Terminal Value Concentration Diagnostic Disclosure:** Terminal value represents **`78.5%`** of implied Enterprise Value under the Perpetuity Growth method (and `79.5%` under Exit Multiple), above the `50%–70%` mature-company diagnostic rule of thumb. Consistent with strict analytical integrity, **we do not artificially inflate WACC or cut terminal `g` to silence this diagnostic warning**. The elevated TV share is economically sound for a 5-year explicit horizon on a low-CapEx (`2.4%–2.6%`), durable duopoly compounder discounted at `7.96%` WACC (`WACC - g = 5.46%` spread), and is robustly cross-checked by the implied exit multiple of **`12.3x` FY30E EBITDA** — conservatively *below* Lowe's current `12.8x` LTM multiple and well below the `14.7x` 8-peer median.

### Live 5×5 DCF Sensitivity Tables (`DCF` Tab)

#### Table A: Implied Share Price (`$/sh`) — WACC × Terminal Perpetuity Growth (`g`)

| WACC \ Terminal Growth (`g`) | `2.00%` | `2.25%` | **`2.50%` (Base)** | `2.75%` | `3.00%` |
|---|---:|---:|---:|---:|---:|
| `6.96%` (-100 bps) | `$281.06` | `$296.33` | `$313.31` | `$332.30` | `$353.70` |
| `7.46%` (-50 bps) | `$249.28` | `$261.59` | `$275.13` | `$290.11` | `$306.78` |
| **`7.96%` (Base WACC)** | `$222.85` | `$232.94` | **`$243.96`** | `$256.04` | `$269.33` |
| `8.46%` (+50 bps) | `$200.51` | `$208.92` | `$218.03` | `$227.94` | `$238.76` |
| `8.96%` (+100 bps) | `$181.40` | `$188.48` | `$196.12` | `$204.37` | `$213.32` |

*Key Sensitivity Takeaway:* A `±50 bps` shift in WACC (`7.46%–8.46%`) combined with `±25 bps` in terminal growth (`2.25%–2.75%`) produces a disciplined core DCF Perpetuity range of **`$208.92 – $290.11`**. Notably, if the 10-Year Treasury yield compresses by `-100 bps` toward `~3.95%` (lowering WACC to `~7.0%`), Lowe's standalone Perpetuity DCF jumps above **`$313/sh` (`+32%` upside)** even before modeling any housing-recovery revenue acceleration!

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Lowe's against **8 public Home Improvement, Building Products, and Big-Box Retail peers** synchronized to official **November 27, 2026** closing prices (`yfinance`).

| Company | Ticker | Price (11/27) | Mkt Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | LTM EBITDA ($M) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | LTM P/E | Fwd P/E (NTM) |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| The Home Depot, Inc. | `HD` | `$362.15` | `$361,372` | `$421,375` | `$171,222` | `$24,769` | `14.5%` | `2.46x` | `17.0x` | `25.1x` | `23.0x` |
| Floor & Decor Holdings | `FND` | `$52.92` | `$5,516` | `$7,118` | `$4,747` | `$498` | `10.5%` | `1.50x` | `14.3x` | `23.8x` | `28.1x` |
| Tractor Supply Company | `TSCO` | `$40.01` | `$20,748` | `$27,269` | `$15,942` | `$1,905` | `12.0%` | `1.71x` | `14.3x` | `21.7x` | `19.4x` |
| Sherwin-Williams Co. | `SHW` | `$363.24` | `$87,754` | `$102,290` | `$24,912` | `$4,778` | `19.2%` | `4.11x` | `21.4x` | `33.2x` | `27.6x` |
| Williams-Sonoma, Inc. | `WSM` | `$212.86` | `$24,919` | `$25,470` | `$8,114` | `$1,686` | `20.8%` | `3.14x` | `15.1x` | `20.9x` | `20.4x` |
| Builders FirstSource | `BLDR` | `$61.93` | `$6,664` | `$11,890` | `$14,362` | `$894` | `6.2%` | `0.83x` | `13.3x` | `163.0x`* | `26.2x` |
| Walmart Inc. | `WMT` | `$133.13` | `$1,059,459` | `$1,127,179` | `$745,179` | `$48,684` | `6.5%` | `1.51x` | `23.2x` | `48.2x` | `41.2x` |
| Target Corporation | `TGT` | `$171.97` | `$77,858` | `$92,562` | `$109,502` | `$8,871` | `8.1%` | `0.85x` | `10.4x` | `16.0x` | `17.6x` |
| **Maximum** | — | — | — | — | — | — | **`20.8%`** | **`4.11x`** | **`23.2x`** | **`163.0x`** | **`41.2x`** |
| **75th Percentile** | — | — | — | — | — | — | **`15.6%`** | **`2.63x`** | **`18.1x`** | **`37.0x`** | **`27.7x`** |
| **Peer Median (8 Peers)** | — | — | — | — | — | — | **`11.2%`** | **`1.61x`** | **`14.7x`** | **`24.5x`** | **`24.6x`** |
| **25th Percentile** | — | — | — | — | — | — | **`7.7%`** | **`1.34x`** | **`14.1x`** | **`21.5x`** | **`20.2x`** |
| **Minimum** | — | — | — | — | — | — | **`6.2%`** | **`0.83x`** | **`10.4x`** | **`16.0x`** | **`17.6x`** |
| **Lowe's (Subject)** | **`LOW`** | **`$236.46`** | **`$133,002`** | **`$166,815`** | **`$92,375`** | **`$12,985`** | **`14.1%`** | **`1.81x`** | **`12.8x`** | **`19.8x`** | **`18.3x`** |
| *LOW vs. Peer Median* | — | — | — | — | — | — | *`+2.8%`* | *`+12.0%`* | *`-12.7%`* | *`-19.0%`* | *`-25.4%`* |

*\*BLDR LTM P/E reflects cyclically depressed trough earnings; Median is robust to single-name outliers. LOW Fwd P/E = `$236.46 / $12.89` FY27E Base GAAP EPS (`18.3x`); on consensus NTM EPS `$12.73`, LOW trades at `18.6x`.*

### Relative Multiple Calibration `[ASSUMPTION]`

Despite generating a **`14.1%` GAAP EBITDA margin** (`+280 bps` above the 8-peer median of `11.2%`, and within `40 bps` of Home Depot's `14.5%`), Lowe's trades at a **`12.7%` EV/EBITDA discount** to the peer median (`12.8x` vs. `14.7x`) and a **`24.4%` EV/EBITDA discount** to Home Depot (`12.8x` vs. `17.0x`). We apply a disciplined **structural discount** to peer medians and Home Depot to account for LOW's smaller Complex Pro scale, post-FBM integration risk, and temporary buyback pause:
- **EV / FY2027E GAAP EBITDA (`$13,486M`):** Applying **`13.5x` Base** (`12.0x` Low / `15.0x` High — a `1.2x` discount to peer median and `3.5x` discount to HD) implies **`$263.56/sh`** (`$227.60 – $299.53`).
- **Forward P/E on FY2027E GAAP EPS (`$12.89`):** Applying **`20.5x` Base** (`18.0x` Low / `23.0x` High — a `2.5x` discount to HD's `23.0x` and `4.1x` discount to the `24.6x` peer median) implies **`$264.27/sh`** (`$232.05 – $296.50`).

---

## 5. BLENDED 12-MONTH PRICE TARGET & SCENARIO ANALYSIS (`Valuation Summary` Tab)

### Multi-Methodology Valuation Reconciliation (Football Field)

We weight **60% Intrinsic DCF** (`40%` Perpetuity Growth + `20%` Exit Multiple) and **40% Relative Trading Multiples** (`20%` FY27E EV/EBITDA + `20%` FY27E Forward P/E). Precedent M&A transactions receive **`0%` weight** because a takeover of a `$167B` EV Fortune 100 retailer is not a realistic investment catalyst.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`WACC 7.96%`, `g 2.50%`, EOY) | `$208.92` | **`$243.96`** | `$290.11` | `40%` | `$97.58` |
| DCF — Exit EV/EBITDA Multiple (`13.0x` FY30E EBITDA, EOY) | `$228.57` | **`$258.57`** | `$291.77` | `20%` | `$51.71` |
| Trading Comps — FY27E EV/EBITDA (`12.0x / 13.5x / 15.0x`) | `$227.60` | **`$263.56`** | `$299.53` | `20%` | `$52.71` |
| Trading Comps — FY27E Forward P/E (`18.0x / 20.5x / 23.0x`) | `$232.05` | **`$264.27`** | `$296.50` | `20%` | `$52.85` |
| **Blended 12-Month Target Value (Raw)** | **`$222.07`** | **`$254.87`** | **`$292.33`** | **`100%`** | **`$254.87`** |
| **Rounded 12-Month Price Target** | — | **`$255.00`** | — | — | **`+7.8%` vs. `$236.46`** |
| *Cross-Check: 52-Week Trading Range (`0%` Weight)* | *`$177.33`* | *`$236.46`* | *`$288.04`* | *`0%`* | *Reference Only* |
| *Cross-Check: Trading Comps EV/FY27E Revenue (`0%` Weight)* | *`$219.29`* | *`$261.62`* | *`$303.95`* | *`0%`* | *Reference Only* |

### Scenario Analysis & Probability-Weighted Expected Value

Toggling the single workbook `Case` switch (`Scenarios!B4`) dynamically propagates full 3-statement and DCF projections across all three scenarios (with Balance Sheet and Cash Flow checks verified `= 0.00` in every case):

| Scenario | Prob. | FY25–30E Rev CAGR | FY30E GAAP EBIT Margin | DCF Perp ($/sh) | Blended Value ($/sh) | Weighted Contrib. | Key Macro & Operational Drivers `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (Case 1)** | `25%` | `2.50%` | `11.38%` | `$179.31` | **`$203.37`** | `$50.84` | 10Y UST stays `>5%`; comps flat `0%–1.5%`; FBM/ADG margin drag; buybacks delayed to FY28E+ |
| **Base Case (Case 2)** | `55%` | `4.24%` | `12.51%` | `$243.96` | **`$254.87`** | `$140.18` | FY26E on guide (`$92.5B`, `11.1%` EBIT); gradual housing thaw (`+2.5%–3.5%` comps); buybacks resume H2 FY27E |
| **Bull Case (Case 3)** | `20%` | `6.07%` | `13.78%` | `$330.93` | **`$320.17`** | `$64.03` | Sub-`6%` mortgage thaw unlocks `+4.5%–5.5%` comps; rapid FBM cross-sell; `$6B–$7B/yr` buybacks |
| **Probability-Weighted** | **`100%`** | **`4.17%`** | **`12.48%`** | **`$245.19`** | **`$255.05`** | **`$255.05`** | **`+7.9%` Expected Upside — Converges Within `$0.18` of `$254.87` Blended Target** |

---

## 6. CATALYSTS & KEY RISKS TO PRICE TARGET

### Dated Upcoming Catalysts (Next 12–18 Months)
1. **December 2026 Analyst & Investor Conference (Immediate — Dec 2026):** Announced on the Q3 FY2026 earnings release (Nov 18, 2026). Management is expected to quantify multi-year FBM/ADG cross-selling revenue synergies, unveil updated long-term Total Home operating margin targets, and clarify the exact timeline for reaching `2.75x` Lease-Adjusted Debt/EBITDAR and resuming share repurchases.
2. **Q4 FY2026 Earnings & Initial FY2027 Guidance (Late Feb 2027):** First full-year read on post-FBM consolidated margins and explicit management guidance for lapping FY2026's `$331M+` IEEPA tariff refunds.
3. **Spring 2027 Selling Season / Q1–Q2 FY2027 Comps (May & Aug 2027):** Peak seasonal demand period (~`55%` of annual earnings); evidence of positive transaction growth returning alongside ticket gains would validate a retail inflection.
4. **H2 FY2027 Share Repurchase Resumption (Late 2027):** Once `$3.0B` of FY2027 bond maturities are addressed and Lease-Adjusted Debt/EBITDAR approaches `~2.75x`, reactivating Lowe's `$10.5B` remaining repurchase authorization provides a powerful mechanical EPS catalyst.

### Upside & Downside Risks to Our `$255.00` Target
- **Upside Risks (What Would Turn Us Bullish / `BUY`):** (a) 10-Year Treasury yields falling below `4.25%` (lifting existing-home sales and reducing WACC toward `~7.2%`, pushing DCF toward `$290–$310+`); (b) faster-than-modeled FBM/ADG revenue synergies and gross margin accretion revealed at the December 2026 Investor Day; or (c) share pullback below `$215–$220` creating `>= +15%` margin of safety.
- **Downside Risks (What Would Trigger a `SELL`):** (a) Renewed rate spike above `5.5%` 10Y UST driving negative FY2027E comps; (b) FBM/ADG customer churn or commercial construction slowdown requiring goodwill/intangible write-downs; or (c) new statutory tariffs compressing retail gross margins below `32.0%`.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).*
