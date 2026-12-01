# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: U.S. Bancorp (NYSE: USB)**
- **Report Date:** November 30, 2026 | **Market Close Anchor:** November 30, 2026 (`$58.68/sh`)
- **Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
- **Rating:** **BUY** | **12-Month Target Price:** **$71.00** (Exact Weighted: `$70.83`)
- **Implied 12-Month Price Return:** **+21.0%** | **Forward Dividend Yield (FY27E):** **3.8%** (`$2.22/sh`) | **Expected 12-Month Total Return:** **+24.8%**
- **Market Capitalization:** **$91,541M (`$91.5B`)** (`1,560.0M` TSM fully diluted shares × `$58.68`) | **52-Week Trading Range:** `$48.74 – $66.08`
- **Model File:** `research/companies/USB/models/USB_Financial_Model_2026-11-30.xlsx` (10 Tabs | 1,410 Live Formulas | 0 Errors | 0 Uncached | BS Check = `0.00` Across Bear/Base/Bull)

---

## 1. EXECUTIVE VALUATION SUMMARY & BANK METHODOLOGY ARCHITECTURE

We initiate coverage on **U.S. Bancorp (`NYSE: USB`)** with a **BUY** rating and a **12-Month Target Price of $71.00** (exact weighted fair value `$70.83`), implying **+21.0% price appreciation** and **+24.8% expected total return** (inclusive of a well-covered **3.8% forward dividend yield**) from the November 30, 2026 NYSE closing price of **$58.68**.

**Strict Bank-Specific Valuation Architecture (100% Equity-Level `Ke`):**
For a regulated commercial bank, customer deposits and wholesale borrowings are core operating raw materials whose funding cost is expensed directly inside Net Interest Income (NII). Consequently, industrial Enterprise Value (`EV`), `EV/EBITDA`, Unlevered Free Cash Flow (`UFCF`), and corporate `WACC` are theoretically invalid and are **not used anywhere** in this valuation. Every intrinsic and relative methodology below operates strictly at the **Common Equity level**, discounting equity cash flows and excess equity returns at U.S. Bancorp's **CAPM Cost of Equity (`Ke = 9.95%`)**, with Stock-Based Compensation (`$235M` FY25A; `$255M` FY26E) strictly expensed inside GAAP Noninterest Expense and Preferred Stock Dividends (`$380M/yr`) deducted prior to Net Income Applicable to Common Shareholders.

### Valuation Triangulation Summary (Blended 12-Month Target Price)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight (%) | Weighted Base ($/sh) | Analytical Basis & Anchor |
|---|---:|---:|---:|---:|---:|---|
| **Excess-Capital Equity DDM** (`±50 bps Ke & g`) | $63.17 | $70.74 | $80.72 | 40% | $28.30 | Primary intrinsic model (`10.50%` CET1 floor, `Ke = 9.95%`, `g = 2.75%`, EOY `t=1..5`) |
| **Residual Income / Excess Return Model** (`Ke`) | $61.34 | $69.71 | $78.07 | 30% | $20.91 | `FY26E TCE ($47.6B) + PV(NI_Common - Ke × Beg TCE)` discounted at `9.95%` |
| **Justified P/TBV vs. ROTCE Regression** (`FY27E`) | $70.34 | $77.80 | $85.94 | 15% | $11.67 | 50% 11-Peer OLS Regression (`2.31x`, `R²=67.7%`) / 50% Gordon P/TBV (`2.26x`) × `$34.09` TBVPS |
| **Forward P/E Trading Comps** (`9.5x / 11.2x / 12.5x`) | $56.27 | $66.34 | $74.04 | 15% | $9.95 | Applied to FY2027E GAAP Diluted EPS (`$5.92`) vs. `10.0x` 11-bank peer median |
| *Cross-Check: Equity DDM Exit P/E (`11.2x FY31E`)* | *$63.17* | *$70.19* | *$77.20* | *0%* | *$0.00* | *Exit P/E cross-check (`11.2x` FY31E NI Common `$11,104M`, EOY `t=5.0`)* |
| *Reference: 52-Week NYSE Trading Range* | *$48.74* | *$58.68* | *$66.08* | *0%* | *$0.00* | *Trailing 52-week NYSE market range as of November 30, 2026* |
| **Blended 12-Month Target Price (Exact Weighted)** | **$62.66** | **$70.83** | **$79.71** | **100%** | **$70.83** | **Rounded Headline 12M Target: `$71.00` (`+21.0%` Price / `+24.8%` Total Return -> BUY)** |

**Target-Price Implied Valuation Multiples (`$71.00` Target):**
- **Implied FY2027E GAAP P/E:** **`12.0x`** (`$71.00 / $5.92`) vs. `9.9x` current (`$58.68 / $5.92`) and `10.0x` 11-bank peer median.
- **Implied FY2027E P/TBV:** **`2.08x`** (`$71.00 / $34.09`) vs. `2.00x` current Q3 2026 P/TBV (`$58.68 / $29.34`) and `1.79x` peer median—entirely justified by USB's **18.5%–19.1% ROTCE** (+450–510 bps above the 14.0% peer median) and **43.5%–45.3% capital-light fee revenue mix**.
- **Implied FY2027E P/B:** **`1.64x`** (`$71.00 / $43.25`).

*Source: U.S. Bancorp Financial Model (`USB_Financial_Model_2026-11-30.xlsx`, `Valuation Summary` tab), SEC Q3 2026 Form 10-Q, Yahoo Finance (`2026-11-30`). All forward estimates are `[ASSUMPTION]`.*

---

## 2. COST OF EQUITY (`Ke`) BUILD (`WACC` TAB)

We anchor USB's discount rate 100% at the common equity level (`We = 100.0%`, `Wd = 0.0%`, `Wp = 0.0%`) via CAPM:

| CAPM Component | Basis / Formula | Value | Source & Documentation |
|---|---|---:|---|
| Risk-Free Rate (`Rf`) | 10-Year U.S. Treasury Yield (`^TNX`) | **4.92%** | Yahoo Finance `^TNX` Close `2026-11-30` (`4.923%`) |
| Raw 5-Year Monthly Beta (`β_raw`) | 60-Month Total Return Regression vs. `^GSPC` | **1.009** | Yahoo Finance 60-mo regression (`1.0085`, `2021–2026`) |
| Blume-Adjusted Equity Beta (`β_adj`) | `(2/3) × 1.0085 + (1/3) × 1.000` | **1.006** | Institutional mean-reversion adjustment (`1.0057`) |
| Equity Risk Premium (`ERP`) | U.S. Large-Cap Equity Risk Premium | **5.00%** | `[ASSUMPTION]` Institutional U.S. Bank ERP |
| **CAPM Cost of Equity (`Ke`)** | **`Rf + β_adj × ERP`** | **9.95%** | **Active Discount Rate (`DCF_WACC = 9.951%`)** |

---

## 3. MODEL 1 — EXCESS-CAPITAL EQUITY DDM (40% WEIGHT)

The Excess-Capital Dividend Discount Model values a bank as the present value of all **distributable equity cash flows** (common dividends plus excess-capital share repurchases) that the bank can return to shareholders while maintaining its binding regulatory Standardized CET1 capital floor (**10.50%** in Base Case vs. `7.10%` regulatory minimum = `4.5%` base + `2.6%` SCB frozen through October 1, 2027), plus any initial FY2026E excess CET1 capital above that floor.

### Explicit 5-Year Excess-Capital DDM Schedule (`Base Case`, `$M`, `[ASSUMPTION]`)

| Line Item ($M) | FY2026E (Anchor) | FY2027E (`t=1`) | FY2028E (`t=2`) | FY2029E (`t=3`) | FY2030E (`t=4`) | FY2031E (`t=5`) | 5Y Total / PV |
|---|---:|---:|---:|---:|---:|---:|---:|
| GAAP Net Income Applicable to Common (SBC Expensed) | $8,223 | $9,060 | $9,695 | $10,225 | $10,656 | $11,104 | $50,740 |
| Ending Standardized RWA | $513,000 | $531,878 | $551,452 | $571,745 | $592,785 | $614,600 | $614,600 |
| Less: Capital Retained for RWA Growth (`ΔRWA × 10.50%`) | $3,425 | $1,982 | $2,055 | $2,131 | $2,209 | $2,291 | $10,668 |
| **Distributable Equity Cash Flow (DDM Numerator)** | **$4,798** | **$7,078** | **$7,640** | **$8,094** | **$8,447** | **$8,813** | **$40,072** |
| *Memo: Common Cash Dividends* | *$3,297* | *$3,445* | *$3,477* | *$3,493* | *$3,498* | *$3,494* | *$17,407* |
| *Memo: Excess-Capital Share Repurchases* | *$728* | *$3,633* | *$4,163* | *$4,601* | *$4,949* | *$5,319* | *$22,665* |
| End-of-Year Discount Factor (`1 / (1 + 9.95%)^t`) | — | `0.9095` | `0.8272` | `0.7523` | `0.6842` | `0.6223` | — |
| **Present Value of Distributable Equity CFs ($M)** | **—** | **$6,437** | **$6,319** | **$6,089** | **$5,780** | **$5,484** | **$30,110** |

### Terminal Value, Equity Bridge & Diagnostic Cross-Checks (`DCF` Tab)
- **PV of 5-Year Explicit Distributable Equity CFs (`FY27E–FY31E`):** `$30,110M`
- **Undiscounted Terminal Value (Gordon Growth, `g = 2.75%`, `Ke = 9.95%`):** `$8,813M × (1.0275) / (0.09951 - 0.0275) = $125,759M`
- **PV of Terminal Value (Strict EOY `t = 5.0` Discounting):** `$125,759M / (1.09951)^5.0 = $78,258M` (`70.9%` of total equity value)
  - *Terminal Value Concentration Disclosure:* Terminal value accounts for **70.9%** of total DDM equity value—just 90 bps above the 50%–70% mature-company diagnostic band, which is entirely standard for a 5-year bank DDM where capital reinvestment funds steady balance-sheet compounding. Per our research integrity rules, we **do not** tune `Ke` or `g` to clear this diagnostic; instead, we cross-check strictly via Exit P/E (`$70.19/sh`), Residual Income (`$69.71/sh`), and 11-bank trading multiples!
  - *Implied Terminal Exit P/E:* `$125,759M / $11,104M FY31E NI Common = 11.3x`—virtually identical to our independent **`11.2x` Exit P/E cross-check (`$70.19/sh`)**!
- **Plus: Initial Excess CET1 Capital (`FY26E Anchor` vs. `10.50%` Floor):** `+$1,984M` (`$55,849M` FY26E CET1 vs. `$53,865M` required at 10.50% of `$513.0B` RWA)
- **Total Implied Common Equity Value (Excess-Capital DDM):** `$110,352M` ÷ `1,560.0M` diluted shares = **`$70.74/sh`** (`+20.6%` vs. `$58.68`)

### Live-Formula 5×5 Sensitivity Matrix — Excess-Capital DDM Implied Price (`$/sh`)

| Cost of Equity (`Ke`) \ Terminal `g` | 1.75% | 2.25% | **2.75% (Base)** | 3.25% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **8.95% (`-100 bps`)** | $73.10 | $77.25 | $82.07 | $87.74 | $94.50 |
| **9.45% (`-50 bps`)** | $68.36 | $71.90 | $75.98 | $80.72 | $86.29 |
| **9.95% (Base `Ke`)** | $64.19 | $67.25 | **[$70.74]** | $74.74 | $79.40 |
| **10.45% (`+50 bps`)** | $60.51 | $63.17 | $66.18 | $69.60 | $73.53 |
| **10.95% (`+100 bps`)** | $57.23 | $59.56 | $62.17 | $65.12 | $68.48 |

*Center cell (`D61 = $70.74`) reconciles to `DCF!C42` with `0.00` difference. Core `±50 bps` DDM sensitivity range: **`$63.17 – $70.74 – $80.72`**.*

---

## 4. MODEL 2 — RESIDUAL INCOME / EXCESS RETURN MODEL (30% WEIGHT)

Our Residual Income (Excess Return on Tangible Common Equity) model anchors valuation directly to USB's audited tangible equity base (`FY26E Anchor TCE = $47,584M`) plus the present value of all future economic profits earned above shareholders' `9.95%` cost of equity (`NI_Common - Ke × Beg_TCE`):
- **FY26E Anchor Tangible Common Equity:** `$47,584M` (`$30.60/sh`)
- **PV of 5-Year Explicit Residual Income (`FY27E–FY31E`):** `$17,450M` (annual residual income ranges from `$4,325M` in FY27E to `$3,760M` in FY31E as USB earns `17.7%–19.1%` ROTCE vs. `9.95%` `Ke`, generating **+775 to +915 bps of positive economic spread** every year!)
- **PV of Continuing Terminal Residual Income (`g = 2.75%`, EOY `t=5.0`):** `$43,708M`
- **Total Residual Income Equity Value:** `$108,742M` ÷ `1,560.0M` shares = **`$69.71/sh`** (`Low $61.34 – High $78.07` at `±12%` spread band), confirming our `$70.74` DDM value within 1.5%!

---

## 5. RELATIVE VALUATION — 11-BANK PEER COMPS, JUSTIFIED P/TBV REGRESSION & FORWARD P/E (30% WEIGHT)

### Comparable U.S. Super-Regional & Money-Center Bank Universe (Q3 2026 SEC XBRL & Nov 30, 2026 Market Close)

| Bank / Institution | Ticker | Price ($) | Mkt Cap ($B) | Assets ($B) | TBVPS ($) | LTM ROTCE | LTM Eff. Ratio | P/TBV (x) | P/B (x) | Fwd P/E (x) | Div. Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| PNC Financial Services | PNC | $220.03 | $87.3 | $627.8 | $123.59 | 15.4% | 59.3% | 1.78x | 1.52x | 10.3x | 3.6% |
| Truist Financial Corp. | TFC | $47.85 | $57.3 | $554.2 | $36.11 | 11.2% | 63.4% | 1.33x | 0.99x | 9.8x | 4.3% |
| Fifth Third Bancorp | FITB | $51.36 | $46.6 | $301.2 | $21.98 | 13.9% | 67.1% | 2.34x | 1.71x | 10.7x | 3.3% |
| M&T Bank Corp. | MTB | $214.12 | $30.7 | $220.5 | $115.98 | 16.6% | 55.7% | 1.85x | 1.24x | 11.2x | 2.8% |
| Huntington Bancshares | HBAN | $14.90 | $30.0 | $287.8 | $9.38 | 13.5% | 65.3% | 1.59x | 1.15x | 8.7x | 4.2% |
| Regions Financial Corp. | RF | $27.74 | $23.5 | $163.2 | $12.46 | 19.8% | 57.4% | 2.23x | 1.44x | 9.8x | 4.3% |
| Citizens Financial Group | CFG | $62.09 | $26.2 | $234.5 | $34.70 | 13.9% | 61.7% | 1.79x | 1.13x | 10.0x | 3.4% |
| KeyCorp | KEY | $20.34 | $21.5 | $193.1 | $12.33 | 14.0% | 61.3% | 1.65x | 1.17x | 9.7x | 4.0% |
| JPMorgan Chase & Co. | JPM | $322.31 | $869.0 | $5,091.5 | $112.39 | 21.6% | 51.9% | 2.87x | 2.41x | 12.6x | 2.0% |
| Bank of America Corp. | BAC | $48.64 | $336.7 | $3,427.7 | $32.64 | 13.6% | 61.9% | 1.49x | 1.23x | 9.4x | 2.6% |
| Wells Fargo & Company | WFC | $81.39 | $244.3 | $2,253.3 | $44.54 | 16.4% | 63.6% | 1.83x | 1.51x | 10.2x | 2.4% |
| **Peer Maximum** | — | — | — | — | — | **21.6%** | **67.1%** | **2.87x** | **2.41x** | **12.6x** | **4.3%** |
| **Peer 75th Percentile** | — | — | — | — | — | **16.5%** | **63.5%** | **2.04x** | **1.52x** | **10.5x** | **4.1%** |
| **Peer Median** | — | — | — | — | — | **14.0%** | **61.7%** | **1.79x** | **1.24x** | **10.0x** | **3.4%** |
| **Peer 25th Percentile** | — | — | — | — | — | **13.8%** | **58.4%** | **1.62x** | **1.16x** | **9.8x** | **2.7%** |
| **Peer Minimum** | — | — | — | — | — | **11.2%** | **51.9%** | **1.33x** | **0.99x** | **8.7x** | **2.0%** |
| **U.S. Bancorp (Subject)** | **USB** | **$58.68** | **$91.5** | **$703.0** | **$29.34** | **18.4%** | **57.4%** | **2.00x** | **1.53x** | **9.9x** | **3.7%** |

### Justified P/TBV vs. ROTCE Valuation (15% Weight)
- **Empirical 11-Bank OLS Regression:** `P/TBV = 0.03 + 11.98 × ROTCE` (**`R² = 67.7%`**). Plugging USB's FY27E–FY28E average ROTCE (`19.0%`) yields an OLS-implied multiple of **`2.31x` P/TBV**.
- **Fundamental Gordon Growth Justified P/TBV:** `(ROTCE - g) / (Ke - g) = (19.0% - 2.75%) / (9.95% - 2.75%) = 2.26x` P/TBV!
- **Blended Justified P/TBV (`50% OLS / 50% Gordon`):** **`2.28x`** × FY2027E TBVPS (`$34.09`) = **`$77.80/sh`** (`Low $70.34 – High $85.94`).

### Forward P/E Trading Comps Valuation (15% Weight)
- Despite generating **+440 bps higher ROTCE** (`18.4%` vs. `14.0%`), **-430 bps superior efficiency** (`57.4%` vs. `61.7%`), and **44% capital-light fee revenue**, USB currently trades at **`9.9x` FY2027E EPS (`$5.92`)**—a slight discount to the `10.0x` peer median and well below high-ROTCE leaders JPM (`12.6x`) and MTB (`11.2x`). Applying **`11.2x` Base Forward P/E** (`9.5x` Bear / `12.5x` Bull) to FY2027E GAAP EPS (`$5.92`) yields **`$66.34/sh`** (`Low $56.27 – High $74.04`).

---

## 6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE (`[ASSUMPTION]`)

| Scenario | Prob. | FY27E NIM | FY27E Eff. Ratio | FY27E GAAP EPS | FY27E ROTCE | FY31E GAAP EPS | Implied Value ($/sh) | Vs. Spot (`$58.68`) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case** (`Case = 1`) | 20% | 2.77% | 58.9% | $4.74 | 15.7% | $4.79 | **$44.99** | -23.3% | $9.00 |
| **Base Case** (`Case = 2`) | 60% | 2.90% | 56.5% | $5.92 | 19.1% | $8.62 | **$70.83** | +20.7% | $42.50 |
| **Bull Case** (`Case = 3`) | 20% | 2.97% | 54.8% | $6.65 | 21.1% | $12.12 | **$94.60** | +61.2% | $18.92 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$70.42** | **+20.0%** | **$70.42** |

*Asymmetry Check:* Risk/reward is skewed **~2.6-to-1 favorable** (`+$35.92` Bull upside vs. `-$13.69` Bear downside), and our probability-weighted expected value (`$70.42`) aligns within `$0.41` of our `$70.83` (`$71.00` rounded) Blended 12M Target Price.

---

## 7. KEY CATALYSTS & INVESTMENT RISKS

### Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 Earnings Release & FY2027 Guidance (January 2027):** Confirmation of full-year FY2026 revenue growth (+8%–9% YoY), ~300 bps positive operating leverage, and FY2027 NIM trajectory toward ~2.95%–3.00% alongside full-year BTIG fee accretion.
2. **Accelerated Share Repurchases & Dividend Growth (1H 2027):** With Standardized CET1 approaching ~11.0% and Cat II pro forma CET1 incl. AOCI climbing past 9.6%–10.0% via AOCI pull-to-par, stepping up quarterly buybacks from `$250M` in 4Q26 toward `$800M–$1.0B/quarter` in FY2027 (`$3.6B` annual Base Case) provides a major EPS and multiple catalyst.
3. **BTIG Revenue Synergy Inflection & Capital Markets Share Gains (FY2027):** Converting the 350+ early two-way referrals into ECM, M&A, and FICC mandates as Capital Markets scales from 8% toward management's 10% revenue-mix goal.
4. **June 2027 CCAR Stress Test & Permanent CRO Appointment:** Formalization of USB's 2.5% floor-bound SCB (effective October 1, 2027) and permanent Chief Risk Officer appointment removing governance overhang.

### Key Downside Risks to Target Price
- **Long-End Rate Spike / AOCI Shock:** A sustained backup in 5Y–10Y Treasury yields above `5.25%–5.50%` would widen unrealized AFS losses, delaying Category II CET1 readiness and constraining FY2027 buybacks.
- **Macro Recession / Credit Normalization Overshoot:** Rising unemployment (>5.5%) or renewed CRE Office / multifamily distress driving provisions from 56 bps toward our 80 bps Bear Case (`-$1.18/sh` FY27E EPS impact).
- **Payments Transformation Lag or BTIG Talent Attrition:** Failure to re-accelerate Elavon merchant processing growth (>4%–5%) or elevated BTIG producer turnover diluting Capital Markets returns.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by [ANALYST NAME — REVIEW REQUIRED].*
