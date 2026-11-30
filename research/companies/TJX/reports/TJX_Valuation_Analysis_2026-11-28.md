# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS REPORT: The TJX Companies, Inc. (NYSE: TJX)**  
**Date:** November 28, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Current Share Price (Close Nov 27, 2026):** $143.77 | **12-Month Target Price:** **$140.00** (`-2.6%` price return; `-1.3%` total return incl. `1.34%` dividend yield)  
**Standardized Rating:** **HOLD** *(Buy `>= +15.0%`, Hold `-10.0%` to `+15.0%`, Sell `<= -10.0%`)*  
**Underlying Financial Model:** `research/companies/TJX/models/TJX_Financial_Model_2026-11-28.xlsx` *(9 tabs, 1,458 live formulas, `recalc_xlsx.py` PASS / `0` errors, `validate_dcf.py` PASS)*

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **The TJX Companies, Inc. (`TJX`)** with a **HOLD** rating and a **12-month Target Price of $140.00** (implying `-2.6%` price return and `-1.3%` total return including the `$1.92` annualized dividend yield of `1.34%` from the November 27, 2026 closing price of `$143.77`). Our valuation balances **50% Intrinsic DCF** (25% Perpetuity Growth at `$118.06` + 25% Exit EV/EBITDA Multiple at `$156.80`) and **50% Relative Trading Comparables** (25% NTM EV/EBITDA at `$140.86` + 25% NTM P/E at `$143.52`), yielding a blended fair value of **`$139.81`** (rounded to **`$140.00`**, Valuation Football Field range **`$116.11–$159.94`**).

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Base vs. $143.77 | Basis / Applied Range |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $102.45 | $118.06 | $140.20 | 25% | $29.51 | -17.9% | WACC `8.50%` (±50 bps), Terminal `g = 2.75%` (±50 bps) |
| **DCF — Exit EV/EBITDA Multiple** | $145.71 | $156.80 | $168.36 | 25% | $39.20 | +9.1% | WACC `8.50%` (±50 bps), Exit `16.0x` FY32E EBITDA (±1.0x) |
| **Trading Comps — NTM EV/EBITDA** | $104.69 | $140.86 | $164.12 | 25% | $35.22 | -2.0% | FY28E EBITDA `$9,714M`: Peer Med `11.6x` / ROST `15.7x` / 75th `18.4x` |
| **Trading Comps — NTM P/E** | $111.58 | $143.52 | $167.06 | 25% | $35.88 | -0.2% | FY28E EPS `$5.77`: Peer Med `19.3x` / ROST `24.9x` / High `29.0x` |
| **52-Week Trading Range** *(Ref. Only)* | $122.78 | $143.77 | $170.00 | 0% | $0.00 | 0.0% | Market reference (52W high reached June 11, 2026) |
| **Blended 12-Month Price Target** | **$116.11** | **$139.81** | **$159.94** | **100%** | **$139.81 → $140.00** | **-2.6%** | **Implies 24.3x FY28E EPS & 15.6x FY28E Ex-Lease EV/EBITDA** |

*Source: `TJX_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab); market data as of November 27, 2026. All projections `[ASSUMPTION]`.*

**Core Valuation Insight (Great Business, Full Price in a ~4.9% Rate Regime):** TJX is an undisputed wide-moat global retail compounder with a raised **7,500-store runway** (+40% unit expansion), fortress **net-cash balance sheet** ($4,610M cash vs. $1,872M funded debt ex-ASC 842 leases), and ~$5.6B–$8.7B projected annual levered FCF funding ~$3.0B–$3.7B in annual share repurchases. However, at **$143.77** (~27.5x FY2027E adjusted EPS of $5.23; ~24.9x FY2028E EPS of $5.77; ~16.1x FY2028E ex-lease EV/EBITDA), the market already capitalizes steady mid-to-high single-digit revenue growth and ~13% operating margins. With the **10-year U.S. Treasury yield elevated at 4.93%** (pushing TJX's WACC to **8.50%**), intrinsic Gordon Growth DCF ($118.06) highlights meaningful multiple-compression sensitivity if Marmaxx's Q3 FY27 comp deceleration (+2%) persists or freight/wage inflation caps margins near ~12%. We recommend patience and view pullbacks toward **$120–$130** (~21x–22.5x NTM P/E) as an attractive long-term Buy entry point.

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. Weighted Average Cost of Capital (WACC) Build (`WACC` Tab)

We construct WACC strictly on a **gross-capitalization basis (`E + D + P`)** excluding ASC 842 operating lease liabilities (since operating lease rent is already expensed inside GAAP EBIT / UFCF) and never using Net Debt / EV (which would produce a nonsensical negative debt weight given TJX's net cash position):

| WACC Component | Value | Basis & Primary Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.93%** | 10-Year U.S. Treasury Yield as of Nov 27, 2026 (Morningstar/Dow Jones `4.933%`; `^TNX 4.94%`) |
| Raw 5-Year Monthly Beta (`β_raw`) | **0.587** | Yahoo Finance 5-Year Monthly Beta vs. S&P 500 as of Nov 27, 2026 |
| Blume-Adjusted Beta (`β_adj`) | **0.723** | `0.67 × 0.587 + 0.33 × 1.00` — institutional mean-reversion adjustment `[ASSUMPTION]` |
| Forward U.S. Equity Risk Premium (`ERP`) | **5.00%** | Institutional forward ERP benchmark (Damodaran / Kroll range) `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **8.55%** | `4.93% + (0.723 × 5.00%)` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.68%** | `4.93% Rf + 0.75%` credit spread (S&P `A` Stable / Moody's `A2` affirmed Mar 16, 2026) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | **25.00%** | Consistent with FY24–FY26 effective tax rates (`24.7%–25.0%`) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd_AT`)** | **4.26%** | `5.68% × (1 - 25.0%)` |
| Equity Market Cap (`E`) / Weight (`We`) | **$159,375M / 98.84%** | `$143.77 × 1,108.54M` TSM fully diluted shares (`1,094.0M` basic + `1.805M` RSUs/PSUs + `12.74M` net ITM options) |
| Total Funded Gross Debt (`D`) / Weight (`Wd`) | **$1,872M / 1.16%** | Q3 FY27 Balance Sheet (Oct 31, 2026) post Sept 15, 2026 `$1.0B` 2.25% note repayment; Preferred `P = $0M (0.00%)` |
| **Weighted Average Cost of Capital (WACC)** | **8.50%** | `(98.84% × 8.55%) + (1.16% × 4.26%)`; Weight sum check = `100.00%` |

*Source: `TJX_Financial_Model_2026-11-28.xlsx` (`WACC` and `DCF` tabs).*

### B. Explicit 5-Year UFCF Projections (`FY2028E–FY2032E`, Base Case)

Because FY2027 is already 9 months complete (Q1–Q3 FY2027 ended October 31, 2026, with those cash flows reflected in the Q3 cash balance of $4,610M), our explicit DCF horizon models **five full forward fiscal years (`FY2028E–FY2032E`)** linked live to `Income Statement` and `Cash Flow Statement`, avoiding double-counting of 9M FY2027 cash generation. Stock-Based Compensation (`~0.36%` of revenue, ~$245M–$315M/yr) is retained as a real operating expense inside GAAP EBIT/UFCF (never added back). All explicit annual UFCFs are discounted via the **mid-year convention (`t - 0.5`: 0.5, 1.5, 2.5, 3.5, 4.5)**:

| Base Case UFCF Schedule ($M) `[ASSUMPTION]` | FY2028E | FY2029E | FY2030E | FY2031E | FY2032E | 5-Year Total / Avg |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated Net Sales | $68,166 | $72,706 | $77,493 | $82,431 | $87,551 | $388,347 |
| Operating Income (GAAP EBIT — SBC Expensed) | $8,248 | $9,088 | $9,842 | $10,716 | $11,557 | $49,451 |
| *GAAP EBIT Margin (%)* | *12.1%* | *12.5%* | *12.7%* | *13.0%* | *13.2%* | *12.7% avg* |
| Less: Cash Taxes on EBIT (25.0% Marginal Rate) | ($2,062) | ($2,272) | ($2,460) | ($2,679) | ($2,889) | ($12,363) |
| **NOPAT (EBIAT)** | **$6,186** | **$6,816** | **$7,381** | **$8,037** | **$8,668** | **$37,088** |
| Plus: Depreciation & Amortization (2.15% of Sales) | $1,466 | $1,563 | $1,666 | $1,772 | $1,882 | $8,349 |
| *Memo: GAAP EBITDA (EBIT + D&A)* | *$9,714* | *$10,651* | *$11,508* | *$12,488* | *$13,439* | *$57,800* |
| Less: Capital Expenditures (3.3% → 3.0% of Sales) | ($2,249) | ($2,327) | ($2,402) | ($2,514) | ($2,627) | ($12,119) |
| Less: Change in Net Working Capital (`-ΔNWC`) | ($71) | ($71) | ($75) | ($76) | ($79) | ($372) |
| **Unlevered Free Cash Flow (UFCF)** | **$5,331** | **$5,982** | **$6,570** | **$7,219** | **$7,844** | **$32,946** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 8.50%`) | 0.9600 | 0.8848 | 0.8155 | 0.7517 | 0.6928 | — |
| **Present Value of Explicit UFCF** | **$5,118** | **$5,293** | **$5,358** | **$5,426** | **$5,434** | **$27,497*** |

*Source: `TJX_Financial_Model_2026-11-28.xlsx` (`DCF` tab). Note: Sum of PV of explicit UFCFs equals `$27,497M` per unrounded Excel formula cells (`C41:G41`).*

### C. Terminal Value, Complete Equity Bridge & Diagnostic Disclosure

- **Method A — Perpetuity Growth (`g = 2.75%`, Mid-Year Perpetuity Discounting `N - 0.5 = 4.5`):**
  - Undiscounted Terminal Value: `$7,844M × (1.0275) / (0.0850 - 0.0275) = $140,213M` (implies `10.4x` FY32E EBITDA)
  - PV of Terminal Value (`1 / (1.0850)^4.5`): **`$100,069M`**
  - Implied Enterprise Value: `$27,497M + $100,069M = $127,565M`
  - **TV `%` of EV Diagnostic Disclosure:** PV of Terminal Value represents **`78.4%`** of Implied Enterprise Value — above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. **Per institutional discipline, we DO NOT tune WACC or terminal growth `g` to clear this diagnostic warning.** Instead, we disclose the economic driver transparently: TJX is still in a multi-decade expansion phase (5,349 stores today vs. 7,500 target, reaching ~6,440 stores in FY2032E with >1,000 stores still left to open post-Year 5, plus capital-light Mexico/MENA JV compounding), naturally concentrating intrinsic value beyond Year 5. We cross-check rigorously via Exit Multiple DCF and Trading Comparables below.
  - **Complete Enterprise-to-Equity Bridge (Q3 FY27A Balance Sheet, Oct 31, 2026):**
    - Implied EV `$127,565M` `-` Funded Gross Debt `$1,872M` `-` Preferred `$0` `-` NCI `$0` `+` Unrestricted Cash `$4,610M` `+` Equity Method Investments `$566M` (`$218M` 49% Grupo Axo MOS Mexico JV + `$348M` 35% Brands For Less MENA stake per FY26 10-K Note A) = **Implied Equity Value `$130,869M`**
    - Divided by **`1,108.54M` TSM Fully Diluted Shares** = **`$118.06/share`** (`-17.9%` vs. `$143.77`).
- **Method B — Exit EV/EBITDA Multiple Cross-Check (`16.0x` FY32E EBITDA, Strict End-of-Year Discounting `N = 5.0`):**
  - Undiscounted Terminal Value: `$13,439M × 16.0x = $215,021M`
  - PV of Exit Multiple TV (`1 / (1.0850)^5.0`, strictly end-of-year): **`$143,024M`**
  - Implied EV: `$27,497M + $143,024M = $170,520M` → Implied Equity Value **`$173,824M`** → **`$156.80/share`** (`+9.1%` vs. `$143.77`; implied perpetual growth rate `4.57%`).

### D. Centered 5×5 Live-Formula Sensitivity Tables (`DCF` Tab)

**Table 1 — Perpetuity DCF Implied Share Price ($): WACC vs. Terminal Growth Rate (`g`)**

| WACC \ Terminal `g` | 1.75% | 2.25% | **2.75% (Base)** | 3.25% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **7.50%** | $122.41 | $132.02 | $143.65 | $158.02 | $176.22 |
| **8.00%** | $112.19 | $120.13 | $129.60 | $141.07 | $155.23 |
| **8.50% (Base)** | $103.52 | $110.17 | **[$118.06]** | $127.46 | $138.86 |
| **9.00%** | $96.08 | $101.73 | $108.35 | $116.17 | $125.51 |
| **9.50%** | $89.64 | $94.47 | $100.09 | $106.68 | $114.46 |

*Source: `TJX_Financial_Model_2026-11-28.xlsx` (`DCF!B71:G76`, live `SUMPRODUCT` formulas; center cell `E74 = $118.06` matches `DCF!C55` exactly).*

**Table 2 — Exit Multiple DCF Implied Share Price ($): WACC vs. Exit EV/EBITDA Multiple**

| WACC \ Exit Multiple | 14.0x | 15.0x | **16.0x (Base)** | 17.0x | 18.0x |
|---|---:|---:|---:|---:|---:|
| **7.50%** | $146.96 | $155.41 | $163.86 | $172.31 | $180.75 |
| **8.00%** | $143.78 | $152.03 | $160.29 | $168.55 | $176.80 |
| **8.50% (Base)** | $140.70 | $148.75 | **[$156.80]** | $164.86 | $172.91 |
| **9.00%** | $137.70 | $145.57 | $153.44 | $161.30 | $169.17 |
| **9.50%** | $134.80 | $142.49 | $150.18 | $157.86 | $165.55 |

*Source: `TJX_Financial_Model_2026-11-28.xlsx` (`DCF!B79:G84`, live `SUMPRODUCT` formulas; center cell `E82 = $156.80` matches `DCF!C66` exactly).*

---

## 3. COMPARABLE COMPANIES ANALYSIS (`Comparable Companies` Tab)

We benchmark TJX against **7 public U.S. retail peers** spanning direct off-price/extreme-value competitors (`ROST`, `BURL`, `FIVE`) and broadline/department-store wallet-share peers (`TGT`, `WMT`, `COST`, `M`). All Enterprise Values are standardized on an **apples-to-apples funded-debt basis excluding ASC 842 operating lease liabilities** (sourced from latest SEC EDGAR 10-Q/10-K balance sheets; market prices as of November 27, 2026):

| Company (Ticker) | Sub-Sector | Price ($) | Market Cap ($M) | Ex-Lease EV ($M) | LTM EBITDA % | NTM EV/Rev | NTM EV/EBITDA | NTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| Ross Stores (`ROST`) | Off-Price | $224.21 | $71,922 | $68,653 | 16.1% | 2.55x | 15.7x | 24.9x |
| Burlington Stores (`BURL`) | Off-Price | $253.10 | $15,827 | $17,342 | 11.6% | 1.29x | 10.7x | 19.3x |
| Five Below (`FIVE`) | Off-Price / Value | $215.14 | $11,844 | $10,656 | 15.4% | 1.79x | 11.6x | 19.4x |
| Target Corp. (`TGT`) | Mass Retail | $171.97 | $77,858 | $88,724 | 8.1% | 0.78x | 9.6x | 17.6x |
| Walmart Inc. (`WMT`) | Mass Retail | $133.13 | $1,059,459 | $1,085,959 | 6.5% | 1.39x | 21.0x | 41.2x |
| Costco Wholesale (`COST`) | Warehouse Club | $1,097.81 | $486,472 | $471,333 | 4.7% | 1.44x | 30.5x | 43.8x |
| Macy's, Inc. (`M`) | Dept. Store | $24.42 | $6,378 | $7,517 | 6.1% | 0.33x | 5.5x | 10.3x |
| **Maximum (All 7 Peers)** | — | — | — | — | **16.1%** | **2.55x** | **30.5x** | **43.8x** |
| **75th Percentile** | — | — | — | — | **13.5%** | **1.61x** | **18.4x** | **33.1x** |
| **Median (All 7 Peers)** | — | — | — | — | **8.1%** | **1.39x** | **11.6x** | **19.3x** |
| **25th Percentile** | — | — | — | — | **6.3%** | **1.03x** | **10.2x** | **18.5x** |
| **Minimum (All 7 Peers)** | — | — | — | — | **4.7%** | **0.33x** | **5.5x** | **10.3x** |
| **Direct Off-Price Median (ROST/BURL/FIVE)** | — | — | — | — | **15.4%** | **1.79x** | **11.6x** | **19.3x** |
| **TJX Companies (`TJX` — Subject, FY28E)** | **Off-Price** | **$143.77** | **$159,375** | **$156,071** | **14.9%** | **2.29x** | **16.1x** | **24.9x** |

*Sources: Market prices, Market Cap, LTM metrics & consensus Forward EPS from Yahoo Finance (Nov 27, 2026); Funded Debt & Cash from SEC EDGAR 10-Q/10-K filings; NTM Revenue/EBITDA estimates `[ASSUMPTION]`; TJX NTM metrics linked live to FY2028E Base Case.*

**Relative Multiple Justification:** TJX currently trades virtually in line with direct #2 peer **Ross Stores (`ROST`)** on both NTM EV/EBITDA (`16.1x` vs. ROST `15.7x`) and NTM P/E (`24.9x` vs. ROST `24.9x`), and at a substantial premium to smaller/lower-margin `BURL` (`10.7x` / `19.3x`) and broad retail median (`11.6x` / `19.3x`). That parity with ROST is fundamentally warranted by TJX's 2.5x revenue scale, standalone $10B+ HomeGoods franchise, and global 7,500-store runway — yet it leaves minimal multiple-expansion upside unless TJX re-rates toward Walmart/Costco staple multiples (`41x–44x` P/E), which is unlikely given apparel/home discretionary exposure. Applying ROST parity as our Base benchmark yields **`$140.86`** on NTM EV/EBITDA and **`$143.52`** on NTM P/E.

*(Precedent M&A Transactions: Assigned `0%` weight and omitted as a valuation driver, as TJX's $159B market cap makes a control acquisition highly unlikely and no comparable mega-cap global off-price retail precedents exist.)*

---

## 4. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

Toggling our single workbook `Case` selector (`Scenarios!C4`) cleanly propagates Bear (`Case=1`), Base (`Case=2`), and Bull (`Case=3`) operating drivers across all 3 statements and the DCF/Valuation Summary tabs (all Balance Sheet checks = `$0.00` across all three cases):

| Scenario `[ASSUMPTION]` | Prob. | FY27–32E Rev CAGR | FY32E EBIT Margin | FY32E Diluted EPS | DCF Perp ($) | DCF Exit ($) | Blended 12M Target ($) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 25% | 3.9% | 10.6% | $5.92 | $75.59 | $98.39 | **$106.51** *(~$105)* | $26.25 |
| **Base Case (Case = 2)** | 55% | 6.5% | 13.2% | $8.67 | $118.06 | $156.80 | **$139.81** *(~$140)* | $77.00 |
| **Bull Case (Case = 3)** | 20% | 8.2% | 14.5% | $10.64 | $146.12 | $202.09 | **$164.38** *(~$174 bull comps)* | $34.80 |
| **Probability-Weighted Expected Value** | **100%** | **6.2%** | **12.8%** | — | — | — | **~$138.05** (`-4.0%` vs. $143.77) | **$138.05** |

*Source: `TJX_Financial_Model_2026-11-28.xlsx` (`Scenarios`, `DCF`, and `Valuation Summary` tabs). Five-year horizon note: By FY2032E, Base EPS of `$8.67` at `24x` implies `$208/sh`, Bear `$5.92` at `20x` implies `$118/sh`, and Bull `$10.64` at `25x` implies `$266/sh` — confirming attractive long-term compounding if purchased below ~$130.*

---

## 5. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming Catalysts (Next 12 Months)
1. **Q4 & Full-Year FY2027 Earnings + Initial FY2028 Guidance (Expected late February 2027):** Critical test of whether Marmaxx comps re-accelerate from Q3's +2% during holiday selling, confirmation of the 4% store unit acceleration schedule toward 7,500 stores, and clean post-tariff FY2028 margin guidance.
2. **Annual Dividend Increase & Capital Return Update (Expected March/April 2027):** Track record of double-digit dividend hikes (+13% to $0.48/qtr in March 2026) and potential renewal/expansion beyond the $3.0B FY2027 buyback pace.
3. **Spain TK Maxx Ramp & Mexico/Middle East JV Updates (FY2027–FY2028):** Proof points on early Spanish store productivity (first openings March 2026) and equity-method earnings progression from Grupo Axo MOS (49% JV) and Brands For Less (35% stake).
4. **U.S. 10-Year Treasury Yield Trajectory:** A decline in 10Y Treasury yields from 4.93% toward 4.00% would lower WACC by ~90 bps and lift Perpetuity DCF fair value by **+$20 to +$25/share** (to ~$138–$143).

### Upside & Downside Risks to Our $140.00 Target Price
- **Upside Risks (Bull Triggers):** Faster-than-modeled Marmaxx comp rebound (+5%+), rapid easing of diesel/freight costs driving adjusted pretax margins past 13.0% earlier than FY2030E, or 10Y Treasury yields falling back toward 4.0% restoring a ~28x P/E multiple.
- **Downside Risks (Bear Triggers):** Persistent Marmaxx planning/allocation softness (<+2% comps), wage/fuel inflation compressing EBIT margins toward 11%, renewed U.S. China/EU tariff hikes disrupting apparel pricing, or broad retail multiple compression toward ~20x NTM P/E (`~$115/sh`).
