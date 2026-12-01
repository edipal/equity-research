DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: ICON plc (NASDAQ: ICLR)

**Date:** November 30, 2026  
**Market Data Anchor:** November 27, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Financial Model Source:** `research/companies/ICLR/models/ICLR_Financial_Model_2026-11-30.xlsx` (1,300 live formulas; verified via LibreOffice `recalc_xlsx.py` & `validate_dcf.py`)

---

## EXECUTIVE VALUATION SUMMARY

| Metric | Value | Notes / Basis |
|---|---|---|
| **Investment Rating** | **Hold** | Standardized scale: Buy `>= +15.0%`, Hold `-10.0%` to `+15.0%`, Sell `<= -10.0%` |
| **Current Share Price** | **$201.87** | NASDAQ: ICLR closing price on November 27, 2026 (`yfinance`) |
| **12-Month Target Price** | **$227.00** | Rounded from `$226.98` blended (`50%` DCF Perpetuity + `25%` EV/EBITDA + `25%` NTM P/E) |
| **Implied 12-Month Return** | **+12.4%** | `($227.00 - $201.87) / $201.87` (`+12.44%` unrounded) |
| **52-Week Trading Range** | **$66.57 – $219.04** | Shares rallied `+203.2%` off Feb–Apr 2026 accounting-probe trough |
| **TSM Diluted Shares** | **75.91M** | `74.917M` basic (Q3 2026) + `0.928M` unvested RSUs/PSUs + `0.069M` ITM options |
| **Market Capitalization** | **$15,324.8M** | `$201.87 × 75.914M` TSM diluted shares |
| **Current Enterprise Value** | **$17,794.6M** | Mkt Cap `$15,324.8M` + Gross Debt `$3,400.0M` − Cash `$809.0M` − Equity Inv. `$121.3M` |
| **WACC / Terminal g / Exit Mult** | **9.71% / 2.75% / 12.0x** | Gross-cap WACC (`Rf 4.94%`, `β 1.18`, `ERP 5.00%`, `Kd 5.66%`, `Tax 18.0%`) |
| **Bear / Base / Bull Targets** | **$166 / $227 / $275** | Probability-weighted expected value (`25% / 55% / 20%`) = **`$221.51`** (`+9.7%`) |

### Headline Valuation Takeaway
We initiate coverage of **ICON plc (`NASDAQ: ICLR`)** with a **Hold** rating and a **12-month Price Target of `$227.00`** (`+12.4%` implied upside from the November 27, 2026 close of `$201.87`). Following a tumultuous 2025–early 2026 cycle marked by large-pharma trial cancellations, a `$465.3 million` impairment of non-core Symphony Health, and an Audit Committee revenue-recognition investigation that pushed shares down to `$66.57`, ICON has executed an impressive operational and financial clearing event: the restatement proved minor (`-0.8%` FY23 / `-1.1%` FY24 revenue; zero cash-flow or customer impact), Symphony Health was divested on May 8, 2026, `$2.15 billion` of unsecured investment-grade notes eliminated all secured liens and cleared maturities until May 2029, and commercial momentum surged to **`1.56x` Q3 2026 book-to-bill** (`$24.5 billion` record backlog). However, with shares already up **`+203%` from their 52-week low** to `15.6x` our FY2027E Adjusted EPS (`$12.94`) and `11.8x` FY2027E Adjusted EBITDA (`$1,507.4M`), the easy clearing-event re-rating has occurred. With pass-through revenue mix still capping near-term Adjusted EBITDA margins (`16.3%` FY26E vs. `20.4%` FY24A), OECD Pillar Two lifting effective cash taxes to `~18.2%`, and formal SOX 404 ICFR remediation still pending EY's FY2026 audit opinion, our multi-methodology valuation converges tightly around **`$225–$233/share`**—supporting a balanced **Hold** stance with upside optionality if margin expansion outperforms in 2027.

---

## 1. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We construct WACC strictly on a **gross-capitalization basis (`E + D + P`)** per institutional standards, excluding Non-Controlling Interest (`$0M`) and excluding ASC 842 operating lease liabilities (`$130.1M` total, since operating lease rent is fully expensed in GAAP EBIT and DCF UFCF):

| WACC Component | Symbol | Value | Primary Source / Basis |
|---|---|---:|---|
| Risk-Free Rate (10-Year U.S. Treasury) | `Rf` | **4.94%** | `yfinance ^TNX` close on 2026-11-27 (`4.936%`) |
| Equity Risk Premium (U.S. Market) | `ERP` | **5.00%** | Institutional ERP benchmark `[ASSUMPTION]` |
| Levered Equity Beta (5Y Monthly) | `β` | **1.18x** | `yfinance ICLR` 5-year monthly beta as of 2026-11-27 |
| **Cost of Equity (CAPM: `Rf + β × ERP`)** | **`Ke`** | **10.84%** | `4.936% + 1.18 × 5.00% = 10.836%` |
| Pre-Tax Cost of Debt (Weighted-Avg Notes Coupon) | `Kd` | **5.66%** | Q3 2026 6-K Note 10: exact weighted coupon across `$3,400M` IG notes (`5.064%–6.000%`) |
| Marginal Corporate Tax Rate (OECD Pillar Two) | `T` | **18.00%** | 15% Irish Pillar Two floor + U.S./EU mix (9M 2026 Adj. ETR `18.1%`) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - T)`)** | **`Kd(1-T)`** | **4.64%** | `5.658% × (1 - 18.00%) = 4.640%` |
| Equity Market Cap (`E`, TSM Diluted) | `E` | `$15,324.8M` | **81.84%** gross capitalization weight |
| Total Gross Debt (`D`, Principal Face Value) | `D` | `$3,400.0M` | **18.16%** gross capitalization weight |
| Preferred Stock (`P`) | `P` | `$0.0M` | **0.00%** gross capitalization weight (`We + Wd + Wp = 100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **`DCF_WACC`** | **9.71%** | `81.84% × 10.84% + 18.16% × 4.64% = 9.71%` |

*Source: `ICLR_Financial_Model_2026-11-30.xlsx` (`WACC` tab); Q3 2026 Form 6-K Note 10; `yfinance` (2026-11-27).*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow (FY2026E–FY2030E, Base Case `[ASSUMPTION]`)
All explicit UFCF lines link live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`). **Stock-Based Compensation (`1.0%` of revenue, `$82M–$106M/yr`) is strictly expensed inside GAAP EBIT and UFCF—never added back.** Non-cash PPA intangible amortization steps down per ICON's audited Note 11 schedule (`$190.6M` FY26E -> `$176.8M` FY30E), providing a durable cash tax shield alongside clean FCF conversion (`11.4%–14.5%` levered FCF margin).

| UFCF Schedule ($M, except factors) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Revenue | $8,162.6 | $8,613.9 | $9,236.6 | $9,899.8 | $10,559.5 |
| **GAAP Operating Income (EBIT; SBC Expensed)** | **$803.0** | **$1,041.8** | **$1,256.8** | **$1,456.0** | **$1,634.9** |
| Effective Cash Tax Rate (Pillar Two) | 18.5% | 18.2% | 18.2% | 18.2% | 18.2% |
| Less: Cash Taxes on EBIT | ($148.5) | ($189.6) | ($228.7) | ($265.0) | ($297.6) |
| **NOPAT** | **$654.4** | **$852.1** | **$1,028.1** | **$1,191.0** | **$1,337.4** |
| Plus: Total Depreciation & Amortization | $358.0 | $351.5 | $358.1 | $360.5 | $366.9 |
| Less: Capital Expenditures | ($155.1) | ($172.3) | ($184.7) | ($198.0) | ($211.2) |
| Plus / (Less): Net Working Capital Cash Flow | $179.4 | $9.3 | $23.4 | $13.9 | $15.8 |
| **Unlevered Free Cash Flow (UFCF)** | **$1,036.7** | **$1,040.7** | **$1,224.8** | **$1,367.4** | **$1,508.9** |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$1,160.9* | *$1,393.3* | *$1,614.9* | *$1,816.5* | *$2,001.9* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Discount Factor (`WACC = 9.71%`) | 0.9547x | 0.8702x | 0.7932x | 0.7230x | 0.6590x |
| **Present Value of Explicit UFCF** | **$989.8** | **$905.7** | **$971.5** | **$988.6** | **$994.3** |

*Source: `ICLR_Financial_Model_2026-11-30.xlsx` (`DCF` tab). Sum of PV of Explicit UFCFs = `$4,849.9M`. Note: FY2026E NWC inflow (`+$179.4M`) reflects actual 9M 2026 unearned revenue expansion (`+$235.6M` per Q3 2026 6-K Cash Flow Statement) from upfront customer milestone prepayments.*

### Terminal Value & Complete Enterprise-to-Equity Bridge

| DCF Valuation Bridge ($M, except per-share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Methodology & Notes |
|---|---:|---:|---|
| Sum of PV of Explicit UFCFs (FY26E–FY30E) | $4,849.9 | $4,849.9 | Mid-year convention (`0.5..4.5`) |
| Terminal Assumption (`g` / Exit Multiple) | 2.75% | 12.0x | `g = 2.75% < WACC 9.71%`; `12.0x` FY30E GAAP EBITDA |
| Undiscounted Terminal Value | $22,272.8 | $24,022.3 | Perp: `UFCF_5×(1+g)/(WACC-g)` \| Exit: `EBITDA_5×12.0x` |
| **Present Value of Terminal Value** | **$14,677.4** | **$15,113.5** | **Perp: Mid-Year (`t=4.5`) \| Exit: Strict EOY (`t=5.0`)** |
| **Implied Enterprise Value (EV)** | **$19,527.3** | **$19,963.4** | `PV(Explicit UFCF) + PV(TV)` |
| *Terminal Value % of EV (Diagnostic)* | *75.2%* | *75.7%* | *Above 50–70% mature benchmark; disclosed below* |
| Less: Total Gross Debt (Principal Face Value) | ($3,400.0) | ($3,400.0) | Q3 2026 6-K Note 10 (excl. ASC 842 leases) |
| Less: Preferred Stock & NCI | $0.0 | $0.0 | Q3 2026 6-K Balance Sheet |
| Plus: Cash & Cash Equivalents | $809.0 | $809.0 | Q3 2026 6-K Balance Sheet (Sept 30, 2026) |
| Plus: Investments in Equity | $121.3 | $121.3 | Q3 2026 6-K Balance Sheet (Sept 30, 2026) |
| **Implied Equity Value** | **$17,057.6** | **$17,493.6** | Complete equity bridge |
| Fully Diluted Shares (TSM, M) | 75.91 | 75.91 | `74.92M` basic + `0.93M` RSUs + `0.07M` ITM options |
| **Implied Share Price ($/share)** | **$224.69** | **$230.44** | **Implied Return: `+11.3%` (Perp) / `+14.2%` (Exit)** |
| *Implied Exit EV / FY30E GAAP EBITDA* | *11.1x* | *12.0x* | *Conservative vs. CRO peer median (`21.4x` LTM / `~14.5x` NTM)* |

*Terminal Value Concentration Disclosure:* Perpetuity Terminal Value represents **`75.2%`** of Enterprise Value—modestly above the `50%–70%` mature-company diagnostic band. We explicitly retain our fundamental operating and WACC/g assumptions rather than tuning parameters to suppress the diagnostic warning: the `75.2%` TV weight reflects ICON's back-end loaded margin recovery (`16.3%` FY26E -> `20.1%` FY30E Adj. EBITDA margin as pass-through mix normalizes and `$24.5B` backlog converts) combined with an elevated `9.71%` WACC (`4.94%` 10Y Treasury). Crucially, the implied terminal multiple of **`11.1x` FY2030E GAAP EBITDA** (`10.5x` Adjusted EBITDA) is highly conservative relative to current Tier-1 CRO trading multiples (`IQV 17.6x`, `LH 15.6x`, peer median `21.4x` LTM), and cross-checks tightly against our `12.0x` strict-EOY Exit Multiple DCF (`$230.44`).

### Live-Formula 5×5 DCF Sensitivity Matrices (`DCF` Tab)

**Table 2A: Implied Share Price ($) — WACC × Terminal Perpetuity Growth Rate (`g`)**

| WACC \ Terminal `g` | 1.75% | 2.25% | **2.75% (Base)** | 3.25% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **8.71%** (-100 bps) | $232.36 | $248.86 | $268.12 | $290.92 | $318.30 |
| **9.21%** (-50 bps) | $214.43 | $228.49 | $244.72 | $263.68 | $286.11 |
| **9.71% (Base)** | $198.76 | $210.86 | **[$224.69]** | $240.67 | $259.33 |
| **10.21%** (+50 bps) | $184.95 | $195.45 | $207.36 | $220.97 | $236.70 |
| **10.71%** (+100 bps) | $172.69 | $181.87 | $192.21 | $203.92 | $217.33 |

**Table 2B: Cross-Check Implied Share Price ($) — WACC × Exit EV/GAAP EBITDA Multiple (Strict EOY)**

| WACC \ Exit Multiple | 10.0x | 11.0x | **12.0x (Base)** | 13.0x | 14.0x |
|---|---:|---:|---:|---:|---:|
| **8.71%** (-100 bps) | $206.53 | $223.89 | $241.26 | $258.63 | $276.00 |
| **9.21%** (-50 bps) | $201.83 | $218.81 | $235.78 | $252.75 | $269.73 |
| **9.71% (Base)** | $197.26 | $213.85 | **[$230.44]** | $247.03 | $263.62 |
| **10.21%** (+50 bps) | $192.80 | $209.02 | $225.24 | $241.46 | $257.67 |
| **10.71%** (+100 bps) | $188.46 | $204.32 | $220.17 | $236.03 | $251.88 |

*DCF Core Sensitivity Range (±50 bps WACC & ±50 bps g): **`$195.45 – $224.69 – $263.68`**.*

---

## 3. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark ICON against **8 public global CRO, clinical laboratory, and life science services peers** (`IQV`, `MEDP`, `CRL`, `LH`, `DGX`, `FTRE`, `TMO`, `DHR`), using consistent November 27, 2026 market prices and excluding ICON from peer quartile statistics:

| Company (Ticker) | Price ($) | EV ($M) | NTM Rev Gr % | LTM EBITDA Mgn | EV / NTM Rev | EV / LTM EBITDA | NTM P/E | LTM FCF Yield |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| IQVIA Holdings (`IQV`) | $249.39 | $54,992 | 7.5% | 18.0% | 3.0x | 17.6x | 17.6x | 5.1% |
| Medpace Holdings (`MEDP`) | $603.98 | $16,361 | 6.4% | 22.4% | 5.4x | 25.8x | 30.4x | 2.9% |
| Charles River Labs (`CRL`) | $337.39 | $18,818 | 2.1% | 22.9% | 4.6x | 20.7x | 26.0x | 2.7% |
| Labcorp Holdings (`LH`) | $370.42 | $36,664 | 7.0% | 16.1% | 2.3x | 15.6x | 18.9x | 3.5% |
| Quest Diagnostics (`DGX`) | $263.29 | $34,567 | 6.6% | 19.9% | 2.7x | 14.7x | 22.0x | 3.0% |
| Fortrea Holdings (`FTRE`) | $20.66 | $2,892 | 3.7% | 4.4% | 1.0x | 24.5x | 18.4x | 12.6% |
| Thermo Fisher (`TMO`) | $683.04 | $288,386 | 6.7% | 25.6% | 5.7x | 23.8x | 24.6x | 2.5% |
| Danaher Corp. (`DHR`) | $228.89 | $183,131 | 10.4% | 32.2% | 6.5x | 22.2x | 24.6x | 2.9% |
| **Maximum** | — | — | **10.4%** | **32.2%** | **6.5x** | **25.8x** | **30.4x** | **12.6%** |
| **75th Percentile** | — | — | **7.1%** | **23.6%** | **5.5x** | **23.9x** | **24.9x** | **3.9%** |
| **Median** | — | — | **6.6%** | **21.1%** | **3.8x** | **21.4x** | **23.3x** | **3.0%** |
| **25th Percentile** | — | — | **5.7%** | **17.5%** | **2.6x** | **17.1x** | **18.8x** | **2.9%** |
| **Minimum** | — | — | **2.1%** | **4.4%** | **1.0x** | **14.7x** | **17.6x** | **2.5%** |
| **ICON plc (`ICLR`, Subject — Adj.)** | **$201.87** | **$17,795** | **4.6%** | **15.9%** | **2.1x** | **13.6x** | **15.6x** | **5.6%** |

*Source: `yfinance` market close 2026-11-27 & consensus NTM estimates; ICON metrics linked live from `ICLR_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab; ICON LTM EBITDA = Adjusted `$1,309.0M`, NTM EPS = our FY2027E Adjusted EPS `$12.94`, LTM FCF = `$857.1M`).*

### Relative Multiple Calibration (`[ASSUMPTION]`)
ICON currently trades at **`13.6x` LTM Adjusted EBITDA** (`11.8x` FY2027E Adjusted EBITDA) and **`15.6x` FY2027E Adjusted EPS**—a meaningful discount to the broader peer median (`21.4x` LTM EV/EBITDA, `23.3x` NTM P/E) and below direct Tier-1 rival IQVIA (`17.6x` LTM EV/EBITDA, `17.6x` NTM P/E). We believe a **partial structural discount vs. peer median remains warranted** until ICON completes SOX 404 ICFR remediation and demonstrates sustained Direct Fee margin expansion back toward `18.5%–20%`, while acknowledging ICON's superior `5.6%` FCF yield and `1.49x` YTD bookings momentum:
- **EV / FY2027E Adjusted EBITDA (`$1,507.4M`):** Applying **`11.5x – 13.0x – 14.5x`** (centered ~`15%–20%` below pure-play/lab LTM medians) implies **`$195.82 – $225.61 – $255.39/share`**.
- **P / FY2027E Adjusted Diluted EPS (`$12.94`):** Applying **`16.0x – 18.0x – 20.0x`** (centered right in line with IQVIA `17.6x` and Fortrea `18.4x`, ~`23%` below broader peer median `23.3x`) implies **`$207.05 – $232.94 – $258.82/share`**.

### Precedent CRO M&A Transactions (Cross-Check Only — 0% Weight)
Major CRO M&A benchmarks—ICON/PRA Health Sciences (`2021`, `$12B`, `~16.5x` EBITDA), Thermo Fisher/PPD (`2021`, `$17.4B`, `~16.9x`), EQT-Goldman/Parexel (`2021`, `$8.5B`, `~15.5x`), and Elliott-Veritas/Syneos Health (`2023`, `$7.1B`, `~12.5x`)—frame a **`14.0x – 15.5x – 17.0x`** LTM Adjusted EBITDA takeover range, implying **`$208.86 – $234.73 – $260.59/share`**. Because near-term strategic M&A is unlikely for `$18B` EV ICON, we assign **`0%` weight** in our standalone 12-month target price and display precedents strictly as a takeover-value cross-check on the football field.

---

## 4. BLENDED VALUATION RECONCILIATION & SCENARIO ANALYSIS

### Football Field & Blended 12-Month Target Price (`Valuation Summary` Tab)

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Implied Return (Base) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF Analysis — Perpetuity Growth (Primary)** | $195.45 | $224.69 | $263.68 | **50%** | $112.35 | +11.3% |
| **Trading Comps — EV / FY2027E Adj. EBITDA** | $195.82 | $225.61 | $255.39 | **25%** | $56.40 | +11.8% |
| **Trading Comps — P / FY2027E Adj. EPS** | $207.05 | $232.94 | $258.82 | **25%** | $58.23 | +15.4% |
| DCF Analysis — Exit Multiple (Cross-Check Only) | $209.02 | $230.44 | $252.75 | 0% | $0.00 | +14.2% |
| Precedent CRO M&A (Cross-Check Only) | $208.86 | $234.73 | $260.59 | 0% | $0.00 | +16.3% |
| 52-Week Trading Range (Reference) | $66.57 | $201.87 | $219.04 | 0% | $0.00 | 0.0% |
| **Blended 12-Month Target Price (Raw)** | **$198.44** | **$226.98** | **$260.39** | **100%** | **$226.98** | **+12.4%** |
| **Published 12-Month Target Price (Rounded)** | — | **$227.00** | — | — | — | **+12.4% (Hold)** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario (`Case` Toggle) | Probability | FY25–30E Rev CAGR | FY30E Adj. EBITDA Mgn | DCF Perp ($) | Blended Target ($) | Weighted Contrib. ($) | vs. Spot ($201.87) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 25% | 2.2% | 17.2% | $141.10 | $166.48 | $41.62 | -17.5% |
| **Base Case (`Case=2`)** | 55% | 5.1% | 20.1% | $224.69 | $226.98 | $124.84 | +12.4% |
| **Bull Case (`Case=3`)** | 20% | 6.9% | 21.7% | $293.71 | $275.27 | $55.05 | +36.4% |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$221.51** | **+9.7%** |

*Arithmetic verification: `0.25 × $166.48 + 0.55 × $226.98 + 0.20 × $275.27 = $41.62 + $124.84 + $55.05 = $221.51` (`+9.7%`), aligning tightly with our `$227.00` blended target and `Hold` rating.*

---

## 5. KEY CATALYSTS & VALUATION RISKS (12-MONTH HORIZON)

### Upcoming Catalysts
1. **Evercore Healthcare Conference Presentation (December 1, 2026):** CEO Barry Balfe's commentary on Q4 pass-through mix, direct-fee bookings momentum, and preliminary 2027 demand trends (Form 6-K filed November 10, 2026).
2. **FY2026 Earnings Release & Initial FY2027 Guidance (February 2027):** Key confirmation of `$8.10–$8.20B` FY26 revenue, `$10.35–$10.65` Adjusted EPS, Q4 buyback execution from the `$750M` authorization, and whether FY2027 guidance validates `+5%–6%` revenue growth and `>100 bps` Adjusted EBITDA margin expansion.
3. **FY2026 Form 20-F & SOX 404 ICFR Audit Opinion (March–April 2027):** Formal Ernst & Young sign-off on remediation of the FY2025 percentage-of-completion revenue-recognition material weaknesses—the single biggest catalyst for closing ICON's multiple gap vs. IQVIA.
4. **Biotech Capital Markets & Direct-Fee Book-to-Bill Progression (H1 2027):** Sustaining direct-fee BtB `>= 1.2x` while headline pass-through share peaks and normalizes below `32%` would unlock Bull Case margin expansion (`18.5%+` in FY27E).

### Key Valuation Sensitivities & Risks
- **Margin Sensitivity:** Every `100 bps` of permanent FY2027E–FY2030E Direct Cost/EBITDA margin variance shifts Base Case DCF value by **`~$20–$22/share`**.
- **WACC / Interest Rate Sensitivity:** Every `+50 bps` increase in WACC (e.g., if 10Y Treasury yields push toward `5.5%`) lowers DCF value by **`-$17.33/share`** (from `$224.69` to `$207.36`).
- **OECD Pillar Two / Tax Rate Sensitivity:** Every `+200 bps` increase in ICON's normalized effective tax rate above `18.2%` lowers DCF intrinsic value by **`~$6.50/share`**.
- **ICFR & Class Action Overhang:** Delayed SOX 404 remediation or an unexpectedly large putative class-action settlement could cap near-term multiple expansion at `11x–12x` EBITDA (`$175–$195/share`).
