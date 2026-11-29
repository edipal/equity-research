DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Thermo Fisher Scientific Inc. (NYSE: TMO)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Current Share Price (Close Nov 27, 2026):** $683.04  
**12-Month Target Price:** $596.00 (Unrounded: $595.54)  
**Implied 12-Month Price Return / Total Return:** -12.7% / -12.4% (incl. 0.27% fwd dividend yield)  
**Standardized Rating:** **SELL** *(Standardized Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%)*  
**Backing Model:** `research/companies/TMO/models/TMO_Financial_Model_2026-11-28.xlsx` (9 tabs; 1,430 live formulas; LibreOffice recalculated `0` errors; `validate_dcf.py` status: `PASS`)

---

## 1. EXECUTIVE VALUATION SUMMARY

Thermo Fisher Scientific Inc. ("TMO") is an elite, wide-moat franchise (5.0/5 moat quality) exiting the 2023–2024 biopharma destocking trough with accelerating organic momentum (+6% organic revenue growth in Q3 2026), raised FY2026 guidance ($47.7B–$48.2B revenue; $25.13–$25.43 adjusted EPS), and an expanded **$255 billion TAM** following the $3.87B Solventum Filtration & Separation and $9.10B Clario Holdings acquisitions.

**However, valuation discipline dictates initiating coverage with a SELL rating and a 12-month Price Target of $596.00 (-12.7% price downside / -12.4% total return vs. $683.04 close on November 27, 2026).** Following a sharp ~31% rally into Q3 2026 earnings that lifted shares within 5% of their 52-week high ($721.63), TMO trades at **24.7x FY2027E Non-GAAP Adjusted EPS ($27.69)** and **25.0x LTM GAAP EBITDA ($11,573M; EV $289.4B)** against an elevated **4.93% 10-year U.S. Treasury yield** (+87 bps YoY). Under our 50% DCF / 50% Trading Comparables framework, intrinsic cash-flow value sits materially below the current quote, and even our Bull Case ($685.35 blended target) implies essentially flat upside from today's level. We view the **$575–$595** zone as fair value and would revisit a constructive stance on pullbacks toward **$520–$550** (offering a >=15% margin of safety) or a meaningful (>75 bps) decline in long-term sovereign yields.

| Valuation Methodology | Weight | Low ($/sh) | Base ($/sh) | High ($/sh) | Weighted Base ($) | Implied Upside / (Downside) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (Mid-Year)** | 30% | $415.77 | $480.33 | $565.06 | $144.10 | -29.7% |
| **DCF — Exit EV/EBITDA Multiple (EOY)** | 20% | $587.68 | $633.18 | $680.53 | $126.64 | -7.3% |
| **Trading Comps — EV / LTM EBITDA** | 25% | $535.22 | $607.59 | $743.45 | $151.90 | -11.1% |
| **Trading Comps — Fwd NTM Adj. P/E** | 25% | $616.95 | $691.63 | $885.93 | $172.91 | +1.3% |
| *Precedent M&A Cross-Check (18.0x–22.0x)* | *0%* | *$465.41* | *$518.24* | *$589.72* | *$0.00* | *-24.1%* |
| **Blended 12-Month Target Price** | **100%** | **$530.31** | **$595.54** | **$712.97** | **$595.54 -> $596.00** | **-12.7% (-12.4% Total)** |

*Source: `TMO_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab), market close November 27, 2026. All forward projections `[ASSUMPTION]`.*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### 2.1 Weighted Average Cost of Capital (WACC = 8.53%)

We construct a 3-tranche **gross-capitalization WACC** (`E + D + P`, strictly excluding Non-Controlling Interest which is deducted in the equity bridge) on the `WACC` tab:

| WACC Component | Value | Weight / Basis | Source & Rationale |
|---|---:|---:|---|
| Risk-Free Rate (`Rf`) | 4.93% | Spot 10Y UST | U.S. Treasury 10Y Yield (`^TNX` / FRED DGS10) as of Nov 27, 2026 |
| Levered Equity Beta (`β`) | 0.85x | 5Y Monthly | Yahoo Finance (`0.845`) reflecting recurring consumables/CRO/CDMO stability |
| Equity Risk Premium (`ERP`) | 5.00% | Implied Market ERP | Damodaran / Kroll institutional ERP in ~4.9% rate regime `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **9.18%** | `4.93% + 0.85 × 5.00%` | CAPM Formula |
| Pre-Tax Marginal Cost of Debt (`Kd`) | 5.75% | `Rf + 82 bps` | Moody's A2 (upgraded Nov 2025) / S&P A- USD senior note spread `[ASSUMPTION]` |
| Marginal Statutory Tax Rate | 21.00% | U.S. Federal Rate | Marginal interest tax shield |
| **After-Tax Cost of Debt** | **4.54%** | `5.75% × (1 - 21%)` | Formula |
| Market Cap (`E`) / Gross Debt (`D`) / Pref (`P`) | $254,378M / $41,370M / $0M | 86.01% / 13.99% / 0.00% | Gross Cap = $295,748M (`Sum = 100.00%`) |
| **Weighted Average Cost of Capital (WACC)** | **8.53%** | `86.01%×9.18% + 13.99%×4.54%` | Linked live to `DCF!C19` (`DCF_WACC`) |

### 2.2 Explicit 5-Year Unlevered Free Cash Flow Projections (Base Case)

All explicit UFCF lines link live from our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`). Stock-based compensation (~0.72% of revenue, $345M–$438M/yr) is **retained as a real economic expense** inside GAAP EBIT and UFCF (not added back). Base Case projects a **6.4% 5-year revenue CAGR** ($44,556M FY2025A -> $47,925M FY2026E -> $60,787M FY2030E), GAAP EBIT margin expanding **+615 bps** from 17.4% to 23.5% (Non-GAAP Adjusted Operating Margin expanding +380 bps from 22.7% to 26.5%) on PPI productivity, Clario synergies, and intangible amortization step-downs, while the effective tax rate normalizes from 11.0% to 14.5% for OECD Pillar Two `[ASSUMPTION]`:

| UFCF Schedule ($M) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| Total Revenue | $44,556 | $47,925 | $50,956 | $54,161 | $57,433 | $60,787 | 6.4% CAGR |
| GAAP Operating Income (EBIT) | $7,746 | $8,863 | $10,097 | $11,384 | $12,763 | $14,305 | 13.1% CAGR |
| Effective Cash Tax Rate (%) | 7.5% | 11.0% | 12.5% | 13.5% | 14.0% | 14.5% | — |
| **NOPAT** | **$7,166** | **$7,888** | **$8,835** | **$9,847** | **$10,976** | **$12,230** | — |
| (+) Depreciation of PP&E | $1,050 | $1,270 | $1,350 | $1,435 | $1,522 | $1,611 | — |
| (+) Acquisition Intangible Amortization | $1,730 | $1,920 | $1,980 | $1,940 | $1,825 | $1,500 | — |
| (-) Capital Expenditures (CapEx) | $(1,525) | $(1,677) | $(1,733) | $(1,787) | $(1,838) | $(1,945) | — |
| (-) Change in Net Working Capital (ΔNWC) | $(1,497) | $(150) | $(231) | $(236) | $(225) | $(309) | — |
| **Unlevered Free Cash Flow (UFCF)** | **$6,924** | **$9,251** | **$10,202** | **$11,199** | **$12,260** | **$13,087** | **$55,999M** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 8.53%`) | — | 0.9599 | 0.8844 | 0.8149 | 0.7509 | 0.6918 | — |
| **Present Value of Explicit UFCF** | — | **$8,880** | **$9,023** | **$9,126** | **$9,206** | **$9,054** | **$45,289M** |
| *Memo: GAAP EBITDA (`EBIT + D&A`)* | *$10,526* | *$12,053* | *$13,427* | *$14,759* | *$16,110* | *$17,416* | *10.6% CAGR* |

### 2.3 Terminal Value, Complete Equity Bridge & TV % of EV Diagnostic

- **Perpetuity Growth Method (Primary, 30% Target Weight):** Using Base Terminal Growth **`g = 3.00%`** (`< 8.53%` WACC, `<= 3.5%` institutional cap, below `4.93%` 10Y Treasury yield `[ASSUMPTION]`), Undiscounted TV = `$13,087M × 1.03 / (8.53% - 3.00%) = $243,701M`. Discounted consistently on a **mid-year perpetuity basis** (`1 / (1.0853)^4.5 = 0.6918`), **PV of Terminal Value = `$168,599M`** and **Implied Enterprise Value = `$213,888M`**.
- **TV % of EV Diagnostic Disclosure:** Terminal Value represents **78.8%** of Perpetuity Enterprise Value — above the 50%–70% mature-company diagnostic benchmark (as flagged by `validate_dcf.py`). In strict compliance with institutional modeling standards, we **do not** artificially tune WACC or `g` to force TV/EV below 70%; rather, the 78.8% proportion reflects Thermo Fisher's durable, long-duration compounding cash-flow profile over a 5-year explicit forecast horizon and is explicitly cross-checked via Exit Multiple TV and Trading Comparables.
- **Exit Multiple Method (Cross-Check, 20% Target Weight):** Applying a mature **19.5x** exit EV/GAAP EBITDA multiple (`[ASSUMPTION]`, a ~3.1x discount to the current 8-peer LTM median of 22.6x) to FY2030E GAAP EBITDA ($17,416M) yields Undiscounted Exit TV = `$339,602M`. Discounted strictly at **end-of-year `N = 5.0`** (`1 / (1.0853)^5.0 = 0.6641`), **PV of Exit TV = `$225,525M`** and **Implied EV = `$270,814M`** (implying a 4.50% perpetual growth rate — highlighting how aggressive the market's current multiple is relative to a 4.93% risk-free rate!).
- **Complete Enterprise-to-Equity Bridge & TSM Diluted Shares:** Starting from Q3 2026 Form 10-Q actuals (`Sept 26, 2026`): Less Total Gross Debt (`-$41,370M`, excluding ASC 842 operating leases since lease rent is expensed in UFCF), Less Preferred Stock (`$0M`), Less Non-Controlling Interest & Redeemable NCI (`-$134M` = `$128M` RNCI + `$6M` Equity NCI), Plus Cash & Short-Term Investments (`+$6,061M` = `$5,461M` Cash + `$600M` STI), Plus Unconsolidated Equity Investments (`+$438M`, FY2025 10-K Note 2) = **Net Bridge Adjustment of `-$35,005M`**. Dividing Implied Equity Value by **372.42M TSM Fully Diluted Shares** (`370.516M` basic Q3'26 + `0.800M` unvested RSUs + `1.105M` net ITM options from 4.30M options @ `$507.59` strike) yields:
  - **Perpetuity Growth DCF Implied Price:** **`$480.33`** (`-29.7%` vs. `$683.04`; Implied Exit EV/EBITDA `14.0x`).
  - **Exit Multiple DCF Implied Price:** **`$633.18`** (`-7.3%` vs. `$683.04`).

### 2.4 Live-Formula 5×5 Sensitivity Matrices

**Table A: Perpetuity DCF Implied Share Price ($) — WACC vs. Terminal Growth Rate (`g`)**

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.53% (-100 bps)** | $546.84 | $575.16 | $606.61 | $641.73 | $681.21 |
| **8.03% (-50 bps)** | $489.01 | $511.96 | $537.19 | $565.06 | $596.00 |
| **8.53% (Base WACC)** | $440.78 | $459.70 | **[$480.33]** | $502.91 | $527.73 |
| **9.03% (+50 bps)** | $399.95 | $415.77 | $432.90 | $451.52 | $471.82 |
| **9.53% (+100 bps)** | $364.93 | $378.33 | $392.75 | $408.32 | $425.18 |

*Key Takeaway:* Even at the most generous corner (`7.53%` WACC / `3.50%` terminal growth — requiring ~100 bps of Treasury yield compression), Perpetuity DCF reaches **$681.21**, essentially matching today's **$683.04** share price!

**Table B: Exit Multiple DCF Implied Share Price ($) — WACC vs. Exit EV/EBITDA Multiple**

| WACC \ Exit Multiple | 17.5x | 18.5x | **19.5x (Base)** | 20.5x | 21.5x |
|---|---:|---:|---:|---:|---:|
| **7.53% (-100 bps)** | $599.69 | $632.21 | $664.74 | $697.26 | $729.79 |
| **8.03% (-50 bps)** | $585.19 | $616.97 | $648.75 | $680.53 | $712.31 |
| **8.53% (Base WACC)** | $571.07 | $602.13 | **[$633.18]** | $664.23 | $695.29 |
| **9.03% (+50 bps)** | $557.33 | $587.68 | $618.03 | $648.38 | $678.73 |
| **9.53% (+100 bps)** | $543.95 | $573.61 | $603.28 | $632.94 | $662.60 |

---

## 3. COMPARABLE COMPANY ANALYSIS (TRADING COMPS)

We benchmark Thermo Fisher against **8 publicly traded Life Sciences Tools & Biopharma Services peers** (market data as of November 27, 2026 via Yahoo Finance & primary SEC filings): Danaher (`DHR`), Agilent (`A`), Mettler-Toledo (`MTD`), Bio-Rad (`BIO`), Revvity (`RVTY`), Avantor (`AVTR`), Illumina (`ILMN`), and IQVIA (`IQV`). *(Note: Waters Corp. `WAT` is analyzed qualitatively in Task 1 but excluded from quantitative LTM statistical quartiles because its February 9, 2026 $18.8B Reverse Morris Trust merger with BD Biosciences & Diagnostic Solutions distorts reported LTM revenue vs. post-merger market capitalization.)*

| Company (Ticker) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | NTM Rev Growth | Gross Margin | EBITDA Margin | EV / LTM EBITDA | Fwd NTM P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Danaher Corp. (`DHR`) | $161,031 | $183,131 | $25,608 | +10.4% | 59.4% | 32.2% | 22.2x | 24.6x |
| Agilent Technologies (`A`) | $50,747 | $52,550 | $7,551 | +14.3% | 54.6% | 26.2% | 26.6x | 23.9x |
| Mettler-Toledo (`MTD`) | $33,426 | $35,397 | $4,198 | +6.0% | 59.2% | 29.8% | 28.3x | 31.6x |
| Bio-Rad Laboratories (`BIO`) | $9,740 | $9,439 | $2,593 | +0.5% | 52.2% | 15.8% | 23.0x | 36.6x |
| Revvity, Inc. (`RVTY`) | $16,888 | $19,060 | $2,942 | +3.2% | 55.9% | 30.7% | 21.1x | 25.4x |
| Avantor, Inc. (`AVTR`) | $9,934 | $13,153 | $6,636 | +3.4% | 31.6% | 14.3% | 13.9x | 16.5x |
| Illumina, Inc. (`ILMN`) | $31,108 | $32,084 | $4,539 | +9.3% | 67.7% | 25.2% | 28.1x | 33.3x |
| IQVIA Holdings (`IQV`) | $41,099 | $54,991 | $17,311 | +7.5% | 33.1% | 18.0% | 17.6x | 17.6x |
| **Maximum** | — | — | — | **+14.3%** | **67.7%** | **32.2%** | **28.3x** | **36.6x** |
| **75th Percentile** | — | — | — | **+9.5%** | **59.3%** | **30.0%** | **27.0x** | **32.0x** |
| **Peer Median** | — | — | — | **+6.7%** | **55.3%** | **25.7%** | **22.6x** | **25.0x** |
| **25th Percentile** | — | — | — | **+3.3%** | **47.4%** | **17.5%** | **20.2x** | **22.3x** |
| **Minimum** | — | — | — | **+0.5%** | **31.6%** | **14.3%** | **13.9x** | **16.5x** |
| **Thermo Fisher (`TMO`) — Target** | **$254,378** | **$289,383** | **$47,351** | **+7.6%** | **41.3%** | **24.4%*** | **25.0x*** | **24.7x** |

*\*Note: TMO LTM EBITDA ($11,573M, 24.4% margin) and EV/LTM EBITDA (25.0x) reflect strict GAAP EBITDA (`EBIT + Depr + Amort`, SBC expensed, pre-restructuring add-back); on Non-GAAP Adjusted EBITDA (~$12.1B), TMO trades at ~23.9x LTM.*

**Comps Implied Valuation:**
- **EV / LTM GAAP EBITDA (25% Weight):** Applying Peer 25th (`20.2x`), Median (`22.6x`), and 75th (`27.0x`) multiples to TMO's LTM GAAP EBITDA (`$11,573M`) plus Net Equity Bridge (`-$35,005M`) ÷ `372.42M` shares implies **`$535.22 – $607.59 – $743.45`**. Trading at `25.0x` GAAP EBITDA, TMO already carries a ~2.4x premium to peer median despite lower consolidated gross/EBITDA margins than pure-play tools leaders (`DHR`, `MTD`, `RVTY`) due to distribution/CRO mix.
- **Forward NTM Adjusted P/E (25% Weight):** Applying Peer 25th (`22.3x`), Median (`25.0x`), and 75th (`32.0x`) Forward P/E multiples to our FY2027E Non-GAAP Adjusted EPS (`$27.69`) implies **`$616.95 – $691.63 – $885.93`**, confirming that on a relative P/E basis TMO is fairly valued right near peer median (`24.7x` vs. `25.0x`), offering minimal relative-multiple re-rating upside.

### Precedent M&A Cross-Check (0% Weight)
Recent sector transactions — including Thermo Fisher's own acquisitions of **PPD** (~16.5x EBITDA, 2021) and **Clario Holdings** (~19.7x EBITDA, closed March 2026) and **Waters/BD Biosciences** (~17.5x–18.5x EBITDA, closed February 2026) — bracket **18.0x–22.0x LTM EBITDA**, implying `$465.41 – $518.24 – $589.72/sh` for TMO. Because an acquisition of a $254B market-cap industry consolidator is effectively impossible, we assign **0% weight** and show Precedents solely as a reference cross-check.

---

## 4. BEAR / BASE / BULL SCENARIO CROSS-CHECK

Each scenario was run live through our integrated 9-tab workbook via `Scenarios!C4` (`Case = 1 / 2 / 3`) and verified with `0.00` Balance Sheet check via LibreOffice:

| Scenario | Probability | 5Y Rev CAGR | FY30E Adj. EBIT Margin | FY30E Adj. EPS | FY30E FCF ($M) | DCF Avg (Perp/Exit) | Blended Target ($/sh) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | 20% | 4.1% | 24.1% | $27.78 | $9,702 | $387.97 | $494.44 | $98.89 |
| **Base Case (`Case=2`)** | 60% | 6.4% | 26.5% | $37.66 | $13,221 | $556.75 | $595.54 | $357.32 |
| **Bull Case (`Case=3`)** | 20% | 8.0% | 28.7% | $43.46 | $15,084 | $710.09 | $685.35 | $137.07 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | — | **$593.28** |

The probability-weighted expected value (**$593.28**) reconciles within $2.26 of our Base Blended 12-Month Target Price (**$596.00**), reinforcing the skewed risk/reward profile at `$683.04`: downside to our Bear Case is **-27.6%** (`$494`), while upside even to our Bull Case (`$685`) is just **+0.3%**.

---

## 5. KEY CATALYSTS & RISKS TO OUR SELL RATING

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Initial FY2027 Guidance (Late January 2027):** Critical test of whether organic growth can sustain 5%–6%+ and whether FY2027 adjusted EPS guidance clears the elevated ~$27.75–$28.00 consensus bar alongside post-Clario interest expense step-ups.
2. **FY2027 U.S. Federal / NIH Budget Finalization (Q1 2027):** Clarity on NIH appropriations and university indirect-cost rules will dictate whether Academic & Government (~14% of revenue) inflects positive or remains an overhang.
3. **Clario Holdings First-Year Integration & Synergy Proof-Points (Q1–Q3 2027):** Anniversary of the March 24, 2026 closing ($9.1B deal); investors will scrutinize cross-selling win rates with PPD and tracking toward the $0.45 Year-1 adjusted EPS accretion and $175M Year-5 synergy targets.
4. **Post-Clario Debt Refinancing & Deleveraging Trajectory ($3.18B maturing in 2027):** Execution of 2027 debt maturities vs. discretionary share buyback pace under new CFO Jim Meyer.

### Key Upside Risks (What Could Invalidate Our SELL Rating)
1. **Sharp Sovereign Yield Compression:** A >100 bps decline in the 10-year U.S. Treasury yield (from 4.93% back toward ~3.75%–3.90%) would reduce TMO's WACC by ~100 bps, lifting Perpetuity DCF from $480 to ~$607/sh and supporting sustained 27x–29x forward P/E multiples.
2. **Faster-Than-Expected Biopharma & AI-Driven Organic Acceleration:** If biotech funding surges and AI-accelerated drug discovery pushes TMO's organic growth above its 7% Investor Day target to 8%–9% across FY2027E–FY2028E, EPS revisions could lift fair value above $700/sh.
3. **Accretive Bolt-On M&A or Rapid Deleveraging:** Faster-than-expected Clario revenue synergies or higher-margin mix shift post-Microbiology divestiture could drive adjusted operating margins above 27% ahead of schedule.

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All model outputs reconciled to `research/companies/TMO/models/TMO_Financial_Model_2026-11-28.xlsx` (recalculated via LibreOffice, 0 errors, `validate_dcf.py` PASS).*
