DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: BlackRock, Inc. (NYSE: BLK)

**Date:** 2026-11-28  
**Rating:** **HOLD** *(Standardized Scale: Buy ≥ +15.0% | Hold -10.0% to +15.0% | Sell ≤ -10.0% 12M Expected Total Return)*  
**Current Share Price (as of 2026-11-27):** $1,166.96  
**12-Month Price Target:** **$1,200.00** *(+2.8% Price Upside + 2.1% Forward Dividend Yield = **+4.9% Implied 12M Total Return**)*  
**Scenario Targets (Bear / Base / Bull):** **$905.00** (-22.4%) / **$1,200.00** (+2.8%) / **$1,520.00** (+30.3%)  
**Probability-Weighted Expected Value (25% / 55% / 20%):** **$1,190.54** (+2.0% price return / +4.1% total return)  
**52-Week Range:** $917.39 – $1,242.12  
**Economic Market Cap (164.5M Diluted Shares incl. Subco Units):** $191,965M ($192.0B)  
**Corporate Enterprise Value (Excl. Separate Accounts & CIPs):** $192,022M ($192.0B)  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage of **BlackRock, Inc. (NYSE: BLK)** with a **HOLD** rating and a **12-Month Price Target of $1,200.00**, representing **+2.8% price upside** and **+4.9% total return** (including BlackRock's ~2.1% forward dividend yield of $24.30/share in FY2027E `[ASSUMPTION]`) from the November 27, 2026 closing price of $1,166.96.

BlackRock represents one of the highest-quality, widest-moat franchises in global financial services (Moat Score: 4.8/5.0). Having completed its $28.3 billion private-markets and data super-pivot (GIP, Preqin, HPS Investment Partners), BlackRock now manages **$15.49 trillion in AUM**, delivered **$868.6 billion in LTM net inflows** (10% organic base fee growth), and expanded its As-Adjusted Operating Margin to a record **47.8% in Q3 2026** (Q3 2026 Form 10-Q; Q3 2026 Earnings Release, 2026-10-14). However, following a strong multi-year re-rating—and against a **4.94% 10-year U.S. Treasury yield** (`^TNX`, Nov 27, 2026) driving a **10.78% WACC**—the stock already prices in substantial private-markets and Aladdin execution at **18.5x our FY2027E As-Adjusted Diluted EPS of $63.13** (vs. 12.5x blended peer median). Our primary intrinsic **Perpetuity Growth DCF yields $1,025.46 (-12.1%)**, while our **Exit Multiple DCF ($1,326.18)** and **Forward Comps ($1,231–$1,280)** point to fair value right around **$1,200**. Disciplined long-term investors should monitor pullbacks toward the **$1,000–$1,050** intrinsic floor for a more compelling risk-adjusted entry.

### Valuation Summary & Weighting Matrix

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Range / Multiple Basis |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Primary Intrinsic)** | $939.92 | **$1,025.46** | $1,129.79 | 30% | $307.64 | WACC 10.28%–11.28% (±50 bps), g 3.00%–3.50% (±25 bps) |
| **DCF — Exit Multiple (15.0x FY31E EBITDA)** | $1,226.40 | **$1,326.18** | $1,434.48 | 25% | $331.55 | WACC 10.28%–11.28%, Exit Multiple 14.0x–16.0x (EOY t=5.0) |
| **Trading Comps — Forward P/E (FY27E As-Adj EPS)** | $1,104.76 | **$1,231.02** | $1,357.28 | 30% | $369.31 | 17.5x – 19.5x – 21.5x FY2027E As-Adj EPS ($63.13) |
| **Trading Comps — Forward EV/EBITDA (FY27E)** | $1,114.45 | **$1,279.61** | $1,444.76 | 15% | $191.94 | 13.5x – 15.5x – 17.5x FY2027E GAAP EBITDA ($13,584M) |
| *Precedent M&A Cross-Check (Reference Only)* | *$1,048.55* | *$1,179.67* | *$1,310.78* | *0%* | *$0.00* | *16.0x – 18.0x – 20.0x LTM EBITDA (M&A unlikely for BLK)* |
| *52-Week Trading Range (Reference Only)* | *$917.39* | *$1,166.96* | *$1,242.12* | *0%* | *$0.00* | *NYSE 52-week range as of 2026-11-27* |
| **Blended 12-Month Target Price** | **$1,087.17** | **$1,200.43** | **$1,321.48** | **100%** | **$1,200.43** | **Rounded 12M Target: $1,200.00 (+2.8% / +4.9% TR → HOLD)** |

*Source: `BLK_Financial_Model_2026-11-28.xlsx` (`Valuation Summary`, `DCF`, `Comparable Companies`), recalculated via LibreOffice and validated via `validate_dcf.py` (status: PASS).*

---

## 2. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### WACC Build (3-Tranche Gross Capitalization `E + D + P`)

We compute BlackRock's WACC strictly on a **gross-capitalization basis (`E + D + P`)** per institutional standards, explicitly including BlackRock's **7.6 million exchangeable HPS Subco Units** inside the fully diluted economic share count (`164.5M` diluted shares per Q3 2026 Form 10-Q Note 17) so equity market value (`E = $191,965M`) and per-share DCF equity value are 100% consistent:

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury yield (`^TNX`) closing 2026-11-27 (yfinance) |
| Raw 5Y Monthly Equity Beta | 1.382 | 5-Year monthly regression vs. S&P 500 (yfinance, 2026-11-27) |
| Blume-Adjusted Forward Beta (`β`) | **1.26** | Institutional Blume adjustment (`0.67 × 1.382 + 0.33 × 1.0`) `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. ERP in ~4.9% risk-free rate regime `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **11.22%** | `4.94% + 1.256 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | 5.55% | `Rf 4.94% + 61 bps` Moody's Aa3 / S&P AA- senior note spread `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | 24.50% | Base effective tax rate (Q3 2026 As-Adj ETR 24.2%; Q4 26 guide ~25%) |
| **After-Tax Cost of Debt** | **4.19%** | `5.55% × (1 - 24.50%)` |
| Economic Equity Value (`E`) | $191,965M | `$1,166.96 × 164.5M` diluted shares (incl. 7.6M Subco Units) |
| Corporate Gross Debt (`D`) | $12,740M | Q3 2026 Form 10-Q LT Borrowings carrying value (excludes Sep Acct/CIPs) |
| Preferred Stock (`P`) | $0M | Zero preferred stock outstanding per Q3 2026 Form 10-Q |
| **Gross Capital Structure Weights (`E / D / P`)** | **93.78% / 6.22% / 0.00%** | Total Gross Cap = `$204,705M` (weights sum to 100.00%) |
| **Calculated WACC (`DCF_WACC`)** | **10.78%** | `(93.78% × 11.22%) + (6.22% × 4.19%)` |

### 5-Year Explicit Unlevered Free Cash Flow (FY2027E–FY2031E)

Because the valuation date is November 28, 2026 (essentially year-end 2026), our explicit 5-year DCF horizon spans **FY2027E through FY2031E** (`t = 1..5`), avoiding any double-counting of realized 2026 cash flows. Crucially, **Stock-Based Compensation (SBC) remains fully expensed inside GAAP EBIT** (never added back to UFCF), while non-cash purchase-accounting **intangible amortization** ($1,040M in FY2027E tapering to $720M in FY2031E) is properly added back alongside PP&E/software depreciation to reflect true corporate unlevered cash generation `[ASSUMPTION]`:

| Unlevered Free Cash Flow ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| Total GAAP Revenue | $31,392 | $33,974 | $36,795 | $39,880 | $43,255 | +8.3% CAGR |
| GAAP Operating Income (EBIT — SBC Expensed) | $12,089 | $13,445 | $14,758 | $16,189 | $17,750 | +10.1% CAGR |
| Less: Cash Taxes on EBIT (24.5%) | ($2,962) | ($3,294) | ($3,616) | ($3,966) | ($4,349) | — |
| **NOPAT** | **$9,127** | **$10,151** | **$11,142** | **$12,223** | **$13,401** | — |
| Plus: Depreciation & Amortization (incl. Intangibles) | $1,495 | $1,453 | $1,414 | $1,378 | $1,347 | — |
| Less: Capital Expenditures (1.5% of Rev) | ($471) | ($510) | ($552) | ($598) | ($649) | — |
| Plus / (Less): Change in Corporate Working Capital | $20 | $26 | $28 | $31 | $34 | — |
| **Unlevered Free Cash Flow (UFCF)** | **$10,172** | **$11,120** | **$12,032** | **$13,033** | **$14,133** | **$60,490** |
| *Memo: GAAP EBITDA (EBIT + Total D&A)* | *$13,584* | *$14,898* | *$16,172* | *$17,567* | *$19,097* | — |
| Mid-Year Discount Period (`t - 0.5`) | 0.50 | 1.50 | 2.50 | 3.50 | 4.50 | — |
| **Present Value of Explicit UFCF (@ 10.78% WACC)** | **$9,664** | **$9,538** | **$9,316** | **$9,109** | **$8,912** | **$46,538** |

### Terminal Value, Corporate Equity Bridge & TV Diagnostic Disclosure

- **Method A — Perpetuity Growth (Primary, `g = 3.25%`, mid-year consistent `(1 + WACC)^4.5`):**
  - Undiscounted Terminal Value = `$14,133M × 1.0325 / (10.78% - 3.25%)` = **$193,736M** (implying a conservative `10.1x` FY2031E Exit EV/EBITDA).
  - Present Value of Terminal Value (`t = 4.5`) = **$122,207M**.
  - **Implied Enterprise Value** = `$46,538M + $122,207M` = **$168,745M**.
  - **Diagnostic Disclosure on Terminal Value % of EV:** Terminal Value represents **72.4% of Enterprise Value**, modestly above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental `10.78%` WACC and `3.25%` terminal growth rate rather than tuning assumptions to silence the warning; a ~72% TV share is economically normal for an asset-light compounder growing revenue at ~8% and UFCF at ~8.6% through FY2031E, and we cross-check rigorously via Exit Multiple TV and Trading Comps below.
- **Method B — Exit EV/EBITDA Multiple (Cross-Check, `15.0x` FY2031E EBITDA, strict end-of-year `(1 + WACC)^5.0`):**
  - Undiscounted Terminal Value = `$19,097M × 15.0x` = **$286,457M**.
  - Present Value of Terminal Value (`t = 5.0`) = **$171,676M**.
  - **Implied Enterprise Value** = `$46,538M + $171,676M` = **$218,214M** (implying a `5.57%` perpetuity growth rate, reflecting public-market multiples' richer premium for high-margin private-markets & Aladdin cash flows).
- **Clean Corporate Enterprise-to-Equity Bridge (Q3 2026 Form 10-Q, Excl. Separate Accounts & CIPs):**
  - Less: Corporate Long-Term Borrowings (`-$12,740M`)
  - Less: Contingent Consideration Liabilities (`-$5,858M` — Level 3 GIP/HPS deferred earnouts not yet in diluted shares)
  - Less: Preferred Stock & Economic NCI (`$0M` — CIP NCI `$4,204M` belongs to fund LPs matched by excluded CIP assets; Subco NCI `$5,440M` is fully captured via `7.6M` Subco Units inside `164.5M` diluted shares)
  - Plus: Corporate Cash & Cash Equivalents Excl. CIPs (`+$12,090M`, stripping out `$787M` CIP cash)
  - Plus: Corporate Net Economic Seed & Co-Investments (`$4,851M`) + Corporate Equity-Method Investments (`$1,600M`, incl. ~21% iCapital) = `+$6,451M`
  - **Net EV-to-Equity Bridge Adjustment = `-$57M`**
  - **Perpetuity DCF Implied Equity Value** = `$168,688M ÷ 164.5M` shares = **$1,025.46 / share** (`-12.1%` vs. current `$1,166.96`)
  - **Exit Multiple DCF Implied Equity Value** = `$218,157M ÷ 164.5M` shares = **$1,326.18 / share** (`+13.6%` vs. current `$1,166.96`)

### Live 5×5 Sensitivity Analysis — Perpetuity Growth DCF ($ / Share)

| WACC \ Terminal Growth (`g`) | 2.75% | 3.00% | **3.25% (Base)** | 3.50% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **9.78%** (-100 bps) | $1,113.81 | $1,146.30 | $1,181.27 | $1,219.02 | $1,259.91 |
| **10.28%** (-50 bps) | $1,040.24 | $1,068.04 | $1,097.82 | $1,129.79 | $1,164.21 |
| **10.78% (Base)** | $975.84 | $999.85 | **[$1,025.46]** | $1,052.83 | $1,082.14 |
| **11.28%** (+50 bps) | $919.01 | $939.92 | $962.13 | $985.77 | $1,010.97 |
| **11.78%** (+100 bps) | $868.49 | $886.83 | $906.24 | $926.82 | $948.69 |

*Note: Center cell (`$1,025.46`) reconciles identically to Base Perpetuity DCF. Every 50 bps reduction in 10-year Treasury yields / WACC adds ~$72/share (+7.0%) to intrinsic equity value, highlighting BLK's rate sensitivity.*

---

## 3. COMPARABLE COMPANY ANALYSIS

We benchmark BlackRock against **8 public peers** across three business buckets that mirror BlackRock's hybrid platform: **Alternative Asset Managers** (`BX`, `KKR`, `APO`, `ARES`), **Traditional Asset Managers** (`TROW`, `BEN`, `IVZ`), and **Investment Tech/Index** (`MSCI`). Market data is verified as of **November 27, 2026** (yfinance):

| Company (Ticker) | Peer Bucket | Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | Op Margin | NTM P/E | EV / LTM Rev | EV / LTM EBITDA |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Blackstone (`BX`) | Alternatives | $121.96 | $150,500 | $122,000 | $15,470 | 49.3% | 16.6x | 7.9x | NM |
| KKR & Co. (`KKR`) | Alternatives | $95.78 | $87,900 | $144,900 | $23,820 | 25.0% | 13.3x | 6.1x | 16.2x |
| Apollo Global (`APO`) | Alternatives | $122.97 | $72,600 | $98,500 | $30,490 | 9.2% | 11.6x | 3.2x | 18.4x |
| Ares Management (`ARES`) | Alternatives | $136.46 | $45,300 | $50,700 | $4,980 | 26.5% | 19.6x | 10.2x | 26.3x |
| T. Rowe Price (`TROW`) | Traditional | $106.57 | $22,700 | $21,000 | $7,700 | 34.2% | 10.5x | 2.7x | 6.9x |
| Franklin Resources (`BEN`) | Traditional | $34.18 | $17,500 | $20,800 | $9,420 | 16.6% | 9.4x | 2.2x | 11.1x |
| Invesco (`IVZ`) | Traditional | $28.99 | $12,700 | $16,600 | $7,140 | 20.6% | 8.8x | 2.3x | 10.4x |
| MSCI Inc. (`MSCI`) | Tech / Index | $637.41 | $45,600 | $52,200 | $3,430 | 55.7% | 28.4x | 15.2x | 25.8x |
| **Maximum** | — | — | **$150,500** | **$144,900** | **$30,490** | **55.7%** | **28.4x** | **15.2x** | **26.3x** |
| **75th Percentile** | — | — | **$76,425** | **$104,375** | **$17,558** | **38.0%** | **17.3x** | **8.5x** | **22.1x** |
| **Median** | — | — | **$45,450** | **$51,450** | **$8,560** | **25.8%** | **12.5x** | **4.7x** | **16.2x** |
| **25th Percentile** | — | — | **$21,400** | **$20,950** | **$6,600** | **19.6%** | **10.3x** | **2.6x** | **10.8x** |
| **Minimum** | — | — | **$12,700** | **$16,600** | **$3,430** | **9.2%** | **8.8x** | **2.2x** | **6.9x** |
| **BlackRock (`BLK`)** | **Integrated Leader** | **$1,166.96** | **$191,965** | **$192,022** | **$28,542** | **45.9%*** | **18.5x** | **6.7x** | **17.8x** |

*\*BLK Operating Margin shown on As-Adjusted basis (45.9% LTM Q3 2026; GAAP 32.5%); BLK NTM P/E based on model FY2027E As-Adjusted Diluted EPS ($63.13); BLK EV/EBITDA based on LTM GAAP EBITDA ($10,784M).*

### Multiple Selection Rationale

BlackRock trades at **18.5x FY2027E As-Adjusted EPS**—a substantial premium to traditional active managers (`8.8x–10.5x`), slightly above Blackstone (`16.6x`), slightly below pure-play private credit leader Ares (`19.6x`), and well below financial-data peer MSCI (`28.4x`). We believe a **19.5x Base NTM P/E** (`17.5x–21.5x` range → **$1,231.02** base) and **15.5x Base Forward EV/EBITDA** (`13.5x–17.5x` range → **$1,279.61** base) are justified by BlackRock's unmatched #1 global scale, 10% organic base fee growth, 46–48% adjusted margins, and rising private-markets/Aladdin revenue mix, while capping upside relative to pure-play SaaS/index peers due to market-beta sensitivity on $15.5T AUM.

---

## 4. SCENARIO ANALYSIS (BEAR / BASE / BULL)

| Scenario | Probability `[ASSUMPTION]` | FY26E–31E Rev CAGR | FY31E As-Adj Op Margin | Terminal `g` / Exit Mult | Perp DCF ($) | Exit DCF ($) | Blended Value ($) | Weighted Contrib. ($) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 2.3% | 43.9% | 2.50% / 13.0x | $683.06 | $856.29 | **$903.49** | $225.87 |
| **Base Case (`Case = 2`)** | 55% | 8.1% | 47.3% | 3.25% / 15.0x | $1,025.46 | $1,326.18 | **$1,200.43** | $660.24 |
| **Bull Case (`Case = 3`)** | 20% | 13.1% | 49.9% | 3.50% / 17.0x | $1,380.92 | $1,910.24 | **$1,522.15** | $304.43 |
| **Probability-Weighted EV** | **100%** | — | — | — | — | — | — | **$1,190.54** |

- **Bear Case ($905 rounded / -22.4%):** Driven by a 2027–2028 equity/credit market drawdown (2.0% annual market return), slower 2.5% organic inflows, steeper -0.40 bps/yr fee drift from Vanguard ETF pressure, private-credit defaults slowing HPS fundraising, and sticky 32.5% core comp ratio.
- **Base Case ($1,200 rounded / +2.8%):** Reflects 4.5% organic net inflows + 4.5% normalized market appreciation (AUM reaching $23.6T by FY2031E; Private Markets to $685B), Technology Services compounding at 12.5%, and steady margin expansion to 47.3%.
- **Bull Case ($1,520 rounded / +30.3%):** Reflects strong risk-on markets (+6.5%/yr), 6.2% organic inflows across iShares Active/FI ETFs and wealth models, accelerated 401(k)/private-wealth adoption of GIP/HPS evergreen vehicles (+19.5% PM AUM growth), Aladdin+Preqin growing 16.5%, and operating leverage lifting As-Adjusted margins to ~50%.

---

## 5. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming 12-Month Catalysts
1. **Q4 2026 & Full-Year 2026 Earnings Release (est. mid-January 2027):** Confirmation of full-year ~$29.4B revenue, Q4 seasonal private-market performance fees, 2027 share repurchase pacing ($550M+/qtr), and annual dividend increase (historically announced in January).
2. **Aladdin + Preqin Unified Private-Markets Product Rollout (1H 2027):** Commercial launches of integrated private-market benchmarks, indices, and Aladdin-Preqin portfolio risk modules accelerating Tech ACV growth back above 14–15%.
3. **401(k) & Wealth-Channel Private-Markets Distribution Milestones (2027):** New wirehouse model-portfolio integrations and target-date (LifePath) private-credit/infrastructure sleeves accelerating progress toward BlackRock's $400B 2030 fundraising target.
4. **U.S. Treasury Yield Normalization (Macro Catalyst):** Every 50 bps decline in the 10-year Treasury yield from today's elevated 4.94% lifts BlackRock's intrinsic DCF value by ~$72/share while simultaneously boosting fixed-income AUM valuations.

### Key Upside & Downside Risks to Our HOLD Rating
- **Downside Risks:** (1) A 15–20% global equity market sell-off directly compressing AUM-linked base fees (~80% of revenue); (2) rising private-credit defaults impairing HPS track records and carry; (3) unexpected departures of GIP/HPS principals or disorderly CEO succession planning; (4) adverse rulings in the 13-state Texas antitrust lawsuit or renewed fee wars with Vanguard.
- **Upside Risks (Would Trigger Upgrade to Buy):** (1) Meaningful drop in long-term interest rates lowering WACC below 10.0%; (2) faster-than-modeled private-market wealth/401(k) inflows pushing organic base fee growth sustainably above 8–10%; (3) a pullback in BLK shares toward **$1,000–$1,050** creating a ≥15% total-return margin of safety.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED].*
