# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: The Coca-Cola Company (NYSE: KO)**
**Date:** November 28, 2026
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Rating:** **SELL** | **12-Month Price Target:** **$80.00** | **Current Price (Nov 27, 2026):** **$97.40**
**Implied Price Return:** **-17.9%** | **Forward Dividend Yield:** **+2.18%** | **Implied 12M Total Return (TSR):** **-15.7%**

---

## 1. Executive Valuation Summary

We initiate draft coverage of **The Coca-Cola Company (NYSE: KO)** with a **SELL** rating (under our standardized rating scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10% 12-month expected total return) and a **12-month blended Price Target of $80.00**, implying **-17.9% price downside** and **-15.7% total shareholder return** (including the $2.12/sh annualized dividend, 2.18% yield) from the November 27, 2026 closing price of **$97.40**.

Our call is strictly a **valuation discipline call on a premier 5.0/5 wide-moat franchise**. Operationally, Coca-Cola is executing at peak form: Q3 2026 organic revenue grew +7% YoY with +5% global unit case volume (led by +16% Coca-Cola Zero Sugar), FY2026 guidance was raised across organic revenue (>=5%), comparable EPS (>=11%), and free cash flow (>=$13.0B), the $6.1B fairlife earnout is fully settled, and yesterday's **November 27, 2026 closing of the 75% CCBA Africa refranchising to Coca-Cola HBC** structurally lifts KO's consolidated gross margin toward ~65%–66% and GAAP operating margin toward 35%–37% by FY2027E–FY2030E.

However, following a **+33.6% 12-month defensive rotation rally** (vs. +7.1% for the S&P 500) that drove KO to an all-time high of $100.56 intraday ($99.48 close on November 16, 2026), shares now trade at **28.0x FY2027E GAAP P/E**, **25.6x LTM EV/EBITDA**, and a **2.18% dividend yield—276 bps below the 4.94% 10-Year US Treasury yield**. Even after crediting KO with **$38.0B of risk-adjusted fair market value for its equity-method investments** (Monster Beverage 21%, CCEP 18%, FEMSA 28%, CCHBC 22%, and retained 25% CCBA), **20.0x terminal EV/EBITDA**, and **a 12% EV/EBITDA quality premium above the 75th percentile of global beverage/staples peers**, our blended fundamental valuation lands at **$79.89 (rounded to $80.00)**. Even our **Bull Case blended valuation ($93.00)** sits 4.5% below today's market price, leaving an asymmetric downside skew if rates remain near 5%, defensive flows normalize, or the pending Eleventh Circuit IRS transfer-pricing ruling breaks unfavorably.

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Key Basis / Assumptions `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $63.79 | **$72.98** | $85.59 | 35% | $25.54 | WACC 7.52%, g 2.75% (±50bps WACC / ±25bps g); implies 16.4x exit EV/EBITDA |
| **DCF — Exit EV/EBITDA Multiple** | $77.21 | **$85.94** | $95.04 | 25% | $21.49 | FY2030E EBITDA ($22,057M) × 20.0x (18x–22x), discounted strictly at N=5.0 |
| **Trading Comps — NTM EV/EBITDA** | $69.16 | **$82.84** | $92.28 | 20% | $16.57 | FY2027E EBITDA ($17,964M) × 19.5x (16.3x–21.7x) + full equity bridge |
| **Trading Comps — NTM P/E** | $70.15 | **$81.48** | $90.01 | 20% | $16.30 | FY2027E Diluted EPS ($3.48) × 23.4x (20.1x–25.9x quality-adjusted) |
| **52-Week Trading Range (Ref. Only)** | $67.27 | $97.40 | $100.56 | 0% | $0.00 | Market reference only (M&A takeover not applicable at $420B mcap) |
| **Blended 12-Month Fair Value** | **$69.49** | **$79.89** | **$90.18** | **100%** | **$79.89** | **Rounded 12M Price Target: $80.00 (-17.9% price / -15.7% TSR → SELL)** |

*Source: Internal draft financial model (`KO_Financial_Model_2026-11-28.xlsx`, `Valuation Summary` tab), verified via `recalc_xlsx.py` and `validate_dcf.py`.*

---

## 2. Discounted Cash Flow (DCF) Analysis

### 2.1 Weighted Average Cost of Capital (WACC = 7.52%)
We compute WACC strictly on a **Gross Capitalization (`E + D + P`)** basis (`WACC` tab), excluding Non-Controlling Interest ($2,161M) from parent WACC weights and deducting NCI in the Enterprise-to-Equity bridge:

| WACC Component | Input / Output | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | 4.94% | 10-Year US Treasury Yield (`^TNX` = 4.936%, Nov 27, 2026) |
| Levered Equity Beta (`β`) | 0.55 | Blume-adjusted 5Y monthly beta vs. S&P 500 (raw 0.27 → Blume 0.51; rounded to 0.55 `[ASSUMPTION]`) |
| Equity Risk Premium (`ERP`) | 5.25% | Institutional US implied ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **7.83%** | `4.94% + 0.55 × 5.25%` |
| Pre-Tax Cost of Debt (`Kd`) | 5.65% | 10Y UST (4.94%) + ~71 bps A+/A1 investment-grade credit spread `[ASSUMPTION]` |
| Marginal Corporate Tax Rate (`t`) | 21.00% | U.S. federal statutory marginal corporate tax rate |
| **After-Tax Cost of Debt** | **4.46%** | `5.65% × (1 - 21.00%)` |
| Cost of Preferred Stock (`Kp`) | 0.00% | Preferred stock = $0M (Q3 2026 10-Q) |
| Market Value of Equity (`E`) | $420,831M | `$97.40 × 4,320.6M` TSM diluted shares (**91.00%** weight) |
| Total Gross Debt (`D`) | $41,619M | Q3 2026 10-Q ($73M ST + $4,923M Curr LT + $36,623M LT; ex-ASC 842 op leases; **9.00%** weight) |
| Preferred Stock (`P`) | $0M | **0.00%** weight (Weight Sum Check = **100.00%**) |
| **Weighted Average Cost of Capital (WACC)** | **7.52%** | `(91.00% × 7.83%) + (9.00% × 4.46%)` |

### 2.2 Explicit 5-Year Unlevered Free Cash Flow Projections (`FY2026E–FY2030E`, Base Case)
All UFCF lines are linked live from our 3-statement model (`Income Statement` and `Cash Flow Statement`). Stock-Based Compensation (~$290M–$330M/yr) is retained as a real operating expense within GAAP EBIT; operating lease rent (~$405M/yr) remains expensed in EBIT (avoiding ASC 842 lease-liability double-counting).

| Unlevered FCF Build ($M) `[ASSUMPTION]` | FY2026E | FY2027E* | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Net Operating Revenues | $51,151 | $49,216 | $51,837 | $54,492 | $57,143 |
| *YoY Revenue Growth (%)* | *+6.7%* | *-3.8%* | *+5.3%* | *+5.1%* | *+4.9%* |
| Gross Profit | $32,020 | $31,892 | $33,798 | $35,747 | $37,714 |
| *Gross Margin (%)* | *62.6%* | *64.8%* | *65.2%* | *65.6%* | *66.0%* |
| **Operating Income (GAAP EBIT)** | **$16,726** | **$17,127** | **$18,402** | **$19,726** | **$21,086** |
| *GAAP Operating Margin (%)* | *32.7%* | *34.8%* | *35.5%* | *36.2%* | *36.9%* |
| Less: Cash Taxes on EBIT | ($3,295) | ($3,425) | ($3,680) | ($3,945) | ($4,217) |
| **NOPAT** | **$13,431** | **$13,702** | **$14,722** | **$15,781** | **$16,869** |
| Plus: Depreciation & Amortization | $1,023 | $837 | $881 | $926 | $971 |
| *Memo: GAAP EBITDA* | *$17,749* | *$17,964* | *$19,284* | *$20,653* | *$22,057* |
| Less: Capital Expenditures | ($2,199) | ($1,723) | ($1,762) | ($1,798) | ($1,829) |
| Less: Change in Net Working Capital (ΔNWC) | $76 | ($591) | $212 | $211 | $152 |
| **Unlevered Free Cash Flow (UFCF)** | **$12,331** | **$12,225** | **$14,052** | **$15,120** | **$16,163** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`7.52%`) | 0.9644 | 0.8969 | 0.8342 | 0.7758 | 0.7215 |
| **PV of Unlevered FCF** | **$11,892** | **$10,965** | **$11,722** | **$11,730** | **$11,661** |

*\*Note: FY2027E reported revenue declines -3.8% solely due to the Nov 27, 2026 CCBA Africa refranchising (-~8% structural A&D headwind), while underlying organic revenue expands +5.3%, Gross Margin steps up +220 bps, and CapEx intensity drops 80 bps.*

### 2.3 Terminal Value, Equity-Method Investments & IRS Tax Dispute Bridge
- **Perpetuity Growth Method (Primary, `g = 2.75%`):** Undiscounted TV = `$16,163M × 1.0275 / (7.52% - 2.75%) = $347,797M`, discounted consistently at mid-year `N - 0.5 = 4.5` → **PV of TV = $250,942M**. Combined with **PV of 5-Year Explicit UFCFs ($57,968M)**, Implied Enterprise Value = **$308,910M** (implying `16.4x` end-of-year FY2030E EBITDA).
  - *TV Concentration Disclosure:* Terminal Value represents **81.2% of Implied EV**, above the 50%–70% mature-company diagnostic benchmark. Per institutional discipline, we **do not** tune WACC or `g` to clear this warning; the high TV share mathematically reflects KO's low 7.52% A+ discount rate and durable multi-decade concentrate annuity, and is cross-checked directly against our Exit Multiple DCF and Trading Comps below.
- **Exit Multiple Method (Cross-Check, `20.0x` FY2030E EBITDA):** Undiscounted TV = `$22,057M × 20.0x = $441,140M`, discounted strictly at end-of-year `N = 5.0` → **PV of TV = $306,927M** → Implied Enterprise Value = **$364,895M**.
- **Complete Enterprise-to-Equity Bridge (Critical KO Adjustments):**
  - Less: Total Gross Debt (Q3 2026 10-Q): **-$41,619M**
  - Less: Preferred Stock: **$0M**
  - Less: Non-Controlling Interest (Q3 2026 10-Q): **-$2,161M**
  - Plus: Cash, Short-Term Investments & Marketable Securities (Q3 2026 10-Q): **+$16,595M**
  - Plus: **Equity Method Investments — Risk-Adjusted Fair Value (`[ASSUMPTION]`): +$38,000M.** Because Equity Income (~$2.0B–$2.1B/yr) sits below EBIT and is excluded from consolidated UFCF, valuing KO's non-consolidated stakes at market value in the bridge avoids omission or double-counting. Per FY2025 10-K Note 6, KO's seven publicly traded equity-method stakes alone had a quoted fair value of **$34,286M** (vs. $13,999M carrying value: Monster Beverage $15,659M, CCEP $7,163M, FEMSA $5,543M, CCHBC $4,051M, CCBJH $822M, CCI $770M, Andina $278M), plus $6,236M of non-public equity-method investees and $850M for the retained 25% CCBA stake = ~$41.4B gross; applying an ~8% tax/illiquidity haircut yields **$38,000M**.
  - Less: **IRS Transfer Pricing Litigation — Probability-Weighted Net Adjustment (`[ASSUMPTION]`): -$4,400M.** KO paid a $6.0B deposit in Sept 2024 ($6,589M incl. accrued interest receivable as of Q3 2026) and faces ~$15.4B of incremental 2010–9M26 exposure if it loses completely at the Eleventh Circuit (oral arguments held June 25, 2026). Weighting a 50% full-win/refund scenario (+$6,589M) and 50% adverse/settlement scenario (-$15,400M) produces a net expected adjustment of **-$4,400M** (~-$1.02/sh; worst-case full loss would shave an additional -$2.55/sh off fair value plus ~3.5% ETR step-up).
  - **Net Equity Bridge Adjustments:** **+$6,415M**
  - **Fully Diluted Shares (TSM):** `4,301.9M` basic + `7.2M` unvested RSUs/PSUs (`$0` strike) + `11.6M` net ITM options (`27.0M @ $55.74`) = **`4,320.6M`**.
  - **Implied Share Price:** **$72.98** (Perpetuity Growth) | **$85.94** (Exit Multiple).

### 2.4 DCF 5×5 Live Sensitivity Table (WACC vs. Terminal Growth Rate, `$ / Share`)

| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75% (Base)** | 3.00% | 3.25% |
|---|---:|---:|---:|---:|---:|
| **6.52% (-100 bps)** | $82.55 | $86.91 | $91.84 | $97.48 | $103.97 |
| **7.02% (-50 bps)** | $74.08 | $77.49 | $81.31 | $85.59 | $90.45 |
| **7.52% (Base WACC)** | $67.22 | $69.96 | **[$72.98]** | $76.34 | $80.09 |
| **8.02% (+50 bps)** | $61.55 | $63.79 | $66.23 | $68.93 | $71.90 |
| **8.52% (+100 bps)** | $56.78 | $58.64 | $60.66 | $62.86 | $65.27 |

*Key Insight:* To justify KO's current **$97.40** stock price via Perpetuity DCF requires simultaneously assuming a **~6.5% WACC** (100 bps below our build—implying a ~150 bps collapse in 10-Year Treasury yields) AND **>=3.0% perpetual nominal growth**.

---

## 3. Comparable Companies Analysis

We benchmark KO against seven liquid, USD-reporting/NYSE-NASDAQ global beverage and mega-cap consumer staples peers (`Comparable Companies` tab, market data as of November 27, 2026):

| Company (Ticker) | Price ($) | Market Cap ($B) | EV ($B) | LTM Rev ($B) | Gross Margin | Op. Margin | EV / LTM Rev | EV / LTM EBITDA | NTM P/E | Div. Yield |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| PepsiCo (PEP) | $144.60 | $197.1 | $238.0 | $98.2 | 54.3% | 16.0% | 2.4x | 12.4x | 16.8x | 4.09% |
| Keurig Dr Pepper (KDP) | $35.45 | $50.6 | $87.9 | $23.1 | 49.6% | 18.3% | 3.8x | 16.3x | 14.0x | 2.60% |
| Monster Beverage (MNST) | $42.59 | $83.4 | $79.8 | $9.6 | 55.3% | 29.8% | 8.3x | 26.6x | 32.8x | 0.00% |
| Celsius Holdings (CELH) | $30.21 | $7.6 | $9.3 | $3.2 | 48.3% | 20.6% | 2.9x | 13.3x | 18.1x | 0.00% |
| Coca-Cola Europacific (CCEP) | $118.06 | $51.8 | $63.0 | $21.4 | 35.6% | 13.6% | 2.9x | 18.0x | 21.3x | 2.13% |
| Mondelez Int'l (MDLZ) | $67.77 | $85.8 | $106.5 | $39.9 | 34.3% | 14.6% | 2.7x | 14.8x | 20.2x | 3.07% |
| Procter & Gamble (PG) | $172.86 | $400.7 | $425.2 | $87.9 | 50.6% | 24.9% | 4.8x | 16.9x | 23.3x | 2.52% |
| **Maximum** | — | $400.7 | $425.2 | $98.2 | 55.3% | 29.8% | 8.3x | 26.6x | 32.8x | 4.09% |
| **75th Percentile** | — | $141.5 | $172.3 | $63.9 | 52.5% | 22.8% | 4.3x | **17.5x** | **22.3x** | 2.84% |
| **Median** | — | $83.4 | $87.9 | $23.1 | 49.6% | 18.3% | **2.9x** | **16.3x** | **20.2x** | 2.52% |
| **25th Percentile** | — | $51.2 | $71.4 | $15.5 | 42.0% | 15.3% | 2.8x | 14.0x | 17.5x | 1.07% |
| **Minimum** | — | $7.6 | $9.3 | $3.2 | 34.3% | 13.6% | 2.4x | 12.4x | 14.0x | 0.00% |
| **The Coca-Cola Co. (KO)** | **$97.40** | **$420.8** | **$448.0** | **$51.1** | **62.3%** | **30.0%** | **8.8x** | **27.4x*** | **28.0x** | **2.18%** |
| *KO Prem. / (Disc.) vs. Median* | — | — | — | — | *+12.7pp* | *+11.7pp* | *+198%* | *+68%* | *+39%* | *-34 bps* |

*\*Note: KO LTM EV/EBITDA shown on GAAP LTM EBITDA ($16,356M) using Market EV ex-equity-investments ($448.0B) for apples-to-apples peer comparability; Yahoo Finance reports 25.6x on adjusted EBITDA. On a full-equity-bridge basis (crediting $38.0B equity investments and -$4.4B IRS adj.), KO trades at 23.1x FY2027E EBITDA.*

**Justified Quality Premium & Comps Valuation:** KO's unmatched 62.3% gross margin (+1,270 bps vs. peer median) and >32%–36% post-CCBA operating margin clearly warrant a **meaningful quality premium** over the peer median (16.3x EV/EBITDA, 20.2x NTM P/E) and even above the 75th percentile (17.5x EV/EBITDA, 22.3x NTM P/E). Applying a **12% premium to peer 75th-percentile EV/EBITDA (`19.5x`)** to FY2027E EBITDA ($17,964M) plus our full equity bridge (+$6,415M) implies **$82.84/sh**. Applying a **5% premium to peer 75th-percentile NTM P/E (`23.4x`)** to FY2027E GAAP Diluted EPS ($3.48) implies **$81.48/sh**. Even on these generous quality-adjusted multiples, KO's current $97.40 share price embeds an unsustainable multiple stretch.

---

## 4. Scenario Analysis & Probability-Weighted Cross-Check

All three scenarios are live-linked via the workbook's single `Case` selector (`Scenarios!C4`):

| Scenario | Probability | FY25–FY30E Rev CAGR* | FY30E EBIT Margin | FY30E Dil. EPS | Perp. DCF | Exit DCF | Blended Target | Implied TSR |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | +1.4% | 34.7% | $3.55 | $55.83 | $66.08 | **$66.00** ($66.38) | -30.1% |
| **Base Case (`Case = 2`)** | 50% | +3.6% | 36.9% | $4.37 | $72.98 | $85.94 | **$80.00** ($79.89) | -15.7% |
| **Bull Case (`Case = 3`)** | 25% | +5.0% | 39.0% | $5.02 | $91.03 | $106.23 | **$93.00** ($93.47) | -2.3% |
| **Probability-Weighted EV** | **100%** | — | — | — | **$73.21** | **$86.05** | **$79.91 → $80.00** | **-15.7%** |

*\*Note: Reported FY2025A–FY2030E revenue CAGR reflects the structural -8% FY2027E step-down from CCBA Africa deconsolidation; underlying post-CCBA organic CAGR (FY2027E–FY2030E) is +3.1% Bear / +5.1% Base / +6.5% Bull.*

---

## 5. Key Catalysts & Risks to Our Rating

### Upcoming Dated Catalysts (Next 12 Months)
1. **Late 2026 / H1 2027 — Eleventh Circuit IRS Transfer Pricing Ruling (`No. 24-13470`):** Binary $22B gross swing event following June 25, 2026 oral arguments. A complete KO victory triggers a $6.6B cash refund and removes the +3.5% ETR overhang (upside risk to our Sell rating); an adverse ruling risks sharp de-rating.
2. **February 2027 — Q4 2026 Earnings & Formal FY2027 Guidance + 65th Consecutive Dividend Increase:** First full-year 2027 P&L framework incorporating the Nov 27, 2026 CCBA deconsolidation (-8% reported revenue / +200 bps margin step-up) and FX headwind.
3. **April 2, 2027 — CFO Handover to David V. Elkins:** External CFO onboarding from Bristol Myers Squibb; investors will monitor updated capital allocation, productivity targets, and buyback cadence.
4. **2027 — Potential India Bottler IPO (Hindustan Coca-Cola Holdings / HCCH):** Potential $1B+ Mumbai public listing unlocking further emerging-market bottling value and refranchising cash.

### Upside Risks to Our SELL Rating
- **Sustained Macro Risk-Off / Sharp Fall in 10Y Treasury Yields:** If 10Y Treasury yields fall from 4.94% toward 3.75%–4.00%, KO's WACC drops ~100 bps to ~6.5%, pushing Perpetuity DCF fair value to **$92–$98/sh**.
- **Sweeping Eleventh Circuit Tax Victory:** Full reversal of the Tax Court opinion restores $6.6B in cash (+$1.53/sh) and eliminates our -$4.4B base-case tax deduction (+$2.55/sh combined positive swing vs. Base Case).
- **Upside Surprise in Emerging-Market Volumes & fairlife:** Sustained +6%–7% organic revenue growth and faster AI-driven SG&A leverage toward our Bull Case ($93–$106/sh Exit DCF).

### Downside Risks Reinforcing Caution
- **Unfavorable IRS Appellate Ruling:** Reinstatement of Tax Court methodology exposes KO to ~$15.4B incremental back taxes/interest + permanent +3.5% ETR increase (-$8 to -$12/sh equity impact).
- **Multiple Reversion Toward Historical Staples Norms:** Reversion from 28.0x toward KO's 10-year average (~22x–23x) or Procter & Gamble's 23.3x NTM P/E directly realizes our $80.00 target.
- **FX Reversal & North America Volume Stagnation:** Renewed USD strength in 2027 alongside GLP-1/functional competition pressuring North American volumes (already flat at 0% in Q3 2026).
