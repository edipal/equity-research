# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Coupang, Inc. (NYSE: CPNG)**
**Report Date:** November 30, 2026 | **Market Data As Of:** November 27, 2026 (NYSE Close)
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Linked Model:** `research/companies/CPNG/models/CPNG_Financial_Model_2026-11-30.xlsx`

---

## 1. Executive Valuation Summary & Recommendation

We initiate coverage on **Coupang, Inc. (`NYSE: CPNG`)** with a **BUY** rating and a **12-Month Target Price of $20.50** (raw blended value: **$20.45**), implying **+25.5% total return** from the November 27, 2026 NYSE closing price of **$16.33** (52-Week Range: **$13.35 – $28.44**; no cash dividend).

| Headline Valuation Metric | Value | Notes / Basis |
|---|---|---|
| **Rating** | **BUY** | Buy >= +15.0% \| Hold -10.0% to +15.0% \| Sell <= -10.0% |
| **Current Share Price (2026-11-27 Close)** | **$16.33** | NYSE: CPNG (USD/KRW spot: 1,343.53) |
| **12-Month Target Price** | **$20.50** | Rounded from $20.45 raw blended target |
| **Implied 12-Month Return** | **+25.5%** | +$4.17/sh upside; 2.6:1 Bull/Bear risk-reward skew |
| **Fully Diluted Shares (TSM)** | **1,857.1M** | 1,792.3M basic + 59.3M unvested RSUs + 5.5M option TSM |
| **Fully Diluted Market Capitalization** | **$30,325.8M** | Basic Market Cap: $29,268.2M (1,792.3M × $16.33) |
| **Total Gross Financial Debt** | **$1,761.0M** | Q3 2026 BS: ST $988M + Curr LT $119M + LT $654M (excl. leases) |
| **Less: Unrestricted Cash & Equivalents** | **($5,444.0M)** | Q3 2026 BS ($96M restricted cash strictly excluded) |
| **Current Enterprise Value (EV)** | **$26,642.8M** | Net Cash: $3,683.0M; Preferred: $0M; NCI: $0M |
| **WACC / Terminal Growth (`g`) / Exit Mult.** | **10.30% / 2.50% / 10.5x** | Gross-Cap WACC (`^TNX` 4.94%); EOY discounting |

### Core Valuation Thesis

At **$16.33/share** ($26.64B Enterprise Value; **0.74x** LTM Q3 2026 EV/Revenue and **0.64x** FY2027E EV/Revenue), the public market is capitalizing three largely quantifiable, non-recurring 2026 shocks — the **$1.2 billion** customer compensation voucher program following the November 2025 data incident, **$410 million** of Q2 2026 PIPC administrative fines, and **$248 million** of Q3 2026 Incheon FC Fire losses — as permanent structural impairment. Yet Q3 2026 operating disclosures confirm that Product Commerce Active Customers rebounded to an all-time record **25.2 million** (+2% YoY) with constant-currency revenue per active customer accelerating back to **+6% YoY ($342)**, while Developing Offerings narrowed its quarterly Adjusted EBITDA loss by **$23 million YoY** (`$(269)M` vs. `$(292)M`) alongside **+27% constant-currency** revenue growth. Even under strictly GAAP-conservative DCF assumptions — expensing 100% of Stock-Based Compensation (zero SBC add-back), modeling full cash payment of the $410M PIPC fine in FY2027E–FY2028E, applying a **10.30% WACC** (incorporating a +50 bps Korea sovereign/FX/regulatory risk premium), and discounting terminal multiples 32%–47% below global e-commerce peers — our blended valuation supports **$20.50/share (+25.5%)**, corroborated by a Sum-of-the-Parts cross-check at **$22.92/share**.

---

## 2. Blended Valuation Methodology & Football Field Reconciliation

We derive our **$20.50** 12-Month Target Price using a three-methodology institutional blend (**50% DCF Perpetuity Growth / 25% DCF Exit Multiple / 25% Global E-Commerce Trading Comps**), supplemented by a **Sum-of-the-Parts (SOTP)** cross-check (0% weight in headline target):

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Range / Multiple Basis |
|---|---|---|---|---|---|---|
| **DCF — Perpetuity Growth** | $16.88 | **$18.81** | $21.32 | **50%** | $9.41 | WACC 10.30% (±50 bps), `g` 2.50% (±50 bps); EOY |
| **DCF — Exit EV/EBITDA Multiple** | $21.11 | **$23.25** | $25.49 | **25%** | $5.81 | 10.5x FY31E GAAP EBITDA (±1.0x), WACC ±50 bps |
| **Global E-Commerce Comps (EV/Rev)** | $17.57 | **$20.90** | $25.36 | **25%** | $5.23 | 0.70x / 0.85x / 1.05x FY27E Rev (vs. 1.60x Peer Med) |
| *SOTP Cross-Check (Memo Only)* | *$17.90* | *$22.92* | *$27.95* | *0%* | *$0.00* | *12.0x PC Adj EBITDA + 0.70x DO Rev - 8.0x SBC + Net Cash* |
| **Blended 12-Month Target Price** | **$18.11** | **$20.45** | **$23.37** | **100%** | **$20.45** | **Rounded Headline Target: $20.50 (+25.5% vs. $16.33)** |

*Source: `CPNG_Financial_Model_2026-11-30.xlsx` (`Valuation Summary`, `DCF`, `Comparable Companies`). All forward metrics tagged `[ASSUMPTION]`.*

---

## 3. WACC Build & Discount Rate Methodology

We compute WACC strictly on a **Gross-Capitalization (`E + D + P`)** basis (`WACC` tab), excluding ASC 842 operating lease obligations ($3,296M) to remain apples-to-apples with GAAP EBIT/UFCF where operating lease rent is fully expensed, and excluding Non-Controlling Interest ($0M post the April 2025 Greenoaks Farfetch buyout):

| WACC Component | Value | Source / Rationale |
|---|---|---|
| Risk-Free Rate (`Rf`) | **4.94%** | US 10-Year Treasury Yield (`^TNX`) closing 4.936% on 2026-11-27 |
| Raw 5Y Monthly Beta (`CPNG` vs. `^GSPC`) | 1.068 | 60 monthly returns OLS regression ending Nov 2026 (`yfinance`: 1.141) |
| **Blume-Adjusted Beta** (`2/3 × Raw + 1/3 × 1.0`) | **1.045** | Standard institutional mean-reversion adjustment |
| US Equity Risk Premium (ERP) | **5.00%** | Institutional forward equity risk premium `[ASSUMPTION]` |
| South Korea Country / FX / Regulatory Risk Premium | **0.50%** | Reflects Aa2/AA Korea sovereign spread, unhedged KRW & KFTC/PIPC risk `[ASSUMPTION]` |
| **Cost of Equity (`Ke = Rf + β_adj × ERP + CRP`)** | **10.66%** | `4.936% + 1.045 × 5.00% + 0.50%` |
| Pre-Tax Marginal Cost of Debt (`Kd_pre`) | **5.50%** | ~56 bps spread over US 10Y (actual ST/LT debt rates 2.87%–4.90%) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate (`T`) | **25.00%** | Normalized Korea statutory (incl. 1% 2026 hike + local surtax) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd_AT`)** | **4.13%** | `5.50% × (1 - 25.0%)` |
| Gross Equity Weight (`E / (E + D + P)`) | **94.51%** | `$30,325.8M / $32,086.8M` |
| Gross Debt Weight (`D / (E + D + P)`) | **5.49%** | `$1,761.0M / $32,086.8M` (Preferred Weight = 0.00%; Sum = 100.00%) |
| **Weighted Average Cost of Capital (WACC)** | **10.30%** | `94.51% × 10.66% + 5.49% × 4.125%` |

---

## 4. Discounted Cash Flow (DCF) Analysis (`FY2027E–FY2031E`)

### Avoiding Double-Counting of Q1–Q3 2026 Cash Burn

Because this report is dated **November 30, 2026** (with Q1–Q3 2026 actuals of $(1,248)M GAAP EBIT and $5,444M unrestricted cash already realized on the September 30, 2026 Balance Sheet), discounting full-year FY2026E cash burn as Year 1 would double-count Q1–Q3 2026 outflows. Accordingly, our 3-statement model explicitly bridges FY2025A → FY2026E (9M actuals + Q4E) → FY2027E–FY2031E, and our 5-year explicit DCF discounts the **five full forward fiscal years `FY2027E–FY2031E`** under **End-of-Year (EOY) discounting (`t = 1..5`)**, with **Stock-Based Compensation strictly expensed** in GAAP EBIT and UFCF (zero SBC add-back).

### Base Case Explicit 5-Year UFCF Projections (`USD Millions`)

| DCF Line Item (`$M`) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / CAGR |
|---|---|---|---|---|---|---|
| **Total Net Revenues** | **$41,338** | **$45,775** | **$50,235** | **$54,616** | **$58,801** | **+9.2% CAGR** |
| *YoY Revenue Growth %* | *11.5%* | *10.7%* | *9.7%* | *8.7%* | *7.7%* | — |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$992** | **$1,785** | **$2,562** | **$3,386** | **$4,234** | **+43.7% CAGR** |
| *GAAP EBIT Margin %* | *2.4%* | *3.9%* | *5.1%* | *6.2%* | *7.2%* | *+480 bps* |
| Less: Cash Taxes on EBIT (25.0% Normalized) | (248) | (446) | (641) | (847) | (1,058) | (3,240) |
| **NOPAT (EBIAT)** | **$744** | **$1,339** | **$1,922** | **$2,540** | **$3,175** | **$9,719** |
| Plus: Depreciation & Amortization | 682 | 769 | 854 | 928 | 1,000 | 4,233 |
| Less: Capital Expenditures (CapEx) | (1,406) | (1,465) | (1,507) | (1,529) | (1,529) | (7,435) |
| Less: Δ Operating NWC (+ Use / - Source)* | (174) | (279) | (561) | (446) | (513) | (1,974) |
| **Unlevered Free Cash Flow (UFCF)** | **$195** | **$922** | **$1,830** | **$2,385** | **$3,159** | **$8,491** |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$1,674* | *$2,554* | *$3,416* | *$4,315* | *$5,233* | *8.9% Term. Mgn* |
| EOY Discount Factor (`WACC = 10.30%`) | 0.9066 | 0.8219 | 0.7451 | 0.6755 | 0.6124 | — |
| **PV of Explicit UFCF** | **$176.8** | **$757.8** | **$1,363.5** | **$1,611.0** | **$1,934.7** | **$5,843.7** |

*\*Note: Negative Δ Operating NWC reflects Coupang's structural negative working-capital float (DPO ~99–101 days vs. DIO 34 days + DSO 3.7 days), net of $205M/yr cash outflows in FY2027E and FY2028E to pay the $410M PIPC administrative fine over six installments.*

### Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Disclosure

| Valuation Bridge Component (`$M`, except per share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) |
|---|---|---|
| Terminal Parameter (`g` / Exit EV/GAAP EBITDA) | **2.50%** | **10.5x** |
| Undiscounted Terminal Value (End of FY2031E) | $41,491.7 | $54,949.5 |
| PV of Explicit 5-Year UFCFs (`FY2027E–FY2031E`) | $5,843.7 | $5,843.7 |
| **PV of Terminal Value (EOY `t = 5.0` @ 10.30%)** | **$25,410.8** | **$33,651.7** |
| **Implied Enterprise Value (EV)** | **$31,254.5** | **$39,495.5** |
| *Terminal Value % of EV (Diagnostic)* | *81.3%* | *85.2%* |
| Less: Total Gross Financial Debt (Q3 2026 BS) | ($1,761.0) | ($1,761.0) |
| Plus: Unrestricted Cash & Equivalents (Excl. $96M Restricted) | $5,444.0 | $5,444.0 |
| **Implied Equity Value** | **$34,937.5** | **$43,178.5** |
| Divided by: Fully Diluted Shares (TSM) | 1,857.1M | 1,857.1M |
| **Implied Share Price ($/share)** | **$18.81** | **$23.25** |
| **Implied Return vs. $16.33** | **+15.2%** | **+42.4%** |
| Cross-Check: Implied Exit Multiple / Implied `g` | **7.9x FY31E EBITDA** | **4.31% Implied `g`** |

**Terminal Value Concentration Disclosure:** Terminal value accounts for **81.3%** of Perpetuity DCF Enterprise Value (above the 50%–70% mature-company diagnostic band). We intentionally retain our fundamental WACC (10.30%) and terminal growth (`2.50%`) without tuning assumptions to compress TV%: elevated terminal concentration is an authentic economic feature of Coupang's post-2026 operating margin inflection (GAAP EBIT rising from 2.4% in FY2027E to 7.2% by FY2031E as Taiwan/Developing Offerings losses narrow from `$(1,059)M` toward breakeven and PIPC fine installments conclude in FY2028E). Cross-checking against Exit Multiple valuation confirms conservatism: our Perpetuity Terminal Value implies just **7.9x** FY2031E GAAP EBITDA — roughly half the **15.5x** global e-commerce peer median.

### Live 5×5 Sensitivity Matrices (`DCF` Tab — Zero What-If Data Tables)

**Table A: Perpetuity DCF Implied Share Price (`WACC × Terminal Growth g`, Center Cell = `$18.81`)**

| WACC \ `g` | 1.50% | 2.00% | **2.50%** | 3.00% | 3.50% |
|---|---|---|---|---|---|
| **9.30%** | $19.42 | $20.47 | $21.67 | $23.05 | $24.68 |
| **9.80%** | $18.21 | $19.11 | $20.14 | $21.32 | $22.68 |
| **10.30%** | $17.14 | $17.93 | **$18.81** | $19.82 | $20.98 |
| **10.80%** | $16.19 | $16.88 | $17.65 | $18.52 | $19.51 |
| **11.30%** | $15.34 | $15.94 | $16.62 | $17.38 | $18.23 |

**Table B: Exit Multiple DCF Implied Share Price (`WACC × Exit EV/GAAP EBITDA`, Center Cell = `$23.25`)**

| WACC \ Exit | 8.5x | 9.5x | **10.5x** | 11.5x | 12.5x |
|---|---|---|---|---|---|
| **9.30%** | $20.59 | $22.40 | $24.20 | $26.01 | $27.82 |
| **9.80%** | $20.19 | $21.96 | $23.72 | $25.49 | $27.25 |
| **10.30%** | $19.80 | $21.53 | **$23.25** | $24.98 | $26.70 |
| **10.80%** | $19.42 | $21.11 | $22.79 | $24.48 | $26.17 |
| **11.30%** | $19.05 | $20.70 | $22.35 | $24.00 | $25.65 |

---

## 5. Comparable Companies & Sum-of-the-Parts Cross-Check

We benchmark Coupang against **10 global e-commerce, regional marketplace, and on-demand delivery peers** (USD-normalized as of November 27, 2026; CNY filers `JD`, `PDD`, and `BABA` converted at spot `USDCNY = 6.6640`):

| Company | Ticker | Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E |
|---|---|---|---|---|---|---|---|---|---|
| Amazon.com, Inc. | AMZN | $254.12 | $2,747,834 | $2,938,449 | $797,455 | 23.0% | 3.7x | 16.0x | 23.7x |
| MercadoLibre, Inc. | MELI | $1,532.92 | $77,714 | $86,500 | $38,523 | 10.2% | 2.2x | 22.0x | 29.1x |
| Sea Limited | SE | $69.11 | $42,329 | $37,667 | $30,319 | 9.3% | 1.2x | 13.3x | 14.9x |
| JD.com, Inc. | JD | $27.35 | $36,936 | $22,837 | $198,675 | 1.5% | 0.1x | 7.7x | 6.3x |
| PDD Holdings Inc. | PDD | $88.43 | $125,871 | $58,254 | $67,653 | 23.3% | 0.9x | 3.7x | 7.0x |
| Alibaba Group | BABA | $89.68 | $223,101 | $199,087 | $160,368 | 12.0% | 1.2x | 10.3x | 9.6x |
| Chewy, Inc. | CHWY | $20.37 | $8,187 | $8,736 | $13,069 | 3.3% | 0.7x | 20.2x | 10.7x |
| Etsy, Inc. | ETSY | $79.49 | $6,853 | $7,621 | $3,010 | 16.9% | 2.5x | 15.0x | 11.4x |
| DoorDash, Inc. | DASH | $167.90 | $73,200 | $70,516 | $17,061 | 10.0% | 4.1x | 41.2x | 22.0x |
| Grab Holdings Ltd. | GRAB | $2.87 | $11,586 | $7,759 | $3,970 | 11.2% | 2.0x | 17.4x | 18.2x |
| **Maximum** | — | — | — | — | — | **23.3%** | **4.1x** | **41.2x** | **29.1x** |
| **75th Percentile** | — | — | — | — | — | **15.7%** | **2.5x** | **19.5x** | **21.1x** |
| **Peer Median** | — | — | — | — | — | **10.7%** | **1.6x** | **15.5x** | **13.1x** |
| **25th Percentile** | — | — | — | — | — | **9.5%** | **0.9x** | **11.1x** | **9.9x** |
| **Minimum** | — | — | — | — | — | **1.5%** | **0.1x** | **3.7x** | **6.3x** |
| **Coupang (LTM Q3 26A)** | **CPNG** | **$16.33** | **$30,326** | **$26,643** | **$36,157** | **-1.8%** | **0.7x** | **NM** | **38.8x** |
| **Coupang (FY27E Norm.)** | **CPNG** | **$16.33** | **$30,326** | **$26,643** | **$41,338** | **4.1%** | **0.6x** | **15.9x** | **38.8x** |

*Source: Yahoo Finance (`yfinance`) as of 2026-11-27; CPNG from `CPNG_Financial_Model_2026-11-30.xlsx`.*

**Relative Multiple Justification:** Because Coupang generates ~75% of revenue from 1P retail sales (structurally lower revenue multiple than pure-play 3P marketplaces like ETSY/MELI/DASH) and faces Korea regulatory/FX and dual-class governance discounts, we apply a conservative **0.85x** target EV/FY2027E Revenue multiple (**47% discount** to the 1.60x peer median; framed between Chewy 0.67x, PDD 0.86x, and Sea 1.24x). Applying **0.70x / 0.85x / 1.05x** to FY2027E Revenue ($41,338M) plus $3,683M Net Cash yields **$17.57 / $20.90 / $25.36 per share**.

**Sum-of-the-Parts (SOTP) Cross-Check (`$22.92/sh` Base; 0% Weight):** Valuing Core Product Commerce at **12.0x** FY2027E Segment Adjusted EBITDA ($3,237M → $38,849M EV), Developing Offerings at **0.70x** FY2027E Revenue ($7,380M → $5,166M EV), deducting **8.0x** capitalized FY2027E SBC ($641M → -$5,126M economic SBC adjustment so SOTP remains strictly GAAP-honest!), and adding **$3,683M Net Cash** yields **$42,572M Equity Value** or **$22.92/share** (range $17.90–$27.95), confirming that at $16.33/share the market assigns effectively negative value to Developing Offerings.

---

## 6. Bear / Base / Bull Scenario Analysis

| Scenario (`Case`) | Prob. | FY26E–31E Rev CAGR | FY31E GAAP EBIT % | FY31E GAAP EBITDA ($M) | DCF Perp ($) | DCF Exit ($) | Comps ($) | **Blended Target ($)** | Return vs. $16.33 |
|---|---|---|---|---|---|---|---|---|---|
| **Bear Case (Case 1)** | 25% | 5.7% | 4.0% | $2,732 | $7.32 | $10.32 | $19.91 | **$11.00** ($11.22 raw) | **-32.6%** |
| **Base Case (Case 2)** | 50% | 9.7% | 7.2% | $5,233 | $18.81 | $23.25 | $20.90 | **$20.50** ($20.45 raw) | **+25.5%** |
| **Bull Case (Case 3)** | 25% | 12.1% | 9.9% | $7,672 | $30.63 | $39.00 | $21.49 | **$30.50** ($30.44 raw) | **+86.8%** |
| **Prob.-Weighted EV** | **100%** | — | — | — | — | — | — | **$20.63** | **+26.3%** |

*Check: `0.25 × $11.00 + 0.50 × $20.50 + 0.25 × $30.50 = $2.75 + $10.25 + $7.63 = $20.63` (+26.3%), tightly corroborating our $20.50 Base Case Target Price.*

---

## 7. Key Upcoming Catalysts & Valuation Risks

### Dated Catalysts (Next 12 Months)
1. **Q4 2026 / FY2026 Earnings Release (Late Feb 2027):** First full quarter lapping the November 2025 data incident; clean proof of Product Commerce gross margin recovery above 30% as the $1.2B voucher program concludes.
2. **Seoul Administrative Court PIPC Stay & Appeal Ruling (Q1–Q2 2027):** Potential reduction or stay of the $410M PIPC fines and corrective orders.
3. **KFTC Decision on WOW / Eats Bundling & Eats MFN Hearings (H1 2027):** Clearing this key regulatory overhang — even with a manageable settlement fine — removes the single largest domestic multiple cap.
4. **Incheon FC Fire Insurance Recovery Recognition (FY2027E):** Potential partial recovery against the $248M Q3 2026 fire loss (precedent: $175M Deokpyeong fire insurance gain recognized in 2024).
5. **Q1–Q2 2027 Developing Offerings Loss Inflection & Buyback Execution:** Sustained YoY narrowing of Taiwan/Rocket Now EBITDA losses alongside deployment of the remaining $706M Class A share repurchase authorization.

### Principal Downside Risks to Target Price
- Mandatory KFTC unbundling of Coupang Eats from WOW Membership (`-$3.00 to -$5.00/sh` impact if WOW churn spikes and Eats loses share to Baemin).
- Deeper or prolonged Taiwan and Rocket Now Japan cash burn keeping Developing Offerings losses above `$1.0B/yr` through FY2028E.
- Renewed Korean Won depreciation beyond KRW 1,450–1,500/USD or adverse Korea NTS/PIPC/class-action cash assessments.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections are `[ASSUMPTION]` estimates subject to analyst review.*
