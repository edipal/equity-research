DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: KEYENCE CORPORATION (TSE: 6861.T / OTC: KYCCF)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **HOLD** (Standardized Scale: `Buy >= +15.0%` | `Hold -10.0% to +15.0%` | `Sell <= -10.0%`)  
**Current Price (Nov 27, 2026 Close, Post 5-for-1 Split):** **¥14,845** (`TSE: 6861.T`) | **$93.04** implied at ¥159.55/USD (`OTC: KYCCF` last close $92.95 on Nov 24, 2026)  
**12-Month Target Price:** **¥15,800** (`6861.T`) | **$99.03** (`KYCCF` @ ¥159.55/USD)  
**Implied 12-Month Return:** **+6.4%** price upside (**+7.3%** total return including **0.88%** forward dividend yield on ¥130.00/sh FY2027E DPS)  
**52-Week Range (Post-Split):** ¥10,302 – ¥17,584 ($64.57 – $110.21)  
**Market Cap:** ¥18.00 Trillion ($112.83B) | **Headline EV (ex Cash & ST Sec):** ¥16.50 Trillion ($103.41B) | **Economic EV (ex All Cash & LT Inv Sec):** ¥14.79 Trillion ($92.68B)  
**Model Reference:** `research/companies/KYCCF/models/KYCCF_Financial_Model_2026-11-28.xlsx` (9 tabs, `recalc_xlsx.py` exit `0`, `validate_dcf.py` status `PASS`)

---

## 1. Executive Valuation Summary

We initiate coverage of **Keyence Corporation (`TSE: 6861.T` / `OTC: KYCCF`)** with a **HOLD** rating and a 12-month blended Target Price of **¥15,800** (**$99.03** per `KYCCF` ordinary share at spot FX ¥159.55/USD), implying **+6.4%** upside from the November 27, 2026 Tokyo closing price of ¥14,845 ($93.04).

Keyence is arguably the highest-quality industrial franchise in global public markets — pairing an **84.6% LTM gross margin**, **53.8% LTM operating margin** (reaching **56.9%** in Q2 FY2027A), **zero financial debt**, **zero stock-based compensation dilution**, and a **¥3.21 trillion ($20.15B)** fortress of cash and investment securities (~17.9% of market cap). Operationally, 1H FY2027A results (released October 29, 2026) were exceptional: revenue surged **+34.9% YoY to ¥735.4B**, operating income jumped **+50.0% YoY to ¥408.3B**, and management delivered four shareholder-friendly governance catalysts (5-for-1 stock split effective Nov 21, dividend hike to ¥130 post-split, buyback-enabling charter amendment, and synergistic CAD software M&A via CADENAS and TraceParts).

However, **great businesses must still be disciplined against valuation and discount-rate reality**. After rallying **+32.4%** over the past 52 weeks, Keyence trades at **32.5x LTM P/E**, **29.7x FY2027E P/E**, **22.0x Headline LTM EV/EBITDA** (**19.7x Economic LTM EV/EBITDA** ex-all cash/securities) at a moment when Bank of Japan monetary normalization has pushed the **Japan 10-Year JGB yield to 2.65%** (vs. 0.92% in 2024), lifting Keyence's JPY WACC to **8.14%**. Our rigorous Perpetuity DCF yields **¥13,216 ($82.83, -11.0%)**, while our Exit-Multiple DCF (**¥18,561 / $116.33**) and quality-adjusted Trading Comps (**¥16,753 EV/EBITDA; ¥15,508 P/E**) reflect Keyence's unmatched margin durability. Blending all four methodologies produces our **¥15,800 ($99.03) Target Price → HOLD**, with a highly attractive **accumulation entry zone near ¥13,000–¥13,200 (~$82)** — aligning directly with our Perpetuity DCF intrinsic floor.

---

## 2. Discounted Cash Flow (DCF) Valuation (`WACC` & `DCF` Tabs)

### 2.1 Weighted Average Cost of Capital (WACC — Native JPY Basis)
We compute Keyence's WACC in native JPY using **gross-capitalization weights (`E + D + P`)** per institutional standards:

| WACC Component | Value | Primary Source & Basis |
|---|---|---|
| Risk-Free Rate (`Rf`) | **2.65%** | Japan 10-Year JGB Yield as of Nov 27, 2026 (Trading Economics / World Gov Bonds) |
| Equity Beta (5Y Monthly) | **1.06** | 5-Year Monthly Beta vs. Market (StockAnalysis / S&P Global Market Intelligence, Nov 26, 2026) |
| Japan Equity Risk Premium (`ERP`) | **5.18%** | Prof. Aswath Damodaran Country ERP (July 2026: 4.17% mature market + 1.01% Japan spread) |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **8.14%** | `2.65% + 1.06 × 5.18% = 8.1408%` |
| Pre-Tax Cost of Debt (`Kd`) | 3.15% | Illustrative AAA-equivalent JPY borrowing cost (`Rf + 50bps`) `[ASSUMPTION]` |
| Marginal Tax Rate (`T`) | 30.00% | Japan statutory (~30.6%) & Keyence LTM effective tax rate (29.83%) |
| After-Tax Cost of Debt (`Kd × (1-T)`) | 2.21% | `3.15% × (1 - 30.0%)` |
| Market Cap (`E`) / Gross Debt (`D`) / Pref (`P`) | ¥18,001.4B / ¥0 / ¥0 | Zero financial debt & zero preferred stock (2Q FY2027A BS as of Sep 20, 2026) |
| Capital Structure Weights (`E / D / P`) | **100.0% / 0.0% / 0.0%** | Gross-capitalization sum check = `100.00%` |
| **Weighted Average Cost of Capital (WACC)** | **8.14%** | `100.0% × 8.14% + 0.0% × 2.21%` (`WACC!C30`, named range `DCF_WACC`) |

### 2.2 Base Case Explicit UFCF Projections (FY2027E–FY2031E) `[ASSUMPTION]`
All explicit operating cash flows link live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) under `Case = 2` (Base Case):
- **Revenue Trajectory:** FY2027E grows **+29.0% YoY to ¥1,508.0B** (reflecting 1H FY2027A actuals of ¥735.4B at +34.9% YoY and modest 2H deceleration to +23.8% YoY; slightly above pre-Q2 QUICK consensus of ¥1,450.2B), followed by cyclical AI/semiconductor capex digestion in FY2028E (**+9.9%**) and normalized secular expansion of **+11.5% / +10.6% / +9.6%** across FY2029E–FY2031E (5-year revenue CAGR **13.9%** to **¥2,237.7B**).
- **Margins & Reinvestment:** Gross margin moderates gently from **85.4%** in FY2027E to **84.5%** by FY2031E (reflecting product mix and Chinese mid-tier vision competition); EBIT margin normalizes from **55.3%** in FY2027E to **53.5%** by FY2031E (with zero SBC dilution). D&A runs at **1.4%** of revenue, CapEx normalizes from **2.2%** in FY2027E (Takatsuki Logistics Center completion) to **1.8%** in FY2029E–FY2031E, and working capital reflects Keyence's deliberate ~150-day same-day-shipping inventory and ~108-day DSO model.

| Base Case UFCF Build (¥ Millions) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Revenue | 1,507,962 | 1,656,697 | 1,846,622 | 2,041,498 | 2,237,671 | 9,290,450 |
| Operating Income (EBIT) | 833,903 | 891,303 | 993,483 | 1,094,243 | 1,197,154 | 5,010,086 |
| *EBIT Margin (%)* | *55.3%* | *53.8%* | *53.8%* | *53.6%* | *53.5%* | *53.9%* |
| Less: Cash Taxes on EBIT (30.0%) | (250,171) | (267,391) | (298,045) | (328,273) | (359,146) | (1,503,026) |
| **NOPAT** | **583,732** | **623,912** | **695,438** | **765,970** | **838,008** | **3,507,060** |
| (+) Depreciation & Amortization | 21,111 | 23,194 | 25,853 | 28,581 | 31,327 | 130,066 |
| (-) Capital Expenditures | (33,175) | (33,134) | (33,239) | (36,747) | (40,278) | (176,573) |
| (+/-) Working Capital Cash Flow | (46,612) | (38,493) | (38,672) | (44,966) | (47,209) | (215,952) |
| **Unlevered Free Cash Flow (UFCF)** | **525,056** | **575,479** | **649,380** | **712,838** | **781,848** | **3,244,601** |
| *Memo: EBITDA* | *855,014* | *914,497* | *1,019,336* | *1,122,824* | *1,228,481* | *5,140,152* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`8.14%` WACC) | 0.9616 | 0.8892 | 0.8223 | 0.7604 | 0.7031 | — |
| **Present Value of UFCF** | **504,904** | **511,724** | **533,962** | **542,020** | **549,734** | **2,679,470*** |

*\*Note: Exact unrounded Excel sum of PVs in `DCF!C31` is ¥2,679,470M (using exact working capital cash flow from `Cash Flow Statement` Row 16).*

### 2.3 Enterprise Value, Complete Equity Bridge & Dual-Method DCF Output
1. **Perpetuity Growth Method (Primary, `g = 2.50%`, mid-year perpetuity discounting `t = 4.5`):**
   - PV of Explicit UFCFs (FY2027E–FY2031E): **¥2,679,470M** ($16.79B)
   - Undiscounted Perpetuity TV (`UFCF_5 × 1.025 / (8.14% - 2.50%)`): **¥14,410,641M** ($90.32B)
   - PV of Perpetuity TV (discounted at `1 / (1 + 8.14%)^4.5 = 0.7031`): **¥10,132,423M** ($63.51B)
   - **Implied Enterprise Value:** **¥12,811,893M** ($80.30B)
   - **TV % of EV Diagnostic Disclosure:** Terminal value represents **79.1%** of Enterprise Value — above the 50%–70% mature-company diagnostic benchmark. Rather than artificially tuning WACC or terminal growth `g` to silence this diagnostic warning, we explicitly disclose that this reflects Keyence's secular double-digit compounding profile (`9.6%` revenue growth still in Year 5) and low near-term CapEx reinvestment; we cross-check rigorously via the Exit-Multiple DCF and Trading Comps below. Notably, our perpetuity DCF implies an exit EV/EBITDA of only **11.7x** FY2031E EBITDA — a steep structural discount to Keyence's 26.4x 5-year average and global peer multiples, explaining why Perpetuity DCF anchors the conservative floor of our valuation range.
   - **Complete Equity Bridge (2Q FY2027A Actual Balance Sheet as of Sep 20, 2026):**
     - Implied Enterprise Value: **¥12,811,893M**
     - Less: Total Gross Financial Debt (`¥0`), Preferred Stock (`¥0`), Non-Controlling Interest (`¥0`): **¥0**
     - Plus: Cash & Short-Term Marketable Securities (Cash & Deposits ¥698,507M + ST Marketable Securities ¥803,618M): **+¥1,502,125M** ($9.41B)
     - Plus: Long-Term Investment Securities (¥1,638,624M), Equity-Method Associates (¥53,217M), & Long-Term Time Deposits (¥20,405M): **+¥1,712,246M** ($10.73B)
     - **Implied Equity Value (Perpetuity):** **¥16,026,264M** ($100.45B)
     - Divided by Split-Adjusted Diluted Shares (**1,212.625M**): **¥13,216 / share** (`$82.83` USD, **-11.0%** vs. current)
2. **Exit EV/EBITDA Multiple Method (Cross-Check, `20.0x` FY2031E EBITDA, strictly end-of-year `t = 5.0`):**
   - Terminal Year FY2031E EBITDA: **¥1,228,481M** × **20.0x** = Undiscounted TV **¥24,569,620M**
   - PV of Exit TV (strictly end-of-year `1 / (1 + 8.14%)^5.0 = 0.6762`): **¥16,613,098M**
   - Implied EV: **¥19,292,568M** + ¥3,214,371M Cash & Investment Securities = Implied Equity Value **¥22,506,939M**
   - **Implied Share Price (Exit Multiple):** **¥18,561 / share** (`$116.33` USD, **+25.0%** vs. current)

### 2.4 DCF 5×5 Sensitivity Matrix — Implied Share Price (`6861.T` JPY)
Centered on live Base `WACC = 8.14%` and `g = 2.50%` (all 25 cells live `SUMPRODUCT` formulas in `DCF!B58:G63`):

| WACC \ Terminal `g` | 1.50% | 2.00% | **2.50% (Base)** | 3.00% | 3.50% |
|---:|---:|---:|---:|---:|---:|
| **7.14%** | ¥13,562 | ¥14,492 | ¥15,623 | ¥17,027 | ¥18,816 |
| **7.64%** | ¥12,671 | ¥13,440 | ¥14,358 | ¥15,475 | ¥16,862 |
| **8.14% (Base)** | ¥11,910 | ¥12,554 | **¥13,216** | ¥14,225 | ¥15,328 |
| **8.64%** | ¥11,252 | ¥11,798 | ¥12,438 | ¥13,187 | ¥14,094 |
| **9.14%** | ¥10,677 | ¥11,146 | ¥11,687 | ¥12,316 | ¥13,053 |

*±50bps WACC / ±50bps `g` Football Field Range (Perpetuity): **¥11,752 – ¥13,216 – ¥15,308** ($73.66 – $82.83 – $95.94).*  
*Exit-Multiple DCF Football Field Range (`18.0x / 20.0x / 22.0x` at `8.14%` WACC): **¥17,191 – ¥18,561 – ¥19,931** ($107.75 – $116.33 – $124.92).*

---

## 3. Comparable Company Analysis (`Comparable Companies` Tab)

We benchmark Keyence against **8 global factory automation, machine vision, and precision metrology leaders** using S&P Global Market Intelligence data as of November 26–27, 2026 (all dollar figures converted to USD Millions at spot Nov 27, 2026 FX):

| Company (Ticker) | LTM Rev ($M) | 3Y Rev Gr | Gross Margin | EBITDA Margin | EBIT Margin | FCF Margin | EV / Rev (LTM) | EV / EBITDA (LTM) | P/E (LTM) | P/E (Fwd) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Cognex (`CGNX`) | $1,130 | 12.5% | 69.7% | 27.4% | 24.9% | 25.4% | 6.4x | 23.5x | 32.7x | 24.9x |
| Rockwell (`ROK`) | $8,990 | 5.9% | 48.9% | 22.2% | 18.8% | 18.9% | 5.1x | 22.7x | 30.0x | 25.6x |
| Fanuc (`6954.T`) | $5,791 | 9.6% | 39.7% | 28.4% | 23.2% | 27.2% | 4.5x | 15.8x | 24.8x | 22.4x |
| SMC Corp (`6273.T`) | $6,242 | 13.5% | 46.8% | 31.0% | 25.9% | 7.8% | 2.9x | 9.5x | 16.9x | 15.1x |
| OMRON (`6645.T`) | $5,081 | 8.4% | 46.0% | 13.1% | 9.0% | 6.6% | 1.2x | 9.1x | 26.6x | 21.6x |
| ABB (`ABBN.SW`) | $34,926 | 13.0% | 40.1% | 19.9% | 17.7% | 13.3% | 3.9x | 19.7x | 28.6x | 18.3x |
| Hexagon (`HEXA-B.ST`) | $5,898 | 3.5% | 65.8% | 27.7% | 24.3% | 23.8% | 4.5x | 16.4x | 24.2x | 26.3x |
| Siemens (`SIE.DE`) | $91,165 | 4.5% | 39.6% | 17.7% | 13.5% | 14.5% | 2.7x | 15.5x | 23.0x | 22.5x |
| **Peer Maximum** | — | **13.5%** | **69.7%** | **31.0%** | **25.9%** | **27.2%** | **6.4x** | **23.5x** | **32.7x** | **26.3x** |
| **Peer 75th Percentile** | — | **12.6%** | **53.1%** | **27.9%** | **24.5%** | **24.2%** | **4.7x** | **20.5x** | **28.9x** | **25.1x** |
| **Peer Median** | — | **9.0%** | **46.4%** | **24.8%** | **21.0%** | **16.7%** | **4.2x** | **16.1x** | **25.7x** | **22.4x** |
| **Peer 25th Percentile** | — | **5.5%** | **40.0%** | **19.4%** | **16.6%** | **11.9%** | **2.9x** | **14.0x** | **23.9x** | **20.7x** |
| **Peer Minimum** | — | **3.5%** | **39.6%** | **13.1%** | **9.0%** | **6.6%** | **1.2x** | **9.1x** | **16.9x** | **15.1x** |
| **Keyence — Headline EV** | **$8,520** | **13.9%*** | **84.6%** | **55.2%** | **53.8%** | **35.4%** | **12.1x** | **22.0x** | **33.1x** | **29.7x** |
| **Keyence — Economic EV** | **$8,520** | **13.9%*** | **84.6%** | **55.2%** | **53.8%** | **35.4%** | **10.9x** | **19.7x** | **33.1x** | **29.7x** |

*Source: StockAnalysis / S&P Global Market Intelligence (Nov 26–27, 2026); Keyence 2Q FY2027 filing. \*Keyence 5Y Base Case Revenue CAGR `13.9%`. Headline EV deducts Cash & ST Securities (¥1.50T); Economic EV additionally deducts LT Investment Securities, Associates & LT Time Deposits (¥1.71T).*

**Multiple Selection & Premium Justification:** Keyence delivers **+38.2 percentage points higher gross margin** (84.6% vs. 46.4% median), **+30.3 percentage points higher EBITDA margin** (55.2% vs. 24.8% median), **+18.7 percentage points higher FCF margin** (35.4% vs. 16.7% median), and faster projected growth than every peer in the table. Consequently, Keyence unequivocally merits a **75th-percentile to top-of-range multiple**:
- **FY2027E EV/EBITDA (`16.0x / 20.0x / 23.0x`, applied to Base FY2027E EBITDA ¥855.0B + ¥3.21T cash/securities):** Implies **¥13,932 – ¥16,753 – ¥18,868** ($87.32 – $105.00 – $118.26).
- **FY2027E P/E (`26.0x / 31.0x / 35.0x`, applied to Base FY2027E EPS ¥500.27):** Implies **¥13,007 – ¥15,508 – ¥17,509** ($81.52 – $97.20 – $109.74).
- **Precedent M&A Cross-Check:** Because Keyence is a ¥18 trillion founder-anchored Japanese national champion with virtually zero takeover probability, Precedent Transactions are assigned **0% weight**.

---

## 4. Valuation Summary, Football Field & Scenario Cross-Check (`Valuation Summary` Tab)

### 4.1 Blended 12-Month Target Price Reconciliation

| Valuation Methodology | Low (JPY) | Base (JPY) | High (JPY) | Low (USD) | Base (USD) | High (USD) | Weight | Weighted Base (JPY) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`±50bps` WACC/g)** | ¥11,752 | **¥13,216** | ¥15,308 | $73.66 | **$82.83** | $95.94 | **35%** | ¥4,626 |
| **DCF — Exit EV/EBITDA (`18x / 20x / 22x`)** | ¥17,191 | **¥18,561** | ¥19,931 | $107.75 | **$116.33** | $124.92 | **25%** | ¥4,640 |
| **Trading Comps — FY2027E EV/EBITDA (`16x / 20x / 23x`)** | ¥13,932 | **¥16,753** | ¥18,868 | $87.32 | **$105.00** | $118.26 | **25%** | ¥4,188 |
| **Trading Comps — FY2027E P/E (`26x / 31x / 35x`)** | ¥13,007 | **¥15,508** | ¥17,509 | $81.52 | **$97.20** | $109.74 | **15%** | ¥2,326 |
| *52-Week Trading Range (Reference Only)* | *¥10,302* | *¥14,845* | *¥17,584* | *$64.57* | *$93.04* | *$110.21* | *0%* | *¥0* |
| *Street Consensus Target (16 Analysts — Reference)* | *¥16,500* | *¥19,656* | *¥22,500* | *$103.42* | *$123.20* | *$141.02* | *0%* | *¥0* |
| **Blended Unrounded Target Price** | **¥13,845** | **¥15,780** | **¥17,684** | **$86.78** | **$98.90** | **$110.84** | **100%** | **¥15,780** |
| **12-Month Target Price (Rounded to ¥100)** | — | **¥15,800** | — | — | **$99.03** | — | — | **+6.4% → HOLD** |

### 4.2 Bear / Base / Bull Probability-Weighted Scenario Cross-Check

| Scenario (Model `Case` Toggle) | Prob. | 5Y Rev CAGR | FY31E EBIT Margin | Implied Price (JPY) | Implied Price (USD) | vs. Current | Weighted Contrib (JPY) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** — Semi Digestion & Hikrobot Pricing | 25% | 7.8% | 49.0% | ¥12,494 | $78.30 | -15.8% | ¥3,124 |
| **Base Case (`Case=2`)** — Secular FA Compounding | 55% | 13.9% | 53.5% | ¥15,780 | $98.90 | +6.3% | ¥8,679 |
| **Bull Case (`Case=3`)** — Sustained AI Capex & Buybacks | 20% | 17.8% | 56.2% | ¥18,898 | $118.44 | +27.3% | ¥3,780 |
| **Probability-Weighted Expected Value** | **100%** | — | — | **¥15,582** | **$97.66** | **+5.0%** | **¥15,582** |

*Exact `SUMPRODUCT` verification: `0.25 × ¥12,494 + 0.55 × ¥15,780 + 0.20 × ¥18,898 = ¥15,582` (`$97.66`, `+5.0%`), closely corroborating our **¥15,800 ($99.03) Target Price** and **HOLD** rating.*

---

## 5. Upcoming Catalysts & Key Risks to Price Target

### Key Catalysts (Next 12 Months)
1. **Q3 FY2027 Earnings Release (Expected Jan 29 – Feb 1, 2027):** Critical read on whether 1H FY2027A's +34.9% revenue / 55.5% OPM momentum sustains into 2H FY2027 or begins moderating across Asian semiconductor/AI accounts.
2. **Inaugural Share Repurchase Authorization (FY2027–FY2028):** Following the June 2026 charter amendment enabling board-approved buybacks, an announcement of even a ¥200B–¥400B share buyback would catalyze an immediate ROE and multiple re-rating.
3. **Full-Year FY2027 Results & FY2028 Dividend Announcement (Late April 2027):** Confirmation of full-year ¥1.5T+ revenue milestone and potential dividend payout expansion above 30%.
4. **Takatsuki Logistics Center Operational Launch (November 2027):** 4× warehouse capacity expansion enabling global scaling of manufacturing-floor 3D printer consumables and next-generation SKUs.
5. **Commercial Integration of CADENAS & TraceParts:** Quantifiable lead-generation uplift in European and North American overseas direct sales.

### Primary Upside & Downside Risks to Target Price
- **Upside Risks (What Would Make Us Upgrade to Buy):** (1) A pullback toward our **¥13,000–¥13,200 (~$82)** Perpetuity DCF floor offering >18%–20% upside to our ¥15,800 target; (2) announcement of an aggressive capital-return / share-buyback program shrinking the ¥3.21T cash hoard; or (3) sustained AI/semiconductor WFE demand keeping FY2028E revenue growth >15% with OPM holding above 55%.
- **Downside Risks (What Would Trigger a Sell):** (1) Abrupt Asian semiconductor/AI capex digestion pushing FY2028E revenue growth negative alongside yen appreciation below ¥140/USD; (2) accelerating Hikrobot / Chinese domestic share gains eroding Keyence's 84%+ gross margin below 81%; or (3) Japan 10Y JGB yields spiking above 3.25%–3.50%, pushing WACC above 9.0% and compressing fair value toward ¥11,000–¥12,000.

---
*Notice: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections are analyst assumptions (`[ASSUMPTION]`) subject to supervisory review.*
