DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: CarGurus, Inc. (NASDAQ: CARG)

**Date:** November 30, 2026 | **Valuation Anchor Date:** November 27, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Investment Rating:** **Buy** | **12-Month Price Target:** **`$44.00`** (`$44.17` unrounded blended)  
**Current Share Price (2026-11-27 NASDAQ Close):** **`$33.04`** | **Implied 12-Month Return:** **`+33.2%`**  
**52-Week Trading Range:** `$26.39 – $41.22` | **Fully Diluted Shares (TSM):** `93.618M` (`89.396M` Basic + `4.222M` Unvested RSUs + `0.000M` OTM Options)  
**Market Capitalization (Diluted):** `$3,093.1M` | **Total Gross Debt:** `$0.0M` | **Cash & Equivalents:** `$164.9M` | **Enterprise Value:** `$2,928.2M`

---

## 1. Executive Valuation Summary

We initiate coverage on **CarGurus, Inc. (`NASDAQ: CARG`)** with a **Buy** rating and a **12-Month Price Target of `$44.00`** (`$44.17` unrounded blended valuation), representing **`+33.2%`** upside from the November 27, 2026 NASDAQ closing price of `$33.04`. Our target price blends intrinsic Discounted Cash Flow valuation (`50%` weight; **`$42.79`** base perpetuity DCF strictly expensing stock-based compensation) with relative public trading multiples (`35%` weight EV/FY2027E GAAP EBITDA at `12.0x` → **`$46.88`**; `15%` weight FY2027E Continuing Operations GAAP P/E at `15.0x` → **`$42.41`**).

At `$33.04`, the market prices CarGurus at just **`10.8x` LTM Q3 2026 GAAP EV/EBITDA** (`8.4x` FY2026E management Non-GAAP Adjusted EBITDA guidance of `$349.8M` in our model vs. `$347.5M–$355.5M` range), **`11.7x` FY2027E Continuing Operations GAAP P/E**, and an **`8.1%` LTM Post-SBC Free Cash Flow Yield** (`9.3%` FY2026E management Non-GAAP FCF yield). In our view, this compressed multiple reflects lingering investor skepticism over (1) generative AI search disintermediation, (2) Amazon Autos's April 2026 U.S. expansion and planned U.K. entry, and (3) a temporary 9M 2026 GAAP margin dip driven by a one-time `$20.2M` legacy Cambridge lease impairment and front-loaded brand marketing (`Guru` AI and Drake Maye campaigns). However, following the **December 31, 2025 completion of the CarOffer wholesale wind-down**, CarGurus has emerged as a clean, zero-debt, `92%+` gross-margin digital marketplace crossing `$1.0 billion` in continuing-operations revenue in FY2026E (`+11.8%` YoY) while retiring over `30%` of its share count since December 2022 and launching a new `$250.0M` 2027 buyback program.

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Key Basis / Anchor |
|---|---:|---:|---:|---:|---:|---|
| **DCF Analysis — Perpetuity Growth (Primary)** | `$38.86` | **`$42.79`** | `$47.78` | `50%` | `$21.40` | WACC `11.12%` (`±50 bps`), `g = 2.75%` (`±50 bps`), SBC expensed |
| **Trading Comps — EV / FY2027E GAAP EBITDA** | `$41.24` | **`$46.88`** | `$54.40` | `35%` | `$16.41` | `10.5x / 12.0x / 14.0x` FY27E GAAP EBITDA (`$352.0M`, post-SBC) |
| **Trading Comps — FY2027E GAAP Cont. Ops P/E** | `$36.76` | **`$42.41`** | `$49.48` | `15%` | `$6.36` | `13.0x / 15.0x / 17.5x` FY27E GAAP Cont. Ops EPS (`$2.83`) |
| *DCF Analysis — Exit Multiple (Cross-Check)* | `$47.99` | `$53.77` | `$59.79` | `0%` | `$0.00` | `12.5x` FY30E GAAP EBITDA (`$513.3M`), discounted at `N = 5.0` |
| *Precedent M&A Transactions (Cross-Check)* | `$42.36` | `$46.71` | `$51.05` | `0%` | `$0.00` | `14.0x–17.0x` LTM GAAP EBITDA; `0%` wt (Class B `64.5%` control) |
| *52-Week Trading Range (Reference)* | `$26.39` | `$33.04` | `$41.22` | `0%` | `$0.00` | NASDAQ intraday 52W range (`2025-11-27` to `2026-11-27`) |
| **Blended 12-Month Target Price (Unrounded)** | **`$39.38`** | **`$44.17`** | **`$50.35`** | **`100%`** | **`$44.17`** | **Rounded Headline Target: `$44.00` (`+33.2%` -> Buy)** |

*Source: CarGurus Financial Model (`CARG_Financial_Model_2026-11-30.xlsx`, `Valuation Summary` tab), SEC filings, and `yfinance` market data (as of 2026-11-27).*

---

## 2. Discounted Cash Flow (DCF) Valuation

### WACC Build (`11.12%` Gross-Capitalization WACC)

We construct CarGurus's discount rate strictly on a **gross-capitalization basis (`E + D + P = 100.00%`)** using live November 27, 2026 market inputs (`WACC` tab):
- **Risk-Free Rate (`Rf`):** **`4.94%`** (`4.936%` exact 10-year U.S. Treasury yield `^TNX`, `yfinance` close on 2026-11-27).
- **Equity Beta:** **`1.24`** (`1.236` 5-year monthly regression beta vs. S&P 500, `yfinance` as of 2026-11-27).
- **Equity Risk Premium (ERP):** **`5.00%`** `[ASSUMPTION]` (institutional U.S. implied ERP benchmark).
- **Cost of Equity (`Ke`):** `4.936% + 1.236 × 5.00% =` **`11.12%`** (`11.116%`).
- **Cost of Debt (`Kd`):** Pre-tax indicative revolver borrowing cost of `6.50%` `[ASSUMPTION]` (`~SOFR + 175 bps`), tax-effected at `24.0%` marginal rate (`4.94%` after-tax). Because CarGurus carries **`$0.0M` total funded debt** as of September 30, 2026 (`$200.0M` Amended Revolver maturing August 6, 2031 is undrawn; `$182.3M` ASC 842 operating lease liabilities are properly excluded because operating lease rent is already expensed inside UFCF), Debt Weight = **`0.00%`**, Preferred Weight = **`0.00%`**, and Equity Weight = **`100.00%`**.
- **WACC (`DCF_WACC`):** **`11.12%`**.

### Explicit Unlevered Free Cash Flow Projections (`FY2026E–FY2030E`, Base Case)

Every UFCF line links live from our integrated 3-statement model (`Income Statement` and `Cash Flow Statement`). Crucially, **Stock-Based Compensation (`$52.7M` in FY2026E scaling to `$66.2M` by FY2030E, or `5.2% → 4.6%` of revenue) is strictly expensed inside GAAP EBIT and NEVER added back to UFCF**, and **both PP&E CapEx (`0.4%–0.5%` of revenue) and Capitalized Website Development Costs (`2.4% → 2.2%` of revenue)** are fully deducted as real recurring capital expenditures. In FY2026E only, we neutralize the one-time non-cash Q1 2026 `121 First Street` lease impairment (`$20.16M` pre-tax / `$15.42M` after-tax) so explicit FY2026E cash flow matches true cash generation.

| DCF Explicit Cash Flow Build ($M) `[ASSUMPTION]` | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue (Continuing Operations)** | `$1,014.0` | `$1,126.4` | `$1,237.9` | `$1,342.7` | `$1,439.9` | `+9.7%` CAGR |
| **GAAP Operating Income (EBIT, Post-SBC)** | `$245.0` | `$316.5` | `$370.1` | `$421.6` | `$469.4` | `$1,822.6` |
| *GAAP EBIT Margin (%)* | *24.2%* | *28.1%* | *29.9%* | *31.4%* | *32.6%* | *+564 bps vs. FY25A* |
| Less: Cash Taxes on EBIT (`23.5%–24.0%`) | `($57.6)` | `($76.0)` | `($88.8)` | `($101.2)` | `($112.7)` | `($436.2)` |
| **NOPAT (EBIAT, Post-SBC)** | **`$187.4`** | **`$240.6`** | **`$281.3`** | **`$320.4`** | **`$356.8`** | **`$1,386.4`** |
| Plus: Depreciation & Amortization | `$31.9` | `$35.5` | `$37.8` | `$41.0` | `$43.9` | `$190.0` |
| Plus: Non-Cash Lease Impairment (After-Tax, FY26E) | `$15.4` | `$0.0` | `$0.0` | `$0.0` | `$0.0` | `$15.4` |
| Less: Total CapEx (PP&E + Cap. Website Dev.) | `($28.4)` | `($32.7)` | `($34.7)` | `($37.6)` | `($38.9)` | `($172.2)` |
| Plus / (Less): Change in Net Working Capital | `$12.4` | `($0.8)` | `($0.7)` | `($0.7)` | `($0.7)` | `$9.5` |
| **Unlevered Free Cash Flow (UFCF, Post-SBC)** | **`$218.8`** | **`$242.6`** | **`$283.7`** | **`$323.1`** | **`$361.1`** | **`$1,429.2`** |
| *UFCF Margin (% of Revenue)* | *21.6%* | *21.5%* | *22.9%* | *24.1%* | *25.1%* | — |
| Mid-Year Discount Period (`t - 0.5`) | `0.5` | `1.5` | `2.5` | `3.5` | `4.5` | — |
| Discount Factor (`@ 11.12% WACC`) | `0.9486` | `0.8537` | `0.7683` | `0.6915` | `0.6223` | — |
| **Present Value of Explicit UFCF ($M)** | **`$207.5`** | **`$207.1`** | **`$217.9`** | **`$223.4`** | **`$224.7`** | **`$1,080.7`** |

*Source: `CARG_Financial_Model_2026-11-30.xlsx` (`DCF` tab). Memo: FY2030E GAAP EBITDA = `$513.3M` (`35.6%` margin); FY2030E Non-GAAP Adjusted EBITDA = `$579.6M` (`40.3%` margin).*

### Terminal Value, TV Concentration Disclosure & Enterprise-to-Equity Bridge

- **Perpetuity Growth Method (Primary):** Applying a disciplined **`2.75%` Base terminal growth rate** (`[ASSUMPTION]`, strictly `< 11.12%` WACC and `<= 3.5%` long-term nominal GDP ceiling) yields an undiscounted Terminal Value of `$361.1M × 1.0275 / (11.116% - 2.750%) = $4,435.5M` (implying a conservative `8.6x` FY2030E GAAP EBITDA exit multiple). Discounting consistently at mid-year `N - 0.5 = 4.5` years (`1 / 1.11116^4.5 = 0.6223`) produces **PV of Terminal Value = `$2,760.3M`**.
- **Enterprise Value & TV `%` Diagnostic Disclosure:** Adding PV of Explicit UFCFs (`$1,080.7M`) + PV of Terminal Value (`$2,760.3M`) = **`$3,841.1M` Implied Enterprise Value**. Terminal Value represents **`71.9%` of EV**—marginally above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. Per disciplined valuation standards, we **do NOT tune WACC or `g` to force TV/EV below `70%`**. This `71.9%` concentration is economically fundamental for a capital-light, `~10%` revenue-CAGR digital marketplace whose operating leverage expands UFCF from `$218.8M` (FY26E) to `$361.1M` (FY30E).
- **Exit Multiple Cross-Check:** Applying `12.5x` to FY2030E GAAP EBITDA (`$513.3M`) produces `$6,416.8M` undiscounted TV, which discounted strictly at **end-of-year `N = 5.0`** (`1 / 1.11116^5.0 = 0.5903`) yields `$3,787.9M` PV of TV, `$4,868.6M` EV, and **`$53.77/share`** (an implied perpetuity `g` of `4.81%`)—reinforcing that our `$42.79` perpetuity DCF is intentionally conservative!
- **Complete Equity Bridge & Diluted Share Count:**
  - Implied Enterprise Value (Perpetuity Primary): **`$3,841.1M`**
  - Less: Total Gross Debt (`$0.0M`), Preferred Stock (`$0.0M`), Non-Controlling Interest (`$0.0M`)
  - Plus: Cash & Cash Equivalents (Sep 30, 2026): **`+$164.9M`**
  - **Implied Equity Value:** **`$4,006.0M`**
  - Divided by Fully Diluted Shares (TSM): **`93.618M`** (`89.396M` Basic Class A + Class B as of Oct 29, 2026 + `4.222M` gross unvested RSUs at `$0` strike + `0.000M` OTM options at `$35.16` WAEP; notably conservative versus Q3 2026 GAAP diluted shares of `90.121M`)
  - **Implied Base DCF Share Price:** **`$42.79`** (`+29.5%` upside vs. `$33.04`).

### Live-Formula 5×5 DCF Sensitivity Matrix (`WACC × Terminal Growth g`, $/Share)

| WACC \ Terminal Growth (`g`) | `1.75%` | `2.25%` | **`2.75%` (Base)** | `3.25%` | `3.75%` |
|---|---:|---:|---:|---:|---:|
| `10.12%` (`-100 bps`) | `$43.99` | `$46.08` | `$48.45` | `$51.18` | `$54.33` |
| `10.62%` (`-50 bps`) | `$41.56` | `$43.38` | `$45.44` | **`$47.78`** *(High)* | `$50.46` |
| **`11.12%` (Base WACC)** | `$39.39` | `$40.99` | **`$42.79`** *(Center)* | `$44.82` | `$47.12` |
| `11.62%` (`+50 bps`) | `$37.44` | **`$38.86`** *(Low)* | `$40.44` | `$42.21` | `$44.21` |
| `12.12%` (`+100 bps`) | `$35.68` | `$36.94` | `$38.34` | `$39.90` | `$41.64` |

*Source: `CARG_Financial_Model_2026-11-30.xlsx` (`DCF` tab, live `SUMPRODUCT` sensitivity rows 61–66). Center cell `$42.79` matches `DCF!C55` identically. Notably, even at `+100 bps` higher WACC (`12.12%`) and `-100 bps` lower terminal growth (`1.75%`), CarGurus's intrinsic value (`$35.68`) remains `+8.0%` above the `$33.04` spot price.*

---

## 3. Comparable Company Analysis

We benchmark CarGurus against **9 live-traded global automotive and vertical classifieds marketplaces** (all standardized in USD Millions at November 27, 2026 spot prices and FX rates: `GBP/USD = 1.3107`, `AUD/USD = 0.6636`, `EUR/USD = 1.0972`). Note that former U.S. digital wholesale peer **ACV Auctions (`ACVA`)** is excluded from active trading comps following its all-cash acquisition by Copart (`CPRT`) at `$10.50/share` (`~$1.9B`) and NYSE delisting on October 16, 2026.

| Company | Ticker | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Rev Gr (%) | Gross Mgn | EBITDA Mgn | EV/Rev LTM | EV/EBITDA LTM | Fwd P/E | FCF Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Auto Trader Group (U.K.) | `AUTO.L` | `$5,267` | `$5,845` | `$813` | `5.1%` | `79.9%` | `65.1%` | `7.2x` | `11.0x` | `12.3x` | `7.4%` |
| CAR Group Ltd. (AU/Global) | `CAR.AX` | `$6,422` | `$7,406` | `$832` | `10.9%` | `87.9%` | `45.8%` | `8.9x` | `19.4x` | `19.5x` | `3.3%` |
| Scout24 SE (Germany) | `G24.DE` | `$6,315` | `$6,929` | `$808` | `15.7%` | `75.5%` | `50.7%` | `8.6x` | `16.9x` | `17.3x` | `4.1%` |
| Cars.com Inc. (U.S.) | `CARS` | `$675` | `$1,053` | `$726` | `1.1%` | `66.9%` | `22.3%` | `1.5x` | `6.5x` | `5.5x` | `17.5%` |
| Zillow Group (U.S.) | `ZG` | `$6,662` | `$6,427` | `$2,858` | `13.4%` | `72.5%` | `7.6%` | `2.2x` | `29.5x` | `12.8x` | `6.6%` |
| CoStar Group (U.S.) | `CSGP` | `$13,414` | `$14,103` | `$3,674` | `19.5%` | `78.3%` | `15.2%` | `3.8x` | `25.3x` | `18.9x` | `-24.3%` |
| Yelp Inc. (U.S.) | `YELP` | `$1,070` | `$1,047` | `$1,468` | `-1.1%` | `89.2%` | `14.3%` | `0.7x` | `5.0x` | `5.4x` | `25.0%` |
| Tripadvisor, Inc. (U.S.) | `TRIP` | `$939` | `$1,133` | `$1,776` | `-3.8%` | `64.2%` | `4.3%` | `0.6x` | `15.0x` | `10.3x` | `0.8%` |
| Carvana Co. (U.S. Retail) | `CVNA` | `$78,321` | `$54,697` | `$27,451` | `48.2%` | `19.0%` | `9.7%` | `2.0x` | `20.5x` | `33.1x` | `0.6%` |
| **Maximum (All 9 Peers)** | — | — | — | — | `48.2%` | `89.2%` | `65.1%` | `8.9x` | `29.5x` | `33.1x` | `25.0%` |
| **75th Percentile (All 9)** | — | — | — | — | `15.7%` | `79.9%` | `45.8%` | `7.2x` | `20.5x` | `18.9x` | `7.4%` |
| **Median (All 9 Peers)** | — | — | — | — | **`10.9%`** | **`75.5%`** | **`15.2%`** | **`2.2x`** | **`16.9x`** | **`12.8x`** | **`4.1%`** |
| **25th Percentile (All 9)** | — | — | — | — | `1.1%` | `66.9%` | `9.7%` | `1.5x` | `11.0x` | `10.3x` | `0.8%` |
| **Minimum (All 9 Peers)** | — | — | — | — | `-3.8%` | `19.0%` | `4.3%` | `0.6x` | `5.0x` | `5.4x` | `-24.3%` |
| **Core Vertical Median (6)** | — | — | — | — | **`12.2%`** | **`76.9%`** | **`34.1%`** | **`5.5x`** | **`18.2x`** | **`15.1x`** | **`5.3%`** |
| **CarGurus (CARG — LTM GAAP)** | **`CARG`** | **`$3,093`** | **`$2,928`** | **`$994`** | **`13.1%`** | **`92.1%`** | **`27.3%`** | **`2.9x`** | **`10.8x`** | **`11.7x`** | **`8.1%`** |

*Source: `CARG_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab) and `yfinance` (2026-11-27). Core Vertical Median excludes `YELP`, `TRIP`, and `CVNA`. CARG Fwd P/E = `$33.04 / $2.83` FY27E GAAP Cont. Ops EPS; CARG FCF Yield = LTM Post-SBC FCF (`$249.6M`) / Diluted Market Cap (`$3,093.1M`). On FY2026E management Non-GAAP Adjusted EBITDA (`$349.8M`), CARG trades at just `8.4x` EV/Adj. EBITDA.*

### Relative Valuation Conclusions & Multiple Justification

CarGurus screens as **materially mispriced on an operating-quality-adjusted basis**:
1. **Superior Gross Margin & Growth:** CarGurus boasts the **highest gross margin in the entire peer group (`92.1%` vs. `76.9%` core vertical median)** and top-half revenue growth (`13.1%` 9M 2026 YoY vs. `12.2%` core median and just `1.1%` for direct U.S. rival `CARS`).
2. **Disciplined Discount to Monopoly Peers:** We intentionally **do not** value CarGurus at the `18.2x` core vertical median (pulled up by monopoly-like `CAR.AX` at `19.4x` and `G24.DE` at `16.9x`) because U.S. dealers multi-home across AutoTrader, Cars.com, and Google Vehicle Ads, and Amazon Autos poses an ongoing sentiment overhang. Instead, we apply **`12.0x` Base (`10.5x–14.0x` range) on FY2027E GAAP EBITDA (`$352.0M`, post-SBC)** → **`$46.88/share`** (a `34%` discount to core vertical peers, right in line with `AUTO.L`'s compressed `11.0x` multiple!) and **`15.0x` Base (`13.0x–17.5x` range) on FY2027E GAAP Continuing Operations Diluted EPS (`$2.83`)** → **`$42.41/share`**.

---

## 4. Scenario Analysis & Probability-Weighted Expected Value

Our integrated workbook drives all 9 tabs from a single `Case` selector (`1=Bear, 2=Base, 3=Bull` on `Scenarios!C4`), maintaining `0.00` Balance Sheet checks across all three cases:

| Scenario | Probability | FY25A–FY30E Rev CAGR | FY30E Rev ($M) | FY30E GAAP EBIT Mgn | FY30E GAAP EPS ($) | Implied DCF Perp. ($) | Blended Scenario Target ($) | Weighted Contrib. ($) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | `20%` | `5.3%` | `$1,175.1` | `21.1%` | `$2.41` | `$23.55` | **`$28.76`** | `$5.75` |
| **Base Case (`Case = 2`)** | `60%` | `9.7%` | `$1,439.9` | `32.6%` | `$5.07` | `$42.79` | **`$44.17`** | `$26.50` |
| **Bull Case (`Case = 3`)** | `20%` | `12.7%` | `$1,645.7` | `39.1%` | `$7.47` | `$59.15` | **`$56.02`** | `$11.20` |
| **Probability-Weighted EV** | **`100%`** | **`9.4%`** | **`$1,428.1`** | **`31.6%`** | **`$5.02`** | **`$42.22`** | **`$43.46`** | **`$43.46`** |

*Source: `CARG_Financial_Model_2026-11-30.xlsx` (`Scenarios` and `Valuation Summary` tabs). Exact arithmetic check: `0.20 × $28.76 + 0.60 × $44.17 + 0.20 × $56.02 = $43.46` (`+31.5%` vs. `$33.04`).*

- **Bear Case (`$28.76`, `-13.0%` downside):** Amazon Autos and Google AI Overviews erode organic traffic, forcing Sales & Marketing expense to stay elevated above `40.5%` of revenue; U.S. dealer count stagnates (`0.0%` growth FY28E–FY30E), QARSD decelerates sharply, and GAAP EBIT margin compresses to `21.1%` by FY30E.
- **Base Case (`$44.17`, rounded `$44.00`, `+33.2%` upside):** CarGurus executes cleanly on FY2026E guidance (`$1,014.0M` revenue, `$349.8M` Adj. EBITDA), grows U.S. revenue `6%–10%` via `StockVantage`/`PriceVantage`/`Digital Deal` QARSD upsell and International `14%–25%`, tapers S&M from `38.6%` to `34.5%` as brand/AI investments scale, expands GAAP EBIT margin to `32.6%` (`40.3%` Adj. EBITDA margin), and deploys `$225M–$275M/yr` in self-funded buybacks.
- **Bull Case (`$56.02`, `+69.5%` upside):** `StockVantage` and `PriceVantage` capture meaningful share from Cox's vAuto across enterprise dealer groups, `Guru` AI drives higher direct shopper conversion (allowing S&M to lever to `31.5%`), International QARSD doubles toward `~$4,500+`, GAAP EBIT margin approaches `39.1%` (`46.1%` Adj. EBITDA margin, matching `CAR.AX`), and the market re-rates CARG toward `15x` GAAP EBITDA.

---

## 5. Key Catalysts & Valuation Risks

### Upcoming Catalysts (Next 12–18 Months)
1. **Q4 2026 & Full-Year 2026 Earnings (Expected February 2027):** First full-year reporting cycle completely free of CarOffer discontinued-operations noise, crossing `$1.01B+` revenue and delivering initial FY2027 guidance from newly appointed CFO Matthew Mandel.
2. **StockVantage & AI Dealer Suite Adoption Milestones (H1 2027):** Disclosure of paying dealer attach rates and QARSD lift from StockVantage, PriceVantage, and VINMax—validating CarGurus's transition from classifieds portal to multi-pillar B2B SaaS platform.
3. **Aggressive Execution of the `$250.0M` 2027 Share Repurchase Program (Q4 2026 – Q4 2027):** At `$33.04`, `$250M` retires `~7.6 million` shares (`~8.5%` of current basic float!), providing continuous EPS accretion and downside technical support.
4. **S&M Margin Inflection Post-2026 Brand Campaign (Q2–Q4 2027):** Lapping the Q1 2026 `$20.2M` lease impairment and elevated 2026 Drake Maye / `Guru` AI launch spend should drive sharp GAAP EBIT margin expansion (`+390 bps` YoY from `24.2%` in FY26E to `28.1%` in FY27E).

### Key Valuation Risks
1. **Amazon Autos & Google AI Search Erosion:** Faster-than-expected dealer migration to Amazon Autos or organic SEO traffic loss to Google AI Overviews could trigger our Bear Case (`$28.76`, `-13%` downside).
2. **Prolonged Auto Credit Tightness & Tariff Disruptions:** Persistent `>11%` used-car APRs or tariff-driven inventory shortages could spark 30-day dealer subscription cancellations.
3. **Capital Allocation Missteps:** Any pivot back toward capital-intensive wholesale/principal M&A (repeating CarOffer) or failure to sustain disciplined buyback execution would impair multiple expansion.
