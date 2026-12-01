---
name: audit-xls
description: Audit a spreadsheet workbook for formula accuracy, errors, and common mistakes. Scopes to a specified cell range, a single named sheet, or the entire model (including financial-model integrity checks like BS balance, cash tie-out, and logic sanity). Triggers on "audit this sheet", "check my formulas", "find formula errors", "QA this spreadsheet", "sanity check this", "debug model", "model check", "model won't balance", "something's off in my model", "model review".
---

<!-- Derived from anthropics/financial-services@3e32c22 (plugins/vertical-plugins/financial-analysis/skills/audit-xls/SKILL.md), Apache-2.0; modified for Google Antigravity. -->

# Audit Spreadsheet

Audit formulas and data in `.xlsx` workbooks (or exported Google Sheets) for accuracy and mistakes. Scope determines depth — from quick formula checks on a target range up to full financial-model integrity audits.

## Execution in Antigravity (Read-Only by Default)

1. Run **`python3 scripts/recalc_xlsx.py <path-to-workbook.xlsx>`** (non-destructive by default; `--check-only` is an explicit alias) first — it recalculates in a temporary directory and scans every sheet for all 7 Excel errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`) **without modifying or overwriting the audited file on disk** (preserving charts, pivot tables, slicers/timelines, shapes/text boxes/images, form/ActiveX controls, sparklines, What-If data tables, and VBA). It also reports `lossy_features`, `data_tables`, `data_table_values_unverified`, and `lossy_features_inspected` in its JSON output.
   - Exit `0` (`"status": "success"`): zero formula errors, all standard formulas verified (when `data_table_values_unverified: true`, treat What-If data-table sensitivity cells as **unverified by LibreOffice** because LibreOffice converts `<f t="dataTable">` to Calc-only `TABLE(...)` and miscalculates indirect chains to flat base values — read unchanged sensitivity grids only from original Excel-cached values, or flag them `[UNVERIFIED — REQUIRES EXCEL RECALC]`).
   - Exit `1` (`"status": "errors_found"` / `"error"`): formula errors found, write refusal (`data_tables` refuses both `--in-place` and plain `--output`; other `lossy_features` refuse `--in-place`), or file/LibreOffice failure — inspect `error_summary`, `data_tables`, and `lossy_features`.
   - Exit `2` (`"status": "unverified"`): LibreOffice is not installed and the workbook has uncached formulas. Report `unverified` explicitly; only pass `--allow-unrecalculated` if the user explicitly accepts unverified cached values.
   - *(Note: Default `--check-only` mode also reports `on_disk_uncached_formulas` and warns if the untouched input file on disk still has uncached formulas. Confirm `on_disk_uncached_formulas == 0` before running `validate_dcf.py` or reading `openpyxl.load_workbook(..., data_only=True)`. When `data_tables` is empty: for untouched analyst originals, write a separate recalculated copy via `--output <recalc_copy.xlsx>` without modifying the original; for newly created or updated canonical models produced via `openpyxl`, populate cached values directly into the canonical versioned path via `--in-place` or temp staging → `--output <canonical.xlsx>` and delete the temp file so no uncached file remains at the canonical name. When `data_tables` is non-empty, `recalc_xlsx.py` refuses both `--in-place` and plain `--output` — prefer replacing What-If data tables with explicit live formulas like `SUMPRODUCT` before recalculating, OR keep the native-table copy untouched as the canonical Excel file, run `python3 scripts/recalc_xlsx.py <file.xlsx> 30 --strip-data-tables --output /tmp/<name>_audit.xlsx` to evaluate all non-sensitivity formulas and run `validate_dcf.py /tmp/<name>_audit.xlsx`, tag changed sensitivity grids `[UNVERIFIED — REQUIRES EXCEL RECALC]`, and delete `/tmp/<name>_audit.xlsx` afterward.)*
2. For DCF workbooks, also run `python3 .agents/skills/dcf-model/scripts/validate_dcf.py <path-to-workbook.xlsx>` (read-only; requires cached formula values on disk, i.e., `on_disk_uncached_formulas == 0` — pass `/tmp/<name>_audit.xlsx` when auditing an uncached native-data-table workbook via `--strip-data-tables`).
   - **Step 1b (covered-company workbooks under `research/companies/<TICKER>/`):** Run `python3 scripts/verify_coverage.py --ticker <TICKER> --pillars historical,market` (read-only; never mutates the workbook) to deterministically cross-check audited historicals against SEC EDGAR XBRL / non-SEC ground truth and market inputs (`yfinance` close, FX, `^TNX`) before manual inspection.
3. Inspect formulas (`data_only=False`) and cached values (`data_only=True`) programmatically with Python (`openpyxl`) across the requested file, sheet(s), and cell range(s). Never modify the workbook until the user explicitly approves fixes. If the user later asks you to fix an existing workbook, warn them first and **ask before modifying** whenever `lossy_features` or `data_tables` are non-empty **or `lossy_features_inspected` is `false`** (e.g., legacy `.xls` or `.ods` inputs that cannot be pre-inspected for charts, pivot tables, or VBA macros) — saving with `openpyxl` (and any LibreOffice re-export) strips or alters charts, pivot tables, slicers/timelines, shapes/text boxes/images, form/ActiveX controls, sparklines, VBA macros, What-If data tables, and newer-Excel conditional formatting — always save approved fixes to a **new versioned copy** rather than overwriting the original, and never route What-If data tables through `--in-place` or plain `--output` (prefer replacing them with explicit live formulas, or keep the native-table copy for Microsoft Excel while evaluating non-sensitivity metrics via `--strip-data-tables --output /tmp/<name>_audit.xlsx` and deleting the `/tmp` copy afterward).

## Step 1: Determine scope

If the user already gave a workbook path and scope, use it. Otherwise **ask them**:

> Which workbook and scope do you want me to audit?
> - **range** — a specified cell range on a named sheet (e.g., `DCF!A1:M60`)
> - **sheet** — a single named sheet in the `.xlsx` workbook
> - **model** — the whole workbook, including financial-model integrity checks (BS balance, cash tie-out, roll-forwards, logic sanity)

The **model** scope is the deepest — use it for DCF, LBO, 3-statement, merger, comps, or any integrated financial model before sending to a client or IC.

---

## Step 2: Formula-level checks (ALL scopes)

Run these regardless of scope:

| Check | What to look for |
|---|---|
| Formula errors | `#REF!`, `#VALUE!`, `#N/A`, `#DIV/0!`, `#NAME?`, `#NUM!`, `#NULL!` |
| Hardcodes inside formulas | `=A1*1.05` — the `1.05` should be a cell reference |
| Inconsistent formulas | A formula that breaks the pattern of its neighbors in a row/column |
| Off-by-one ranges | `SUM`/`AVERAGE` that misses the first or last row |
| Pasted-over formulas | Cell that looks like a formula but is actually a hardcoded value |
| Circular references | Intentional or accidental |
| Broken cross-sheet links | References to cells that moved or were deleted |
| Unit/scale mismatches | Thousands mixed with millions, % stored as whole numbers |
| Hidden rows/tabs | Could contain overrides or stale calculations |

---

## Step 3: Model-integrity checks (MODEL scope only)

If scope is **model**, identify the model type (DCF / LBO / 3-statement / merger / comps / custom) and run the appropriate integrity checks below.

### 3a. Structural review

| Check | What to look for |
|---|---|
| Input/formula separation | Are inputs clearly separated from calculations? |
| Color convention | Blue=input, black=formula, green=link — or whatever the model uses, applied consistently? |
| Tab flow | Logical order (Assumptions → IS → BS → CF → Valuation)? |
| Date headers | Consistent across all tabs? |
| Units | Consistent (thousands vs millions vs actuals)? |

### 3b. Balance Sheet

| Check | Test |
|---|---|
| BS balances | Total Assets = Total Liabilities + Equity (every period) |
| RE rollforward | Prior RE + Net Income − Dividends = Current RE |
| Goodwill/intangibles | Flow from acquisition assumptions (if M&A) |

If BS doesn't balance, **quantify the gap per period and trace where it breaks** — nothing else matters until this is fixed.

### 3c. Cash Flow Statement

| Check | Test |
|---|---|
| Cash tie-out | CF Ending Cash = BS Cash (every period) |
| CF sums | CFO + CFI + CFF = Δ Cash |
| D&A match | D&A on CF = D&A on IS |
| CapEx match | CapEx on CF matches PP&E rollforward on BS |
| WC changes | Signs match BS movements (ΔAR, ΔAP, ΔInventory) |

### 3d. Income Statement

| Check | Test |
|---|---|
| Revenue build | Ties to segment/product detail |
| Tax | Tax expense = Pre-tax income × tax rate (allow for deferred tax adj) |
| Share count | Ties to dilution schedule (options, converts, buybacks) |

### 3e. Circular references

- Interest → debt balance → cash → interest is a common intentional circ in LBO/3-stmt models
- If intentional: verify iteration toggle exists and works
- If unintentional: trace the loop and flag how to break it

### 3f. Logic & reasonableness

| Check | Flag if |
|---|---|
| Growth rates | >100% revenue growth without explanation |
| Margins | Outside industry norms |
| Terminal value concentration | TV outside 50%–70% mature-company diagnostic benchmark (disclosure flag matching `validate_dcf.py` — normal at 70%–85%+ for high-growth names; verify disclosure & Exit Multiple/comps cross-check rather than tuning WACC or `g`) |
| Hockey-stick | Projections ramp unrealistically in out-years |
| Compounding | EBITDA compounds to absurd $ by Year 10 |
| Edge cases | Model breaks at 0% or negative growth, negative EBITDA, leverage goes negative |

### 3g. Model-type-specific bugs

**DCF:**
- Discount rate applied to wrong period (mid-year `t - 0.5` for explicit FCFs, mid-year `N - 0.5` for perpetuity-growth TV, and strictly end-of-year `(1 + WACC)^N` for exit-multiple TV — NOT `N - 0.5`)
- Terminal value not discounted back, or terminal growth `g >= WACC` / `g > 3.5%`
- WACC uses `Net Debt / EV` (producing negative debt weight) or book equity instead of gross-capitalization market weights `E/(E+D+P)`, `D/(E+D+P)`, `P/(E+D+P)` (excluding NCI, which is deducted in the equity bridge)
- ASC 842 operating lease liabilities deducted from EV when UFCF already expenses lease rent (double-counting)
- SBC added back to UFCF without dilution reconciliation; basic shares used instead of TSM/if-converted diluted shares
- FCF includes interest expense (should be unlevered) or tax shield double-counted

**LBO:**
- Debt paydown doesn't match cash sweep mechanics
- PIK interest not accruing to principal
- Management rollover not reflected in returns
- Exit multiple applied to wrong EBITDA (LTM vs NTM)
- Fees/expenses not deducted from Day 1 equity

**Merger:**
- Accretion/dilution uses wrong share count (pre- vs post-deal)
- Synergies not phased in
- Purchase price allocation doesn't balance
- Foregone interest on cash not included
- Transaction fees not in sources & uses

**3-statement:**
- Working capital changes have wrong sign
- Depreciation doesn't match PP&E schedule
- Debt maturity schedule doesn't match principal payments
- Dividends exceed net income without explanation

---

## Step 4: Report

Output a findings table:

| # | Sheet | Cell/Range | Severity | Category | Issue | Suggested Fix |
|---|---|---|---|---|---|---|

**Severity:**
- **Critical** — wrong output (BS doesn't balance, formula broken, cash doesn't tie)
- **Warning** — risky (hardcodes, inconsistent formulas, edge-case failures)
- **Info** — style/best-practice (color coding, layout, naming)

For **model** scope, prepend a summary line:

> Model type: [DCF/LBO/3-stmt/...] — Overall: [Clean / Minor Issues / Major Issues] — [N] critical, [N] warnings, [N] info

**Don't change anything without asking** — report first, fix on request.

---

## Notes

- **BS balance first** — if it doesn't balance, everything downstream is suspect
- **Hardcoded overrides are the #1 source of silent bugs** — search aggressively
- **Sign convention errors** (positive vs negative for cash outflows) are extremely common
- If the model uses VBA macros, note any macro-driven calculations that can't be audited from formulas alone
