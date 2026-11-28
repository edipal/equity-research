<!-- Derived from anthropics/financial-services@3e32c22 (plugins/vertical-plugins/financial-analysis/skills/dcf-model/TROUBLESHOOTING.md), Apache-2.0; modified for Google Antigravity. -->

# DCF Model Troubleshooting Guide

**When to read this file:** If `scripts/recalc_xlsx.py` reports `"errors_found"`, `"error"`, or `"unverified"`, if `validate_dcf.py` reports `"FAIL"`, if valuation results look unreasonable, or if the `Case` selector does not update projections.

## 1. Recalculation & Validation Failures

### `status: "unverified"` (Exit Code 2) or Uncached Formulas
- **Cause:** Either LibreOffice (`soffice`) is not installed on `PATH`, OR `recalc_xlsx.py` was run in its default non-destructive (`--check-only`) mode on an `openpyxl`-written file so cached values were never written back to disk before `validate_dcf.py` ran.
- **Fix:** Ensure LibreOffice is installed (`sudo apt-get install libreoffice-calc` or macOS `brew install --cask libreoffice`) and populate cached values directly into the canonical versioned path via `python3 scripts/recalc_xlsx.py <canonical.xlsx> 30 --in-place` (for clean newly generated `.xlsx` files) or stage to `/tmp/<name>_staged.xlsx`, write `--output <canonical.xlsx>`, and delete the staging file — then run `validate_dcf.py` on that canonical recalculated file. If the workbook preserves native Excel What-If data tables (`data_tables` non-empty), run `python3 scripts/recalc_xlsx.py <canonical.xlsx> 30 --strip-data-tables --output /tmp/<name>_audit.xlsx`, run `validate_dcf.py /tmp/<name>_audit.xlsx`, read all non-sensitivity metrics strictly from `/tmp/<name>_audit.xlsx`, delete the `/tmp` audit copy afterward, and keep the untouched canonical file for Microsoft Excel. Only pass `--allow-unrecalculated` when the analyst explicitly accepts unverified cached values, and disclose `recalculated_with_libreoffice: false`.

### `Refusing to overwrite / write ... Excel What-If data table(s)` or LibreOffice-Lossy Features (Exit Code 1)
- **Cause:**
  - **Excel What-If data tables (`data_tables` non-empty):** Both `--in-place` and plain `--output` are refused whenever `<f t="dataTable">` is present because LibreOffice re-export converts What-If data tables into Calc-only `TABLE(...)` formulas (unreadable by Excel) AND miscalculates indirect formula chains to flat base values.
  - **Other LibreOffice-lossy features (`lossy_features` non-empty, `data_tables` empty):** `--in-place` (or `--output` pointing to the same file) was passed on an existing workbook containing Excel features that LibreOffice re-export can drop or alter (`lossy_features` + `lossy_feature_details`, such as charts, pivot tables, slicers/timelines, drawings/shapes, form/ActiveX controls, sparklines, VBA macros, or worksheet extensions).
- **Fix:**
  - **For Excel What-If data tables (`data_tables` non-empty):** Do **not** route through `--in-place` or plain `--output`. **Preferred:** replace the What-If data table(s) in a new versioned copy with explicit live `IF(WACC<=g,"NM", SUMPRODUCT(...))` sensitivity formulas so LibreOffice recalculates every cell accurately and Excel opens cleanly. **If native What-If data tables must be preserved:** keep the `openpyxl`-saved versioned copy (`research/companies/<TICKER>/models/<TICKER>_Model_YYYY-MM-DD.xlsx`) untouched as the canonical Excel workbook; run `python3 scripts/recalc_xlsx.py <canonical.xlsx> 30 --strip-data-tables --output /tmp/<name>_audit.xlsx`; run `validate_dcf.py /tmp/<name>_audit.xlsx` and read every non-sensitivity financial metric (Revenue, EBITDA, EBIT, EPS, FCF, WACC, EV, Implied Share Price) strictly from `/tmp/<name>_audit.xlsx`; tag changed sensitivity grids `[UNVERIFIED — REQUIRES EXCEL RECALC]` (or cite unchanged grids only from the untouched prior Excel-cached file), delete `/tmp/<name>_audit.xlsx` after drafting, and note prominently in the handoff (including in Subagent Mode) that the canonical Excel file must be opened/saved in Microsoft Excel to populate cached values.
  - **For other `lossy_features` (when `data_tables` is empty):** Run `python3 scripts/recalc_xlsx.py <model.xlsx>` (default non-destructive / `--check-only`) for safe read-only auditing without mutating the workbook, or pass `--output <new.xlsx>` to write a recalculated separate copy while leaving the original untouched (inspect and disclose `lossy_features`, `lossy_feature_details`, and `lossy_features_inspected`). For newly built DCF models, always use live `IF(WACC<=g,"NM", SUMPRODUCT(...))` sensitivity formulas (never Excel What-If data tables).

### `#REF!` Errors
- **Cause:** Formulas reference wrong or deleted rows (usually from inserting headers after writing formulas), or an out-of-bounds `INDEX` row offset (e.g., `Case` outside `1..3` or the stacked scenario range `C$26:C$58` shorter than the 33 rows spanning Bear/Base/Bull metrics: `(3 - 1) * BLOCK_STRIDE + 9 = 33`).
- **Fix:** Lock every section's row constants first (see `references/dcf-layout-and-formulas.md` and `scripts/build_dcf_skeleton.py`), verify `Case` is `1`, `2`, or `3` with a 33-row `INDEX` range (`C$26:C$58`), then regenerate the workbook cleanly.

### `#DIV/0!` Errors
- **Cause:** Division by zero (e.g., `WACC - g = 0`, zero shares, zero total capital, or zero EBITDA).
- **Fix:** Ensure `g < WACC`, verify diluted shares `> 0`, and guard ratio cells with `=IF(divisor=0,"NM",num/divisor)`.

### `#VALUE!`, `#NAME?`, `#NUM!`, `#N/A`, `#NULL!` Errors
- `#VALUE!`: Text string stored where a numeric input is expected (convert formatted numbers to floats).
- `#NAME?`: Misspelled Excel function name or missing `Case` defined name (`wb.defined_names["Case"] = DefinedName("Case", attr_text="DCF!$B$4")`).
- `#NUM!`: Invalid exponent or negative base (check WACC and discount periods).
- `#N/A`: Lookup key not found (`VLOOKUP`, `XLOOKUP`, or `MATCH` mismatch, or an explicit `NA()` placeholder).
- `#NULL!`: Accidental space intersection operator in a range reference (missing comma or colon).

## 2. Valuation Seems Unreasonable

### Implied Share Price Far Too High
- Check **TV `%` of EV** (`DCF!C113`): `50%–70%` is a **mature-company diagnostic benchmark, NOT a valuation target** (`validate_dcf.py` warns if `< 50%` or `> 70%`). Confirm `g <= 3.5%` and `< WACC`, but **NEVER artificially tune WACC, `g`, or operating assumptions just to clear a `> 70%` warning** — `70%–85%+` is normal for high-growth companies on a 5-year DCF; retain fundamental assumptions, disclose the TV concentration, and cross-check via Exit Multiple TV and trading comps. *(Selecting a 7–10 year explicit horizon is an upfront modeling choice based on time-to-steady-state, not a post-hoc fix.)*
- Confirm Exit Multiple TV is discounted strictly at `(1 + WACC)^N` (NOT `N - 0.5`; only mid-year Perpetuity Growth TV uses `N - 0.5`).
- Confirm SBC is NOT added back to UFCF without modeling full dilution/repurchase offset.
- Check whether `Net Debt / EV` was accidentally used in WACC (must use gross-capitalization weights `E/(E+D+P)`, `D/(E+D+P)`, `P/(E+D+P)`).

### Implied Share Price Far Too Low
- Verify the **Enterprise-to-Equity bridge** signs (`- Gross Debt - Preferred - NCI + Cash + Equity Investments`).
- Confirm **ASC 842 operating lease liabilities** were not double-counted (do not deduct them from EV if FCF already deducts operating lease rent).
- Check WACC (`WACC!C30`) against peer range (`5%–20%`) and verify CapEx / NWC signs.

## 3. Case Selector Not Working

### Active Case Block Not Updating When Switching `Case` (`DCF!B4`)
- Confirm `DCF!B4` holds an integer (`1`, `2`, or `3`) with `1..3` `DataValidation`, and `wb.defined_names["Case"]` points to `DCF!$B$4`.
- Verify `DCF!C4` uses `=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")`.
- Confirm Active Case formulas use `INT($B$4)` and match the exact vertical stride of the Bear/Base/Bull blocks: `=INDEX(C$26:C$58,(INT($B$4)-1)*12+offset)`.
- Test switching `--case 1`, `--case 2`, `--case 3` and recalculating via `recalc_xlsx.py <model.xlsx> 30 --in-place` to confirm Bear < Base < Bull implied share prices.
