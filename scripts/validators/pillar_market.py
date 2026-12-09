"""Pillar 2: Market Data Ground Truth Validator (Price, 52W Range, FX, ADR Parity, Splits, Rf)."""

from __future__ import annotations

import re
from typing import Any

from .artifact_extract import ArtifactMetrics, CurrencyAmount
from .excel_extract import ModelExtraction
from .market_client import MarketClient
from .models import CheckResult, Severity
from .registry import IssuerInfo

NORMALIZED_RF_RE = re.compile(r"\b(?:normali[sz]ed|20[\s-]?y|30[\s-]?y|long[\s-]term\s+avg|through[\s-]cycle|blended)\b", re.IGNORECASE)


def _pick_amount_for_currency(amounts: list[CurrencyAmount], target_ccy: str) -> float | None:
    ccy = target_ccy.upper()
    for a in amounts:
        if a.currency and a.currency.upper() == ccy:
            return a.value
    if len(amounts) == 1 and amounts[0].currency is None:
        return amounts[0].value
    return None


def _resolve_valuation_date(
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    manifest: dict[str, Any] | None = None,
) -> str | None:
    if manifest and manifest.get("valuation_date"):
        return str(manifest["valuation_date"])[:10]
    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if am and am.valuation_date:
            return am.valuation_date
    if model.valuation_date:
        return model.valuation_date
    # Fallback to date in model filename if present
    m = re.search(r"(202\d-\d{2}-\d{2})", model.path.name)
    return m.group(1) if m else None


def _resolve_reported_price(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    *,
    secondary: bool = False,
) -> tuple[float | None, str]:
    """Resolve reported primary or secondary/ADR share price across model & valuation artifacts."""
    if not secondary:
        # Check model first
        if model.current_price is not None:
            return model.current_price, model.current_price_coord or "model"
        for key in ("valuation_md", "thesis_md", "docx"):
            am = artifacts_map.get(key)
            if am and am.current_prices:
                v = _pick_amount_for_currency(am.current_prices, issuer.trading_currency)
                if v is not None:
                    return v, am.raw_sources.get("current_price", key)
                return am.current_prices[0].value, am.raw_sources.get("current_price", key)
        return None, ""
    else:
        sec_ccy = (issuer.secondary_currency or "USD").upper()
        if model.secondary_price is not None:
            # Guard against US-ADS-primary models (e.g., BIDU/BABA) where an "ADS Price" label repeats
            # the primary USD price rather than quoting the foreign ordinary secondary (e.g., 9888.HK in HKD).
            # Require explicit cell/label provenance so a legitimate 1:1 parity secondary quote is never hidden.
            same_cell = (
                bool(model.secondary_price_coord)
                and bool(model.current_price_coord)
                and model.secondary_price_coord == model.current_price_coord
            )
            lbl_up = (model.secondary_price_label or "").upper()
            sec_sym_up = (issuer.yf_secondary or "").upper()
            prim_sym_up = issuer.yf_primary.upper()
            mentions_secondary = (
                (sec_ccy and re.search(rf"\b{re.escape(sec_ccy)}\b", lbl_up) is not None)
                or (bool(sec_sym_up) and sec_sym_up in lbl_up)
            )
            mentions_primary = (
                re.search(r"\b(?:USD|ADS|ADR|OTC)\b", lbl_up) is not None
                or (bool(prim_sym_up) and re.search(rf"\b{re.escape(prim_sym_up)}\b", lbl_up) is not None)
            )
            is_duplicate_primary_ads = (
                issuer.trading_currency.upper() == "USD"
                and sec_ccy != "USD"
                and not mentions_secondary
                and (
                    same_cell
                    or (bool(lbl_up) and mentions_primary)
                    or (
                        model.current_price is not None
                        and abs(model.secondary_price - model.current_price) <= 1e-6
                    )
                )
            )
            if not is_duplicate_primary_ads:
                return model.secondary_price, "model (secondary)"
        for key in ("valuation_md", "thesis_md", "docx"):
            am = artifacts_map.get(key)
            if am and am.current_prices:
                # If dual-listed and trading currency != secondary currency, find secondary currency amount
                if issuer.trading_currency != sec_ccy:
                    v = _pick_amount_for_currency(am.current_prices, sec_ccy)
                    if v is not None:
                        return v, am.raw_sources.get("current_price", key)
                elif len(am.current_prices) >= 2:
                    return am.current_prices[1].value, am.raw_sources.get("current_price", key)
        return None, ""


def _resolve_reported_fx(
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
) -> tuple[float | None, str]:
    if model.fx_rate is not None:
        return model.fx_rate, model.fx_coord or "model"
    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if am and am.fx_rates:
            return am.fx_rates[0], f"{key}:fx"
    return None, ""


def _resolve_52w_range(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
) -> tuple[float | None, float | None, str | None, str]:
    cands: list[tuple[float, float, str | None, str]] = []
    if model.week52_low is not None and model.week52_high is not None:
        cands.append((model.week52_low, model.week52_high, model.week52_currency, "model"))
    for key in ("valuation_md", "thesis_md", "docx", "research_md"):
        am = artifacts_map.get(key)
        if am and am.week52_low is not None and am.week52_high is not None:
            cands.append((am.week52_low, am.week52_high, am.week52_currency, key))
    if not cands:
        return None, None, None, ""
    prim_ccy = issuer.trading_currency.upper()
    for lo, hi, ccy, src in cands:
        if ccy and ccy.upper() == prim_ccy:
            return lo, hi, ccy, src
    return cands[0]


def run_market_pillar(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    market_client: MarketClient,
    *,
    manifest: dict[str, Any] | None = None,
) -> tuple[list[CheckResult], dict[str, Any]]:
    """Execute Pillar 2 market data ground-truth validation."""
    checks: list[CheckResult] = []
    val_date = _resolve_valuation_date(model, artifacts_map, manifest)
    meta: dict[str, Any] = {
        "valuation_date": val_date,
        "yf_primary": issuer.yf_primary,
        "yf_secondary": issuer.yf_secondary,
    }

    if not val_date:
        checks.append(
            CheckResult(
                id="MKT.VALUATION_DATE",
                pillar="market",
                severity=Severity.WARN,
                metric="Valuation Date",
                message="Could not determine valuation date from model or valuation artifacts.",
            )
        )
        return checks, meta

    # 1. Primary Closing Share Price (MKT.PRICE)
    rep_price, price_src = _resolve_reported_price(issuer, model, artifacts_map, secondary=False)
    mkt_primary = market_client.get_close_on_date(issuer.yf_primary, val_date)

    # Special case: AZN model may quote NYSE ADR ($USD) as primary headline price even though AZN.L is LSE primary
    used_symbol = issuer.yf_primary
    used_is_pence = issuer.yf_primary_pence
    used_currency = issuer.trading_currency
    if (
        mkt_primary is not None
        and rep_price is not None
        and issuer.yf_secondary
        and model.currency == issuer.secondary_currency
        and issuer.trading_currency != issuer.secondary_currency
    ):
        mkt_sec_probe = market_client.get_close_on_date(issuer.yf_secondary, val_date)
        if mkt_sec_probe is not None:
            prim_px = mkt_primary["close"] / 100.0 if used_is_pence else mkt_primary["close"]
            sec_px = mkt_sec_probe["close"]
            if abs(rep_price - sec_px) / max(sec_px, 1e-9) < abs(rep_price - prim_px) / max(prim_px, 1e-9):
                mkt_primary = mkt_sec_probe
                used_symbol = issuer.yf_secondary
                used_is_pence = False
                used_currency = issuer.secondary_currency or "USD"

    if rep_price is None:
        checks.append(
            CheckResult(
                id="MKT.PRICE",
                pillar="market",
                severity=Severity.WARN,
                metric=f"Closing Price ({used_symbol})",
                message="Reported current share price could not be extracted from model or reports.",
            )
        )
    elif mkt_primary is None:
        checks.append(
            CheckResult(
                id="MKT.PRICE",
                pillar="market",
                severity=Severity.SKIP if market_client.offline else Severity.WARN,
                metric=f"Closing Price ({used_symbol})",
                actual=rep_price,
                sources={"model": price_src, "ground_truth": f"yfinance:{used_symbol} ({val_date})"},
                message=(
                    f"Market close for {used_symbol} on {val_date} unavailable "
                    f"({'offline/uncached' if market_client.offline else 'yfinance fetch returned no data'})."
                ),
            )
        )
    else:
        gt_close = mkt_primary["close"] / 100.0 if used_is_pence else mkt_primary["close"]
        # Handle LSE pence vs GBP automatically if reported in pence
        if issuer.yf_primary_pence and used_symbol == issuer.yf_primary and rep_price > gt_close * 20:
            gt_close = mkt_primary["close"]

        delta_abs = rep_price - gt_close
        delta_pct = abs(delta_abs) / abs(gt_close) if gt_close > 0 else 1.0
        warn_cap = 0.025 if issuer.is_otc_only else 0.015
        if delta_pct <= 0.01:
            sev = Severity.PASS
        elif delta_pct <= warn_cap:
            sev = Severity.WARN
        else:
            sev = Severity.FAIL

        checks.append(
            CheckResult(
                id="MKT.PRICE",
                pillar="market",
                severity=sev,
                metric=f"Closing Price ({used_symbol}, {val_date})",
                expected=round(gt_close, 4),
                actual=round(rep_price, 4),
                delta_abs=delta_abs,
                delta_pct=delta_pct,
                tolerance=f"<=1.0% PASS / <={warn_cap * 100:.1f}% WARN",
                sources={
                    "model": price_src,
                    "ground_truth": f"yfinance:{used_symbol} close={gt_close:.4f} on {mkt_primary['actual_date']}",
                },
                message=(
                    f"Reported price ({rep_price:,.2f}) vs yfinance close ({gt_close:,.2f} on "
                    f"{mkt_primary['actual_date']}): delta {delta_pct * 100:.2f}%."
                ),
            )
        )

        # 2. 52-Week High/Low Range (MKT.52W_RANGE) — disambiguate currency cleanly, never silently drop outliers!
        rep_low, rep_high, rng_ccy, rng_src = _resolve_52w_range(issuer, model, artifacts_map)
        gt_low = mkt_primary.get("low_52w")
        gt_high = mkt_primary.get("high_52w")
        if rep_low is not None and rep_high is not None and gt_low is not None and gt_high is not None:
            best_sym = used_symbol
            best_mkt = mkt_primary
            best_is_pence = used_is_pence

            # If extracted 52W range explicitly specifies the secondary/ADR currency (e.g. USD for KYCCF/SAP/CP),
            # compare directly against the secondary/ADR listing instead of primary listing.
            sec_ccy = (issuer.secondary_currency or "USD").upper()
            if (
                rng_ccy is not None
                and issuer.yf_secondary
                and issuer.yf_secondary != used_symbol
                and rng_ccy.upper() == sec_ccy
                and rng_ccy.upper() != used_currency.upper()
            ):
                mkt_sec_52 = market_client.get_close_on_date(issuer.yf_secondary, val_date)
                if mkt_sec_52 and mkt_sec_52.get("low_52w") and mkt_sec_52.get("high_52w"):
                    best_sym = issuer.yf_secondary
                    best_mkt = mkt_sec_52
                    best_is_pence = False

            best_gt_low = float(best_mkt["low_52w"]) / (100.0 if best_is_pence else 1.0)
            best_gt_high = float(best_mkt["high_52w"]) / (100.0 if best_is_pence else 1.0)
            d_low = abs(rep_low - best_gt_low) / max(best_gt_low, 1e-9)
            d_high = abs(rep_high - best_gt_high) / max(best_gt_high, 1e-9)
            c_low = best_mkt.get("close_low_52w")
            c_high = best_mkt.get("close_high_52w")
            if c_low and c_high:
                cl_v = float(c_low) / (100.0 if best_is_pence else 1.0)
                ch_v = float(c_high) / (100.0 if best_is_pence else 1.0)
                d_low = min(d_low, abs(rep_low - cl_v) / max(cl_v, 1e-9))
                d_high = min(d_high, abs(rep_high - ch_v) / max(ch_v, 1e-9))
            max_d = max(d_low, d_high)

            # When 52W currency was unlabeled on a dual-listed issuer, also check secondary listing
            if (
                rng_ccy is None
                and max_d > 0.04
                and issuer.yf_secondary
                and issuer.yf_secondary != best_sym
            ):
                mkt_sec_52 = market_client.get_close_on_date(issuer.yf_secondary, val_date)
                if mkt_sec_52 and mkt_sec_52.get("low_52w") and mkt_sec_52.get("high_52w"):
                    sl = float(mkt_sec_52["low_52w"])
                    sh = float(mkt_sec_52["high_52w"])
                    sd_l = abs(rep_low - sl) / max(sl, 1e-9)
                    sd_h = abs(rep_high - sh) / max(sh, 1e-9)
                    sc_l = mkt_sec_52.get("close_low_52w")
                    sc_h = mkt_sec_52.get("close_high_52w")
                    if sc_l and sc_h:
                        sd_l = min(sd_l, abs(rep_low - float(sc_l)) / max(float(sc_l), 1e-9))
                        sd_h = min(sd_h, abs(rep_high - float(sc_h)) / max(float(sc_h), 1e-9))
                    if max(sd_l, sd_h) < max_d:
                        d_low, d_high = sd_l, sd_h
                        max_d = max(sd_l, sd_h)
                        best_sym = issuer.yf_secondary
                        best_gt_low, best_gt_high = sl, sh

            if max_d <= 0.02:
                sev_52 = Severity.PASS
            elif max_d <= 0.04:
                sev_52 = Severity.WARN
            else:
                sev_52 = Severity.FAIL
            checks.append(
                CheckResult(
                    id="MKT.52W_RANGE",
                    pillar="market",
                    severity=sev_52,
                    metric=f"52-Week Range ({best_sym})",
                    expected=f"{best_gt_low:.2f} - {best_gt_high:.2f}",
                    actual=f"{rep_low:.2f} - {rep_high:.2f}",
                    delta_pct=max_d,
                    tolerance="<=2.0% PASS / <=4.0% WARN",
                    sources={"artifact": rng_src, "ground_truth": f"yfinance:{best_sym} 52W OHLCV"},
                    message=f"52W range max deviation {max_d * 100:.2f}% (low {d_low * 100:.2f}%, high {d_high * 100:.2f}%).",
                )
            )

        # 4b. Splits Check (MKT.SPLITS)
        splits_after = mkt_primary.get("splits_after_val") or []
        if splits_after:
            checks.append(
                CheckResult(
                    id="MKT.SPLITS",
                    pillar="market",
                    severity=Severity.WARN,
                    metric=f"Post-Valuation Splits ({used_symbol})",
                    actual=splits_after,
                    sources={"ground_truth": f"yfinance:{used_symbol}"},
                    message=f"Stock split(s) occurred after valuation date {val_date}: {splits_after}.",
                )
            )

    # 1b. Secondary / ADR Price Check (if dual-listed)
    if issuer.yf_secondary and used_symbol != issuer.yf_secondary:
        sec_rep, sec_src = _resolve_reported_price(issuer, model, artifacts_map, secondary=True)
        mkt_sec = market_client.get_close_on_date(issuer.yf_secondary, val_date)
        if sec_rep is not None and mkt_sec is not None:
            gt_sec = mkt_sec["close"]
            d_abs = sec_rep - gt_sec
            d_pct = abs(d_abs) / max(gt_sec, 1e-9)
            is_otc = issuer.yf_secondary.endswith("F") or issuer.yf_secondary.endswith("Y")
            warn_cap = 0.025 if is_otc else 0.015
            sev = Severity.PASS if d_pct <= 0.01 else (Severity.WARN if d_pct <= warn_cap else Severity.FAIL)
            # OTC parity quotes (e.g., "USD 36.32 Oslo parity") can legitimately differ from stale OTC print -> WARN
            if is_otc and sev == Severity.FAIL and "parity" in sec_src.lower():
                sev = Severity.WARN
            checks.append(
                CheckResult(
                    id="MKT.PRICE.SECONDARY",
                    pillar="market",
                    severity=sev,
                    metric=f"Secondary/ADR Price ({issuer.yf_secondary}, {val_date})",
                    expected=round(gt_sec, 4),
                    actual=round(sec_rep, 4),
                    delta_abs=d_abs,
                    delta_pct=d_pct,
                    tolerance=f"<=1.0% PASS / <={warn_cap * 100:.1f}% WARN",
                    sources={"artifact": sec_src, "ground_truth": f"yfinance:{issuer.yf_secondary} ({mkt_sec['actual_date']})"},
                    message=f"Secondary/ADR price ({sec_rep:,.2f}) vs yfinance ({gt_sec:,.2f}): delta {d_pct * 100:.2f}%.",
                )
            )

    # 3. Spot FX Rate (MKT.FX)
    fx_gt_rates: dict[str, float] = {}
    meta["fx_gt_rates"] = fx_gt_rates
    fx_gt_rate: float | None = None
    if issuer.fx_pair:
        fx_data = market_client.get_fx_rate(issuer.fx_pair, val_date)
        rep_fx, fx_src = _resolve_reported_fx(model, artifacts_map)
        if fx_data is not None:
            fx_gt_rate = fx_data["rate"]
            if fx_gt_rate and fx_gt_rate > 0:
                fx_gt_rates[issuer.fx_pair] = float(fx_gt_rate)
        if rep_fx is not None and fx_gt_rate is not None:
            # Handle quote inversion automatically (e.g. USD/EUR vs EUR/USD)
            inv_gt = 1.0 / fx_gt_rate if fx_gt_rate > 0 else fx_gt_rate
            d_direct = abs(rep_fx - fx_gt_rate) / max(fx_gt_rate, 1e-9)
            d_inv = abs(rep_fx - inv_gt) / max(inv_gt, 1e-9)
            if d_direct <= d_inv:
                eff_gt = fx_gt_rate
                d_pct = d_direct
            else:
                eff_gt = inv_gt
                d_pct = d_inv
            sev = Severity.PASS if d_pct <= 0.015 else (Severity.WARN if d_pct <= 0.03 else Severity.FAIL)
            checks.append(
                CheckResult(
                    id="MKT.FX",
                    pillar="market",
                    severity=sev,
                    metric=f"Spot FX Rate ({issuer.fx_pair})",
                    expected=round(eff_gt, 6),
                    actual=round(rep_fx, 6),
                    delta_abs=rep_fx - eff_gt,
                    delta_pct=d_pct,
                    tolerance="<=1.5% PASS / <=3.0% WARN",
                    sources={"model": fx_src, "ground_truth": f"yfinance:{issuer.fx_pair} ({fx_data['actual_date']})"},
                    message=f"Reported FX ({rep_fx:.4f}) vs yfinance {issuer.fx_pair} ({eff_gt:.4f}): delta {d_pct * 100:.2f}%.",
                )
            )
        elif rep_fx is not None and fx_data is None:
            checks.append(
                CheckResult(
                    id="MKT.FX",
                    pillar="market",
                    severity=Severity.SKIP if market_client.offline else Severity.WARN,
                    metric=f"Spot FX Rate ({issuer.fx_pair})",
                    actual=rep_fx,
                    sources={"model": fx_src, "ground_truth": f"yfinance:{issuer.fx_pair}"},
                    message="Spot FX ground truth unavailable (offline/uncached).",
                )
            )

    # 4a. ADR Target Parity (MKT.ADR_PARITY)
    parity_fx_pair = issuer.adr_fx_pair or issuer.fx_pair
    parity_fx_mode = issuer.adr_fx_quote_mode or issuer.fx_quote_mode
    trd_ccy = issuer.trading_currency.upper()
    sec_ccy = (issuer.secondary_currency or "USD").upper()
    if issuer.yf_secondary and issuer.adr_ratio and parity_fx_pair and trd_ccy != sec_ccy:
        val_am = artifacts_map.get("valuation_md") or artifacts_map.get("thesis_md")
        if val_am and len(val_am.target_prices) >= 2:
            home_tgt = _pick_amount_for_currency(val_am.target_prices, trd_ccy)
            sec_tgt = _pick_amount_for_currency(val_am.target_prices, sec_ccy)
            if issuer.adr_fx_pair and issuer.adr_fx_pair != issuer.fx_pair:
                p_fx_data = market_client.get_fx_rate(parity_fx_pair, val_date)
                parity_gt_rate = p_fx_data["rate"] if p_fx_data is not None else None
                if parity_gt_rate and parity_gt_rate > 0:
                    fx_gt_rates[issuer.adr_fx_pair] = float(parity_gt_rate)
                use_fx = parity_gt_rate
            else:
                parity_gt_rate = fx_gt_rate
                rep_fx, _ = _resolve_reported_fx(model, artifacts_map)
                use_fx = rep_fx or parity_gt_rate
            if home_tgt is not None and sec_tgt is not None and use_fx is not None and use_fx > 0:
                expected_adr: float | None = None
                if trd_ccy != "USD" and sec_ccy == "USD":
                    # Foreign ordinary primary -> USD ADR/OTC secondary (e.g., 2330.TW -> TSM 5:1, ASML.AS -> ASML 1:1)
                    if parity_fx_mode == "USD_PER_CCY":
                        usd_per_ccy = (
                            use_fx
                            if (parity_gt_rate is None or abs(use_fx - parity_gt_rate) <= abs(1.0 / use_fx - parity_gt_rate))
                            else 1.0 / use_fx
                        )
                        expected_adr = home_tgt * issuer.adr_ratio * usd_per_ccy
                    elif parity_fx_mode == "CCY_PER_USD":
                        ccy_per_usd = (
                            use_fx
                            if (parity_gt_rate is not None and abs(use_fx - parity_gt_rate) <= abs(1.0 / use_fx - parity_gt_rate))
                            else (use_fx if use_fx > 1.0 else (1.0 / use_fx))
                        )
                        expected_adr = (home_tgt * issuer.adr_ratio) / ccy_per_usd
                elif trd_ccy == "USD" and sec_ccy != "USD":
                    # USD ADS/OTC primary -> foreign ordinary secondary (e.g., BABA -> 9988.HK 8:1, RCI -> RCI-B.TO 1:1)
                    if parity_fx_mode == "USD_PER_CCY":
                        usd_per_ccy = (
                            use_fx
                            if (parity_gt_rate is None or abs(use_fx - parity_gt_rate) <= abs(1.0 / use_fx - parity_gt_rate))
                            else 1.0 / use_fx
                        )
                        expected_adr = (home_tgt / issuer.adr_ratio) / usd_per_ccy
                    elif parity_fx_mode == "CCY_PER_USD":
                        ccy_per_usd = (
                            use_fx
                            if (parity_gt_rate is not None and abs(use_fx - parity_gt_rate) <= abs(1.0 / use_fx - parity_gt_rate))
                            else (use_fx if use_fx > 1.0 else (1.0 / use_fx))
                        )
                        expected_adr = (home_tgt * ccy_per_usd) / issuer.adr_ratio
                elif parity_fx_mode == "CROSS_RATE":
                    pair_code = parity_fx_pair.upper().removesuffix("=X")
                    if len(pair_code) == 6:
                        base_ccy, quote_ccy = pair_code[:3], pair_code[3:]
                        if trd_ccy == base_ccy and sec_ccy == quote_ccy:
                            expected_adr = home_tgt * issuer.adr_ratio * use_fx
                        elif trd_ccy == quote_ccy and sec_ccy == base_ccy:
                            expected_adr = (home_tgt * issuer.adr_ratio) / use_fx

                if expected_adr is not None:
                    d_abs = sec_tgt - expected_adr
                    d_pct = abs(d_abs) / max(expected_adr, 1e-9)
                    # Check if an ADR premium is explicitly discussed in Valuation_Analysis.md (e.g., TSM)
                    adr_prem_noted = False
                    if val_am.path.is_file():
                        txt = val_am.path.read_text(encoding="utf-8", errors="ignore")
                        if re.search(r"\badr\s+premium\b", txt, re.IGNORECASE):
                            adr_prem_noted = True
                    if d_pct <= 0.01:
                        sev = Severity.PASS
                    elif adr_prem_noted:
                        sev = Severity.WARN
                    else:
                        sev = Severity.FAIL
                    checks.append(
                        CheckResult(
                            id="MKT.ADR_PARITY",
                            pillar="market",
                            severity=sev,
                            metric=f"ADR Target FX Conversion ({issuer.ticker})",
                            expected=round(expected_adr, 2),
                            actual=round(sec_tgt, 2),
                            delta_abs=d_abs,
                            delta_pct=d_pct,
                            tolerance="<=1.0% (unless ADR premium modeled)",
                            sources={"artifact": val_am.raw_sources.get("target_price", val_am.path.name)},
                            message=(
                                f"ADR target ({sec_tgt:.2f}) vs FX-converted home target ({expected_adr:.2f}, "
                                f"ratio {issuer.adr_ratio:g}:1 via {parity_fx_pair}): delta {d_pct * 100:.2f}%"
                                + (" [ADR premium explicitly modeled]." if adr_prem_noted else ".")
                            ),
                        )
                    )

    # 5. Risk-Free Rate Check (MKT.RF)
    rf = model.risk_free_rate
    rf_src = model.rf_coord or "model"
    if rf is None:
        for k in ("valuation_md", "docx"):
            am = artifacts_map.get(k)
            if am and am.risk_free_rate is not None:
                rf = am.risk_free_rate
                rf_src = f"{k}:rf"
                break

    if rf is not None:
        # Determine if WACC is USD-based or non-USD sovereign
        is_usd_rf = (model.currency == "USD") or ("^TNX" in issuer.rf_benchmark and model.currency == "USD")
        if is_usd_rf:
            tnx = market_client.get_us_10y_yield(val_date)
            if tnx is None:
                checks.append(
                    CheckResult(
                        id="MKT.RF",
                        pillar="market",
                        severity=Severity.SKIP if market_client.offline else Severity.WARN,
                        metric="Risk-Free Rate (US 10Y)",
                        actual=round(rf, 5),
                        sources={"model": rf_src, "ground_truth": "yfinance:^TNX"},
                        message="US 10Y Treasury yield (^TNX) unavailable (offline/uncached).",
                    )
                )
            else:
                gt_rf = tnx["yield_decimal"]
                diff_bps = abs(rf - gt_rf) * 10_000.0
                is_norm = bool(NORMALIZED_RF_RE.search(model.rf_note))
                if diff_bps <= 35.0:
                    sev = Severity.PASS
                elif diff_bps <= 75.0 or is_norm:
                    sev = Severity.WARN
                else:
                    sev = Severity.FAIL
                checks.append(
                    CheckResult(
                        id="MKT.RF",
                        pillar="market",
                        severity=sev,
                        metric="Risk-Free Rate vs US 10Y (^TNX)",
                        expected=round(gt_rf, 5),
                        actual=round(rf, 5),
                        delta_abs=rf - gt_rf,
                        delta_pct=diff_bps / 10_000.0,
                        tolerance="<=35 bps PASS / <=75 bps WARN",
                        sources={"model": rf_src, "ground_truth": f"yfinance:^TNX ({tnx['actual_date']}: {gt_rf * 100:.2f}%)"},
                        message=(
                            f"Model Rf ({rf * 100:.2f}%) vs ^TNX ({gt_rf * 100:.2f}%): diff {diff_bps:.1f} bps"
                            + (" [normalized/long-bond note present]." if is_norm else ".")
                        ),
                    )
                )
        else:
            lo_rf, hi_rf = issuer.rf_bounds
            in_bounds = lo_rf <= rf <= hi_rf
            checks.append(
                CheckResult(
                    id="MKT.RF",
                    pillar="market",
                    severity=Severity.PASS if in_bounds else Severity.WARN,
                    metric=f"Risk-Free Rate ({issuer.rf_benchmark})",
                    expected=f"{lo_rf * 100:.1f}% - {hi_rf * 100:.1f}%",
                    actual=round(rf, 5),
                    tolerance=f"{issuer.rf_benchmark} plausible bounds",
                    sources={"model": rf_src, "ground_truth": issuer.rf_benchmark},
                    message=(
                        f"Non-USD Rf ({rf * 100:.2f}%) within {issuer.rf_benchmark} bounds "
                        f"({lo_rf * 100:.1f}%–{hi_rf * 100:.1f}%)."
                        if in_bounds
                        else f"Non-USD Rf ({rf * 100:.2f}%) outside typical {issuer.rf_benchmark} bounds "
                        f"({lo_rf * 100:.1f}%–{hi_rf * 100:.1f}%); verify currency-matched benchmark."
                    ),
                )
            )

    return checks, meta
