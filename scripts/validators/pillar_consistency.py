"""Pillar 3: Cross-Artifact Consistency & Deterministic Accounting/Valuation Invariants."""

from __future__ import annotations

import math
from typing import Any

from .artifact_extract import ArtifactMetrics, CurrencyAmount
from .excel_extract import ModelExtraction
from .models import CheckResult, Severity
from .registry import IssuerInfo


def _pick_matching_currency_value(
    amounts: list[CurrencyAmount],
    preferred_ccy: str,
    anchor: float | None = None,
    *,
    in_millions: bool = False,
) -> float | None:
    if not amounts:
        return None
    ccy = preferred_ccy.upper()
    same_ccy = [a for a in amounts if a.currency and a.currency.upper() == ccy]
    pool = same_ccy if same_ccy else amounts
    vals = [a.in_millions() if in_millions else a.value for a in pool]
    if anchor is not None and anchor > 0:
        # Pick the candidate closest in relative terms to the anchor (handles BRK-A/BRK-B & dual-ccy cleanly)
        return min(vals, key=lambda v: abs(v - anchor) / anchor)
    return vals[0]


def _check_rating_consistency(
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    checks: list[CheckResult],
) -> str | None:
    observed: dict[str, str] = {}
    if model.rating:
        observed["model"] = model.rating
    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if am and am.rating:
            observed[key] = am.rating

    if len(observed) < 2:
        checks.append(
            CheckResult(
                id="CONS.RATING",
                pillar="consistency",
                severity=Severity.WARN,
                metric="Headline Rating Consistency",
                actual=observed,
                sources=observed,
                message=f"Rating extracted from fewer than 2 deliverables ({observed}).",
            )
        )
        return next(iter(observed.values()), None)

    unique = set(observed.values())
    if len(unique) == 1:
        rating_val = next(iter(unique))
        checks.append(
            CheckResult(
                id="CONS.RATING",
                pillar="consistency",
                severity=Severity.PASS,
                metric="Headline Rating Consistency",
                expected=rating_val,
                actual=rating_val,
                sources=observed,
                message=f"All {len(observed)} deliverables agree on rating '{rating_val}'.",
            )
        )
        return rating_val

    checks.append(
        CheckResult(
            id="CONS.RATING",
            pillar="consistency",
            severity=Severity.FAIL,
            metric="Headline Rating Consistency",
            expected=observed.get("valuation_md") or observed.get("model"),
            actual=observed,
            sources=observed,
            message=f"Rating mismatch across deliverables: {observed}.",
        )
    )
    return observed.get("valuation_md") or observed.get("model")


def _check_price_consistency(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    checks: list[CheckResult],
) -> float | None:
    ccy = issuer.trading_currency
    anchor = model.current_price
    observed: dict[str, float] = {}
    if anchor is not None:
        observed["model"] = anchor

    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if not am or not am.current_prices:
            continue
        val = _pick_matching_currency_value(am.current_prices, ccy, anchor=anchor)
        if val is not None:
            observed[key] = val
            if anchor is None:
                anchor = val

    if len(observed) < 2:
        checks.append(
            CheckResult(
                id="CONS.CURRENT_PRICE",
                pillar="consistency",
                severity=Severity.WARN,
                metric="Current Price Consistency",
                actual=observed,
                sources=observed,
                message=f"Current price extracted from fewer than 2 deliverables ({observed}).",
            )
        )
        return anchor

    ref_val = observed.get("model") or observed.get("valuation_md") or next(iter(observed.values()))
    max_pct = 0.0
    worst_pair = ""
    for k, v in observed.items():
        pct = abs(v - ref_val) / max(ref_val, 1e-9)
        if pct > max_pct:
            max_pct = pct
            worst_pair = f"{k}={v:.2f} vs ref={ref_val:.2f}"

    sev = Severity.PASS if max_pct <= 0.002 else (Severity.WARN if max_pct <= 0.005 else Severity.FAIL)
    checks.append(
        CheckResult(
            id="CONS.CURRENT_PRICE",
            pillar="consistency",
            severity=sev,
            metric=f"Current Price Consistency ({ccy})",
            expected=round(ref_val, 4),
            actual={k: round(v, 4) for k, v in observed.items()},
            delta_pct=max_pct,
            tolerance="<=0.2% PASS / <=0.5% WARN",
            sources=observed,
            message=(
                f"Current price aligns across {len(observed)} deliverables (max delta {max_pct * 100:.2f}%)."
                if sev != Severity.FAIL
                else f"Current price mismatch across deliverables ({worst_pair}, delta {max_pct * 100:.2f}%)."
            ),
        )
    )
    return ref_val


def _check_target_price_consistency(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    checks: list[CheckResult],
) -> tuple[float | None, float | None]:
    """Reconcile 12M Target Price across model, Valuation_Analysis.md, thesis.md, and .docx.

    Accepts either the model's unrounded blended target or its explicitly rounded headline target.
    """
    ccy = issuer.trading_currency
    model_anchors = [v for v in (model.target_price_rounded, model.target_price_raw) if v is not None and v > 0]
    anchor = model_anchors[0] if model_anchors else None

    observed: dict[str, float] = {}
    if model.target_price_rounded is not None:
        observed["model_rounded"] = model.target_price_rounded
    if model.target_price_raw is not None:
        observed["model_blended"] = model.target_price_raw

    doc_observed: dict[str, float] = {}
    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if not am or not am.target_prices:
            continue
        val = _pick_matching_currency_value(am.target_prices, ccy, anchor=anchor)
        if val is not None:
            doc_observed[key] = val
            if anchor is None:
                anchor = val

    if not doc_observed and not model_anchors:
        checks.append(
            CheckResult(
                id="CONS.TARGET_PRICE",
                pillar="consistency",
                severity=Severity.WARN,
                metric="12M Target Price Consistency",
                message="12M Target Price could not be extracted from deliverables.",
            )
        )
        return None, None

    # Primary headline target is Valuation_Analysis.md (or model_rounded)
    headline_ref = (
        doc_observed.get("valuation_md")
        or model.target_price_rounded
        or doc_observed.get("thesis_md")
        or doc_observed.get("docx")
        or model.target_price_raw
    )
    assert headline_ref is not None

    valid_refs = list(model_anchors)
    if headline_ref not in valid_refs:
        valid_refs.append(headline_ref)

    max_pct = 0.0
    mismatches: list[str] = []
    warnings: list[str] = []
    # Check all narrative deliverables against headline_ref (and model anchors)
    for k, v in doc_observed.items():
        d_head = abs(v - headline_ref) / max(headline_ref, 1e-9)
        d_best_model = min((abs(v - r) / max(r, 1e-9) for r in model_anchors), default=d_head)
        # Allow matching either the model's explicit rounded or explicit unrounded target when both exist
        if model.target_price_rounded is not None and model.target_price_raw is not None:
            eff_d = min(d_head, d_best_model)
        else:
            eff_d = d_head
        if eff_d > max_pct:
            max_pct = eff_d
        if eff_d > 0.005:
            mismatches.append(f"{k}={v:.2f} vs ref={headline_ref:.2f} ({eff_d * 100:.2f}%)")

    # Also verify model matches headline_ref (including FX and ADR ratio conversion for dual-currency/dual-listed issuers)
    unrounded_only_model = model.target_price_rounded is None and model.target_price_raw is not None
    if model_anchors:
        fx_cands = [r for r in model_anchors]
        # For dual-currency/dual-listed issuers (e.g., SPOT EUR DCF vs USD NYSE target; TSM 5:1; AZN 0.5:1)
        if issuer.fx_pair and (issuer.trading_currency != model.currency or issuer.yf_secondary):
            fx_rate = model.fx_rate
            if fx_rate is None:
                for k in ("valuation_md", "thesis_md", "docx"):
                    am = artifacts_map.get(k)
                    if am and am.fx_rates:
                        fx_rate = am.fx_rates[0]
                        break
            adr_r = issuer.adr_ratio or 1.0
            if fx_rate and fx_rate > 0:
                for r in list(model_anchors):
                    fx_cands.append(r * fx_rate)
                    fx_cands.append(r / fx_rate)
                    if abs(adr_r - 1.0) > 1e-6:
                        fx_cands.append(r * adr_r * fx_rate)
                        fx_cands.append(r * adr_r / fx_rate)
                        fx_cands.append((r / adr_r) * fx_rate)
                        fx_cands.append((r / adr_r) / fx_rate)

        d_model_to_head = min(abs(headline_ref - r) / max(headline_ref, 1e-9) for r in fx_cands)
        if d_model_to_head > max_pct:
            max_pct = d_model_to_head
        if d_model_to_head > 0.005:
            if unrounded_only_model and d_model_to_head <= 0.012:
                warnings.append(
                    f"model unrounded={model_anchors[0]:.2f} vs rounded headline={headline_ref:.2f} "
                    f"({d_model_to_head * 100:.2f}%, within 1.2% rounding band)"
                )
            else:
                mismatches.append(
                    f"model={model_anchors[0]:.2f} vs headline={headline_ref:.2f} ({d_model_to_head * 100:.2f}%)"
                )

    all_sources = {**observed, **doc_observed}
    if mismatches:
        sev = Severity.FAIL
    elif warnings:
        sev = Severity.WARN
    else:
        sev = Severity.PASS

    tol_str = (
        "<=0.5% PASS / <=1.2% WARN (unrounded-only model) / >1.2% FAIL"
        if unrounded_only_model
        else "<=0.5% PASS / >0.5% FAIL"
    )
    if sev == Severity.PASS:
        msg = f"Target price aligns across deliverables (headline={headline_ref:,.2f}, max delta {max_pct * 100:.2f}%)."
    elif sev == Severity.WARN:
        msg = f"Target price within rounding band (model exposes unrounded target only): {'; '.join(warnings)}."
    else:
        msg = f"Target price discrepancy across deliverables: {'; '.join(mismatches)}."

    checks.append(
        CheckResult(
            id="CONS.TARGET_PRICE",
            pillar="consistency",
            severity=sev,
            metric=f"12M Target Price Consistency ({ccy})",
            expected=round(headline_ref, 2),
            actual={k: round(v, 2) for k, v in all_sources.items()},
            delta_pct=max_pct,
            tolerance=tol_str,
            sources=all_sources,
            message=msg,
        )
    )
    return headline_ref, model.target_price_raw


def _check_wacc_and_tg_consistency(
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    checks: list[CheckResult],
) -> None:
    # WACC
    wacc_obs: dict[str, float] = {}
    if model.wacc is not None:
        wacc_obs["model"] = model.wacc
    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if am and am.wacc is not None:
            wacc_obs[key] = am.wacc

    if len(wacc_obs) >= 2:
        ref = wacc_obs.get("model") or next(iter(wacc_obs.values()))
        max_bps = max(abs(v - ref) * 10_000.0 for v in wacc_obs.values())
        sev = Severity.PASS if max_bps <= 5.0 else (Severity.WARN if max_bps <= 15.0 else Severity.FAIL)
        checks.append(
            CheckResult(
                id="CONS.WACC",
                pillar="consistency",
                severity=sev,
                metric="WACC Consistency",
                expected=round(ref, 5),
                actual={k: round(v, 5) for k, v in wacc_obs.items()},
                delta_abs=max_bps / 10_000.0,
                tolerance="<=5 bps PASS / <=15 bps WARN",
                sources={k: f"{v * 100:.2f}%" for k, v in wacc_obs.items()},
                message=f"WACC max spread across {len(wacc_obs)} deliverables is {max_bps:.1f} bps.",
            )
        )
    else:
        checks.append(
            CheckResult(
                id="CONS.WACC",
                pillar="consistency",
                severity=Severity.WARN,
                metric="WACC Consistency",
                actual=wacc_obs,
                message=f"WACC extracted from fewer than 2 deliverables ({wacc_obs}).",
            )
        )

    # Terminal Growth
    tg_obs: dict[str, float] = {}
    if model.terminal_growth is not None:
        tg_obs["model"] = model.terminal_growth
    for key in ("valuation_md", "thesis_md", "docx"):
        am = artifacts_map.get(key)
        if am and am.terminal_growth is not None:
            tg_obs[key] = am.terminal_growth

    if len(tg_obs) >= 2:
        ref = tg_obs.get("model") or next(iter(tg_obs.values()))
        max_bps = max(abs(v - ref) * 10_000.0 for v in tg_obs.values())
        sev = Severity.PASS if max_bps <= 5.0 else (Severity.WARN if max_bps <= 15.0 else Severity.FAIL)
        checks.append(
            CheckResult(
                id="CONS.TERMINAL_GROWTH",
                pillar="consistency",
                severity=sev,
                metric="Terminal Growth Rate Consistency",
                expected=round(ref, 5),
                actual={k: round(v, 5) for k, v in tg_obs.items()},
                delta_abs=max_bps / 10_000.0,
                tolerance="<=5 bps PASS / <=15 bps WARN",
                sources={k: f"{v * 100:.2f}%" for k, v in tg_obs.items()},
                message=f"Terminal growth max spread across {len(tg_obs)} deliverables is {max_bps:.1f} bps.",
            )
        )


def _pair_currencies(fx_pair: str | None, fx_quote_mode: str | None) -> tuple[str, str] | None:
    """Return canonical (base_ccy, quote_ccy) where 1 base_ccy = rate * quote_ccy."""
    if not fx_pair or not fx_quote_mode:
        return None
    code = fx_pair.upper().removesuffix("=X")
    if fx_quote_mode == "USD_PER_CCY":
        if len(code) == 6 and code.endswith("USD") and code[:3] != "USD":
            return code[:3], "USD"
        return None
    if fx_quote_mode == "CCY_PER_USD":
        if len(code) == 3 and code != "USD":
            return "USD", code
        if len(code) == 6 and code.startswith("USD") and code[3:] != "USD":
            return "USD", code[3:]
        return None
    if fx_quote_mode == "CROSS_RATE":
        if len(code) == 6 and code[:3] != "USD" and code[3:] != "USD":
            return code[:3], code[3:]
        return None
    return None


def _convert_with_pair(
    val_m: float,
    src_ccy: str,
    tgt_ccy: str,
    fx_pair: str | None,
    fx_quote_mode: str | None,
    fx_rate: float | None,
    *,
    expected_fx_rate: float | None = None,
) -> float | None:
    """Convert val_m between src_ccy and tgt_ccy only when (fx_pair, fx_quote_mode) covers {src_ccy, tgt_ccy}.

    Canonical orientation is quote_ccy per 1 base_ccy:
    - USD_PER_CCY (e.g., EURUSD=X, GBPUSD=X): aligns to expected_fx_rate when supplied; otherwise auto-inverts
      rates >= 3.0 or sub-1.0 EUR/GBP quotes (e.g., 0.9204 EUR/USD -> 1.0865 USD/EUR).
      Limitation: in consistency-only runs without Pillar 2 expected_fx_rate, a canonical sub-parity
      EURUSD/GBPUSD rate (e.g., 0.98 USD/EUR) is inverted; run with market+consistency to supply ground truth.
    - CCY_PER_USD (e.g., CNY=X, HKD=X): aligns to expected_fx_rate when supplied; otherwise auto-inverts <= 1.0.
    - CROSS_RATE (e.g., EURSEK=X, EURPLN=X): expects quote-per-base and aligns to expected_fx_rate when supplied;
      without expected_fx_rate, auto-inverts sub-0.5 reciprocals (e.g., 0.0890 EUR/SEK -> 11.236 SEK/EUR).
      Limitation: a future CROSS_RATE pair whose canonical rate is < 0.5 (e.g., EURKWD) requires expected_fx_rate.
    """
    if fx_rate is None or fx_rate <= 0:
        return None
    pair = _pair_currencies(fx_pair, fx_quote_mode)
    if pair is None:
        return None
    base_ccy, quote_ccy = pair
    if {src_ccy, tgt_ccy} != {base_ccy, quote_ccy}:
        return None

    if expected_fx_rate is not None and expected_fx_rate > 0:
        eff_rate = (
            fx_rate
            if abs(fx_rate - expected_fx_rate) <= abs((1.0 / fx_rate) - expected_fx_rate)
            else (1.0 / fx_rate)
        )
    elif fx_quote_mode == "USD_PER_CCY":
        if fx_rate >= 3.0 or (base_ccy in ("EUR", "GBP") and fx_rate < 1.0):
            eff_rate = 1.0 / fx_rate
        else:
            eff_rate = fx_rate
    elif fx_quote_mode == "CCY_PER_USD":
        eff_rate = fx_rate if fx_rate > 1.0 else (1.0 / fx_rate)
    else:  # CROSS_RATE
        eff_rate = (1.0 / fx_rate) if fx_rate < 0.5 else fx_rate

    if src_ccy == base_ccy and tgt_ccy == quote_ccy:
        return val_m * eff_rate
    if src_ccy == quote_ccy and tgt_ccy == base_ccy:
        return val_m / eff_rate
    return None


def _convert_amount_to_ccy(
    amt: CurrencyAmount,
    target_ccy: str,
    issuer: IssuerInfo,
    fx_rate: float | None,
    *,
    adr_fx_rate: float | None = None,
    expected_fx_rate: float | None = None,
    expected_adr_fx_rate: float | None = None,
) -> float | None:
    """Convert a CurrencyAmount (in millions) into target_ccy cleanly; return None if currency is incompatible."""
    val_m = amt.in_millions()
    src_ccy = (amt.currency or target_ccy).upper()
    tgt_ccy = target_ccy.upper()
    if src_ccy == tgt_ccy:
        return val_m
    conv = _convert_with_pair(
        val_m,
        src_ccy,
        tgt_ccy,
        issuer.fx_pair,
        issuer.fx_quote_mode,
        fx_rate,
        expected_fx_rate=expected_fx_rate,
    )
    if conv is not None:
        return conv
    if issuer.adr_fx_pair and adr_fx_rate is not None and adr_fx_rate > 0:
        return _convert_with_pair(
            val_m,
            src_ccy,
            tgt_ccy,
            issuer.adr_fx_pair,
            issuer.adr_fx_quote_mode,
            adr_fx_rate,
            expected_fx_rate=expected_adr_fx_rate,
        )
    return None


def _check_mktcap_ev_consistency(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    checks: list[CheckResult],
    manifest: dict[str, Any] | None = None,
    expected_fx_rates: dict[str, float] | None = None,
) -> None:
    """Reconcile Market Cap and EV across deliverables using validated FX conversion.

    Manifest FX schema: prefer the generic `adr_fx_rate` key matching `issuer.adr_fx_pair`
    (with legacy fallback to `hkd_fx_rate` only when `adr_fx_pair == "HKD=X"` and `hkd_fx_pair`
    is unset or `"HKD=X"`). When `expected_fx_rates` is plumbed from Pillar 2, inverse FX quotes
    are normalized against live ground-truth rates.
    """
    ccy = (model.currency or issuer.reporting_currency).upper()
    fx_rate = model.fx_rate
    if fx_rate is None:
        for k in ("valuation_md", "thesis_md", "docx"):
            am = artifacts_map.get(k)
            if am and am.fx_rates:
                fx_rate = am.fx_rates[0]
                break

    expected_fx = expected_fx_rates.get(issuer.fx_pair) if (expected_fx_rates and issuer.fx_pair) else None
    expected_adr_fx = (
        expected_fx_rates.get(issuer.adr_fx_pair) if (expected_fx_rates and issuer.adr_fx_pair) else None
    )

    adr_fx_rate: float | None = None
    if manifest and issuer.adr_fx_pair:
        raw_adr_fx = manifest.get("adr_fx_rate")
        if (
            raw_adr_fx is None
            and issuer.adr_fx_pair.upper() == "HKD=X"
            and str(manifest.get("hkd_fx_pair") or "").upper() in ("", "HKD=X")
        ):
            raw_adr_fx = manifest.get("hkd_fx_rate")
        if raw_adr_fx is not None:
            try:
                v = float(raw_adr_fx)
                if v > 0:
                    adr_fx_rate = v
            except (TypeError, ValueError):
                pass
    if adr_fx_rate is None and expected_adr_fx is not None and expected_adr_fx > 0:
        adr_fx_rate = expected_adr_fx

    for field_name, chk_id, model_val, attr in (
        ("Market Cap", "CONS.MKTCAP", model.market_cap, "market_caps"),
        ("Enterprise Value", "CONS.EV", model.current_ev, "enterprise_values"),
    ):
        obs: dict[str, float] = {}
        anchor = model_val
        if anchor is not None and anchor > 0:
            obs["model"] = anchor
        for key in ("valuation_md", "thesis_md", "docx"):
            am = artifacts_map.get(key)
            if not am:
                continue
            amts = getattr(am, attr)
            if not amts:
                continue
            # Prefer explicit same-currency quotes; otherwise FX-convert explicitly using validated FX pair
            same_ccy = [a for a in amts if a.currency and a.currency.upper() == ccy]
            if same_ccy:
                vals = [a.in_millions() for a in same_ccy if a.value > 0]
            else:
                vals = []
                for a in amts:
                    if a.value <= 0:
                        continue
                    conv = _convert_amount_to_ccy(
                        a,
                        ccy,
                        issuer,
                        fx_rate,
                        adr_fx_rate=adr_fx_rate,
                        expected_fx_rate=expected_fx,
                        expected_adr_fx_rate=expected_adr_fx,
                    )
                    if conv is not None and conv > 0:
                        vals.append(conv)
            if not vals:
                continue
            val = min(vals, key=lambda v: abs(v - anchor) / anchor) if (anchor is not None and anchor > 0) else vals[0]
            obs[key] = val
            if anchor is None:
                anchor = val

        if len(obs) >= 2:
            ref = obs.get("model") or obs.get("valuation_md") or next(iter(obs.values()))
            max_pct = max(abs(v - ref) / max(ref, 1e-9) for v in obs.values())
            sev = Severity.PASS if max_pct <= 0.01 else (Severity.WARN if max_pct <= 0.02 else Severity.FAIL)
            if chk_id == "CONS.EV" and sev == Severity.FAIL and issuer.is_financial_or_reit:
                sev = Severity.WARN
            checks.append(
                CheckResult(
                    id=chk_id,
                    pillar="consistency",
                    severity=sev,
                    metric=f"{field_name} Consistency ({ccy} M)",
                    expected=round(ref, 2),
                    actual={k: round(v, 2) for k, v in obs.items()},
                    delta_pct=max_pct,
                    tolerance="<=1.0% PASS / <=2.0% WARN",
                    sources=obs,
                    message=f"{field_name} max delta across {len(obs)} deliverables is {max_pct * 100:.2f}%.",
                )
            )


def _check_financial_tables_consistency(
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    checks: list[CheckResult],
) -> None:
    """Reconcile overlapping FY summary financial table rows (.xlsx vs .docx / Val.md / Res.md).

    Table/row unit scale ($B/$M/$K) is determined strictly at extraction time in artifact_extract.py;
    never auto-rescales 1000x mismatches away.
    """
    from .excel_extract import CF_METRIC_RULES, IS_METRIC_RULES, _match_statement_metric

    is_stmt = model.statements.get("is")
    cf_stmt = model.statements.get("cf")
    if not is_stmt:
        return

    # Build multi-candidate model lookup: metric -> {"FY2025": [(val, coord, label), ...]}
    model_cands: dict[str, dict[str, list[tuple[float, str, str]]]] = {}
    period_by_norm_is = {p.norm_label: p for p in is_stmt.periods if p.fy_year is not None}
    for _, raw_lbl, vals in is_stmt.all_rows_by_label:
        m_key = _match_statement_metric(raw_lbl, IS_METRIC_RULES)
        if m_key not in ("revenue", "operating_income", "ebitda", "net_income", "diluted_eps"):
            continue
        bucket = model_cands.setdefault(m_key, {})
        for norm_lbl, (v, coord) in vals.items():
            p = period_by_norm_is.get(norm_lbl)
            if p is not None and p.fy_year is not None:
                bucket.setdefault(f"FY{p.fy_year}", []).append((v, coord, raw_lbl))

    if cf_stmt:
        period_by_norm_cf = {p.norm_label: p for p in cf_stmt.periods if p.fy_year is not None}
        for _, raw_lbl, vals in cf_stmt.all_rows_by_label:
            m_key = _match_statement_metric(raw_lbl, CF_METRIC_RULES)
            if m_key != "fcf":
                continue
            bucket = model_cands.setdefault("fcf", {})
            for norm_lbl, (v, coord) in vals.items():
                p = period_by_norm_cf.get(norm_lbl)
                if p is not None and p.fy_year is not None:
                    bucket.setdefault(f"FY{p.fy_year}", []).append((v, coord, raw_lbl))

    for art_key in ("docx", "valuation_md", "research_md"):
        am = artifacts_map.get(art_key)
        if not am or not am.financial_table:
            continue
        compared = 0
        worst_pct = 0.0
        worst_detail = ""
        mismatches: list[str] = []
        any_warn_beyond_floor = False
        for metric, fy_map in am.financial_table.items():
            m_bucket = model_cands.get(metric)
            if not m_bucket:
                continue
            for fy_key, doc_val in fy_map.items():
                if fy_key not in m_bucket:
                    continue
                cands = m_bucket[fy_key]
                abs_floor = 0.05 if metric == "diluted_eps" else 2.0

                # Pick closest matching explicit row in this metric family (e.g., GAAP vs Adj, Group vs Consol)
                best_pct = float("inf")
                best_diff = float("inf")
                best_m_val = cands[0][0]
                best_coord = cands[0][1]
                for m_val, coord, _ in cands:
                    diff = abs(doc_val - m_val)
                    pct = diff / max(abs(m_val), 1e-9) if abs(m_val) > abs_floor else (0.0 if diff <= abs_floor else 1.0)
                    if pct < best_pct:
                        best_pct = pct
                        best_diff = diff
                        best_m_val = m_val
                        best_coord = coord

                compared += 1
                if best_pct > worst_pct:
                    worst_pct = best_pct
                    worst_detail = f"{metric} {fy_key}: {art_key}={doc_val:,.2f} vs model={best_m_val:,.2f} ({best_coord})"
                if best_diff > abs_floor and best_pct > 0.015:
                    mismatches.append(
                        f"{metric} {fy_key} ({art_key}={doc_val:,.2f} vs model={best_m_val:,.2f}, {best_pct * 100:.2f}%)"
                    )
                elif best_diff > abs_floor and best_pct > 0.005:
                    any_warn_beyond_floor = True

        if compared > 0:
            if not mismatches:
                sev = Severity.WARN if any_warn_beyond_floor else Severity.PASS
            else:
                sev = Severity.WARN if art_key == "research_md" else Severity.FAIL
            checks.append(
                CheckResult(
                    id=f"CONS.FIN_TABLE.{art_key.upper()}",
                    pillar="consistency",
                    severity=sev,
                    metric=f"Financial Table Sync (model vs {art_key})",
                    expected=f"{compared} overlapping cells",
                    actual=f"{len(mismatches)} >1.5% mismatch(es)",
                    delta_pct=worst_pct,
                    tolerance="<=0.5% PASS / <=1.5% WARN / >1.5% FAIL",
                    sources={"artifact": am.path.name, "worst": worst_detail},
                    message=(
                        f"Reconciled {compared} overlapping FY cells with {art_key} (max delta {worst_pct * 100:.2f}%)."
                        if not mismatches
                        else f"{len(mismatches)}/{compared} FY cells differ >1.5% vs {art_key}: {'; '.join(mismatches[:3])}."
                    ),
                )
            )


def _check_invariants(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    rating: str | None,
    price: float | None,
    target: float | None,
    checks: list[CheckResult],
) -> None:
    """Run all 9 deterministic accounting & valuation invariants from Section 4.3.3."""

    # 1. INV.RATING_RULE & 2. INV.RETURN_MATH
    if price is not None and price > 0 and target is not None and target > 0:
        calc_ret = target / price - 1.0

        # Check INV.RETURN_MATH against stated implied return
        stated_ret = model.implied_return
        ret_src = "model"
        if stated_ret is None:
            for k in ("valuation_md", "thesis_md", "docx"):
                am = artifacts_map.get(k)
                if am and am.implied_return is not None:
                    stated_ret = am.implied_return
                    ret_src = k
                    break
        if stated_ret is not None:
            diff_ret = abs(calc_ret - stated_ret)
            # Also allow comparison against unrounded model blended target if model stated return from raw target
            if diff_ret > 0.005 and model.target_price_raw:
                diff_raw = abs((model.target_price_raw / price - 1.0) - stated_ret)
                diff_ret = min(diff_ret, diff_raw)
            sev = Severity.PASS if diff_ret <= 0.005 else Severity.FAIL
            checks.append(
                CheckResult(
                    id="INV.RETURN_MATH",
                    pillar="consistency",
                    severity=sev,
                    metric="Implied Return Arithmetic (Target / Price - 1)",
                    expected=round(calc_ret, 5),
                    actual=round(stated_ret, 5),
                    delta_abs=stated_ret - calc_ret,
                    tolerance="<= 50 bps",
                    sources={"stated": ret_src},
                    message=(
                        f"Computed return ({calc_ret * 100:+.2f}%) matches stated ({stated_ret * 100:+.2f}%) within 50 bps."
                        if sev == Severity.PASS
                        else f"Stated return ({stated_ret * 100:+.2f}%) differs from Target/Price - 1 ({calc_ret * 100:+.2f}%) by {diff_ret * 10000:.0f} bps."
                    ),
                )
            )

        # Check INV.RATING_RULE (>= +15% BUY, -10%..+15% HOLD, <= -10% SELL)
        if rating in ("BUY", "HOLD", "SELL"):
            # Allow explicit price-return vs total-return disambiguation within ±1% of boundary
            stated_tot = model.implied_total_return
            if stated_tot is None:
                for k in ("valuation_md", "thesis_md", "docx"):
                    am = artifacts_map.get(k)
                    if am and am.implied_total_return is not None:
                        stated_tot = am.implied_total_return
                        break

            def _expected_rating(r: float) -> str:
                if r >= 0.15:
                    return "BUY"
                if r <= -0.10:
                    return "SELL"
                return "HOLD"

            exp_price_rating = _expected_rating(calc_ret)
            exp_tot_rating = _expected_rating(stated_tot) if stated_tot is not None else exp_price_rating
            # Near boundary tolerance (±1% when price vs total return straddles boundary or rounding straddles)
            near_boundary = (abs(calc_ret - 0.15) <= 0.01) or (abs(calc_ret + 0.10) <= 0.01)
            if rating == exp_price_rating:
                sev_r = Severity.PASS
                msg_r = f"Rating '{rating}' satisfies standardized rule for price return {calc_ret * 100:+.2f}%."
            elif rating == exp_tot_rating and stated_tot is not None:
                sev_r = Severity.PASS
                msg_r = (
                    f"Rating '{rating}' aligns with stated total return {stated_tot * 100:+.2f}% "
                    f"(price return {calc_ret * 100:+.2f}%)."
                )
            elif near_boundary:
                sev_r = Severity.WARN
                msg_r = (
                    f"Rating '{rating}' is within 1% of standardized threshold boundary "
                    f"(price return {calc_ret * 100:+.2f}%, expected '{exp_price_rating}')."
                )
            else:
                sev_r = Severity.FAIL
                msg_r = (
                    f"Rating '{rating}' violates standardized scale (Buy >= +15%, Hold -10%..+15%, Sell <= -10%): "
                    f"implied return is {calc_ret * 100:+.2f}% -> expected '{exp_price_rating}'."
                )

            checks.append(
                CheckResult(
                    id="INV.RATING_RULE",
                    pillar="consistency",
                    severity=sev_r,
                    metric="Standardized Rating Threshold Rule",
                    expected=exp_price_rating,
                    actual=rating,
                    delta_pct=calc_ret,
                    tolerance="Buy >=+15%, Hold -10%..+15%, Sell <=-10%",
                    message=msg_r,
                )
            )

    # 3. INV.EV_BRIDGE
    if issuer.is_financial_or_reit:
        checks.append(
            CheckResult(
                id="INV.EV_BRIDGE",
                pillar="consistency",
                severity=Severity.SKIP,
                metric="Enterprise Value Bridge",
                message=f"Standard industrial EV bridge skipped for financial/REIT/conglomerate issuer {issuer.ticker}.",
            )
        )
    elif model.market_cap and model.current_ev and model.gross_debt is not None and model.cash_and_st_inv is not None:
        non_op = model.non_operating_investments or 0.0
        calc_ev = (
            model.market_cap
            + model.gross_debt
            + (model.preferred or 0.0)
            + (model.nci or 0.0)
            - model.cash_and_st_inv
            - non_op
        )
        d_pct = abs(calc_ev - model.current_ev) / max(abs(model.current_ev), 1e-9)
        sev = Severity.PASS if d_pct <= 0.015 else (Severity.WARN if d_pct <= 0.03 else Severity.FAIL)
        non_op_str = f" - NonOpInv({non_op:,.1f})" if abs(non_op) > 0.01 else ""
        checks.append(
            CheckResult(
                id="INV.EV_BRIDGE",
                pillar="consistency",
                severity=sev,
                metric="Enterprise Value Bridge",
                expected=round(calc_ev, 2),
                actual=round(model.current_ev, 2),
                delta_abs=model.current_ev - calc_ev,
                delta_pct=d_pct,
                tolerance="<=1.5% PASS / <=3.0% WARN",
                message=(
                    f"EV bridge MktCap({model.market_cap:,.1f}) + Debt({model.gross_debt:,.1f}) "
                    f"+ Pref/NCI({(model.preferred or 0) + (model.nci or 0):,.1f}) "
                    f"- Cash({model.cash_and_st_inv:,.1f}){non_op_str} = {calc_ev:,.1f} vs stated {model.current_ev:,.1f} "
                    f"(delta {d_pct * 100:.2f}%)."
                ),
            )
        )

    # 4. INV.MKTCAP — share count unit normalized at extraction time; never silently drop >5x breaks!
    if price and model.diluted_shares and model.market_cap and not issuer.dual_class_secondary:
        calc_mc = price * model.diluted_shares
        # Handle FX and ADR-ratio conversion explicitly for dual-currency / ADR issuers
        if issuer.trading_currency != model.currency or (issuer.adr_ratio and abs(issuer.adr_ratio - 1.0) > 1e-6):
            mc_cands = [calc_mc]
            fx = model.fx_rate
            if fx is None:
                for k in ("valuation_md", "thesis_md", "docx"):
                    am = artifacts_map.get(k)
                    if am and am.fx_rates:
                        fx = am.fx_rates[0]
                        break
            adr_r = issuer.adr_ratio or 1.0
            if issuer.trading_currency != model.currency and fx and fx > 0:
                mc_cands.append(calc_mc * fx)
                mc_cands.append(calc_mc / fx)
                if abs(adr_r - 1.0) > 1e-6:
                    mc_cands.append((calc_mc / adr_r) * fx)
                    mc_cands.append((calc_mc / adr_r) / fx)
                    mc_cands.append((calc_mc * adr_r) * fx)
                    mc_cands.append((calc_mc * adr_r) / fx)
            elif abs(adr_r - 1.0) > 1e-6:
                mc_cands.append(calc_mc / adr_r)
                mc_cands.append(calc_mc * adr_r)
            calc_mc = min(mc_cands, key=lambda c: abs(c - model.market_cap))

        d_pct = abs(calc_mc - model.market_cap) / max(model.market_cap, 1e-9)
        # Basic vs diluted share count difference is often 1-4% (MktCap uses basic shares while DCF uses diluted)
        sev = Severity.PASS if d_pct <= 0.01 else (Severity.WARN if d_pct <= 0.05 else Severity.FAIL)
        checks.append(
            CheckResult(
                id="INV.MKTCAP",
                pillar="consistency",
                severity=sev,
                metric="Market Cap Arithmetic (Price * Shares)",
                expected=round(calc_mc, 2),
                actual=round(model.market_cap, 2),
                delta_pct=d_pct,
                tolerance="<=1.0% PASS / <=5.0% WARN (basic vs diluted)",
                message=f"Price * Shares ({calc_mc:,.1f}) vs stated Market Cap ({model.market_cap:,.1f}): delta {d_pct * 100:.2f}%.",
            )
        )

    # 5. INV.BS_BALANCE
    bs = model.statements.get("bs")
    if bs and "total_assets" in bs.rows:
        assets_row = bs.rows["total_assets"]
        l_and_e_row = bs.rows.get("total_liabilities_and_equity")
        liab_row = bs.rows.get("total_liabilities")
        eq_row = bs.rows.get("total_equity")
        nci_row = bs.rows.get("nci")
        imbalances: list[str] = []
        checked_cols = 0
        for p in bs.periods:
            if p.norm_label not in assets_row.values_by_period:
                continue
            a_val, a_coord = assets_row.values_by_period[p.norm_label]
            rhs: float | None = None
            if l_and_e_row and p.norm_label in l_and_e_row.values_by_period:
                rhs = l_and_e_row.values_by_period[p.norm_label][0]
            elif liab_row and eq_row and p.norm_label in liab_row.values_by_period and p.norm_label in eq_row.values_by_period:
                rhs = liab_row.values_by_period[p.norm_label][0] + eq_row.values_by_period[p.norm_label][0]
                if nci_row and p.norm_label in nci_row.values_by_period:
                    nci_v = nci_row.values_by_period[p.norm_label][0]
                    if abs(a_val - (rhs + nci_v)) < abs(a_val - rhs):
                        rhs += nci_v
            if rhs is None:
                continue
            checked_cols += 1
            diff = abs(a_val - rhs)
            tol = max(1.0, 0.0005 * abs(a_val))
            if diff > tol:
                imbalances.append(f"{p.norm_label} ({a_coord}): Assets={a_val:,.2f} vs L+E={rhs:,.2f} (diff={diff:,.2f})")

        if checked_cols > 0:
            checks.append(
                CheckResult(
                    id="INV.BS_BALANCE",
                    pillar="consistency",
                    severity=Severity.PASS if not imbalances else Severity.FAIL,
                    metric="Balance Sheet Balance (Assets = L + E)",
                    expected="0 imbalanced columns",
                    actual=f"{len(imbalances)}/{checked_cols} imbalanced",
                    tolerance="<= max(1.0, 0.05% * Assets)",
                    message=(
                        f"Balance sheet balances across all {checked_cols} columns."
                        if not imbalances
                        else f"Balance sheet imbalance in {len(imbalances)}/{checked_cols} column(s): {'; '.join(imbalances[:3])}."
                    ),
                )
            )

    # 6. INV.CF_TIEOUT
    cf = model.statements.get("cf")
    if bs and cf and "cash" in bs.rows and "ending_cash" in cf.rows:
        bs_cash = bs.rows["cash"]
        cf_end = cf.rows["ending_cash"]
        st_inv = bs.rows.get("st_investments")
        rest_cash = bs.rows.get("restricted_cash")
        tie_fails: list[str] = []
        checked_cf = 0
        for p in cf.periods:
            if p.norm_label not in cf_end.values_by_period or p.norm_label not in bs_cash.values_by_period:
                continue
            cf_v, cf_coord = cf_end.values_by_period[p.norm_label]
            bs_v, _ = bs_cash.values_by_period[p.norm_label]
            checked_cf += 1
            tol = max(1.5, 0.002 * abs(bs_v))
            diff = abs(cf_v - bs_v)
            if diff > tol and rest_cash and p.norm_label in rest_cash.values_by_period:
                rc_v = rest_cash.values_by_period[p.norm_label][0]
                if abs(cf_v - (bs_v + rc_v)) <= max(1.5, 0.002 * abs(bs_v + rc_v)):
                    diff = 0.0
            if diff > tol and st_inv and p.norm_label in st_inv.values_by_period:
                st_v = st_inv.values_by_period[p.norm_label][0]
                if abs(cf_v - (bs_v + st_v)) <= max(1.5, 0.002 * abs(bs_v + st_v)):
                    diff = 0.0
            if diff > tol:
                tie_fails.append(f"{p.norm_label} ({cf_coord}): CF End={cf_v:,.2f} vs BS Cash={bs_v:,.2f}")
        if checked_cf > 0:
            # ASC 230: CF Ending Cash explicitly labeled as including Restricted Cash vs unrestricted BS Cash -> WARN
            import re as _re
            is_asc230_restricted = bool(
                _re.search(r"\brestricted\b", cf_end.label, _re.IGNORECASE)
                and not _re.search(r"\brestricted\b", bs_cash.label, _re.IGNORECASE)
            )
            sev_cf = Severity.PASS if not tie_fails else (Severity.WARN if is_asc230_restricted else Severity.FAIL)
            checks.append(
                CheckResult(
                    id="INV.CF_TIEOUT",
                    pillar="consistency",
                    severity=sev_cf,
                    metric="Cash Flow Ending Cash Tie-Out to Balance Sheet",
                    expected="0 tie-out breaks",
                    actual=f"{len(tie_fails)}/{checked_cf} breaks",
                    tolerance="<= max(1.5, 0.2% * BS Cash)",
                    message=(
                        f"Cash flow ending cash ties to Balance Sheet across all {checked_cf} columns."
                        if not tie_fails
                        else f"CF ending cash ('{cf_end.label}') differs from BS cash ('{bs_cash.label}') in {len(tie_fails)}/{checked_cf} column(s): {'; '.join(tie_fails[:3])}."
                    ),
                )
            )

    # 7. INV.FCF_MATH
    if cf and "cfo" in cf.rows and "capex" in cf.rows and "fcf" in cf.rows:
        cfo_r = cf.rows["cfo"]
        capex_r = cf.rows["capex"]
        fcf_r = cf.rows["fcf"]
        fcf_fails: list[str] = []
        checked_fcf = 0
        for p in cf.periods:
            if not (
                p.norm_label in cfo_r.values_by_period
                and p.norm_label in capex_r.values_by_period
                and p.norm_label in fcf_r.values_by_period
            ):
                continue
            cfo_v = cfo_r.values_by_period[p.norm_label][0]
            cap_v = abs(capex_r.values_by_period[p.norm_label][0])
            fcf_v, fcf_coord = fcf_r.values_by_period[p.norm_label]
            exp_fcf = cfo_v - cap_v
            tol = max(2.0, 0.01 * abs(cfo_v))
            checked_fcf += 1
            if abs(fcf_v - exp_fcf) > tol:
                fcf_fails.append(
                    f"{p.norm_label} ({fcf_coord}): FCF={fcf_v:,.2f} vs CFO-CapEx={exp_fcf:,.2f}"
                )
        if checked_fcf > 0:
            is_adj_fcf = bool(
                fcf_r.is_adjusted
                or any(
                    tok in fcf_r.label.lower()
                    for tok in ("unlevered", "ex-sbc", "ex sbc", "adjusted", "normalized", "software", "nci", "attributable", "net capex", "lease")
                )
            )
            sev_fcf = Severity.PASS if not fcf_fails else (Severity.WARN if is_adj_fcf else Severity.FAIL)
            checks.append(
                CheckResult(
                    id="INV.FCF_MATH",
                    pillar="consistency",
                    severity=sev_fcf,
                    metric="Free Cash Flow Arithmetic (CFO - CapEx)",
                    expected="0 arithmetic breaks",
                    actual=f"{len(fcf_fails)}/{checked_fcf} breaks",
                    tolerance="<= max(2.0, 1.0% * |CFO|)",
                    message=(
                        f"FCF equals CFO - |CapEx| across all {checked_fcf} columns."
                        if not fcf_fails
                        else f"FCF ('{fcf_r.label}') differs from CFO - |CapEx| in {len(fcf_fails)}/{checked_fcf} column(s): {'; '.join(fcf_fails[:3])}."
                    ),
                )
            )

    # 8. INV.WEIGHTS
    if model.methodology_weights:
        w_sum = sum(w for _, w, _ in model.methodology_weights)
        ok = abs(w_sum - 1.0) <= 0.001
        checks.append(
            CheckResult(
                id="INV.WEIGHTS",
                pillar="consistency",
                severity=Severity.PASS if ok else Severity.FAIL,
                metric="Valuation Methodology Weights Sum",
                expected=1.0,
                actual=round(w_sum, 6),
                delta_abs=w_sum - 1.0,
                tolerance="1.000 ± 0.001",
                sources={lbl: f"{w:.4f} ({coord})" for lbl, w, coord in model.methodology_weights},
                message=(
                    f"Active methodology weights ({len(model.methodology_weights)} methods) sum to {w_sum:.4f}."
                ),
            )
        )

    # 9. INV.SBC_CONSISTENCY
    if model.sbc_ufcf_addback_suspects:
        checks.append(
            CheckResult(
                id="INV.SBC_CONSISTENCY",
                pillar="consistency",
                severity=Severity.WARN,
                metric="DCF UFCF SBC Treatment",
                actual=model.sbc_ufcf_addback_suspects,
                message=(
                    "Detected potential SBC add-back inside DCF UFCF formula(s); verify SBC is treated as a real "
                    f"economic expense: {'; '.join(model.sbc_ufcf_addback_suspects[:2])}."
                ),
            )
        )
    else:
        # Also verify GAAP vs Non-GAAP labeling discipline in narrative artifacts
        unlabeled = [
            k
            for k, am in artifacts_map.items()
            if am.mentions_non_gaap and not am.has_gaap_reconciliation_label
        ]
        if unlabeled:
            checks.append(
                CheckResult(
                    id="INV.SBC_CONSISTENCY",
                    pillar="consistency",
                    severity=Severity.WARN,
                    metric="GAAP / Non-GAAP & SBC Labeling",
                    actual=unlabeled,
                    message=f"Deliverable(s) {unlabeled} reference Non-GAAP/Adjusted metrics without explicit GAAP label.",
                )
            )
        else:
            checks.append(
                CheckResult(
                    id="INV.SBC_CONSISTENCY",
                    pillar="consistency",
                    severity=Severity.PASS,
                    metric="DCF UFCF SBC & GAAP/Non-GAAP Discipline",
                    message="No silent SBC add-back in DCF UFCF formulas; GAAP/Non-GAAP labeling verified.",
                )
            )


def _check_manifest_consistency(
    manifest: dict[str, Any],
    issuer: IssuerInfo,
    model: ModelExtraction,
    rating: str | None,
    price: float | None,
    target: float | None,
    checks: list[CheckResult],
    *,
    has_local_companyfacts: bool = False,
    trusted_cik: str | None = None,
) -> None:
    """Validate optional data/coverage_manifest.json trust boundaries and cross-check headline fields."""
    # 1. Trust boundary validation (Fix 5): manifest cannot downgrade/falsify sec_filer, cik,
    #    is_financial_or_reit, is_otc_only, or dual_class_secondary
    violations: list[str] = []
    if "sec_filer" in manifest:
        man_sec = bool(manifest["sec_filer"])
        if (issuer.sec_filer or has_local_companyfacts) and not man_sec:
            violations.append(
                f"manifest declares sec_filer=false for trusted SEC filer '{issuer.ticker}'"
                + (" (local companyfacts.json present)" if has_local_companyfacts else "")
            )
    if "is_financial_or_reit" in manifest:
        man_fin = bool(manifest["is_financial_or_reit"])
        if man_fin and not issuer.is_financial_or_reit:
            violations.append(
                f"manifest declares is_financial_or_reit=true for non-financial issuer '{issuer.ticker}'"
            )
    if "is_otc_only" in manifest:
        man_otc = bool(manifest["is_otc_only"])
        if man_otc != bool(issuer.is_otc_only):
            violations.append(
                f"manifest declares is_otc_only={str(man_otc).lower()} for issuer '{issuer.ticker}' "
                f"(trusted={str(bool(issuer.is_otc_only)).lower()})"
            )
    if "dual_class_secondary" in manifest:
        raw_man_dcs = manifest["dual_class_secondary"]
        man_dcs = (
            str(raw_man_dcs).strip().upper()
            if raw_man_dcs is not None and str(raw_man_dcs).strip() != ""
            else None
        )
        trusted_dcs = issuer.dual_class_secondary.strip().upper() if issuer.dual_class_secondary else None
        if man_dcs != trusted_dcs:
            violations.append(
                f"manifest declares dual_class_secondary={man_dcs!r} for issuer '{issuer.ticker}' "
                f"(trusted={trusted_dcs!r})"
            )
    if "cik" in manifest and manifest["cik"] is not None and str(manifest["cik"]).strip() != "":
        raw_man_cik = str(manifest["cik"]).strip()
        man_cik_norm = raw_man_cik.zfill(10) if raw_man_cik.isdigit() else raw_man_cik
        if trusted_cik:
            trusted_norm = str(trusted_cik).strip().zfill(10)
            if man_cik_norm != trusted_norm:
                violations.append(
                    f"manifest cik '{raw_man_cik}' conflicts with trusted SEC CIK '{trusted_norm}'"
                )
        elif not raw_man_cik.isdigit():
            violations.append(f"manifest cik '{raw_man_cik}' is not a valid numeric SEC CIK")

    if violations:
        checks.append(
            CheckResult(
                id="CONS.MANIFEST.TRUST_VIOLATION",
                pillar="consistency",
                severity=Severity.FAIL,
                metric="Manifest Trust Boundary",
                expected={
                    "sec_filer": bool(issuer.sec_filer or has_local_companyfacts),
                    "is_financial_or_reit": bool(issuer.is_financial_or_reit),
                    "is_otc_only": bool(issuer.is_otc_only),
                    "dual_class_secondary": issuer.dual_class_secondary,
                    "cik": trusted_cik,
                },
                actual={
                    k: manifest[k]
                    for k in ("sec_filer", "is_financial_or_reit", "is_otc_only", "dual_class_secondary", "cik")
                    if k in manifest
                },
                sources={"manifest": "data/coverage_manifest.json"},
                message=(
                    "coverage_manifest.json attempted to override trusted issuer metadata: "
                    + "; ".join(violations)
                    + "."
                ),
            )
        )

    # 2. Declarative headline metric cross-check
    hm = manifest.get("headline_metrics")
    if not isinstance(hm, dict):
        return
    if hm.get("rating") and rating and str(hm["rating"]).upper() != rating:
        checks.append(
            CheckResult(
                id="CONS.MANIFEST.RATING",
                pillar="consistency",
                severity=Severity.FAIL,
                metric="Manifest vs Artifact Rating",
                expected=str(hm["rating"]).upper(),
                actual=rating,
                message=f"coverage_manifest.json rating '{hm['rating']}' != artifact rating '{rating}'.",
            )
        )
    if hm.get("current_price") is not None and price is not None:
        mp = float(hm["current_price"])
        pct = abs(price - mp) / max(mp, 1e-9)
        checks.append(
            CheckResult(
                id="CONS.MANIFEST.PRICE",
                pillar="consistency",
                severity=Severity.PASS if pct <= 0.005 else Severity.FAIL,
                metric="Manifest vs Artifact Price",
                expected=mp,
                actual=price,
                delta_pct=pct,
                tolerance="<=0.5%",
                message=f"Manifest price ({mp}) vs artifact price ({price}): delta {pct * 100:.2f}%.",
            )
        )
    if hm.get("target_price") is not None and target is not None:
        mt = float(hm["target_price"])
        pct = abs(target - mt) / max(mt, 1e-9)
        checks.append(
            CheckResult(
                id="CONS.MANIFEST.TARGET",
                pillar="consistency",
                severity=Severity.PASS if pct <= 0.005 else Severity.FAIL,
                metric="Manifest vs Artifact Target Price",
                expected=mt,
                actual=target,
                delta_pct=pct,
                tolerance="<=0.5%",
                message=f"Manifest target ({mt}) vs artifact target ({target}): delta {pct * 100:.2f}%.",
            )
        )


def run_consistency_pillar(
    issuer: IssuerInfo,
    model: ModelExtraction,
    artifacts_map: dict[str, ArtifactMetrics],
    *,
    allow_unrecalculated: bool = False,
    manifest: dict[str, Any] | None = None,
    has_local_companyfacts: bool = False,
    trusted_cik: str | None = None,
    expected_fx_rates: dict[str, float] | None = None,
) -> tuple[list[CheckResult], bool]:
    """Execute Pillar 3 cross-artifact reconciliation & deterministic invariants.

    Returns (checks, is_unverified).
    """
    checks: list[CheckResult] = []
    is_unverified = False

    # 0. Workbook Formula Errors & Uncached Formulas Gate
    if model.total_errors > 0:
        checks.append(
            CheckResult(
                id="MODEL.FORMULA_ERRORS",
                pillar="consistency",
                severity=Severity.FAIL,
                metric="Excel Formula Errors",
                expected=0,
                actual=model.total_errors,
                sources={"model": model.path.name, "error_summary": model.error_summary},
                message=f"Workbook contains {model.total_errors} formula error(s): {list(model.error_summary.keys())}.",
            )
        )
    else:
        checks.append(
            CheckResult(
                id="MODEL.FORMULA_ERRORS",
                pillar="consistency",
                severity=Severity.PASS,
                metric="Excel Formula Errors",
                expected=0,
                actual=0,
                sources={"model": model.path.name},
                message=f"Zero Excel formula errors across {model.total_formulas:,} live formulas.",
            )
        )

    if model.uncached_formulas > 0:
        if not allow_unrecalculated:
            is_unverified = True
        checks.append(
            CheckResult(
                id="MODEL.UNCACHED_FORMULAS",
                pillar="consistency",
                severity=Severity.WARN if allow_unrecalculated else Severity.FAIL,
                metric="Excel Cached Formula Values",
                expected=0,
                actual=model.uncached_formulas,
                sources={"model": model.path.name},
                message=(
                    f"Workbook has {model.uncached_formulas} uncached formula(s); recalculate via "
                    "scripts/recalc_xlsx.py --in-place (or pass --allow-unrecalculated)."
                ),
            )
        )

    # 1. Cross-Artifact Reconciliation
    rating = _check_rating_consistency(model, artifacts_map, checks)
    price = _check_price_consistency(issuer, model, artifacts_map, checks)
    target, _ = _check_target_price_consistency(issuer, model, artifacts_map, checks)
    _check_wacc_and_tg_consistency(model, artifacts_map, checks)
    _check_mktcap_ev_consistency(
        issuer,
        model,
        artifacts_map,
        checks,
        manifest=manifest,
        expected_fx_rates=expected_fx_rates,
    )
    _check_financial_tables_consistency(model, artifacts_map, checks)

    # 2. Deterministic Accounting & Valuation Invariants
    _check_invariants(issuer, model, artifacts_map, rating, price, target, checks)

    # 3. Optional coverage_manifest.json cross-check & trust boundary validation
    if manifest:
        _check_manifest_consistency(
            manifest,
            issuer,
            model,
            rating,
            price,
            target,
            checks,
            has_local_companyfacts=has_local_companyfacts,
            trusted_cik=trusted_cik,
        )

    return checks, is_unverified
