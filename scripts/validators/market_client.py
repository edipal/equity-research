"""yfinance market data, FX, Treasury yield, split, and non-SEC financials client with disk caching."""

from __future__ import annotations

import json
import math
import os
import re
import tempfile
import threading
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any


def _safe_filename(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", text)


def _atomic_write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".mkt_", suffix=".json", dir=path.parent)
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        tmp_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        os.replace(tmp_path, path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


def _parse_iso_date(val: str) -> date:
    return datetime.strptime(val[:10], "%Y-%m-%d").date()


def _extract_series(df: Any, col: str) -> Any:
    """Safely extract a 1-D pandas Series for *col* from yfinance 1.x DataFrames."""
    if df is None or getattr(df, "empty", True):
        return None
    if col in df.columns:
        sub = df[col]
        if hasattr(sub, "columns"):
            if sub.shape[1] == 0:
                return None
            return sub.iloc[:, 0]
        return sub
    return None


class MarketClient:
    """Disk-cached market data client backed by yfinance (zero network calls under offline=True)."""

    def __init__(
        self,
        cache_dir: Path,
        *,
        offline: bool = False,
        use_disk_cache: bool = False,
        refresh_cache: bool = False,
    ) -> None:
        self.cache_dir = cache_dir / "market"
        self.fin_cache_dir = cache_dir / "yf_financials"
        self.offline = offline
        self.use_disk_cache = use_disk_cache
        self.refresh_cache = refresh_cache
        self.cache_used = False
        self._mem_cache: dict[str, Any] = {}
        self._refreshed_keys: set[str] = set()
        self._lock = threading.Lock()
        self._yf_lock = threading.Lock()

    def _can_read_disk_cache(self) -> bool:
        return (not self.offline) or self.use_disk_cache

    def _read_cache(self, path: Path) -> Any | None:
        if not self._can_read_disk_cache():
            return None
        key = str(path)
        with self._lock:
            can_use_cache = (not self.refresh_cache) or (key in self._refreshed_keys)
            if can_use_cache and key in self._mem_cache:
                if key not in self._refreshed_keys:
                    self.cache_used = True
                return self._mem_cache[key]
        if can_use_cache and path.is_file():
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                with self._lock:
                    self._mem_cache[key] = data
                    if key not in self._refreshed_keys:
                        self.cache_used = True
                return data
            except (OSError, json.JSONDecodeError):
                return None
        return None

    def _write_cache(self, path: Path, data: Any) -> None:
        key = str(path)
        with self._lock:
            self._mem_cache[key] = data
            self._refreshed_keys.add(key)
        try:
            _atomic_write_json(path, data)
        except OSError:
            pass

    def get_splits(self, symbol: str) -> list[dict[str, Any]] | None:
        """Fetch and cache verified historical stock split events (10y actions merged with 2y history).

        Uses `history(period='10y', actions=True)` rather than `Ticker.splits` (`period='max'` from 1927,
        which intermittently triggers Yahoo Finance 'possibly delisted' empty responses) and never caches
        an empty split list when Yahoo returns an empty DataFrame.
        """
        cache_file = self.cache_dir / f"splits_{_safe_filename(symbol)}.json"
        cached = self._read_cache(cache_file)
        if isinstance(cached, dict) and isinstance(cached.get("splits"), list):
            return cached["splits"]
        if self.offline:
            if self.use_disk_cache:
                h2y = self._read_cache(self.cache_dir / f"hist2y_{_safe_filename(symbol)}.json")
                if isinstance(h2y, dict) and isinstance(h2y.get("splits"), list):
                    return h2y["splits"]
            return None

        try:
            import yfinance as yf
        except ImportError:
            return None

        by_date: dict[str, float] = {}
        got_valid_df = False

        # 1. Fetch 10-year actions history (covers all multi-year historical 10-K periods without 1927 max-range errors)
        df = None
        for attempt in range(2):
            try:
                with self._yf_lock:
                    tk = yf.Ticker(symbol)
                    df = tk.history(period="10y", auto_adjust=False, actions=True)
            except Exception:
                df = None
            if df is not None and not getattr(df, "empty", True):
                got_valid_df = True
                break
            if attempt == 0:
                time.sleep(1.0)

        if got_valid_df and df is not None:
            splits_s = _extract_series(df, "Stock Splits")
            if splits_s is not None:
                for idx_val, val in splits_s.items():
                    if val is None or (isinstance(val, float) and math.isnan(val)):
                        continue
                    fval = float(val)
                    if math.isfinite(fval) and fval > 0.0 and abs(fval - 1.0) > 1e-6:
                        d_str = idx_val.strftime("%Y-%m-%d") if hasattr(idx_val, "strftime") else str(idx_val)[:10]
                        by_date[d_str] = fval

        # 2. Merge with 2y history splits (already cached or reliable fallback)
        h2y = self.get_history_2y(symbol)
        if isinstance(h2y, dict) and isinstance(h2y.get("splits"), list):
            got_valid_df = True
            for ev in h2y["splits"]:
                if isinstance(ev, dict) and ev.get("date") and ev.get("ratio"):
                    fval = float(ev["ratio"])
                    if math.isfinite(fval) and fval > 0.0 and abs(fval - 1.0) > 1e-6:
                        by_date.setdefault(str(ev["date"])[:10], fval)

        if not got_valid_df:
            return None

        events = [{"date": d, "ratio": r} for d, r in sorted(by_date.items())]
        payload = {"symbol": symbol, "splits": events}
        self._write_cache(cache_file, payload)
        return events

    def get_history_2y(self, symbol: str) -> dict[str, Any] | None:
        """Fetch and cache 2 years of unadjusted daily OHLCV + splits via Ticker.history(period='2y')."""
        cache_file = self.cache_dir / f"hist2y_{_safe_filename(symbol)}.json"
        cached = self._read_cache(cache_file)
        if cached is not None:
            return cached
        if self.offline:
            return None

        try:
            import yfinance as yf
        except ImportError:
            return None

        df = None
        for attempt in range(2):
            try:
                with self._yf_lock:
                    tk = yf.Ticker(symbol)
                    df = tk.history(period="2y", auto_adjust=False, actions=True)
            except Exception:
                df = None
            if df is not None and not getattr(df, "empty", True):
                break
            if attempt == 0:
                time.sleep(1.0)

        if df is None or getattr(df, "empty", True):
            return None

        close_s = _extract_series(df, "Close")
        adj_close_s = _extract_series(df, "Adj Close")
        high_s = _extract_series(df, "High")
        low_s = _extract_series(df, "Low")
        splits_s = _extract_series(df, "Stock Splits")
        if close_s is None:
            return None

        rows: list[dict[str, Any]] = []
        splits: list[dict[str, Any]] = []
        for idx_val in close_s.index:
            d_str = idx_val.strftime("%Y-%m-%d") if hasattr(idx_val, "strftime") else str(idx_val)[:10]
            c_val = close_s.loc[idx_val]
            if c_val is None or (isinstance(c_val, float) and math.isnan(c_val)):
                continue
            row: dict[str, Any] = {
                "date": d_str,
                "close": float(c_val),
            }
            if adj_close_s is not None:
                ac = adj_close_s.loc[idx_val]
                if ac is not None and not (isinstance(ac, float) and math.isnan(ac)):
                    row["adj_close"] = float(ac)
            if high_s is not None:
                hv = high_s.loc[idx_val]
                if hv is not None and not (isinstance(hv, float) and math.isnan(hv)):
                    row["high"] = float(hv)
            if low_s is not None:
                lv = low_s.loc[idx_val]
                if lv is not None and not (isinstance(lv, float) and math.isnan(lv)):
                    row["low"] = float(lv)
            if splits_s is not None:
                sv = splits_s.loc[idx_val]
                if sv is not None and not (isinstance(sv, float) and math.isnan(sv)) and float(sv) != 0.0:
                    splits.append({"date": d_str, "ratio": float(sv)})
            rows.append(row)

        payload = {
            "symbol": symbol,
            "rows": rows,
            "splits": splits,
        }
        self._write_cache(cache_file, payload)
        return payload

    def get_close_on_date(
        self,
        symbol: str,
        valuation_date: str,
        *,
        lookback_days: int = 7,
    ) -> dict[str, Any] | None:
        """Return unadjusted close on or within *lookback_days* before *valuation_date*, plus 52W window."""
        val_dt = _parse_iso_date(valuation_date)
        data = self.get_history_2y(symbol)
        if not data or not data.get("rows"):
            return None

        rows = data["rows"]
        best_row = None
        for r in rows:
            rd = _parse_iso_date(r["date"])
            if rd <= val_dt:
                best_row = r
        if best_row is None:
            return None

        best_dt = _parse_iso_date(best_row["date"])
        lag_days = (val_dt - best_dt).days
        if lag_days > lookback_days:
            return None

        yr_start = val_dt - timedelta(days=366)
        highs: list[float] = []
        lows: list[float] = []
        closes: list[float] = []
        for r in rows:
            rd = _parse_iso_date(r["date"])
            if yr_start <= rd <= best_dt:
                if "high" in r:
                    highs.append(float(r["high"]))
                if "low" in r:
                    lows.append(float(r["low"]))
                closes.append(float(r["close"]))

        splits_in_window = [
            s for s in data.get("splits", []) if yr_start <= _parse_iso_date(s["date"]) <= (val_dt + timedelta(days=5))
        ]
        splits_after_val = [
            s for s in data.get("splits", []) if _parse_iso_date(s["date"]) > best_dt
        ]

        return {
            "symbol": symbol,
            "requested_date": valuation_date,
            "actual_date": best_row["date"],
            "lag_days": lag_days,
            "close": float(best_row["close"]),
            "adj_close": float(best_row.get("adj_close", best_row["close"])),
            "high_52w": max(highs) if highs else (max(closes) if closes else None),
            "low_52w": min(lows) if lows else (min(closes) if closes else None),
            "close_high_52w": max(closes) if closes else None,
            "close_low_52w": min(closes) if closes else None,
            "splits_52w": splits_in_window,
            "splits_after_val": splits_after_val,
        }

    def get_fx_rate(self, fx_pair: str, valuation_date: str) -> dict[str, Any] | None:
        val_dt = _parse_iso_date(valuation_date)
        data = self.get_history_2y(fx_pair)
        if not data or not data.get("rows"):
            return None
        best = None
        for r in data["rows"]:
            if _parse_iso_date(r["date"]) <= val_dt:
                best = r
        if best is None:
            return None
        return {
            "pair": fx_pair,
            "actual_date": best["date"],
            "rate": float(best["close"]),
        }

    def get_us_10y_yield(self, valuation_date: str) -> dict[str, Any] | None:
        val_dt = _parse_iso_date(valuation_date)
        data = self.get_history_2y("^TNX")
        if not data or not data.get("rows"):
            return None
        best = None
        for r in data["rows"]:
            if _parse_iso_date(r["date"]) <= val_dt:
                best = r
        if best is None:
            return None
        raw = float(best["close"])
        yield_dec = raw / 100.0 if raw > 0.5 else raw
        return {
            "symbol": "^TNX",
            "actual_date": best["date"],
            "yield_decimal": yield_dec,
            "yield_pct": yield_dec * 100.0,
        }

    def get_annual_financials(self, symbol: str) -> dict[str, Any] | None:
        """Fetch and cache annual income_stmt, balance_sheet, and cashflow from yfinance (for non-SEC issuers)."""
        cache_file = self.fin_cache_dir / f"yf_fin_{_safe_filename(symbol)}.json"
        cached = self._read_cache(cache_file)
        if cached is not None:
            return cached
        if self.offline:
            return None

        try:
            import yfinance as yf
        except ImportError:
            return None

        def _df_to_dict(df: Any) -> dict[str, dict[str, float]]:
            out: dict[str, dict[str, float]] = {}
            if df is None or getattr(df, "empty", True):
                return out
            for col in df.columns:
                col_key = col.strftime("%Y-%m-%d") if hasattr(col, "strftime") else str(col)[:10]
                col_map: dict[str, float] = {}
                for row_label, val in df[col].items():
                    if val is None or (isinstance(val, float) and math.isnan(val)):
                        continue
                    try:
                        fval = float(val)
                        if math.isfinite(fval):
                            col_map[str(row_label)] = fval
                    except (TypeError, ValueError):
                        continue
                if col_map:
                    out[col_key] = col_map
            return out

        try:
            with self._yf_lock:
                tk = yf.Ticker(symbol)
                inc = _df_to_dict(tk.income_stmt)
                bs = _df_to_dict(tk.balance_sheet)
                cf = _df_to_dict(tk.cashflow)
                currency = None
                try:
                    info = tk.fast_info
                    currency = getattr(info, "currency", None)
                except Exception:
                    currency = None
        except Exception:
            return None

        if not inc and not bs and not cf:
            return None

        payload = {
            "symbol": symbol,
            "currency": currency,
            "income_stmt": inc,
            "balance_sheet": bs,
            "cashflow": cf,
        }
        self._write_cache(cache_file, payload)
        return payload
