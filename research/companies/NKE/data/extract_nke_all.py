#!/usr/bin/env python3
"""Parse NKE FY2026/FY2025/FY2024 10-Ks, Q1 FY2027 10-Q, DEF 14A, and XBRL into a comprehensive reference dump."""

from __future__ import annotations

import json
import re
from pathlib import Path
import yfinance as yf

DATA_DIR = Path("research/companies/NKE/data")


def print_xbrl_full():
    xbrl = json.loads((DATA_DIR / "xbrl_summary.json").read_text())
    years = [2022, 2023, 2024, 2025, 2026]
    lines = []
    hdr = f"{'Metric':<34}" + "".join(f"{'FY'+str(y):>12}" for y in years) + f"{'Q1FY26':>12}{'Q1FY27':>12}"
    lines.append(hdr)
    lines.append("-" * len(hdr))
    for label, ann in xbrl["annual"].items():
        q1 = xbrl["q1"].get(label, {})
        row = f"{label:<34}"
        for y in years:
            e = ann.get(y)
            if not e:
                row += f"{'-':>12}"
            else:
                v, u = e["val"], e["unit"]
                row += f"{v/1e6:>12,.1f}" if u in ("USD", "shares") else f"{v:>12,.2f}"
        for qy in [2026, 2027]:
            e = q1.get(qy)
            if not e:
                row += f"{'-':>12}"
            else:
                v, u = e["val"], e["unit"]
                row += f"{v/1e6:>12,.1f}" if u in ("USD", "shares") else f"{v:>12,.2f}"
        lines.append(row)
    return "\n".join(lines)


def find_block(path: Path, anchor: str, n_lines: int = 90, occurrence: int = 1) -> str:
    txt = path.read_text(encoding="utf-8").splitlines()
    rx = re.compile(anchor, re.I)
    seen = 0
    for i, ln in enumerate(txt):
        if rx.search(ln):
            seen += 1
            if seen == occurrence:
                return f"=== {path.name} line {i+1} ({anchor}) ===\n" + "\n".join(txt[i : i + n_lines])
    return f"=== {path.name}: NOT FOUND ({anchor}, occ={occurrence}) ==="


def main():
    out = []
    out.append("## 1. XBRL FULL HISTORICAL TABLE (FY2022-FY2026 & Q1 FY26/FY27)\n")
    out.append(print_xbrl_full())

    k26 = DATA_DIR / "10K_20260531.txt"
    k24 = DATA_DIR / "10K_20240531.txt"
    q27 = DATA_DIR / "10Q_20260831.txt"
    proxy = DATA_DIR / "DEF14A_20260531.txt"

    out.append("\n\n## 2. FY2026 10-K STATEMENTS (IS, BS, CF, EQUITY)\n")
    out.append(find_block(k26, r"CONSOLIDATED STATEMENTS OF INCOME", 95, 2))
    out.append(find_block(k26, r"CONSOLIDATED BALANCE SHEETS", 95, 2))
    out.append(find_block(k26, r"CONSOLIDATED STATEMENTS OF CASH FLOWS", 110, 2))

    out.append("\n\n## 3. FY2024 10-K STATEMENTS (FOR FY2022-FY2024 HISTORY)\n")
    out.append(find_block(k24, r"CONSOLIDATED STATEMENTS OF INCOME", 95, 2))
    out.append(find_block(k24, r"CONSOLIDATED BALANCE SHEETS", 95, 2))
    out.append(find_block(k24, r"CONSOLIDATED STATEMENTS OF CASH FLOWS", 110, 2))

    out.append("\n\n## 4. Q1 FY2027 10-Q CASH FLOWS & SHARES & DEBT\n")
    out.append(find_block(q27, r"CONSOLIDATED STATEMENTS OF CASH FLOWS", 110, 1))
    out.append(find_block(q27, r"Class A Common Stock", 35, 1))
    out.append(find_block(q27, r"EARNINGS PER COMMON SHARE", 60, 1))
    out.append(find_block(q27, r"LONG-TERM DEBT|NOTE \d+.*DEBT", 70, 1))
    out.append(find_block(q27, r"TARIFF|IEEPA|PACE", 60, 1))

    out.append("\n\n## 5. FY2026 10-K FOOTNOTES (SEGMENTS, MANUFACTURING, DEBT, EQUITY COMP, TAXES, TARIFFS)\n")
    out.append(find_block(k26, r"NOTE 17.*OPERATING SEGMENTS|OPERATING SEGMENTS AND RELATED INFORMATION", 180, 2))
    out.append(find_block(k26, r"DISAGGREGATION OF REVENUES", 160, 1))
    out.append(find_block(k26, r"NOTE 8.*LONG-TERM DEBT|LONG-TERM DEBT", 100, 2))
    out.append(find_block(k26, r"STOCK-BASED COMPENSATION", 110, 2))
    out.append(find_block(k26, r"EARNINGS PER COMMON SHARE", 65, 2))
    out.append(find_block(k26, r"Vietnam.*Indonesia.*China|footwear.*Vietnam", 60, 1))
    out.append(find_block(k26, r"EMPLOYEES|HUMAN CAPITAL", 50, 1))
    out.append(find_block(k26, r"IEEPA", 60, 1))
    out.append(find_block(k26, r"RETAIL STORES|FACTORY STORES", 60, 1))

    out.append("\n\n## 6. FY2024 10-K SEGMENTS & DISAGGREGATION (FOR FY2022-FY2023)\n")
    out.append(find_block(k24, r"DISAGGREGATION OF REVENUES", 160, 1))
    out.append(find_block(k24, r"OPERATING SEGMENTS AND RELATED INFORMATION", 140, 2))

    out.append("\n\n## 7. DEF 14A 2026 (EXECUTIVES, BOARD, CLASS A/B OWNERSHIP)\n")
    out.append(find_block(proxy, r"STOCK OWNERSHIP INFORMATION|PRINCIPAL SHAREHOLDERS|SWOOSH", 120, 1))
    out.append(find_block(proxy, r"EXECUTIVE OFFICERS|ELLIOTT HILL", 120, 1))

    # Additional FX rates for CHF, CNY, and ONON shares check
    fx_extra = {}
    for sym in ["CHFUSD=X", "CNYUSD=X", "EURUSD=X", "HKDUSD=X", "JPY=X"]:
        df = yf.Ticker(sym).history(period="1mo")
        if len(df):
            df.index = df.index.tz_localize(None)
            df_a = df.loc[: "2026-11-27"]
            fx_extra[sym] = float(df_a.iloc[-1]["Close"])
    onon = yf.Ticker("ONON").info or {}
    pum = yf.Ticker("PUM.DE").info or {}
    out.append("\n\n## 8. EXTRA FX & PEER CHECKS\n")
    out.append("FX Extra: " + json.dumps(fx_extra, indent=2))
    out.append("\nONON info subset: " + json.dumps({k: onon.get(k) for k in ["sharesOutstanding", "impliedSharesOutstanding", "marketCap", "enterpriseValue", "totalRevenue", "ebitda", "totalDebt", "totalCash", "financialCurrency"]}, indent=2))
    out.append("\nPUM.DE info subset: " + json.dumps({k: pum.get(k) for k in ["sharesOutstanding", "impliedSharesOutstanding", "marketCap", "enterpriseValue", "totalRevenue", "ebitda", "totalDebt", "totalCash", "financialCurrency"]}, indent=2))

    dest = DATA_DIR / "extracted_10k_all.txt"
    dest.write_text("\n".join(out), encoding="utf-8")
    print(f"Wrote {dest} ({dest.stat().st_size:,} bytes)")
    print("\n=== XBRL FULL TABLE ===")
    print(print_xbrl_full())
    print("\n=== FX EXTRA ===")
    print(json.dumps(fx_extra, indent=2))


if __name__ == "__main__":
    main()
