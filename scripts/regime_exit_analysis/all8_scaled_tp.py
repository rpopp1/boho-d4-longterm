# All 8 months: flat $ profit-take vs profit-take scaled by position size (extends dec_scaled_tp.py).
# Usage: python all8_scaled_tp.py <workbook copy.xlsx> <out.json>
# Current rules in every month: the month's stop (Config row 27) and the profit-only month-start re-entry.
# Forms: flat, level x current size, level x largest size held so far, and both with the stop scaled too.
# Per month at the current $100k; portfolio with one level for all months picked on 2021-23 (scored
# 2024-26) and by walk-forward (pick on all earlier years, trade the next, 2023-26). The flat $100k
# baseline must reproduce each month's Effective Daily PnL (BT) exactly.
import json
import sys

import numpy as np
import pandas as pd

import exit_backtest as eb

OUT = sys.argv[2]
LEVELS = [None] + list(range(50000, 300001, 25000))
FORMS = {"flat": (None, False), "current": ("current", False), "max": ("max", False),
         "current+stop": ("current", True), "max+stop": ("max", True)}
IS, OOS, WF = [2021, 2022, 2023], [2024, 2025, 2026], [2023, 2024, 2025, 2026]


def stats(s):
    s = s[s.index.year >= 2021]
    sd = s.std(ddof=0)
    c = s.cumsum()
    return {"pnl": float(s.sum()), "sharpe": float(s.mean() / sd * np.sqrt(252)) if sd else 0.0,
            "maxdd": float((c - c.cummax()).min())}


def yrs(s, years):
    return s[s.index.year.isin(years)]


runs, trades = {}, {}
for m in eb.MONTHS:
    df = eb.load(m)
    for form, (scale, sstop) in FORMS.items():
        for lv in LEVELS:
            if lv is None and form != "flat":
                continue
            eff, tr = eb.simulate(df, stop=eb.STOP_BASE[m], profit=lv, reentry_month="profit_only",
                                  scale=scale, scale_stop=sstop)
            runs[(m, form, lv)] = pd.Series(eff, index=df.Date)
            trades[(m, form, lv)] = tr
    diff = float(np.abs(runs[(m, "flat", 100000)].values - df.BT.values).max())
    assert diff < 1e-6, (m, diff)
print("validation: flat $100k reproduces BT in all 8 months")


def port(form, lv):
    return pd.concat([runs[(m, form, lv)] for m in eb.MONTHS], axis=1).fillna(0).sum(axis=1)


def changed(m, form, lv=100000):
    """Trades (keyed by start date) whose PnL or exit reason differs from flat at the same level."""
    a = trades[(m, "flat", lv)].groupby("start").agg(pnl=("pnl", "sum"), reason=("reason", "last"))
    b = trades[(m, form, lv)].groupby("start").agg(pnl=("pnl", "sum"), reason=("reason", "last"))
    j = a.join(b, how="outer", lsuffix="_flat", rsuffix="_new").fillna({"pnl_flat": 0, "pnl_new": 0})
    j["delta"] = j.pnl_new - j.pnl_flat
    return j[(j.delta.abs() > 0.5) | (j.reason_flat != j.reason_new)]


per_month = {}
for m in eb.MONTHS:
    per_month[m] = {}
    for form in FORMS:
        s, t = runs[(m, form, 100000)], trades[(m, form, 100000)]
        ch = changed(m, form) if form != "flat" else None
        per_month[m][form] = {"full": stats(s), "is": stats(yrs(s, IS)), "oos": stats(yrs(s, OOS)),
                              "profit_takes": int((t.reason == "profit").sum()), "stops": int((t.reason == "stop").sum()),
                              **({"trades_changed": int(len(ch)), "biggest_gain": float(ch.delta.max()) if len(ch) else 0.0,
                                  "biggest_loss": float(ch.delta.min()) if len(ch) else 0.0} if ch is not None else {})}
    per_month[m]["no_pt"] = {"full": stats(runs[(m, "flat", None)])}

portfolio = {"no_pt": stats(port("flat", None))}
for form in FORMS:
    s = port(form, 100000)
    portfolio[form] = {"full": stats(s), "is": stats(yrs(s, IS)), "oos": stats(yrs(s, OOS))}
    if form != "flat":
        ch = pd.concat([changed(m, form) for m in eb.MONTHS])
        top = ch.delta.sort_values(ascending=False)
        portfolio[form] |= {"trades_changed": int(len(ch)), "net_change": float(ch.delta.sum()),
                            "top3_gain": float(top.head(3).sum()),
                            "by_year": {int(y): float(v) for y, v in ch.groupby(pd.to_datetime(ch.index).year).delta.sum().items()}}

split, wf = {}, {}
for form in FORMS:
    cands = [lv for lv in LEVELS if lv is not None]
    best = max(cands, key=lambda lv: stats(yrs(port(form, lv), IS))["sharpe"])
    split[form] = {"picked": best, "is": stats(yrs(port(form, best), IS)), "oos": stats(yrs(port(form, best), OOS))}
    parts, picks = [], {}
    for y in WF:
        b = max(cands, key=lambda lv: stats(yrs(port(form, lv), list(range(2021, y))))["sharpe"])
        picks[y] = b
        parts.append(yrs(port(form, b), [y]))
    wf[form] = {"picks": picks, "oos": stats(pd.concat(parts))}
wf_fixed = stats(yrs(port("flat", 100000), WF))

json.dump({"per_month": per_month, "portfolio": portfolio, "split": split, "walkforward": wf,
           "walkforward_fixed_flat100k": wf_fixed}, open(OUT, "w"), indent=1, default=str)

f = lambda d: f"${d['pnl']/1e6:,.2f}M / {d['sharpe']:.2f} / DD ${d['maxdd']/1e3:,.0f}k"
print("\nPER MONTH at $100k (2021-26 PnL / Sharpe / max DD)")
for m in eb.MONTHS:
    pm = per_month[m]
    print(f"{m:10s} flat {f(pm['flat']['full'])} | x size {f(pm['current']['full'])} chg {pm['current']['trades_changed']}"
          f" (best {pm['current']['biggest_gain']/1e3:+.0f}k, worst {pm['current']['biggest_loss']/1e3:+.0f}k)"
          f" | +stop {f(pm['current+stop']['full'])} | max {f(pm['max']['full'])}")
print("\nPORTFOLIO at $100k")
for k, v in portfolio.items():
    if k == "no_pt":
        print(f"{'no PT':13s} {f(v)}")
        continue
    extra = f" | chg {v['trades_changed']} net {v['net_change']/1e3:+.0f}k top3 {v['top3_gain']/1e3:+.0f}k by year {{{', '.join(f'{y}: {x/1e3:+.0f}k' for y, x in v['by_year'].items())}}}" if k != "flat" else ""
    print(f"{k:13s} full {f(v['full'])}  21-23 {f(v['is'])}  24-26 {f(v['oos'])}{extra}")
print("\nSPLIT (one level for all months, picked on 2021-23 portfolio Sharpe)")
for k, v in split.items():
    print(f"{k:13s} pick ${v['picked']//1000}k  21-23 {f(v['is'])} -> 24-26 {f(v['oos'])}")
print(f"\nWALK-FORWARD 2023-26 (fixed flat $100k: {f(wf_fixed)})")
for k, v in wf.items():
    print(f"{k:13s} picks {[p//1000 for p in v['picks'].values()]}  {f(v['oos'])}")
