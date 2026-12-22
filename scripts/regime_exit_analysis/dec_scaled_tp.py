# December: flat $ profit-take vs profit-take scaled by position size.
# Usage: python dec_scaled_tp.py <workbook copy.xlsx> <out.json>
# All runs keep the December stop (-$65k) and the profit-only month-start re-entry (the current rules).
# Forms (see exit_backtest.simulate `scale`): flat, current size, max size in the trade, per-unit
# (spread move captured). Each form is also run with the stop scaled the same way.
# Out of sample: pick the level on 2021-23 by Sharpe, score 2024-26; and a walk-forward that picks
# on all earlier years and trades the next year (2023-26). The flat $100k baseline must reproduce
# the workbook's Effective Daily PnL (BT) exactly.
import json
import sys

import numpy as np
import pandas as pd

import exit_backtest as eb

OUT = sys.argv[2]
MONTH = "December"
STOP = eb.STOP_BASE[MONTH]
LEVELS = [None] + list(range(50000, 300001, 25000))
FORMS = {"flat": (None, False), "current": ("current", False), "max": ("max", False), "unit": ("unit", False),
         "current+stop": ("current", True), "max+stop": ("max", True), "unit+stop": ("unit", True)}
IS, OOS = [2021, 2022, 2023], [2024, 2025, 2026]


def stats(s):
    sd = s.std(ddof=0)
    c = s.cumsum()
    return {"pnl": float(s.sum()), "sharpe": float(s.mean() / sd * np.sqrt(252)) if sd else 0.0,
            "maxdd": float((c - c.cummax()).min())}


def yrs(s, years):
    return s[s.index.year.isin(years)]


df = eb.load(MONTH)

runs, trades = {}, {}
for form, (scale, sstop) in FORMS.items():
    for lv in LEVELS:
        if lv is None and form != "flat":
            continue
        eff, tr = eb.simulate(df, stop=STOP, profit=lv, reentry_month="profit_only", scale=scale, scale_stop=sstop)
        runs[(form, lv)] = pd.Series(eff, index=df.Date)
        trades[(form, lv)] = tr

base = runs[("flat", 100000)]
diff = float(np.abs(base.values - df.BT.values).max())
assert diff < 1e-6, diff
print("validation: flat $100k vs workbook BT, max abs diff", diff)

# trade log of the current rule, by largest size held
tr = trades[("flat", 100000)]
size_mix = tr.groupby("maxsize").agg(trades=("pnl", "size"), pnl=("pnl", "sum"),
                                     profit_takes=("reason", lambda r: int((r == "profit").sum())),
                                     stops=("reason", lambda r: int((r == "stop").sum()))).reset_index()
print(size_mix)


def row(form, lv):
    s = runs[(form, lv)]
    t = trades[(form, lv)]
    return {"form": form, "level": lv, "full": stats(s[s.index.year >= 2021]), "is": stats(yrs(s, IS)),
            "oos": stats(yrs(s, OOS)), "profit_takes": int((t.reason == "profit").sum()),
            "stops": int((t.reason == "stop").sum())}


grid = [row(f, lv) for (f, lv) in runs]

# split test: pick on 2021-23 by Sharpe within each form
split = []
for form in FORMS:
    cands = [lv for (f, lv) in runs if f == form and lv is not None]
    best = max(cands, key=lambda lv: stats(yrs(runs[(form, lv)], IS))["sharpe"])
    split.append(row(form, best) | {"picked": best})

# walk-forward: each year Y in 2023-26, pick on all years < Y (within form), trade year Y
wf = {}
for form in FORMS:
    cands = [lv for (f, lv) in runs if f == form and lv is not None]
    parts, picks = [], {}
    for y in [2023, 2024, 2025, 2026]:
        prior = list(range(2021, y))
        best = max(cands, key=lambda lv: stats(yrs(runs[(form, lv)], prior))["sharpe"])
        picks[y] = best
        parts.append(yrs(runs[(form, best)], [y]))
    wf[form] = {"picks": picks, "oos": stats(pd.concat(parts))}
wf_base = stats(yrs(base, [2023, 2024, 2025, 2026]))

json.dump({"validation_maxdiff": diff, "size_mix": size_mix.to_dict("records"), "grid": grid, "split": split,
           "walkforward": wf, "walkforward_base_flat100k": wf_base}, open(OUT, "w"), indent=1, default=str)

pd.set_option("display.width", 250, "display.max_columns", 30)
f = lambda d: f"${d['pnl']/1e6:,.2f}M / {d['sharpe']:.2f} / DD ${d['maxdd']/1e3:,.0f}k"
print("\nbaseline flat $100k: full", f(row("flat", 100000)["full"]), "| 2024-26", f(row("flat", 100000)["oos"]))
print("no profit-take:      full", f(row("flat", None)["full"]), "| 2024-26", f(row("flat", None)["oos"]))
print("\nSPLIT (pick on 2021-23 Sharpe, score 2024-26)")
for r in split:
    print(f"{r['form']:13s} pick ${r['picked']//1000}k  2021-23 {f(r['is'])}  ->  2024-26 {f(r['oos'])}  full {f(r['full'])}  PT {r['profit_takes']} stops {r['stops']}")
print("\nWALK-FORWARD 2023-26 (base flat $100k:", f(wf_base), ")")
for form, v in wf.items():
    print(f"{form:13s} picks {[p//1000 for p in v['picks'].values()]}  {f(v['oos'])}")
print("\nAT $100k (same level, every form)")
for form in FORMS:
    r = row(form, 100000)
    print(f"{form:13s} full {f(r['full'])}  2021-23 {f(r['is'])}  2024-26 {f(r['oos'])}  PT {r['profit_takes']} stops {r['stops']}")
