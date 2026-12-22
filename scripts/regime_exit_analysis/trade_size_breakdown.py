# How 0.25, 0.75 and full positions have done, trade by trade, under the current rules
# (month's stop, flat $100k profit-take, profit-only month-start re-entry; reproduces BT exactly).
# Usage: python trade_size_breakdown.py <workbook copy.xlsx> <out.json> [<trades.csv>]
# Size = the position that earned the day's PnL (exit_backtest.load: Total Position one row back).
# Views, all 8 months, trades starting 2021 on:
#   by largest size - the largest size held while the trade was live (before any exit latched it)
#   by size path    - the sizes a trade went through, in order (e.g. 0.25->1 = entered at a quarter, added
#                     the rest later); within a trade size only ever steps up under the current rules
#   by phase        - daily PnL while building (before the trade's largest size), at its largest size, or in
#                     a trade that never changed size
# each split 2021-23 / 2024-26.
import json
import sys

import numpy as np
import pandas as pd

import exit_backtest as eb

OUT = sys.argv[2]
CSV = sys.argv[3] if len(sys.argv) > 3 else None
trades, days = [], []
for m in eb.MONTHS:
    df = eb.load(m)
    eff, tr = eb.simulate(df, stop=eb.STOP_BASE[m], profit=100000, reentry_month="profit_only")
    assert np.abs(eff - df.BT.values).max() < 1e-6, m
    size = df.Size.values
    pos = {d: i for i, d in enumerate(df.Date)}
    for _, t in tr.iterrows():
        if pd.isna(t.get("end")) or t.start.year < 2021:
            continue
        a, b = pos[t.start], pos[t.end]
        sz = size[a:b + 1]
        if not (sz > 0).any():
            continue
        path = [x for k, x in enumerate(sz) if k == 0 or x != sz[k - 1]]
        mx, single, reached, build = sz.max(), len(path) == 1, False, 0.0
        for i in range(a, b + 1):
            reached = reached or size[i] == mx
            phase = "single size" if single else ("at largest size" if size[i] == mx else
                                                  ("building" if not reached else "after largest"))
            days.append({"year": df.Date[i].year, "size": float(size[i]), "phase": phase, "pnl": float(eff[i])})
            build += eff[i] if phase == "building" else 0.0
        trades.append({"month": m, "start": t.start.date().isoformat(), "end": t.end.date().isoformat(),
                       "half": "2021-23" if t.start.year <= 2023 else "2024-26", "path": "->".join(f"{x:g}" for x in path),
                       "max": float(mx), "pnl": float(t.pnl), "building_pnl": build, "reason": t.reason, "days": b - a + 1})

T, D = pd.DataFrame(trades), pd.DataFrame(days)
D["half"] = np.where(D.year <= 2023, "2021-23", "2024-26")


def agg(g):
    return g.agg(trades=("pnl", "size"), total=("pnl", "sum"), avg=("pnl", "mean"), median=("pnl", "median"),
                 win=("pnl", lambda p: (p > 0).mean()), worst=("pnl", "min"), best=("pnl", "max"),
                 profit_takes=("reason", lambda r: int((r == "profit").sum())),
                 stops=("reason", lambda r: int((r == "stop").sum())), building=("building_pnl", "sum"))


out = {"by_max": agg(T.groupby("max")), "by_max_half": agg(T.groupby(["max", "half"])),
       "by_path": agg(T.groupby("path")), "by_path_half": agg(T.groupby(["path", "half"])),
       "days_by_phase": D.groupby(["phase", "size"]).pnl.agg(days="size", total="sum", per_day="mean")}
pd.set_option("display.width", 250, "display.max_columns", 30, "display.float_format", lambda x: f"{x:,.2f}")
for k, v in out.items():
    print(f"\n{k.upper()}\n", v)
json.dump({k: v.reset_index().to_dict("records") for k, v in out.items()}, open(OUT, "w"), indent=1, default=str)
if CSV:
    T.to_csv(CSV, index=False)
