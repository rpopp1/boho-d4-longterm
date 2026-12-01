# Seasonality of each contract month's PnL: calendar month and trading days before the roll.
# Usage: python seasonality.py <workbook.xlsx> <out.json>   (run on a copy of the Sandbox if it is open in Excel)
# Roll = first trading day on or after the 15th of the month before expiry; roll buckets are 21 trading days.
# Result 11/30/2026 (1/4/2021-11/30/2026): no tradable seasonal edge. 9 of 96 month x calendar-month cells are
# significant; their 2021-23 vs 2024-26 rank correlation is -0.11; the weak stretch just after a roll is the one
# consistent pattern. The walk-forward rules (choose months/seasons on earlier years, trade the next year; all lost
# $2.9-5.9M) were run from the JSON this writes and are not saved here.
import datetime as dt
import json
import sys
from pathlib import Path

import numpy as np
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from multi_month import MONTHS  # noqa: E402

EXPIRY = {"January": 1, "March": 3, "May": 5, "July": 7, "August": 8, "September": 9, "October": 10, "December": 12}
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0

wb = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
dates, pnl, held = None, {}, {}
for m in MONTHS:
    rows = [r for r in wb[f"Position Model - {m}"].iter_rows(min_row=2, values_only=True)
            if isinstance(r[0], dt.datetime) and r[0].year > 2015]
    d = [r[0].date() for r in rows]
    dates = dates or d
    assert d == dates
    v = np.array([num(r[21]) for r in rows]); bs = np.array([num(r[70]) for r in rows]); bt = np.array([num(r[71]) for r in rows])
    vprev = np.concatenate([[0.0], v[:-1]])
    pnl[m] = bt
    held[m] = np.where((bs == 1) | (bt != 0), np.abs(vprev), 0.0)
n = len(dates)
yr = np.array([d.year for d in dates]); mo = np.array([d.month for d in dates])
YEARS = sorted(int(y) for y in set(yr))
FULL = [y for y in YEARS if y < 2026]  # 2026 is partial (through November)


def months_to_roll(d, e):
    """Whole months until this contract's roll (first business day on/after the 15th of the month before expiry).
    0 = the final month before the roll, 11 = just rolled into next year's contract."""
    roll_month = (e - 2) % 12 + 1
    k = (roll_month - d.month) % 12
    if d.month == roll_month and d.day >= 15:
        k = 12
    if k == 12:
        k = 11  # first days of the new contract
    return k


out = {"months": MONTHS, "years": YEARS, "first": str(dates[0]), "last": str(dates[-1]), "cells": {}, "mtr": {}}
print(f"Data {dates[0]} - {dates[-1]}, {n} days\n")
CAL = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()

# ---------- calendar month x contract ----------
grid = {}
for m in MONTHS:
    for c in range(1, 13):
        sel = mo == c
        by_year = {int(y): float(pnl[m][sel & (yr == y)].sum()) for y in YEARS}
        active = int((held[m][sel] > 0).sum())
        vals = np.array([by_year[y] for y in YEARS if (sel & (yr == y)).any()])
        tot = float(pnl[m][sel].sum())
        pos = int((vals > 0).sum()); neg = int((vals < 0).sum())
        t = float(vals.mean() / (vals.std(ddof=1) / np.sqrt(len(vals)))) if len(vals) > 2 and vals.std(ddof=1) > 0 else 0.0
        h1 = sum(by_year[y] for y in YEARS if y <= 2023); h2 = sum(by_year[y] for y in YEARS if y >= 2024)
        grid[(m, c)] = dict(total=tot, by_year=by_year, pos=pos, neg=neg, t=t, active=active, h1=h1, h2=h2)
out["cells"] = {f"{m}|{c}": v for (m, c), v in grid.items()}

print("TOTAL PnL ($k) by contract (rows) x calendar month (cols)")
print(f"{'':10}" + "".join(f"{c:>7}" for c in CAL) + f"{'Total':>8}")
for m in MONTHS:
    print(f"{m:10}" + "".join(f"{grid[(m, c)]['total'] / 1e3:7.0f}" for c in range(1, 13)) + f"{pnl[m].sum() / 1e3:8.0f}")
port = {c: sum(grid[(m, c)]['total'] for m in MONTHS) for c in range(1, 13)}
print(f"{'Portfolio':10}" + "".join(f"{port[c] / 1e3:7.0f}" for c in range(1, 13)))

print("\nYEARS POSITIVE / years with any PnL (2021-2026)")
for m in MONTHS:
    print(f"{m:10}" + "".join(f"{grid[(m, c)]['pos']:>4}/{grid[(m, c)]['pos'] + grid[(m, c)]['neg']}" for c in range(1, 13)))

print("\nt-stat of yearly PnL (|t|>2.6 ~ 5% two-sided with 5 df)")
for m in MONTHS:
    print(f"{m:10}" + "".join(f"{grid[(m, c)]['t']:7.1f}" for c in range(1, 13)))

# ---------- split-half stability ----------
h1 = np.array([grid[k]['h1'] for k in grid]); h2 = np.array([grid[k]['h2'] for k in grid])
both = (h1 != 0) & (h2 != 0)
agree = np.mean(np.sign(h1[both]) == np.sign(h2[both]))
rank = np.corrcoef(np.argsort(np.argsort(h1)), np.argsort(np.argsort(h2)))[0, 1]
print(f"\nSPLIT HALF (2021-23 vs 2024-26) over 96 cells: sign agrees {agree:.0%} of {both.sum()} cells; rank corr {rank:+.2f}")
# top/bottom cells in H1 and how they did in H2
order = sorted(grid, key=lambda k: grid[k]['h1'])
print("  best 10 cells in 2021-23 -> 2024-26:", ", ".join(f"{k[0][:3]}-{CAL[k[1]-1]} {grid[k]['h1']/1e3:.0f}->{grid[k]['h2']/1e3:.0f}" for k in order[-10:][::-1]))
print("  worst 10 cells in 2021-23 -> 2024-26:", ", ".join(f"{k[0][:3]}-{CAL[k[1]-1]} {grid[k]['h1']/1e3:.0f}->{grid[k]['h2']/1e3:.0f}" for k in order[:10]))
top = [k for k in order[-10:]]; bot = [k for k in order[:10]]
print(f"  2024-26 total: top-10 cells {sum(grid[k]['h2'] for k in top)/1e3:,.0f}k, bottom-10 {sum(grid[k]['h2'] for k in bot)/1e3:,.0f}k, "
      f"average cell {np.mean(h2)*10/1e3:,.0f}k per 10")

# permutation: how often would random shuffling of years-within-cell produce this many cells with |t|>2.6?
obs = sum(abs(v['t']) > 2.6 for v in grid.values())
print(f"\ncells with |t|>2.6: {obs} of 96 (about 5 expected by chance)")

# ---------- trading days before roll, 21-day buckets (aligns every contract on its own life cycle) ----------
def roll_dates(e):
    """Roll = first trading day on/after the 15th of the month before expiry, each year."""
    rm = (e - 2) % 12 + 1
    out_ = []
    for y in range(YEARS[0], YEARS[-1] + 2):
        target = dt.date(y, rm, 15)
        nxt = [d for d in dates if d >= target]
        out_.append(dates.index(nxt[0]) if nxt else n + (target - dates[-1]).days * 252 // 365)
    return sorted(set(out_))

print("\nTOTAL PnL ($k) by trading days before the next roll, 21-day buckets (B12 = 232-252 days, just rolled; B1 = last 21 days)")
print(f"{'':10}" + "".join(f"{'B'+str(k):>7}" for k in range(12, 0, -1)))
bucket_all = {}
for m in MONTHS:
    rolls = roll_dates(EXPIRY[m])
    b = np.array([min(12, (min(r for r in rolls if r > i) - i - 1) // 21 + 1) for i in range(n)])
    bucket_all[m] = b
    row = []
    for k in range(12, 0, -1):
        sel = b == k
        out["mtr"][f"{m}|{k}"] = dict(total=float(pnl[m][sel].sum()), days=int(sel.sum()),
                                     by_year={int(y): float(pnl[m][sel & (yr == y)].sum()) for y in YEARS})
        row.append(pnl[m][sel].sum())
    print(f"{m:10}" + "".join(f"{x / 1e3:7.0f}" for x in row))
allb = [sum(out['mtr'][f'{m}|{k}']['total'] for m in MONTHS) for k in range(12, 0, -1)]
print(f"{'All':10}" + "".join(f"{x / 1e3:7.0f}" for x in allb))
h = lambda m, k, lo, hi: sum(v for y, v in out['mtr'][f'{m}|{k}']['by_year'].items() if lo <= y <= hi)
a1 = [sum(h(m, k, 2021, 2023) for m in MONTHS) for k in range(12, 0, -1)]
a2 = [sum(h(m, k, 2024, 2026) for m in MONTHS) for k in range(12, 0, -1)]
print(f"{'All 21-23':10}" + "".join(f"{x / 1e3:7.0f}" for x in a1))
print(f"{'All 24-26':10}" + "".join(f"{x / 1e3:7.0f}" for x in a2))
print(f"  bucket split-half corr {np.corrcoef(a1, a2)[0,1]:+.2f}")
cells1 = np.array([h(m, k, 2021, 2023) for m in MONTHS for k in range(1, 13)]); cells2 = np.array([h(m, k, 2024, 2026) for m in MONTHS for k in range(1, 13)])
print(f"  contract x bucket split-half rank corr {np.corrcoef(np.argsort(np.argsort(cells1)), np.argsort(np.argsort(cells2)))[0,1]:+.2f}")

# PnL per active day by calendar month (portfolio), to separate 'more trades' from 'better trades'
print("\nPortfolio by calendar month: total $k / position-days / $ per position-day / years positive")
for c in range(1, 13):
    sel = mo == c
    tot = sum(pnl[m][sel].sum() for m in MONTHS); pdays = sum((held[m][sel] > 0).sum() for m in MONTHS)
    yp = sum(1 for y in YEARS if (sel & (yr == y)).any() and sum(pnl[m][sel & (yr == y)].sum() for m in MONTHS) > 0)
    yn = sum(1 for y in YEARS if (sel & (yr == y)).any())
    ys = [sum(pnl[m][sel & (yr == y)].sum() for m in MONTHS) / 1e3 for y in YEARS]
    print(f"  {CAL[c-1]}: {tot/1e3:8,.0f}k  {pdays:5d}  {tot/max(pdays,1):8,.0f}  {yp}/{yn}   by year " + " ".join(f"{v:6.0f}" for v in ys))

# calendar-month portfolio split-half
c1 = [sum(grid[(m, c)]['h1'] for m in MONTHS) for c in range(1, 13)]; c2 = [sum(grid[(m, c)]['h2'] for m in MONTHS) for c in range(1, 13)]
print("\nPortfolio calendar month 2021-23 $k:", " ".join(f"{x/1e3:5.0f}" for x in c1))
print("Portfolio calendar month 2024-26 $k:", " ".join(f"{x/1e3:5.0f}" for x in c2))
print(f"  split-half corr {np.corrcoef(c1, c2)[0,1]:+.2f}, rank corr {np.corrcoef(np.argsort(np.argsort(c1)), np.argsort(np.argsort(c2)))[0,1]:+.2f}")
# contract-specific part: each cell minus that calendar month's average across contracts
r1 = np.array([[grid[(m, c)]['h1'] - c1[c-1]/8 for c in range(1, 13)] for m in MONTHS]).ravel()
r2 = np.array([[grid[(m, c)]['h2'] - c2[c-1]/8 for c in range(1, 13)] for m in MONTHS]).ravel()
print(f"Contract-specific residual (cell minus all-contract average for that calendar month): split-half corr {np.corrcoef(r1, r2)[0,1]:+.2f}")
# correlation of daily PnL between contract months
P = np.array([pnl[m] for m in MONTHS]); C = np.corrcoef(P)
print(f"Average pairwise daily PnL correlation across the 8 contracts: {C[np.triu_indices(8,1)].mean():.2f}")
# trades: entries by calendar month and their outcome
print("\nTrades by entry calendar month (all contracts): count / total $k / avg $k / win%")
for c in range(1, 13):
    tr = []
    for m in MONTHS:
        on = held[m] > 0
        starts = [i for i in range(n) if on[i] and (i == 0 or not on[i-1])]
        for s0 in starts:
            e = s0
            while e + 1 < n and on[e + 1]:
                e += 1
            if dates[s0].month == c:
                tr.append(pnl[m][s0:e + 2].sum() if e + 1 < n else pnl[m][s0:e + 1].sum())
    tr = np.array(tr)
    if len(tr):
        print(f"  {CAL[c-1]}: {len(tr):3d}  {tr.sum()/1e3:8,.0f}  {tr.mean()/1e3:6.1f}  {np.mean(tr>0):.0%}")
json.dump(out, open(sys.argv[2], "w"))
