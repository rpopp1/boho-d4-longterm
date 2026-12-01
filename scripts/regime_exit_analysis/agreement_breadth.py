# Cross-month agreement: does a month earn more per contract when the other months hold the same direction?
# Usage: python agreement_breadth.py <workbook.xlsx>
# Result 11/30/2026 (1/4/2021-11/30/2026): only all-8 agreement stands out ($231/contract/day, t 5.4, every year);
# trimming size when few months agree changed nothing.
# Run on a copy of the Sandbox if it is open in Excel. Positions are the ones that earned each day's PnL
# (sign of Total Position V on the previous row, while BS==1 or BT!=0); agreement is known before the day's PnL.
import datetime as dt
import sys
from collections import defaultdict
from pathlib import Path

import numpy as np
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from multi_month import MONTHS  # noqa: E402

K = 84
wb = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
dates, held, size, pnl = None, {}, {}, {}
for m in MONTHS:
    rows = [r for r in wb[f"Position Model - {m}"].iter_rows(min_row=2, values_only=True)
            if isinstance(r[0], dt.datetime) and r[0].year > 2015]
    d = [r[0].date() for r in rows]
    dates = dates or d
    assert d == dates, m
    v = np.array([num(r[21]) for r in rows]); bs = np.array([num(r[70]) for r in rows])
    bt = np.array([num(r[71]) for r in rows])
    vprev = np.concatenate([[0.0], v[:-1]])
    earn = (bs == 1) | (bt != 0)
    held[m] = np.where(earn, np.sign(vprev), 0.0)
    size[m] = np.where(earn, np.abs(vprev), 0.0)
    pnl[m] = bt
n = len(dates)
yr = np.array([d.year for d in dates])
H = np.array([held[m] for m in MONTHS]); S = np.array([size[m] for m in MONTHS]); P = np.array([pnl[m] for m in MONTHS])
PK = np.divide(P, S * K, out=np.zeros_like(P), where=S > 0)
same = (H[:, None, :] == H[None, :, :]) & (H[None, :, :] != 0)
AG = same.sum(1) - (H != 0)                      # agreeing other months, per (month, day)
OP = ((H[:, None, :] * H[None, :, :]) < 0).sum(1)

rec = [(i, t, AG[i, t], OP[i, t], H[i, t], PK[i, t], P[i, t]) for i in range(8) for t in range(n) if H[i, t] != 0]
ag = np.array([r[2] for r in rec]); op = np.array([r[3] for r in rec]); dr = np.array([r[4] for r in rec])
pk = np.array([r[5] for r in rec]); dl = np.array([r[6] for r in rec]); ty = yr[[r[1] for r in rec]]
tt = np.array([r[1] for r in rec])

def day_t(mask):
    """mean per-contract PnL, with a t-stat clustered by day (avg the months on each day first)."""
    dd = defaultdict(list)
    for t, x in zip(tt[mask], pk[mask]):
        dd[t].append(x)
    a = np.array([np.mean(v) for v in dd.values()])
    return pk[mask].mean(), a.mean() / a.std(ddof=1) * np.sqrt(len(a)) if len(a) > 2 else np.nan, len(a)

print(f"{len(rec)} month-days held, {len(set(tt))} days, {dates[0]} to {dates[-1]}\n")
print("A. Daily PnL per contract by number of other months agreeing")
print(f"{'agree':>5} {'m-days':>7} {'days':>5} {'mean/k':>8} {'t(day)':>7} {'%up':>5} {'21-23':>8} {'24-26':>8} {'sum $k':>8}")
h1 = ty <= 2023
for a in range(8):
    i = ag == a
    if i.sum() < 5: continue
    mu, t, nd = day_t(i)
    print(f"{a:5d} {i.sum():7d} {nd:5d} {mu:8.0f} {t:7.2f} {np.mean(pk[i] > 0):5.0%} "
          f"{pk[i & h1].mean() if (i & h1).any() else np.nan:8.0f} {pk[i & ~h1].mean() if (i & ~h1).any() else np.nan:8.0f} {dl[i].sum()/1e3:8.0f}")

BANDS = [(0, 2, "low 0-2"), (3, 4, "mid 3-4"), (5, 6, "high 5-6"), (7, 7, "all 7")]
print("\nB. Same, banded, by year (mean $/contract/day)")
print(f"{'band':9}" + "".join(f"{y:>7}" for y in sorted(set(yr))) + f"{'all':>7} {'t':>6}")
for lo, hi, lb in BANDS:
    i = (ag >= lo) & (ag <= hi)
    print(f"{lb:9}" + "".join(f"{pk[i & (ty == y)].mean() if (i & (ty == y)).any() else np.nan:7.0f}" for y in sorted(set(yr)))
          + f"{pk[i].mean():7.0f} {day_t(i)[1]:6.2f}")

print("\nC. Split by direction (mean $/contract/day; m-days)")
for lo, hi, lb in BANDS:
    i = (ag >= lo) & (ag <= hi)
    L, Sh = i & (dr > 0), i & (dr < 0)
    print(f"  {lb:9} long {pk[L].mean() if L.any() else np.nan:7.0f} ({L.sum():4d})   short {pk[Sh].mean() if Sh.any() else np.nan:7.0f} ({Sh.sum():4d})")

print("\nD. Any month opposing vs none (mean $/contract/day)")
for lb, i in (("none opposed", op == 0), ("1+ opposed", op > 0)):
    print(f"  {lb:13} m-days {i.sum():5d} mean {pk[i].mean():7.0f} t {day_t(i)[1]:5.2f}")

# ---- trade level: agreement at entry ----
trades = []
for i in range(8):
    t = 0
    while t < n:
        if H[i, t] == 0: t += 1; continue
        j = t
        while j + 1 < n and H[i, j + 1] == H[i, t]: j += 1
        trades.append((i, t, AG[i, t], PK[i, t:j + 1].sum(), P[i, t:j + 1].sum(), j - t + 1))
        t = j + 1
ta = np.array([x[2] for x in trades]); tk = np.array([x[3] for x in trades]); tyr = yr[[x[1] for x in trades]]
print(f"\nE. Trades by agreement on their first day ({len(trades)} trades; trade = run of same direction)")
for lo, hi, lb in BANDS:
    i = (ta >= lo) & (ta <= hi)
    if not i.any(): continue
    a1, a2 = i & (tyr <= 2023), i & (tyr > 2023)
    print(f"  {lb:9} n {i.sum():3d}  mean/k {tk[i].mean():7.0f}  win {np.mean(tk[i] > 0):4.0%}  "
          f"21-23 {tk[a1].mean() if a1.any() else np.nan:7.0f} (n{a1.sum()})  24-26 {tk[a2].mean() if a2.any() else np.nan:7.0f} (n{a2.sum()})")

# ---- sizing sims ----
def stats(x):
    eq = np.cumsum(x); dd = (eq - np.maximum.accumulate(np.maximum(eq, 0))).min()
    return x.sum(), x.mean() / x.std() * np.sqrt(252), dd

print("\nF. Book PnL if each month's size is scaled by its agreement (positions still from the model)")
schemes = {
    "base (no change)": lambda a: np.ones_like(a, float),
    "half size if agree<=2": lambda a: np.where(a <= 2, 0.5, 1.0),
    "skip if agree<=2": lambda a: np.where(a <= 2, 0.0, 1.0),
    "half size if agree>=5": lambda a: np.where(a >= 5, 0.5, 1.0),
    "half size if agree==7": lambda a: np.where(a == 7, 0.5, 1.0),
}
print(f"  {'scheme':24} {'total $k':>9} {'ann Sharpe':>10} {'maxDD $k':>9} | {'21-23 Sh':>8} {'24-26 Sh':>8} | yrs better")
base_y = None
for name, f in schemes.items():
    book = (P * f(AG)).sum(0)
    tot, sh, dd = stats(book)
    s1 = stats(book[yr <= 2023])[1]; s2 = stats(book[yr > 2023])[1]
    by = np.array([book[yr == y].sum() for y in sorted(set(yr))])
    base_y = by if base_y is None else base_y
    print(f"  {name:24} {tot/1e3:9.0f} {sh:10.2f} {dd/1e3:9.0f} | {s1:8.2f} {s2:8.2f} | {int((by > base_y).sum())}/{len(by)}")

# ---- the all-8 stretches ----
u = (AG == 7).any(0); t = 0; eps = []
while t < n:
    if not u[t]:
        t += 1; continue
    j = t
    while j + 1 < n and u[j + 1]:
        j += 1
    eps.append((dates[t], dates[j], j - t + 1, "Long" if H[:, t].max() > 0 else "Short", P[:, t:j + 1].sum())); t = j + 1
print(f"\nG. All-8 stretches")
for e in eps:
    print(f"  {e[0]} to {e[1]} {e[2]:3d}d {e[3]:5} book ${e[4]:>12,.0f}")
x = np.array([e[4] for e in eps])
print(f"  {len(eps)} stretches, {np.mean(x > 0):.0%} profitable, total ${x.sum():,.0f}, median ${np.median(x):,.0f}, "
      f"top-3 share {np.sort(x)[-3:].sum() / x.sum():.0%}")
