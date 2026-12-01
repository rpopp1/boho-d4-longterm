# How often other contract months held a position opposite December, and the PnL on those days.
# Usage: python dec_opposition.py <workbook.xlsx> <out.csv>
#   (run on a copy of the Sandbox if it is open in Excel)
# Positions are the ones that earned each day's PnL: sign of Total Position (V) on the previous row,
# counted while the effective trade is active (BS) or BT is non-zero (exit days), so stops,
# profit-takes and re-entry are included. "Per contract" = PnL / (size x 84 SBO contracts).
# Result 11/30/2026 (data 1/4/2021-11/30/2026): rejected as a strategy idea -- the opposing months
# netted ~+$50k (all from 11/18-12/11/2025) and, at actual sizes, stacking them raised risk.
import csv
import datetime as dt
import sys
from pathlib import Path

import numpy as np
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from multi_month import MONTHS  # noqa: E402

SBO_PER_FULL = 84  # Max SBO Contract Size at Risk Level 1 (DK8); HO 16

wb = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
dates, held, size, pnl = None, {}, {}, {}
for m in MONTHS:
    rows = [r for r in wb[f"Position Model - {m}"].iter_rows(min_row=2, values_only=True)
            if isinstance(r[0], dt.datetime) and r[0].year > 2015]
    d = [r[0].date() for r in rows]
    dates = dates or d
    assert d == dates, m
    v = np.array([num(r[21]) for r in rows])          # V  Total Position (end of day)
    bs = np.array([num(r[70]) for r in rows])         # BS Effective Trade Active
    bt = np.array([num(r[71]) for r in rows])         # BT Effective Daily PnL
    vprev = np.concatenate([[0.0], v[:-1]])           # PnL on day r comes from the position held at r-1
    earning = (bs == 1) | (bt != 0)
    held[m] = np.where(earning, np.sign(vprev), 0.0)
    size[m] = np.where(earning, np.abs(vprev), 0.0)
    pnl[m] = bt
n = len(dates)
per_k = lambda m, i: pnl[m][i] / (size[m][i] * SBO_PER_FULL) if size[m][i] else 0.0

# ---------- Part 1: all months, how much opposing positions offset ----------
M = np.array([held[m] for m in MONTHS])
P = np.array([pnl[m] for m in MONTHS])
opp = (M.max(0) > 0) & (M.min(0) < 0)
L = np.where(M > 0, P, 0).sum(0)[opp]
S = np.where(M < 0, P, 0).sum(0)[opp]
print(f"ALL MONTHS: {opp.sum()} opposing days (held positions, PnL-aligned)")
print(f"  long-side PnL {L.sum():,.0f}  short-side PnL {S.sum():,.0f}  net {L.sum()+S.sum():,.0f}")
print(f"  days the two sides' PnL had opposite signs (one offset the other): {np.mean(np.sign(L)*np.sign(S) < 0):.0%}")
print(f"  share of gross PnL cancelled: {1 - abs(L+S).sum()/(abs(L)+abs(S)).sum():.0%}")
print(f"  correlation of long-side vs short-side daily PnL: {np.corrcoef(L, S)[0,1]:.2f}")

# ---------- Part 2: December vs each month that opposed it ----------
dec = "December"
rows_out, eps = [], []
for m in MONTHS:
    if m == dec:
        continue
    o = held[dec] * held[m] < 0
    i = 0
    while i < n:
        if not o[i]:
            i += 1
            continue
        j = i
        while j + 1 < n and o[j + 1]:
            j += 1
        idx = range(i, j + 1)
        dpnl = sum(pnl[dec][k] for k in idx); mpnl = sum(pnl[m][k] for k in idx)
        dk = sum(per_k(dec, k) for k in idx); mk = sum(per_k(m, k) for k in idx)
        eps.append(dict(month=m, start=dates[i], end=dates[j], days=j - i + 1,
                        dec_dir="Long" if held[dec][i] > 0 else "Short",
                        dec_size=sorted({size[dec][k] for k in idx}), m_size=sorted({size[m][k] for k in idx}),
                        dec_pnl=dpnl, m_pnl=mpnl, net=dpnl + mpnl, dec_k=dk, m_k=mk, net_k=dk + mk))
        for k in idx:
            rows_out.append([dates[k], m, "Long" if held[dec][k] > 0 else "Short", size[dec][k], size[m][k],
                             round(pnl[dec][k], 2), round(pnl[m][k], 2), round(pnl[dec][k] + pnl[m][k], 2),
                             round(per_k(dec, k), 2), round(per_k(m, k), 2), round(per_k(dec, k) + per_k(m, k), 2)])
        i = j + 1
eps.sort(key=lambda e: e["start"])
any_opp = np.zeros(n, bool)
for m in MONTHS:
    if m != dec:
        any_opp |= held[dec] * held[m] < 0
print(f"\nDECEMBER: held a position on {int((held[dec]!=0).sum())} days; opposed by at least one month on {any_opp.sum()} days")
print(f"{'#':>2} {'month':9} {'start':10} {'end':10} {'d':>3} {'Dec':5} {'decSz':>9} {'mSz':>11} "
      f"{'Dec $':>10} {'Other $':>10} {'Net $':>10} | {'Dec/k':>8} {'Oth/k':>8} {'Net/k':>8}")
for k, e in enumerate(eps, 1):
    print(f"{k:2d} {e['month']:9} {e['start']} {e['end']} {e['days']:3d} {e['dec_dir']:5} "
          f"{'/'.join(f'{s:g}' for s in e['dec_size']):>9} {'/'.join(f'{s:g}' for s in e['m_size']):>11} "
          f"{e['dec_pnl']:10,.0f} {e['m_pnl']:10,.0f} {e['net']:10,.0f} | {e['dec_k']:8,.0f} {e['m_k']:8,.0f} {e['net_k']:8,.0f}")
print("\nBy opposing month:")
for m in MONTHS:
    es = [e for e in eps if e["month"] == m]
    if es:
        f = lambda key: sum(e[key] for e in es)
        print(f"  {m:9} episodes {len(es):2d} days {f('days'):3d}  Dec {f('dec_pnl'):10,.0f}  other {f('m_pnl'):10,.0f}  "
              f"net {f('net'):10,.0f} | per k: Dec {f('dec_k'):7,.0f} other {f('m_k'):7,.0f} net {f('net_k'):7,.0f}")
f = lambda key: sum(e[key] for e in eps)
print(f"  {'TOTAL':9} episodes {len(eps):2d} pair-days {f('days'):3d}  Dec {f('dec_pnl'):10,.0f}  other {f('m_pnl'):10,.0f}  "
      f"net {f('net'):10,.0f} | per k: Dec {f('dec_k'):7,.0f} other {f('m_k'):7,.0f} net {f('net_k'):7,.0f}")
dd = np.array([pnl[dec][k] for k in range(n) if any_opp[k]])
print(f"  Dec's own PnL on its {any_opp.sum()} opposed days: {dd.sum():,.0f}  (Dec total all days {pnl[dec].sum():,.0f})")

with open(sys.argv[2], "w", newline="") as fh:
    w = csv.writer(fh)
    w.writerow(["Date", "Opposing month", "Dec direction", "Dec size", "Other size", "Dec $", "Other $", "Net $",
                "Dec $/contract", "Other $/contract", "Net $/contract"])
    w.writerows(sorted(rows_out))

# ---------- Part 3: does adding the opposing month cut risk? ----------
def stats(label, x):
    eq = np.cumsum(x)
    mdd = (eq - np.maximum.accumulate(np.maximum(eq, 0))).min()
    print(f"  {label:22} total {x.sum():11,.0f} mean {x.mean():8,.0f} sd {x.std():8,.0f} "
          f"mean/sd {x.mean() / x.std():.3f} worst {x.min():10,.0f} maxDD {mdd:10,.0f}")

pd_ = sorted(rows_out)                     # one row per (day, opposing month)
dk = np.array([r[8] for r in pd_]); ok = np.array([r[9] for r in pd_])
d_ = np.array([r[5] for r in pd_]); o_ = np.array([r[6] for r in pd_])
print(f"\nRISK, one opposing month at a time ({len(pd_)} pair-days)")
print(f"  1:1 per contract, corr {np.corrcoef(dk, ok)[0, 1]:+.2f}")
stats("Dec alone /contract", dk); stats("Dec + other /contract", dk + ok)
print(f"  actual sizes, corr {np.corrcoef(d_, o_)[0, 1]:+.2f}")
stats("Dec alone $", d_); stats("Dec + other $", d_ + o_)

idx = np.flatnonzero(any_opp)              # each Dec-opposed day once, all opposers summed
d = pnl[dec][idx]
o = np.array([sum(pnl[m][k] for m in MONTHS if m != dec and held[dec][k] * held[m][k] < 0) for k in idx])
osz = np.array([sum(size[m][k] for m in MONTHS if m != dec and held[dec][k] * held[m][k] < 0) for k in idx])
net = size[dec][idx] - osz
print(f"\nRISK, every opposing month at actual size ({len(idx)} Dec-opposed days), corr {np.corrcoef(d, o)[0, 1]:+.2f}")
stats("Dec alone", d); stats("Opposers", o); stats("Dec + all opposers", d + o)
print(f"  both up {np.mean((d > 0) & (o > 0)):.0%}, both down {np.mean((d < 0) & (o < 0)):.0%}")
for lo, hi, lbl in ((-9, -0.01, "opposers bigger"), (-0.01, 0.01, "net 0"), (0.01, 0.3, "net 0.25"),
                    (0.3, 0.6, "net 0.5"), (0.6, 9, "net 0.75+")):
    i = (net > lo) & (net <= hi)
    if i.sum():
        c = d[i] + o[i]
        print(f"  {lbl:16} days {i.sum():3d}  Dec mean {d[i].mean():8,.0f} sd {d[i].std():8,.0f} | "
              f"combined mean {c.mean():8,.0f} sd {c.std():8,.0f}")
