# Why does "all 8 months agree" pay while "7 agree, 8th flat" does not?
# Usage: python agreement_why8.py <workbook.xlsx>
# Result 11/30/2026: the flat 8th month had usually just exited (stop or profit-take, ~2-3 days earlier) and the other
# 7 then earned ~$0/contract; all-8 PnL is highest on day 1 of a stretch and when the weakest month's z is deepest.
# Run on a copy of the Sandbox if it is open in Excel. Positions are the ones that earned each day's PnL
# (sign of Total Position V on the previous row, while BS==1 or BT!=0); agreement is known before the day's PnL.
import datetime as dt
import sys
from pathlib import Path
from collections import Counter

import numpy as np
import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from multi_month import MONTHS  # noqa: E402

EXPIRY = {"January": 1, "March": 3, "May": 5, "July": 7, "August": 8, "September": 9, "October": 10, "December": 12}
K = 84
wb = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
dates = None
Z, V, BS, BT, BQ, REG, ROWS = ({} for _ in range(7))
for m in MONTHS:
    rows = [r for r in wb[f"Position Model - {m}"].iter_rows(min_row=2, values_only=True)
            if isinstance(r[0], dt.datetime) and r[0].year > 2015]
    d = [r[0].date() for r in rows]
    dates = dates or d
    assert d == dates
    ROWS[m] = rows
    Z[m] = np.array([num(r[11]) for r in rows]); V[m] = np.array([num(r[21]) for r in rows])
    BS[m] = np.array([num(r[70]) for r in rows]); BT[m] = np.array([num(r[71]) for r in rows])
    BQ[m] = np.array([num(r[68]) for r in rows]); REG[m] = [r[106] for r in rows]
n = len(dates); yr = np.array([x.year for x in dates])
prev = lambda a: np.concatenate([[0.0], a[:-1]])
H, S, P, Zp, Vp, BQp = [], [], [], [], [], []
for m in MONTHS:
    vp = prev(V[m]); earn = (BS[m] == 1) | (BT[m] != 0)
    H.append(np.where(earn, np.sign(vp), 0.0)); S.append(np.where(earn, np.abs(vp), 0.0)); P.append(BT[m])
    Zp.append(prev(Z[m])); Vp.append(vp); BQp.append(prev(BQ[m]))
H, S, P, Zp, Vp, BQp = map(np.array, (H, S, P, Zp, Vp, BQp))
PK = np.divide(P, S * K, out=np.zeros_like(P), where=S > 0)

# sign convention: does the model go against z (mean reversion)?
on = Vp != 0
print(f"sign(position) == -sign(z) on {np.mean(np.sign(Vp[on]) == -np.sign(Zp[on])):.0%} of held month-days  "
      f"(|z| when held: median {np.median(abs(Zp[on])):.2f})")

def roll_dates(e):
    rm = (e - 2) % 12 + 1; out = []
    for y in range(yr[0] - 1, yr[-1] + 2):
        nxt = [i for i, x in enumerate(dates) if x >= dt.date(y, rm, 15)]
        out.append(nxt[0] if nxt else -10**6)
    return sorted(set(out))
since_roll = np.array([[i - max([r for r in roll_dates(EXPIRY[m]) if r <= i] or [-10**6]) for i in range(n)] for m in MONTHS])

non = (H != 0).sum(0); nl = (H > 0).sum(0); ns = (H < 0).sum(0)
grp = np.sign(nl - ns)
uni8 = (non == 8) & ((nl == 8) | (ns == 8))
seven = (non == 7) & ((nl == 7) | (ns == 7))
print(f"\nall-8 days {uni8.sum()}, 7-agree-8th-flat days {seven.sum()}")

def grp_pk(mask_days):
    x = np.where(H[:, mask_days] != 0, PK[:, mask_days], np.nan)
    return np.nanmean(x), np.nanmean(x, 0)

# ---- 1. why is the 8th month flat? ----
cat = []
for t in np.flatnonzero(seven):
    f = int(np.flatnonzero(H[:, t] == 0)[0]); g = grp[t]
    zf = Zp[f, t] * -g                         # >0 means its z points the same way as the group's trade
    if Vp[f, t] != 0 or BQp[f, t] == 1:
        c = "exit latched (stop/PT)"
    elif zf >= 1.75:
        c = "z past 1.75 but flat"
    elif zf >= 1.0:
        c = "z 1.0-1.75 same side"
    elif zf > 0:
        c = "z 0-1.0 same side"
    else:
        c = "z opposite side"
    cat.append((t, f, c, since_roll[f, t], zf))
print("\n1. 7-agree days: why the 8th month was flat (state at the prior close)")
print(f"  {'reason':24} {'days':>5} {'7 months $/k/day':>17} {'%up':>5}  flat-month just rolled (<21d)")
for c in ["exit latched (stop/PT)", "z past 1.75 but flat", "z 1.0-1.75 same side", "z 0-1.0 same side", "z opposite side"]:
    ts = [x for x in cat if x[2] == c]
    if not ts: continue
    mask = np.zeros(n, bool); mask[[x[0] for x in ts]] = True
    mu, per = grp_pk(mask)
    print(f"  {c:24} {len(ts):5d} {mu:17.0f} {np.mean(per > 0):5.0%}  {np.mean([x[3] < 21 for x in ts]):.0%}")
print("  flat month:", dict(Counter(MONTHS[x[1]] for x in cat).most_common()))
jr = np.zeros(n, bool); jr[[x[0] for x in cat if x[3] < 21]] = True
nj = np.zeros(n, bool); nj[[x[0] for x in cat if x[3] >= 21]] = True
print(f"  flat month rolled <21d ago: {jr.sum()} days, 7 months {grp_pk(jr)[0]:.0f}/k;  otherwise: {nj.sum()} days, {grp_pk(nj)[0]:.0f}/k")

# ---- 2. curve-wide z: weakest month's z in the trade direction ----
print("\n2. All days with 7+ months agreeing: weakest month's |z| in the trade direction (prior close)")
dd = np.flatnonzero(seven | uni8)
zmin = np.array([(Zp[:, t] * -grp[t]).min() for t in dd])
for lo, hi in ((-9, 0), (0, 1.0), (1.0, 1.75), (1.75, 2.25), (2.25, 99)):
    i = (zmin >= lo) & (zmin < hi)
    if i.sum() < 3: continue
    mask = np.zeros(n, bool); mask[dd[i]] = True
    mu, per = grp_pk(mask)
    print(f"  weakest z {lo:5.2f} to {hi:5.2f}: days {i.sum():4d} (all-8 {uni8[dd[i]].sum():3d})  $/k/day {mu:6.0f}  %up {np.mean(per > 0):4.0%}")

# ---- 3. is it just position size? per-contract by own size, unanimous vs not ----
print("\n3. $/contract/day by the month's own size: all-8 days vs other days")
for s in (0.25, 0.5, 0.75, 1.0):
    a = (abs(S - s) < 1e-9) & uni8[None, :]; b = (abs(S - s) < 1e-9) & ~uni8[None, :]
    if a.sum() + b.sum() == 0: continue
    print(f"  size {s:4}: all-8 {PK[a].mean() if a.any() else np.nan:6.0f} (n{a.sum():4d})   other {PK[b].mean() if b.any() else np.nan:6.0f} (n{b.sum():5d})")

# ---- 4. days into the unanimous stretch ----
print("\n4. All-8 stretches: $/contract/day by day number within the stretch")
k = np.zeros(n, int)
for t in range(n):
    k[t] = (k[t - 1] + 1 if t and uni8[t - 1] else 1) if uni8[t] else 0
for j, lb in ((1, "day 1"), (2, "day 2"), (3, "day 3+")):
    mask = (k == j) if j < 3 else (k >= 3)
    mu, per = grp_pk(mask)
    print(f"  {lb:6} days {mask.sum():3d}  $/k/day {mu:6.0f}  %up {np.mean(per > 0):4.0%}")
# and the day AFTER a stretch ends
after = np.zeros(n, bool); after[1:] = uni8[:-1] & ~uni8[1:]
print(f"  day after it ends: days {after.sum():3d}  $/k/day {grp_pk(after)[0]:6.0f}  (months on: {np.bincount(non[after], minlength=9)[1:]})")

# ---- 5. regime label ----
print("\n5. Regime label (December sheet) on all-8 vs 7-agree days")
dec = MONTHS.index("December")
reg_prev = [None] + REG["December"][:-1]
for lb, mask in (("all-8", uni8), ("7-agree", seven)):
    print(f"  {lb:8}", dict(Counter(reg_prev[t] for t in np.flatnonzero(mask)).most_common()))

# ---- 6. latched exits: stop or profit-take? ----
EXT = {m: [r[67] for r in rows_] for m, rows_ in ROWS.items()}   # BP Exit Triggered Today
EN = {m: [r[143] for r in rows_] for m, rows_ in ROWS.items()}   # EN Exit Was Profit-Take
print("\n6. 7-agree days where the 8th month's exit was latched: was that exit a stop or a profit-take?")
out = {"profit-take": [], "stop": [], "?": []}
for t, f, c, sr, zf in cat:
    if not c.startswith("exit"): continue
    m = MONTHS[f]; j = t - 1
    while j >= 0 and not (isinstance(EXT[m][j], (int, float)) and EXT[m][j] == 1): j -= 1
    v = EN[m][j] if j >= 0 else None
    k = "profit-take" if v in (1, True, "TRUE", "Yes") else "stop" if v in (0, False, "FALSE", "No") else "?"
    out[k].append((t, t - j))
for k, v in out.items():
    if not v: continue
    mask = np.zeros(n, bool); mask[[x[0] for x in v]] = True
    mu, per = grp_pk(mask)
    print(f"  {k:12} days {len(v):3d}  other 7 months $/k/day {mu:6.0f}  %up {np.mean(per>0):4.0%}  days since that exit: median {np.median([x[1] for x in v]):.0f}")
