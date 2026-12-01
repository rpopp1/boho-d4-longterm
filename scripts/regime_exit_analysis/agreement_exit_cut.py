# When one month exits (stop or profit-take), cut the other months holding the same direction?
# Usage: python agreement_exit_cut.py <workbook.xlsx>   (needs agreement_why8.py beside it)
# Result 11/30/2026: rejected. The months still on earned +$63/contract/day after a peer's exit; every variant lost
# money and helped only 2024.
# Run on a copy of the Sandbox if it is open in Excel. Positions are the ones that earned each day's PnL
# (sign of Total Position V on the previous row, while BS==1 or BT!=0); agreement is known before the day's PnL.
import contextlib
import datetime as dt
import io
import runpy
import sys
from pathlib import Path

import numpy as np
import openpyxl

with contextlib.redirect_stdout(io.StringIO()):
    g = runpy.run_path(str(Path(__file__).with_name("agreement_why8.py")), run_name="__main__")
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
MONTHS, H, P, PK, n, yr, dates = (g[k] for k in ("MONTHS", "H", "P", "PK", "n", "yr", "dates"))
wb = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
EXT, PT = [], []
for m in MONTHS:
    rows = [r for r in wb[f"Position Model - {m}"].iter_rows(min_row=2, values_only=True)
            if isinstance(r[0], dt.datetime) and r[0].year > 2015]
    EXT.append([r[67] == 1 for r in rows]); PT.append([r[143] == 1 for r in rows])
EXT, PT = np.array(EXT), np.array(PT)
ev = [(f, e) for f in range(8) for e in range(n) if EXT[f, e] and H[f, e] != 0]
print(f"{len(ev)} exits ({int(sum(PT[f, e] for f, e in ev))} profit-takes)\n")

def affected(trigger):
    """mask[m, t] = True where month m would be cut on day t."""
    A = np.zeros_like(H, bool)
    for f, e in ev:
        d = H[f, e]
        peers = [m for m in range(8) if m != f and H[m, e] == d]
        if not trigger(f, e, len(peers)):
            continue
        for m in peers:
            t = e + 1
            while t < n and H[m, t] == d:
                A[m, t] = True; t += 1
    return A

def stats(x):
    eq = np.cumsum(x); dd = (eq - np.maximum.accumulate(np.maximum(eq, 0))).min()
    return x.sum(), x.mean() / x.std() * np.sqrt(252), dd

Y = sorted(set(yr))
base = P.sum(0); bt, bsh, bdd = stats(base); by = np.array([base[yr == y].sum() for y in Y])
print(f"{'rule':38} {'cut m-days':>10} {'$/k on cut':>10} {'total $k':>9} {'Sharpe':>7} {'maxDD $k':>9} {'21-23':>6} {'24-26':>6} {'yrs+':>5}")
print(f"{'base':38} {'':10} {'':10} {bt/1e3:9.0f} {bsh:7.2f} {bdd/1e3:9.0f} {stats(base[yr<=2023])[1]:6.2f} {stats(base[yr>2023])[1]:6.2f}")
rules = {
    "any exit": lambda f, e, k: True,
    "profit-take exits only": lambda f, e, k: PT[f, e],
    "stop exits only": lambda f, e, k: not PT[f, e],
    "any exit, 4+ others same side": lambda f, e, k: k >= 4,
    "any exit, 6+ others same side": lambda f, e, k: k >= 6,
}
detail = {}
for name, trig in rules.items():
    A = affected(trig)
    detail[name] = A
    for scale in (0.0, 0.5):
        b = (P * np.where(A, scale, 1.0)).sum(0)
        tot, sh, dd = stats(b); yy = np.array([b[yr == y].sum() for y in Y])
        lbl = f"{name} -> {'close' if scale == 0 else 'half'}"
        print(f"{lbl:38} {A.sum():10d} {PK[A].mean():10.0f} {tot/1e3:9.0f} {sh:7.2f} {dd/1e3:9.0f} "
              f"{stats(b[yr<=2023])[1]:6.2f} {stats(b[yr>2023])[1]:6.2f} {int((yy > by).sum())}/{len(Y)}")

A = detail["any exit"]
print("\nPnL the cut months earned after a peer's exit, by year ($k) and per contract:")
print("  " + "  ".join(f"{y}: {P[:, yr == y][A[:, yr == y]].sum()/1e3:7.0f}k ({PK[:, yr == y][A[:, yr == y]].mean():5.0f}/k)" for y in Y))
# per-contract by days since the trigger
since = np.full(H.shape, -1)
for f, e in ev:
    d = H[f, e]
    for m in range(8):
        if m == f or H[m, e] != d: continue
        t = e + 1
        while t < n and H[m, t] == d:
            since[m, t] = t - e if since[m, t] < 0 else min(since[m, t], t - e); t += 1
print("\n$/contract/day for cut months by days since the peer's exit:")
for lo, hi in ((1, 1), (2, 3), (4, 10), (11, 999)):
    i = (since >= lo) & (since <= hi)
    print(f"  day {lo}-{hi if hi < 999 else '+'}: m-days {i.sum():4d}  $/k {PK[i].mean():6.0f}  up {np.mean(PK[i] > 0):4.0%}  $k {P[i].sum()/1e3:7.0f}")
