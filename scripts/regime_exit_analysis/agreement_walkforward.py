# Walk-forward check of sizing up when all 8 months agree.
# Usage: python agreement_walkforward.py <workbook.xlsx>   (needs agreement_why8.py beside it)
# Result 11/30/2026: passed. Walk-forward 2022-26 $33.5M vs $22.5M base (Sharpe 2.13 vs 1.94). Candidate rule:
# 1.5x on days 1-2 of an all-8 stretch (+$4.6M, max DD -$1.41M vs -$1.52M). Not adopted yet.
# Run on a copy of the Sandbox if it is open in Excel. Positions are the ones that earned each day's PnL
# (sign of Total Position V on the previous row, while BS==1 or BT!=0); agreement is known before the day's PnL.
import contextlib
import io
import runpy
import sys
from pathlib import Path

import numpy as np

with contextlib.redirect_stdout(io.StringIO()):
    g = runpy.run_path(str(Path(__file__).with_name("agreement_why8.py")), run_name="__main__")
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
H, S, P, Zp, grp, uni8, n, yr = (g[k] for k in ("H", "S", "P", "Zp", "grp", "uni8", "n", "yr"))
Y = sorted(set(yr))
same = (H[:, None, :] == H[None, :, :]) & (H[None, :, :] != 0)
AG = same.sum(1) - (H != 0)
day = np.zeros(n, int)
for t in range(n):
    day[t] = (day[t - 1] + 1 if t and uni8[t - 1] else 1) if uni8[t] else 0
zmin = np.array([(Zp[:, t] * -grp[t]).min() if uni8[t] else -9 for t in range(n)])

def mult_days(mask_days, x):
    return np.where(mask_days[None, :] & (H != 0), x, 1.0)

C = {"no change": np.ones_like(P)}
for x in (1.25, 1.5, 2.0):
    C[f"{x}x all 8"] = mult_days(uni8, x)
    C[f"{x}x all 8, day 1 only"] = mult_days(day == 1, x)
    C[f"{x}x all 8, days 1-2"] = mult_days((day >= 1) & (day <= 2), x)
    C[f"{x}x all 8, weakest z>=1.75"] = mult_days(uni8 & (zmin >= 1.75), x)
for k in (4, 5, 6):
    C[f"1.5x when {k+1}+ of 8 agree"] = np.where(AG >= k, 1.5, 1.0)

def sharpe(x):
    return x.mean() / x.std() * np.sqrt(252) if x.std() > 0 else 0.0
def mdd(x):
    eq = np.cumsum(x); return (eq - np.maximum.accumulate(np.maximum(eq, 0))).min()
book = {k: (P * v).sum(0) for k, v in C.items()}

print("1. Walk-forward (train = all years before the test year, pick best Sharpe)")
print(f"  {'test yr':7} {'chosen rule':32} {'train Sh':>8} {'test $k':>9} {'base $k':>9} {'diff $k':>8} {'test Sh':>7} {'base Sh':>7}")
wf, bs = [], []
for ty in Y[1:]:
    tr = yr < ty; te = yr == ty
    best = max(C, key=lambda k: sharpe(book[k][tr]))
    wf.append(book[best][te]); bs.append(book["no change"][te])
    print(f"  {ty:7} {best:32} {sharpe(book[best][tr]):8.2f} {book[best][te].sum()/1e3:9.0f} "
          f"{book['no change'][te].sum()/1e3:9.0f} {(book[best][te].sum()-book['no change'][te].sum())/1e3:8.0f} "
          f"{sharpe(book[best][te]):7.2f} {sharpe(book['no change'][te]):7.2f}")
wf, bs = np.concatenate(wf), np.concatenate(bs)
print(f"  out-of-sample 2022-26: walk-forward ${wf.sum()/1e3:,.0f}k Sharpe {sharpe(wf):.2f} maxDD ${mdd(wf)/1e3:,.0f}k"
      f"  |  base ${bs.sum()/1e3:,.0f}k Sharpe {sharpe(bs):.2f} maxDD ${mdd(bs)/1e3:,.0f}k")

print("\n2. Fixed rules, year by year (difference vs no change, $k) and full-period risk")
print(f"  {'rule':32}" + "".join(f"{y:>7}" for y in Y) + f" {'Sharpe':>7} {'maxDD$k':>8} {'worst day$k':>11} {'worst 5d$k':>10} {'1% day$k':>9} {'peak SBO':>8}")
for k in ["no change", "1.25x all 8", "1.5x all 8", "2.0x all 8", "1.5x all 8, day 1 only", "1.5x all 8, days 1-2",
          "1.5x all 8, weakest z>=1.75", "1.5x when 7+ of 8 agree", "1.5x when 6+ of 8 agree"]:
    b = book[k]; base = book["no change"]
    r5 = np.convolve(b, np.ones(5), "valid")
    sbo = (S * 84 * C[k] * (H != 0)).sum(0).max()
    print(f"  {k:32}" + "".join(f"{(b[yr == y].sum() - base[yr == y].sum())/1e3:7.0f}" for y in Y)
          + f" {sharpe(b):7.2f} {mdd(b)/1e3:8.0f} {b.min()/1e3:11.0f} {r5.min()/1e3:10.0f} {np.percentile(b, 1)/1e3:9.0f} {sbo:8.0f}")

print("\n3. Per-contract edge on all-8 days vs other held days, as known before each year")
for ty in Y[1:]:
    tr = yr < ty; te = yr == ty
    PK = g["PK"]
    f = lambda m: PK[:, m][H[:, m] != 0].mean()
    print(f"  through {ty-1}: all-8 {f(tr & uni8):5.0f}/k vs other {f(tr & ~uni8):4.0f}/k  ->  {ty}: all-8 {f(te & uni8):5.0f}/k vs other {f(te & ~uni8):4.0f}/k")
