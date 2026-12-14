"""Christmas F&O figures on ALL available years (minimum 4) instead of only 2022-2025.

Non-Nifty stocks: side + window re-selected on the project 8x8 grid (best win rate, then average return), using a window
only if it covers all of the stock's history (at most one year missing). Nifty 50 names keep the Nifty 50 playbook's
side and window. Entry = close of T-n, exit = close of T+m (Adj Close), T = 25-Dec, before costs.
Total P&L = sum of yearly returns applied to ONE lot at the latest price (old adjusted prices would distort rupees).
model rank = 95% Wilson lower bound of the win rate, so short histories do not outrank long ones.
Additive: writes dashboard_data/christmas_2026_fo_allyears.json (+ docs copy) only.
"""
import glob, json, os, shutil, warnings
import numpy as np, pandas as pd
warnings.filterwarnings('ignore')

YEARS = list(range(2000, 2026)); MIN_YEARS = 4
load = lambda p: json.load(open(p, encoding='utf-8'))
px = {os.path.basename(f)[:-4]: pd.read_csv(f, usecols=['Date', 'Adj Close', 'Volume'], parse_dates=['Date'])
      .dropna().drop_duplicates('Date').set_index('Date').sort_index() for f in glob.glob('Stock_Data_213/daily_ohlc/*.csv')}
vol = pd.DataFrame({k: d.Volume for k, d in px.items()})
cnt = vol.notna().sum(axis=1)
CAL = vol.index[(cnt >= 5) & ((vol > 0).sum(axis=1) / cnt >= 0.30)]

uni = {s['symbol']: s for s in load('dashboard_data/fo_stocks_211.json')}
old = {s['symbol']: s for s in [h for h in load('dashboard_data/holidays_dataset.json') if h['id'] == 'christmas'][0]['top_stocks']}
nifty = {s['symbol']: s for s in [h for h in load('dashboard_data/event_dashboard_data.json')['holidays']
                                  if h['id'] == 'christmas_2026'][0]['stocks']}


def cube(sym):
    """LONG return % for every year x lead x hold."""
    d = px[sym]
    days = CAL[(CAL >= d.index.min()) & (CAL <= d.index.max())]
    a = d['Adj Close'].reindex(days).ffill().values
    C = np.full((len(YEARS), 8, 8), np.nan)
    for yi, y in enumerate(YEARS):
        t = pd.Timestamp(y, 12, 25)
        pre, post = days.searchsorted(t, 'left') - 1, days.searchsorted(t, 'right')
        if pre < 0 or post >= len(days) or (t - days[pre]).days > 7 or (days[post] - t).days > 7:
            continue
        for i in range(8):
            for j in range(8):
                e, x = pre - i, post + j
                if e < 0 or x >= len(days) or (days[x] - days[e]).days > 40:
                    continue
                seg = a[e:x + 1]
                if np.abs(np.diff(seg) / seg[:-1]).max() > 0.35:
                    continue
                C[yi, i, j] = (a[x] / a[e] - 1) * 100
    return C


def select(C):
    n = (~np.isnan(C)).sum(0)
    need = max(MIN_YEARS, int(n.max()) - 1)
    ok = n >= need
    if not ok.any():
        return None
    wl, ws, avg = (C > 0).sum(0) / n, (C < 0).sum(0) / n, np.nanmean(C, 0)
    sl, ss = np.where(ok, wl + 1e-6 * avg, -1), np.where(ok, ws - 1e-6 * avg, -1)
    if abs(np.where(ok, wl, -1).max() - np.where(ok, ws, -1).max()) < 1e-9:
        return 'TIE'                                # long and short equally good: no real direction
    s, side = (sl, 'LONG') if sl.max() >= ss.max() else (ss, 'SHORT')
    i, j = np.unravel_index(s.argmax(), s.shape)
    return side, int(i), int(j)


def wilson(w, n, z=1.96):
    p = w / n
    return (p + z * z / (2 * n) - z * np.sqrt(p * (1 - p) / n + z * z / (4 * n * n))) / (1 + z * z / n)


out = {}
for sym in sorted(set(uni) | set(old)):
    lot = (uni.get(sym) or old[sym])['lot_size']
    C = cube(sym) if sym in px else None
    have = 0 if C is None else int((~np.isnan(C)).sum(0).max())
    n50 = nifty.get(sym)
    pick = None
    if C is not None and have >= MIN_YEARS:
        pick = (n50['direction'], n50['lead'] - 1, n50['hold'] - 1) if n50 else select(C)
    if pick is None or pick == 'TIE':
        out[sym] = dict(call=False, lot_size=lot, years=have, tie=pick == 'TIE')
        continue
    side, i, j = pick
    sg = 1 if side == 'LONG' else -1
    r = sg * C[:, i, j]
    r = r[~np.isnan(r)]
    oos = []                                    # walk-forward: choose on earlier years, test on the next one
    for yi in range(MIN_YEARS, len(YEARS)):
        p = select(C[:yi]) if not np.isnan(C[yi]).all() else None
        if p and p != 'TIE':
            v = (1 if p[0] == 'LONG' else -1) * C[yi, p[1], p[2]]
            if not np.isnan(v):
                oos.append(v)
    wins = int((r > 0).sum())
    last = float(px[sym]['Adj Close'].iloc[-1])
    out[sym] = dict(call=True, side=side, window=f'T-{i + 1} to T+{j + 1}', lot_size=lot, years=len(r), wins=wins,
                    win_rate=round(wins / len(r) * 100, 1), avg_ret_pct=round(float(r.mean()), 2),
                    total_pnl=round(float(r.sum()) / 100 * last * lot, 2), score=round(float(wilson(wins, len(r))), 4),
                    wf_trades=len(oos), wf_win_rate=round(float(np.mean(np.array(oos) > 0)) * 100, 1) if oos else None)

calls = [k for k in out if out[k]['call']]
for i, k in enumerate(sorted(calls, key=lambda k: (-out[k]['score'], -out[k]['avg_ret_pct'], k)), 1):
    out[k]['rank'] = i
OUT = 'dashboard_data/christmas_2026_fo_allyears.json'
json.dump(dict(min_years=MIN_YEARS, years=[YEARS[0], YEARS[-1]], stocks=out), open(OUT, 'w', encoding='utf-8'), separators=(',', ':'))
shutil.copy(OUT, 'docs/' + OUT)
print('stocks', len(out), '| with a call', len(calls), '| no call', len(out) - len(calls))
