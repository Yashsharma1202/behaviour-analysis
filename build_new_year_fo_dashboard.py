"""New Year (1-Jan-2027) F&O tab data - EVERY F&O stock, on all available history (minimum 4 years), same convention as build_christmas_fo_allyears.py.

Per stock: side + window re-selected on the project 8x8 grid (best win rate, then average return), a window is used only if it covers all of the
stock's history (at most one year missing); a LONG/SHORT tie = no call; fewer than 4 years = no call. Entry = close of T-n, exit = close of T+m (Adj Close),
T = first market day on/after 1-Jan. Walk-forward: choose on the earlier years only, test on the next one. Rank = 95% Wilson lower bound of the win rate.
Entries on 21-Dec (lead 8) and 22-Dec (lead 7) move to 23-Dec (lead 6, same exit day) and their figures are recomputed on that window; only the four
Top 50 stocks that enter today (OIL, MUTHOOTFIN, INDHOTEL, CGPOWER) keep 22-Dec - the dashboard applies the Top 50 list's own figures to its 50 stocks.
Grid source: New_Year_FO_All_Stocks_Data_8x8_min12.json (it holds the full year-by-year grid for every stock). Additive: writes
dashboard_data/newyear_2027_fo_allfo.json and .js (file:// fallback).
"""
import json, os, datetime as _dt
import numpy as np, pandas as pd
ROOT = os.path.dirname(os.path.abspath(__file__)); D = os.path.join(ROOT, 'dashboard_data')
SRC = next(p for p in (os.path.join(ROOT, 'New_Year_FO_All_Stocks_Data_8x8_min12.json'), 'D:/behaviour analysis/New_Year_FO_All_Stocks_Data_8x8_min12.json') if os.path.exists(p))
_j = json.load(open(SRC, encoding='utf-8')); src = _j['stocks']
SESS = {x['offset']: _dt.date.fromisoformat(x['date']) for x in _j['event_2026']['sessions']}
def fmt(d): return d.strftime('%d-%b-%Y') + ' (' + d.strftime('%A') + ')'
uni = json.load(open(os.path.join(D, 'fo_stocks_211.json'), encoding='utf-8'))
PLAY = {x['symbol']: x for x in next(h for h in json.load(open(os.path.join(D, 'event_dashboard_data.json'), encoding='utf-8'))['holidays'] if h['id'] == 'newyear_2027')['stocks']}

YEARS = list(range(2001, 2027)); MIN_YEARS = 4; SHIFT_FROM, SHIFT_TO = (8, 7), 6
_pq = next(p for p in (os.path.join(ROOT, 'Stock_Data_213/all_stocks_daily_ohlc.parquet'), 'D:/behaviour analysis/Stock_Data_213/all_stocks_daily_ohlc.parquet') if os.path.exists(p))
px = pd.read_parquet(_pq, columns=['Symbol', 'Date', 'Adj Close', 'Close', 'Volume']).dropna().sort_values(['Symbol', 'Date'])
_a = px.groupby('Date').agg(n=('Symbol', 'size'), pos=('Volume', lambda v: (v > 0).sum()))
CAL = _a.index[(_a.n >= 5) & (_a.pos / _a.n >= 0.30)].values.astype('datetime64[D]')

def grid(sym):
    yrs = (src.get(sym) or {}).get('years') or {}
    R = np.full((len(YEARS), 8, 8), np.nan)
    for yi, y in enumerate(YEARS):
        g = (yrs.get(str(y)) or {}).get('long_return_pct_grid')
        if g: R[yi] = np.array([[np.nan if v is None else v for v in row] for row in g], dtype=float)
    return R
def select(C):
    n = (~np.isnan(C)).sum(0)
    if n.max() < MIN_YEARS: return None
    need = max(MIN_YEARS, int(n.max()) - 1); ok = n >= need
    with np.errstate(all='ignore'):
        wl, ws, avg = (C > 0).sum(0) / n, (C < 0).sum(0) / n, np.nanmean(C, 0)
    sl, ss = np.where(ok, wl + 1e-6 * avg, -1), np.where(ok, ws - 1e-6 * avg, -1)
    if abs(np.where(ok, wl, -1).max() - np.where(ok, ws, -1).max()) < 1e-9: return 'TIE'
    s, side = (sl, 'LONG') if sl.max() >= ss.max() else (ss, 'SHORT')
    i, j = np.unravel_index(s.argmax(), s.shape)
    return side, int(i), int(j)
def shifted(li): return SHIFT_TO - 1 if li + 1 in SHIFT_FROM else li
def wilson(w, n, z=1.96):
    p = w / n; return (p + z * z / (2 * n) - z * np.sqrt(p * (1 - p) / n + z * z / (4 * n * n))) / (1 + z * z / n)
def figures(R):
    pick = select(R)
    if pick is None: return None, None
    if pick == 'TIE': return 'TIE', None
    side, li, hi = pick; moved = (li + 1 in SHIFT_FROM); li = shifted(li); sg = 1 if side == 'LONG' else -1
    r = sg * R[:, li, hi]; r = r[~np.isnan(r)]
    oos = []
    for yi in range(MIN_YEARS, len(YEARS)):
        if np.isnan(R[yi]).all(): continue
        p = select(R[:yi])
        if p is None or p == 'TIE': continue
        l2 = shifted(p[1]) if moved else p[1]; v = (1 if p[0] == 'LONG' else -1) * R[yi, l2, p[2]]
        if not np.isnan(v): oos.append(float(v))
    return (side, li + 1, hi + 1), dict(wins=int((r > 0).sum()), n=int(len(r)), avg=float(r.mean()), moved=moved,
                                         wf=(float(np.mean(np.array(oos) > 0) * 100) if oos else None), wfn=len(oos))
def pnl4(sym, lead, hold, lot, sign):
    """last four New Year events (Jan 2023-2026), one lot: sum of adj returns x raw entry close"""
    g = px[px.Symbol == sym].drop_duplicates('Date').set_index('Date'); g.index = g.index.values.astype('datetime64[D]'); g = g[g.index.isin(CAL)]
    cal = CAL[(CAL >= g.index.min()) & (CAL <= g.index.max())]; g = g.reindex(cal).ffill(); adj = g['Adj Close'].values.astype(float); raw = g['Close'].values.astype(float)
    tot = 0.0
    for y in (2023, 2024, 2025, 2026):
        T = np.datetime64(f'{y}-01-01', 'D'); iT = int(np.searchsorted(cal, T, 'left')); e, x = iT - lead, iT + hold
        if e < 0 or x >= len(cal) or cal[iT] - T > np.timedelta64(7, 'D'): continue
        tot += sign * (adj[x] / adj[e] - 1) * raw[e] * lot
    return round(tot)

rows = []
for u in uni:
    sym = u['symbol']; lot = u.get('lot_size') or 0
    r = {'symbol': sym, 'name': u.get('name'), 'is_nifty50': 'YES' if str(u.get('is_nifty50')).upper() == 'YES' else 'NO', 'lot_size': u.get('lot_size')}
    sel, f = figures(grid(sym)) if sym in src else (None, None)
    if sel is None: r.update(call=False, tie=False)
    elif sel == 'TIE': r.update(call=False, tie=True)
    else:
        side, lead, hold = sel
        r.update(call=True, tie=False, side=side, window='T-%d to T+%d' % (lead, hold), lead=lead, hold=hold, win_rate=round(f['wins'] / f['n'] * 100, 2),
                 avg_ret=round(f['avg'], 3), years=f['n'], wins=f['wins'], score=round(float(wilson(f['wins'], f['n'])), 4),
                 wf_win_rate=None if f['wf'] is None else round(f['wf'], 1), wf_trades=f['wfn'], total_pnl=pnl4(sym, lead, hold, lot, 1 if side == 'LONG' else -1),
                 entry_date=fmt(SESS['T-%d' % lead]), exit_date=fmt(SESS['T+%d' % hold]), moved_entry=f['moved'])
    pl = PLAY.get(sym)
    if pl: r['pb_pnl'] = pnl4(sym, pl['lead'], pl['hold'], pl['lot'], 1)
    rows.append(r)
ok = sorted([r for r in rows if r['call']], key=lambda r: (-r['score'], -r['avg_ret'], r['symbol']))
for i, r in enumerate(ok, 1): r['rank'] = i
out = {'event': 'newyear_2027', 'min_years': MIN_YEARS, 'note': 'All available history (min 4 years). Win rate is in-sample; walk-forward chooses the window on earlier years only and tests it on the next year.', 'stocks': rows}
js = json.dumps(out, ensure_ascii=False, separators=(',', ':'))
open(os.path.join(D, 'newyear_2027_fo_allfo.json'), 'w', encoding='utf-8').write(js)
open(os.path.join(D, 'newyear_2027_fo_allfo.js'), 'w', encoding='utf-8').write('window.NY_FO_JS = ' + js + ';\n')
nn = [r for r in rows if r['is_nifty50'] == 'YES']
print(len(rows), 'stocks;', len(ok), 'with a call;', sum(1 for r in rows if r['tie']), 'ties;', sum(1 for r in rows if not r['call'] and not r['tie']), 'no data;',
      'Nifty 50 with a call:', sum(r['call'] for r in nn), 'of', len(nn))
