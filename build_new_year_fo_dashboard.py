"""New Year (1-Jan-2027) F&O tab data: every F&O stock, windows from New_Year_FO_All_Stocks_Data_8x8_min12.json (>=12 valid years, 8x8 grid),
in-sample win rate + walk-forward win rate, real Nifty 50 flag and current lot size from dashboard_data/fo_stocks_211.json.
Additive: writes dashboard_data/newyear_2027_fo_allfo.json and .js (file:// fallback)."""
import json, os
import numpy as np
ROOT = os.path.dirname(os.path.abspath(__file__)); D = os.path.join(ROOT, 'dashboard_data')
SRC = next(p for p in (os.path.join(ROOT, 'New_Year_FO_All_Stocks_Data_8x8_min12.json'), 'D:/behaviour analysis/New_Year_FO_All_Stocks_Data_8x8_min12.json') if os.path.exists(p))
_j = json.load(open(SRC, encoding='utf-8')); src = _j['stocks']
import datetime as _dt
SESS = {x['offset']: _dt.date.fromisoformat(x['date']) for x in _j['event_2026']['sessions']}
def fmt(d): return d.strftime('%d-%b-%Y') + ' (' + d.strftime('%A') + ')'
uni = json.load(open(os.path.join(D, 'fo_stocks_211.json'), encoding='utf-8'))
# --- last-4-year P&L for the stocks of the New Year entry list, on THAT list's own window (close of T-n -> close of T+m) ---
import re, numpy as np, pandas as pd
PLAY = {x['symbol']: x for x in next(h for h in json.load(open(os.path.join(D, 'event_dashboard_data.json'), encoding='utf-8'))['holidays'] if h['id'] == 'newyear_2027')['stocks']}
_pq = next(p for p in (os.path.join(ROOT, 'Stock_Data_213/all_stocks_daily_ohlc.parquet'), 'D:/behaviour analysis/Stock_Data_213/all_stocks_daily_ohlc.parquet') if os.path.exists(p))
px = pd.read_parquet(_pq, columns=['Symbol', 'Date', 'Adj Close', 'Close', 'Volume']).dropna().sort_values(['Symbol', 'Date'])
_a = px.groupby('Date').agg(n=('Symbol', 'size'), pos=('Volume', lambda v: (v > 0).sum()))
CAL = _a.index[(_a.n >= 5) & (_a.pos / _a.n >= 0.30)].values.astype('datetime64[D]')
def play_pnl(sym, lead, hold, lot, sign=1):
    g = px[px.Symbol == sym].drop_duplicates('Date').set_index('Date'); g.index = g.index.values.astype('datetime64[D]'); g = g[g.index.isin(CAL)]
    cal = CAL[(CAL >= g.index.min()) & (CAL <= g.index.max())]; g = g.reindex(cal).ffill(); adj = g['Adj Close'].values.astype(float); raw = g['Close'].values.astype(float)
    tot = 0.0
    for y in (2023, 2024, 2025, 2026):
        T = np.datetime64(f'{y}-01-01', 'D'); iT = int(np.searchsorted(cal, T, 'left'))        # T = first market day on/after 1-Jan
        e, x = iT - lead, iT + hold
        if e < 0 or x >= len(cal) or cal[iT] - T > np.timedelta64(7, 'D'): continue
        tot += sign * (adj[x] / adj[e] - 1) * raw[e] * lot
    return round(tot)
# --- selection / walk-forward on the 8x8 grid, same rule as build_new_year_json_min12.py; a lead-8 entry (21-Dec-2026, already passed) is moved to lead 6 (23-Dec-2026), same exit day ---
YEARS = list(range(2001, 2027)); MIN_YEARS = 12; SHIFT_FROM, SHIFT_TO = (8, 7), 6   # entries on 21-Dec (lead 8) and 22-Dec (lead 7) move to 23-Dec (lead 6); only the four Top 50 stocks that enter today keep 22-Dec
def grid(sym):
    yrs = (src.get(sym) or {}).get('years') or {}
    R = np.full((len(YEARS), 8, 8), np.nan)
    for yi, y in enumerate(YEARS):
        g = (yrs.get(str(y)) or {}).get('long_return_pct_grid')
        if g: R[yi] = np.array([[np.nan if v is None else v for v in row] for row in g], dtype=float)
    return R
def select(C):
    valid = ~np.isnan(C); n = valid.sum(0)
    with np.errstate(all='ignore'):
        wl = ((C > 0) & valid).sum(0) / n; wsh = ((C < 0) & valid).sum(0) / n; avg = np.nanmean(C, 0)
    sl = np.where(n >= MIN_YEARS, wl + 1e-6 * avg, -1); ss = np.where(n >= MIN_YEARS, wsh - 1e-6 * avg, -1)
    if max(np.nanmax(sl), np.nanmax(ss)) < 0: return None
    li, hi = np.unravel_index(np.nanargmax(sl), sl.shape); lw = wl[li, hi]
    lj, hj = np.unravel_index(np.nanargmax(ss), ss.shape); sw = wsh[lj, hj]
    if abs(lw - sw) < 1e-9: return ('TIE', int(li), int(hi))
    return ('LONG', int(li), int(hi)) if lw > sw else ('SHORT', int(lj), int(hj))
def shifted(li): return SHIFT_TO - 1 if li + 1 in SHIFT_FROM else li
def figures(R):
    sel = select(R)
    if sel is None or sel[0] == 'TIE': return sel and ('TIE',), None
    side, li, hi = sel; moved = (li + 1 in SHIFT_FROM); li = shifted(li); sg = 1 if side == 'LONG' else -1
    v = sg * R[:, li, hi]; v = v[~np.isnan(v)]
    oos = []
    for yi in range(len(YEARS)):
        if np.isnan(R[yi]).all() or yi < MIN_YEARS: continue
        p = select(R[:yi])
        if p is None or p[0] == 'TIE': continue
        l2 = shifted(p[1]) if moved else p[1]; r = (1 if p[0] == 'LONG' else -1) * R[yi, l2, p[2]]
        if not np.isnan(r): oos.append(float(r))
    return (side, li + 1, hi + 1), dict(win=float(np.mean(v > 0) * 100), avg=float(np.mean(v)), n=int(len(v)),
                                         wf=(float(np.mean(np.array(oos) > 0) * 100) if oos else None), wfn=len(oos))
rows = []
for u in uni:
    sym = u['symbol']; r = {'symbol': sym, 'name': u.get('name'), 'is_nifty50': 'YES' if str(u.get('is_nifty50')).upper() == 'YES' else 'NO', 'lot_size': u.get('lot_size')}
    sp = (src.get(sym) or {}).get('selected_position')
    if not sp: r.update(call=False, tie=False)
    elif sp['side'] == 'TIE': r.update(call=False, tie=True)
    else:
        sel, f = figures(grid(sym)); side, lead, hold = sel
        # the recomputation must reproduce the earlier build for every stock whose window is not moved
        if sp['lead'] not in SHIFT_FROM:
            assert (side, lead, hold) == (sp['side'], sp['lead'], sp['hold']), (sym, sel, sp['window'])
            assert abs(f['win'] - sp['win_rate_pct']) < 0.01 and (sp['wf_win_rate_pct'] is None or abs(f['wf'] - sp['wf_win_rate_pct']) < 0.06), (sym, f, sp['win_rate_pct'], sp['wf_win_rate_pct'])
            tr = sorted(sp['yearly_trades'], key=lambda t: t['year'])[-4:]
            pnl = sum(t['signed_return_pct'] / 100 * t['entry_raw_close'] * (u.get('lot_size') or 0) for t in tr)
        else:
            pnl = play_pnl(sym, lead, hold, u.get('lot_size') or 0, 1 if side == 'LONG' else -1)
        r.update(call=True, tie=False, side=side, window='T-%d to T+%d' % (lead, hold), lead=lead, hold=hold, win_rate=round(f['win'], 2),
                 avg_ret=round(f['avg'], 3), years=f['n'], wf_win_rate=None if f['wf'] is None else round(f['wf'], 1), wf_trades=f['wfn'], total_pnl=round(pnl),
                 entry_date=fmt(SESS['T-%d' % lead]), exit_date=fmt(SESS['T+%d' % hold]), moved_entry=(sp['lead'] in SHIFT_FROM))
    pl = PLAY.get(sym)
    if pl: r['pb_pnl'] = play_pnl(sym, pl['lead'], pl['hold'], pl['lot'])
    rows.append(r)
ok = sorted([r for r in rows if r['call']], key=lambda r: (-r['win_rate'], -r['avg_ret']))
for i, r in enumerate(ok, 1): r['rank'] = i
out = {'event': 'newyear_2027', 'note': 'In-sample win rate (window chosen on the same years) plus walk-forward (out-of-sample) win rate. >=12 valid years, project 8x8 grid.', 'stocks': rows}
js = json.dumps(out, ensure_ascii=False, separators=(',', ':'))
open(os.path.join(D, 'newyear_2027_fo_allfo.json'), 'w', encoding='utf-8').write(js)
open(os.path.join(D, 'newyear_2027_fo_allfo.js'), 'w', encoding='utf-8').write('window.NY_FO_JS = ' + js + ';\n')
print(len(rows), 'stocks;', len(ok), 'with a call;', sum(1 for r in rows if r['tie']), 'ties;', sum(1 for r in rows if r['is_nifty50'] == 'YES'), 'Nifty 50')
