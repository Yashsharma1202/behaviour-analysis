"""New Year (1-Jan-2027) F&O tab data: every F&O stock, windows from New_Year_FO_All_Stocks_Data_8x8_min12.json (>=12 valid years, 8x8 grid),
in-sample win rate + walk-forward win rate, real Nifty 50 flag and current lot size from dashboard_data/fo_stocks_211.json.
Additive: writes dashboard_data/newyear_2027_fo_allfo.json and .js (file:// fallback)."""
import json, os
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
def play_pnl(sym, lead, hold, lot):
    g = px[px.Symbol == sym].drop_duplicates('Date').set_index('Date'); g.index = g.index.values.astype('datetime64[D]'); g = g[g.index.isin(CAL)]
    cal = CAL[(CAL >= g.index.min()) & (CAL <= g.index.max())]; g = g.reindex(cal).ffill(); adj = g['Adj Close'].values.astype(float); raw = g['Close'].values.astype(float)
    tot = 0.0
    for y in (2023, 2024, 2025, 2026):
        T = np.datetime64(f'{y}-01-01', 'D'); iT = int(np.searchsorted(cal, T, 'left'))        # T = first market day on/after 1-Jan
        e, x = iT - lead, iT + hold
        if e < 0 or x >= len(cal) or cal[iT] - T > np.timedelta64(7, 'D'): continue
        tot += (adj[x] / adj[e] - 1) * raw[e] * lot
    return round(tot)
rows = []
for u in uni:
    sym = u['symbol']; r = {'symbol': sym, 'name': u.get('name'), 'is_nifty50': 'YES' if str(u.get('is_nifty50')).upper() == 'YES' else 'NO', 'lot_size': u.get('lot_size')}
    sp = (src.get(sym) or {}).get('selected_position')
    if not sp: r.update(call=False, tie=False)
    elif sp['side'] == 'TIE': r.update(call=False, tie=True)
    else:
        tr = sorted(sp['yearly_trades'], key=lambda t: t['year'])[-4:]
        pnl = sum(t['signed_return_pct'] / 100 * t['entry_raw_close'] * (u.get('lot_size') or 0) for t in tr)
        r.update(call=True, tie=False, side=sp['side'], window=sp['window'], lead=sp['lead'], hold=sp['hold'], win_rate=sp['win_rate_pct'],
                 avg_ret=sp['avg_signed_return_pct'], years=sp['valid_years'], wf_win_rate=sp['wf_win_rate_pct'], wf_trades=sp['wf_trades'], total_pnl=round(pnl),
                 entry_date=fmt(SESS['T-%d' % sp['lead']]), exit_date=fmt(SESS['T+%d' % sp['hold']]))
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
