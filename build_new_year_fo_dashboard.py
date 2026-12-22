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
    rows.append(r)
ok = sorted([r for r in rows if r['call']], key=lambda r: (-r['win_rate'], -r['avg_ret']))
for i, r in enumerate(ok, 1): r['rank'] = i
out = {'event': 'newyear_2027', 'note': 'In-sample win rate (window chosen on the same years) plus walk-forward (out-of-sample) win rate. >=12 valid years, project 8x8 grid.', 'stocks': rows}
js = json.dumps(out, ensure_ascii=False, separators=(',', ':'))
open(os.path.join(D, 'newyear_2027_fo_allfo.json'), 'w', encoding='utf-8').write(js)
open(os.path.join(D, 'newyear_2027_fo_allfo.js'), 'w', encoding='utf-8').write('window.NY_FO_JS = ' + js + ';\n')
print(len(rows), 'stocks;', len(ok), 'with a call;', sum(1 for r in rows if r['tie']), 'ties;', sum(1 for r in rows if r['is_nifty50'] == 'YES'), 'Nifty 50')
