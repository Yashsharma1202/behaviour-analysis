"""Rebuild the 4-year Christmas F&O figures with the entry exactly on the labelled T-n trading day and current lot sizes.

Why: in dashboard_data/holidays_dataset.json the Christmas trade log enters one trading day before the T-n label
and uses lot 500 for most stocks. Side and window are NOT re-selected. Nifty 50 names use the Nifty 50 playbook's
side and window, matching what the dashboard shows.
Additive: writes dashboard_data/christmas_2026_fo_rebuilt.json (+ docs copy) only.
Entry = close of T-n, exit = close of T+m (Adj Close), T = 25-Dec, P&L per 1 lot, before costs.
"""
import glob, json, os, shutil
import numpy as np, pandas as pd

YEARS = [2022, 2023, 2024, 2025]
load = lambda p: json.load(open(p, encoding='utf-8'))
px = {os.path.basename(f)[:-4]: pd.read_csv(f, usecols=['Date', 'Adj Close', 'Volume'], parse_dates=['Date'])
      .dropna().drop_duplicates('Date').set_index('Date').sort_index() for f in glob.glob('Stock_Data_213/daily_ohlc/*.csv')}
vol = pd.DataFrame({k: d.Volume for k, d in px.items()})
cnt = vol.notna().sum(axis=1)
CAL = vol.index[(cnt >= 5) & ((vol > 0).sum(axis=1) / cnt >= 0.30)]   # real market days only

table = [h for h in load('dashboard_data/holidays_dataset.json') if h['id'] == 'christmas'][0]['top_stocks']
nifty = {s['symbol']: s for s in [h for h in load('dashboard_data/event_dashboard_data.json')['holidays']
                                  if h['id'] == 'christmas_2026'][0]['stocks']}
lots = {s['symbol']: s['lot_size'] for s in load('dashboard_data/fo_stocks_211.json')}


def trade(sym, year, lead, hold):
    d = px[sym]
    days = CAL[(CAL >= d.index.min()) & (CAL <= d.index.max())]
    xmas = pd.Timestamp(year, 12, 25)
    e, x = days.searchsorted(xmas, 'left') - lead, days.searchsorted(xmas, 'right') + hold - 1
    if e < 0 or x >= len(days) or (xmas - days[e]).days > 25 or (days[x] - xmas).days > 25:
        return None
    seg = d['Adj Close'].reindex(days[e:x + 1]).ffill().bfill()
    if seg.isna().any() or seg.pct_change().abs().max() > 0.35:   # no prices in window, or split / bad-tick guard
        return None
    return days[e], days[x], float(seg.iloc[0]), float(seg.iloc[-1])


out = {}
for s in table:
    sym = s['symbol']
    n = nifty.get(sym)
    side = n['direction'] if n else s['direction']
    lead, hold = (n['lead'], n['hold']) if n else (s['entry_lead_days'], s['exit_hold_days'])
    lot = lots.get(sym) or s['lot_size']          # names no longer in the current F&O list keep their old lot
    sg = 1 if side == 'LONG' else -1
    trades = []
    for y in YEARS:
        t = trade(sym, y, lead, hold) if sym in px else None
        if t:
            en, ex, a, b = t
            trades.append(dict(year=y, entry_date=str(en.date()), exit_date=str(ex.date()), entry_price=round(a, 2),
                               exit_price=round(b, 2), ret_pct=round(sg * (b / a - 1) * 100, 2), pnl=round(sg * (b - a) * lot, 2)))
    wins = sum(t['pnl'] > 0 for t in trades)
    out[sym] = dict(side=side, window=f'T-{lead} to T+{hold}', lot_size=lot, years=len(trades), wins=wins,
                    win_rate=round(wins / len(trades) * 100, 1) if trades else None,
                    total_4y_pnl=round(sum(t['pnl'] for t in trades), 2) if trades else None,
                    avg_ret_pct=round(float(np.mean([t['ret_pct'] for t in trades])), 2) if trades else None, trades=trades)

# rank: full 4-year history first, then win rate, then average return
for i, k in enumerate(sorted(out, key=lambda k: (out[k]['years'] != 4, -(out[k]['win_rate'] or 0), -(out[k]['avg_ret_pct'] or -999), k)), 1):
    out[k]['rank'] = i

OUT = 'dashboard_data/christmas_2026_fo_rebuilt.json'
json.dump(dict(note='Entry = close of T-n (as labelled), exit = close of T+m, current lot sizes, before costs.',
               years=YEARS, stocks=out), open(OUT, 'w', encoding='utf-8'), indent=1)
shutil.copy(OUT, 'docs/' + OUT)
full = [v for v in out.values() if v['years'] == 4]
print('stocks', len(out), '| 4 full years', len(full), '| fewer', len(out) - len(full))
print('win-rate spread (full history):', pd.Series([v['win_rate'] for v in full]).value_counts().sort_index().to_dict())
