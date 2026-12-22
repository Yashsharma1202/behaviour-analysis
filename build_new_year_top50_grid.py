"""New Year (1-Jan-2027) TOP 50 on the PROJECT 8x8 GRID: entry close of T-N (N=1..8), exit close of T+M (M=1..8) - T itself is never an exit.
Same recipe as the earlier list (15 New Years 2012-2026, net of 0.10% round-trip cost, window = best t-stat of the net return, long or short, all 15 years valid,
15-yr net win rate >= 80%, ranked by t-stat), but on the grid, and only windows that can still be taken: entry 23-Dec-2026 or later (N <= 6).
The four stocks that enter today (OIL, MUTHOOTFIN, INDHOTEL, CGPOWER) are kept exactly as they were.
Walk-forward: window chosen on earlier years only (>=6 training years), tested on the next New Year; shown only with >=6 tested years.
Additive: the previous list is saved to dashboard_data/newyear_2027_top50_previous.json before dashboard_data/event_dashboard_data.json is updated."""
import json, os, re, sys, datetime as dt, collections
import numpy as np, pandas as pd, warnings
warnings.filterwarnings('ignore')
ROOT = os.path.dirname(os.path.abspath(__file__)); D = os.path.join(ROOT, 'dashboard_data')
DATA = os.path.join(D, 'event_dashboard_data.json')
KEEP = ['OIL', 'MUTHOOTFIN', 'INDHOTEL', 'CGPOWER']; COST = 0.10; MAXLEAD = 6; YEARS = list(range(2001, 2027)); TEST0 = 11   # index of 2012
src = json.load(open(next(p for p in (os.path.join(ROOT, 'New_Year_FO_All_Stocks_Data_8x8_min12.json'), 'D:/behaviour analysis/New_Year_FO_All_Stocks_Data_8x8_min12.json') if os.path.exists(p)), encoding='utf-8'))
SESS = {x['offset']: dt.date.fromisoformat(x['date']) for x in src['event_2026']['sessions']}
def fmt(d): return d.strftime('%d-%b-%Y') + ' (' + d.strftime('%A') + ')'
doc = json.load(open(DATA, encoding='utf-8')); hol = [h for h in doc['holidays'] if h['id'] == 'newyear_2027'][0]
old = {s['symbol']: s for s in hol['stocks']}
uni = {u['symbol']: u for u in json.load(open(os.path.join(D, 'fo_stocks_211.json'), encoding='utf-8'))}
sector = {}
for h in doc['holidays']:
    for s in h.get('stocks', []):
        if s.get('sector') and s['sector'] != 'Unclassified': sector.setdefault(s['symbol'], s['sector'])
lots = {}
_lot = next(p for p in (os.path.join(ROOT, 'Event_Annualized_Reports/prices/fo_mktlots_NSE_10Dec2026.csv'), 'D:/behaviour analysis/Event_Annualized_Reports/prices/fo_mktlots_NSE_10Dec2026.csv') if os.path.exists(p))
for ln in open(_lot, encoding='utf-8').read().splitlines()[1:]:
    c = [x.strip() for x in ln.split(',')]
    if len(c) > 3 and c[1] and c[2].isdigit(): lots[c[1]] = (int(c[2]), int(c[3]) if c[3].isdigit() else None)
px = pd.read_parquet(next(p for p in (os.path.join(ROOT, 'Stock_Data_213/all_stocks_daily_ohlc.parquet'), 'D:/behaviour analysis/Stock_Data_213/all_stocks_daily_ohlc.parquet') if os.path.exists(p)),
                     columns=['Symbol', 'Date', 'Open', 'Close', 'Adj Close', 'Volume']).dropna().sort_values(['Symbol', 'Date'])
_a = px.groupby('Date').agg(n=('Symbol', 'size'), pos=('Volume', lambda v: (v > 0).sum()))
CAL = _a.index[(_a.n >= 5) & (_a.pos / _a.n >= 0.30)].values.astype('datetime64[D]')
def series(sym):
    g = px[px.Symbol == sym].drop_duplicates('Date').set_index('Date'); g.index = g.index.values.astype('datetime64[D]'); g = g[g.index.isin(CAL)]
    cal = CAL[(CAL >= g.index.min()) & (CAL <= g.index.max())]; g = g.reindex(cal).ffill()
    adj = g['Adj Close'].values.astype(float); opn = g['Open'].values.astype(float) * adj / g['Close'].values.astype(float)
    return cal, adj, opn
def one(cal, adj, y, lead, exit_off, entry=None):
    """long return % entry close T-lead -> exit close T+exit_off (exit_off may be <=0 only for the kept off-grid positions); entry='open' uses the 09:20 open"""
    T = np.datetime64(f'{y}-01-01', 'D'); iT = int(np.searchsorted(cal, T, 'left'))
    if iT >= len(cal) or (cal[iT] - T).astype(int) > 7: return np.nan
    e, x = iT - lead, iT + exit_off
    if e < 0 or x >= len(cal) or x <= e or (cal[x] - cal[e]).astype(int) > 40: return np.nan
    seg = adj[e:x + 1]
    if np.max(np.abs(np.diff(seg) / seg[:-1])) > 0.35: return np.nan
    return (adj[x] / adj[e] - 1) * 100
def cube(cal, adj):
    R = np.full((len(YEARS), 8, 8), np.nan)
    for yi, y in enumerate(YEARS):
        for li in range(MAXLEAD):
            for hi in range(8): R[yi, li, hi] = one(cal, adj, y, li + 1, hi + 1)
    return R
def pick(R, minn):
    best = None
    for side, sg in (('LONG', 1), ('SHORT', -1)):
        C = sg * R - COST; n = (~np.isnan(R)).sum(0)
        with np.errstate(all='ignore'): av = np.nanmean(C, 0); sd = np.nanstd(C, 0, ddof=1); t = av / (sd / np.sqrt(n))
        sc = np.where(n >= minn, t, -1e9)
        if np.nanmax(sc) <= -1e8: continue
        li, hi = np.unravel_index(np.nanargmax(sc), sc.shape)
        if best is None or sc[li, hi] > best[0]: best = (float(sc[li, hi]), side, int(li), int(hi))
    return best
def tstat(r): return float(np.mean(r) / (np.std(r, ddof=1) / np.sqrt(len(r))))

cand = {}
for sym in sorted(uni):
    if sym not in set(px.Symbol.unique()) or sym in KEEP: continue
    cal, adj, opn = series(sym); R = cube(cal, adj); p = pick(R[TEST0:], 10)
    if p is None: continue
    t, side, li, hi = p; sg = 1 if side == 'LONG' else -1
    r = sg * R[TEST0:, li, hi] - COST; v = ~np.isnan(r)
    if v.sum() < 15 or np.mean(r[v] > 0) * 100 < 80: continue
    oos = []                                                    # walk-forward, window chosen on earlier years only
    for yi in range(TEST0, len(YEARS)):
        if np.isnan(R[yi]).all(): continue
        q = pick(R[:yi], 6)
        if q is None: continue
        z = (1 if q[1] == 'LONG' else -1) * R[yi, q[2], q[3]] - COST
        if not np.isnan(z): oos.append(float(z))
    ropen = []                                                  # same window, entering at the 09:20 open instead of the previous close
    for y in YEARS[TEST0:]:
        T = np.datetime64(f'{y}-01-01', 'D'); iT = int(np.searchsorted(cal, T, 'left')); e, x = iT - (li + 1), iT + hi + 1
        if e >= 0 and x < len(cal) and not np.isnan(opn[e]): ropen.append(sg * (adj[x] / opn[e] - 1) * 100 - COST)
    cand[sym] = dict(R=R, t=t, side=side, lead=li + 1, hold=hi + 1, r=r[v], wf=oos, ropen=np.array(ropen))
pool = sorted(cand, key=lambda s: -cand[s]['t'])
print('stocks qualifying on the 8x8 grid (all 15 yrs, win rate >= 80%, entry >= 23-Dec):', len(pool), '| taking', 50 - len(KEEP))
chosen = pool[:50 - len(KEEP)]

def build(sym):
    c = cand[sym]; u = uni[sym]; r = c['r']; lead, hold = c['lead'], c['hold']
    en, ex = SESS['T-%d' % lead], SESS['T+%d' % hold]
    lot = (lots.get(sym) or (None, None))[0 if ex <= dt.date(2026, 12, 29) else 1] or u['lot_size']
    wr = round(float(np.mean(r > 0) * 100), 1); avg = round(float(r.mean()), 2); l4 = r[-4:]
    wfn = len(c['wf']); wf = round(float(np.mean(np.array(c['wf']) > 0) * 100), 1) if wfn >= 6 else None
    wro = round(float(np.mean(c['ropen'] > 0) * 100), 1); avo = round(float(c['ropen'].mean()), 2)
    mon = ex.strftime('%b').upper()
    basis = ('New Year 1-Jan-2027: best window T-%d to T+%d on the 8x8 grid. Last 15 yrs (2012-2026), net of 0.10%% cost: win %d%% over 15 yrs, avg %+.2f%% (in-sample for this window). '
             % (lead, hold, round(wr), avg)) + (('Genuine out-of-sample (walk-forward, window chosen only from earlier years): %d%% win over %d traded yrs. ' % (round(wf), wfn)) if wf is not None else '') + \
            'Entering at the 09:20 open instead of the prior close (as the backtest does): win %d%%, avg %+.2f%%.' % (round(wro), avo)
    return dict(symbol=sym, name=u['name'], direction=c['side'], window='T-%d to T+%d' % (lead, hold), lead=lead, hold=hold, entry_date=fmt(en), exit_date=fmt(ex),
                total_years=15, hist_years=15, full_19y_wr=wr, full_19y_avg_ret=avg, last_4y_wr=round(float(np.mean(l4 > 0) * 100), 1), last_4y_avg_ret=round(float(l4.mean()), 2),
                lot=lot, margin=round(u['spot_ltp'] * lot * 0.20, 1),
                fut_action=('BUY FUTURES (LONG %d qty)' if c['side'] == 'LONG' else 'SELL FUTURES (SHORT %d qty)') % lot,
                opt_action='BUY %s %s OPTION' % (mon, 'CALL' if c['side'] == 'LONG' else 'PUT'), sector=sector.get(sym, 'Unclassified'), direction_basis=basis,
                n_years=15, conviction='STRONG', wf_oos_win_rate=wf, wf_oos_trades=wfn if wf is not None else 0, confidence_flag='OK', confidence_note='',
                wr_open_entry=wro, avg_open_entry=avo), c['t']
new = {s: build(s) for s in chosen}
# kept stocks: untouched objects; their t-stat (own window, may exit on T) is only used to place them in the order
order = []
for s in KEEP:
    o = old[s]; cal, adj, _ = series(s); off = int(o['hold']); lead = int(o['lead'])
    r = np.array([one(cal, adj, y, lead, off) for y in YEARS[TEST0:]]); r = (1 if o['direction'] == 'LONG' else -1) * r[~np.isnan(r)] - COST
    order.append((tstat(r), o))
order += [(t, o) for o, t in new.values()]
order.sort(key=lambda z: -z[0]); stocks = [o for _, o in order]
assert len(stocks) == 50 and len({s['symbol'] for s in stocks}) == 50
# book figures for the page text: equal-weight average, per New Year, of each stock's walk-forward net return
res_by_year = []
for yi, y in enumerate(YEARS[TEST0:], start=TEST0):
    rr = []
    for s in chosen:
        R = cand[s]['R']; q = pick(R[:yi], 6)
        if q is None: continue
        z = (1 if q[1] == 'LONG' else -1) * R[yi, q[2], q[3]] - COST
        if not np.isnan(z): rr.append(z)
    if len(rr) >= 5: res_by_year.append((y, float(np.mean(rr))))
pos = sum(1 for _, v in res_by_year if v > 0); mean_book = float(np.mean([v for _, v in res_by_year])); worst = min(v for _, v in res_by_year)
wro_avg = float(np.mean([s['wr_open_entry'] for s in stocks])); wrc_avg = float(np.mean([s['full_19y_wr'] for s in stocks]))
top2 = sorted(stocks, key=lambda s: -s['full_19y_avg_ret'])[:2]
longs = sum(1 for s in stocks if s['direction'] == 'LONG')
bias = ('New Year 1-Jan-2027 -- top-50 F&O stocks on the project 8x8 grid (entry T-1..T-8, exit T+1..T+8), each with all 15 New Years valid and a 15-yr net win rate of at least 80%%, per-stock best window, long/short: 50 positions (%d LONG / %d SHORT). '
        '15-yr walk-forward (equal-weight average of the stocks, window chosen only from earlier years): %+.2f%% per New Year on average, %d of %d years positive, worst year %+.2f%%. T = Fri 1-Jan-2027 (25-Dec holiday).'
        % (longs, 50 - longs, mean_book, pos, len(res_by_year), worst))
subnote = ('Walk-forward book (equal-weight, window chosen only from earlier years): %+.2f%% per New Year, %d of %d years positive. Backtest enters at the CLOSE of T-N; entering at the 09:20 open instead lowers the average win rate from %d%% to %d%% (per-stock figure in each stock\'s basis note).'
           % (mean_book, pos, len(res_by_year), round(wrc_avg), round(wro_avg)))

bak = os.path.join(D, 'newyear_2027_top50_previous.json')
if not os.path.exists(bak): json.dump(dict(note='New Year Top 50 as it was before the 8x8-grid rebuild (25 windows exited on or before T)', bias=hol['bias'], stocks=hol['stocks']), open(bak, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
hol['stocks'] = stocks; hol['bias'] = bias; hol['subnote'] = subnote; hol['stocks_count'] = 50
hol['top_pick'] = '%s (%+.2f%% avg) & %s (%+.2f%% avg)' % (top2[0]['symbol'], top2[0]['full_19y_avg_ret'], top2[1]['symbol'], top2[1]['full_19y_avg_ret'])
json.dump(doc, open(DATA, 'w', encoding='utf-8'), ensure_ascii=False, indent=2 if open(DATA, encoding='utf-8').read(400).count('\n') > 3 else None)
print('wrote', len(stocks), 'stocks | LONG', longs, '| book', round(mean_book, 2), '%/yr', pos, 'of', len(res_by_year), '| avg win rate close/open', round(wrc_avg, 1), round(wro_avg, 1))
print('kept:', KEEP, '| dropped from old list:', sorted(set(old) - {s['symbol'] for s in stocks}))
