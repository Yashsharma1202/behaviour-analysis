"""RBI MPC 04-Dec-2026 - position-taking windows PDF (all 218 F&O stocks). Reads RBI_Dec2026_AllFO_218_Positions.json; writes the PDF only."""
import json, datetime as dt
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
TODAY = dt.date(2026, 11, 30)
S = json.load(open('RBI_Dec2026_AllFO_218_Positions.json'))['stocks']
fmt = lambda s: dt.date.fromisoformat(s).strftime('%d-%b (%a)')
S.sort(key=lambda s: (s['entry_date'], s['top50_rank'] or 999, -s['backtest']['win_rate_pct']))
ss = getSampleStyleSheet(); small = ParagraphStyle('s', parent=ss['Normal'], fontSize=8, leading=10)
doc = SimpleDocTemplate('RBI_Dec2026_Position_Taking_Windows.pdf', pagesize=landscape(A4), leftMargin=24, rightMargin=24, topMargin=26, bottomMargin=26,
                        title='RBI MPC 04-Dec-2026 - Position Taking Windows')
el = [Paragraph('RBI MPC 04-Dec-2026 &mdash; Position-Taking Windows (all 218 F&amp;O stocks)', ss['Title']),
      Paragraph('Grid: buy/sell at the <b>close of T-N</b>, exit at the <b>close of T+M</b> (T = 04-Dec-2026, N and M = 1..8). Sorted by entry date, then Top-50 rank. '
                '<b>Win%</b> and <b>Avg%</b> are in-sample (window picked with hindsight); <b>OOS win%</b> is walk-forward (window chosen from earlier events only, n = trades). '
                '<b>L</b> = low sample (&lt;30 RBI events, recent listing). Margin is an indicative 20% of notional, not SPAN. Entries before 30-Nov-2026 have already passed. Not a recommendation.', small), Spacer(1, 6)]
head = ['#', 'Stock', 'Side', 'Window', 'Entry (close)', 'Exit (close)', 'Win %', 'Events', 'Avg %', 'OOS win % (n)', 'Lot', 'Margin Rs', 'Top50', 'N50', 'BN']
rows = [head]; styles = []
for i, s in enumerate(S, 1):
    b = s['backtest']; oos = f"{b['oos_win_rate_pct']:.0f} ({b['oos_trades']})" if b['oos_trades'] else '–'
    rows.append([i, s['symbol'] + (' L' if b['low_sample'] else ''), s['side'], s['window'], fmt(s['entry_date']), fmt(s['exit_date']), f"{b['win_rate_pct']:.1f}", b['events'],
                 f"{b['avg_return_pct']:+.2f}", oos, int(s['lot']) if s['lot'] else '–', f"{int(s['margin_20pct']):,}" if s['margin_20pct'] else '–',
                 f"#{s['top50_rank']}" if s['top50_rank'] else '', 'Y' if s['universe']['nifty50'] else '', 'Y' if s['universe']['banknifty'] else ''])
    r = i
    styles.append(('TEXTCOLOR', (2, r), (2, r), colors.HexColor('#0a7a3d') if s['side'] == 'LONG' else colors.HexColor('#b3261e')))
    if dt.date.fromisoformat(s['entry_date']) < TODAY: styles.append(('TEXTCOLOR', (4, r), (4, r), colors.grey))
    if s['top50_rank']: styles.append(('BACKGROUND', (0, r), (-1, r), colors.HexColor('#efe9fb')))
t = Table(rows, repeatRows=1, colWidths=[22, 78, 36, 58, 70, 70, 36, 38, 38, 62, 42, 56, 34, 26, 24])
t.setStyle(TableStyle([('FONTSIZE', (0, 0), (-1, -1), 7.2), ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F3864')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('FONTNAME', (2, 1), (2, -1), 'Helvetica-Bold'), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#c8cdd6')),
    ('ALIGN', (6, 0), (-1, -1), 'CENTER'), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5)] + styles))
el += [t]
# summary page
el += [PageBreak(), Paragraph('Summary by entry date', ss['Heading2'])]
from collections import OrderedDict
g = OrderedDict()
for s in S: g.setdefault(s['entry_date'], []).append(s)
sm = [['Entry date', 'Stocks', 'LONG', 'SHORT', 'Status']]
for d, L in g.items():
    sm.append([fmt(d), len(L), sum(x['side'] == 'LONG' for x in L), sum(x['side'] == 'SHORT' for x in L), 'PASSED' if dt.date.fromisoformat(d) < TODAY else ('TODAY' if dt.date.fromisoformat(d) == TODAY else 'UPCOMING')])
t2 = Table(sm, colWidths=[110, 60, 60, 60, 80]); t2.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F3864')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white), ('GRID', (0, 0), (-1, -1), 0.25, colors.grey), ('FONTSIZE', (0, 0), (-1, -1), 8), ('ALIGN', (1, 0), (-1, -1), 'CENTER')]))
el += [t2, Spacer(1, 8), Paragraph(f'{len(S)} stocks: {sum(s["side"]=="LONG" for s in S)} LONG / {sum(s["side"]=="SHORT" for s in S)} SHORT. Exit dates fall between 07-Dec and 16-Dec-2026.', small)]
def foot(c, d): c.setFont('Helvetica', 7); c.drawRightString(landscape(A4)[0] - 24, 14, f'RBI MPC 04-Dec-2026 position-taking windows  |  page {d.page}')
doc.build(el, onFirstPage=foot, onLaterPages=foot)
print('ok', len(S))
