import os, sys, csv
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
from matplotlib.patches import Patch
from model import *
from decomp import pit, lat
HERE = os.path.dirname(os.path.abspath(__file__)); OUT = HERE + '/charts/'
BLUE, ORANGE, AQUA, GREY = '#257de0', '#f47230', '#00b894', '#9a9a9a'
TXT, TXT2, GRID = '#191919', '#666666', '#e6e6e6'
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 10, 'axes.edgecolor': GRID, 'axes.labelcolor': TXT2, 'xtick.color': TXT2, 'ytick.color': TXT2, 'axes.spines.top': False, 'axes.spines.right': False, 'axes.grid': True, 'grid.color': GRID, 'grid.linewidth': 0.6, 'axes.axisbelow': True})
SRC = 'Source: Bloomberg BEST consensus via Sai\'s Nifty.xlsx (16 Dec 2026), NSE (Nifty close and P/E, 8 Dec 2026). History = index members at each March end; FY27E-29E = today\'s members.'
def title(fig, t, s):
    fig.text(0.01, 0.975, t, fontsize=13, weight='bold', color=TXT, va='top')
    fig.text(0.01, 0.925, s, fontsize=9.5, color=TXT2, va='top')
    fig.text(0.01, 0.012, SRC, fontsize=7, color=TXT2)
P = pit('Nifty50'); Lt = lat('Nifty50')
yrs = ['FY24', 'FY25', 'FY26', 'FY27E', 'FY28E', 'FY29E']
src = [P['FY24'], P['FY25'], P['FY26'], Lt['FY27E'], Lt['FY28E'], Lt['FY29E']]

# Chart 1: where Nifty profit growth comes from
fig, ax = plt.subplots(figsize=(10, 6)); fig.subplots_adjust(top=0.76, bottom=0.12, left=0.08, right=0.98)
parts = [('Financials', BLUE), ('Commodities', ORANGE), ('Core', AQUA)]
for i, d in enumerate(src):
    pos = neg = 0; est = i >= 3
    for k, c in parts:
        v = d[k] * 100
        b = pos if v >= 0 else neg
        ax.bar(i, v, 0.55, bottom=b, color=c, alpha=0.55 if est else 1, edgecolor='white', linewidth=1.5, hatch='//' if est else None)
        if abs(v) >= 2.0: ax.text(i, b + v / 2, f'{v:.1f}', ha='center', va='center', fontsize=8.5, color='white' if not est else TXT)
        if v >= 0: pos += v
        else: neg += v
    t = d['PAT'] * 100
    ax.plot(i, t, 'o', color=TXT, ms=7, zorder=5); ax.text(i + 0.32, t, f'{t:.1f}%', va='center', fontsize=10, weight='bold', color=TXT)
ax.axhline(0, color=TXT2, lw=0.8); ax.axvline(2.5, color=GREY, lw=1, ls='--')
ax.text(1, 29.5, 'Actual (index members at each March end)', ha='center', color=TXT2, fontsize=9); ax.text(4, 29.5, 'Consensus (today\'s members)', ha='center', color=TXT2, fontsize=9)
ax.set_xticks(range(6)); ax.set_xticklabels(yrs); ax.set_ylabel('Contribution to Nifty PAT growth, pp'); ax.set_ylim(-4, 33)
ax.legend(handles=[Patch(color=c, label=k) for k, c in parts] + [plt.Line2D([], [], marker='o', color=TXT, ls='', label='Total PAT growth')], loc='lower left', frameon=False, ncol=4, bbox_to_anchor=(0, 1.0))
title(fig, 'Chart 1. Consensus FY27 profit growth of 21% leans on commodities, after two years of ~5%',
      'Each bar splits Nifty PAT growth into what financials, commodities (energy, OMCs, metals) and the core (everything else) added, in pp.\nFY27E: commodities add 7.7pp, more than in any of the last three years (5.0, -0.3, 2.4). Hatched = consensus estimates.')
fig.savefig(OUT + 'chart1-where-profit-growth-comes-from.png', dpi=200); plt.close()

# Chart 2: chain-linked core EBITDA margin
lvl = [cons['core_ebitda27'] and None]
m23 = None
nxr = L['Nifty50']['next']['rows']
m23 = s(nxr, 1, 0, 'Core') / s(nxr, 0, 0, 'Core')
chain = [m23 * 100]
for d in src: chain.append(chain[-1] + d['MarginChg_bps'] / 100)
xs = ['FY23'] + yrs
fig, ax = plt.subplots(figsize=(10, 6)); fig.subplots_adjust(top=0.78, bottom=0.12, left=0.08, right=0.97)
ax.plot(range(4), chain[:4], color=BLUE, lw=2.5, marker='o', ms=7)
ax.plot(range(3, 7), chain[3:], color=BLUE, lw=2.5, ls='--', marker='o', ms=7, mfc='white')
for i, v in enumerate(chain): ax.text(i, v + 0.12, f'{v:.1f}%', ha='center', fontsize=9, color=TXT)
for i, d in enumerate(src):
    b = d['MarginChg_bps']; ax.text(i + 1, chain[i + 1] - 0.3, f'{b:+.0f}bps', ha='center', fontsize=8.5, color=TXT2)
for n, c in (('Bear', ORANGE), ('Base', GREY)):
    r = run(n); v = chain[4] + (r['m28'] - m27) * 100
    ax.plot(5, v, 'D', color=c, ms=8, zorder=5); ax.text(5.15, v, f'{n}: {v:.1f}%', va='center', fontsize=9, color=TXT)
ax.text(5, chain[5] + 0.45, 'Bull = consensus', ha='center', fontsize=9, color=TXT)
ax.set_xticks(range(7)); ax.set_xticklabels(xs); ax.set_ylabel('Core EBITDA margin, %, chain-linked'); ax.set_ylim(19.5, 24)
title(fig, 'Chart 2. Consensus FY28 needs a 74bps rise in the core margin, more than any of the last three years',
      'Core = Nifty ex financials and commodities. Each year\'s change is on the same companies; the line chains them from the FY23 level.\nThe best of the last three years was +71bps (FY24). The margin then fell 95bps in FY26 and consensus has it falling another 81bps in FY27.')
fig.savefig(OUT + 'chart2-core-margin-needs-to-turn.png', dpi=200); plt.close()

# Chart 3: today's list flatters history
fig, ax = plt.subplots(figsize=(10, 5.8)); fig.subplots_adjust(top=0.78, bottom=0.12, left=0.08, right=0.98)
idxs = [('Nifty50', 'Nifty 50', BLUE), ('NSE100', 'NSE100', ORANGE), ('NSE200', 'NSE200', AQUA)]
for j, (k, lab, c) in enumerate(idxs):
    p, l = pit(k), lat(k)
    for i, y in enumerate(['FY24', 'FY25', 'FY26']):
        g = (l[y]['PAT'] - p[y]['PAT']) * 100
        ax.bar(i + (j - 1) * 0.26, g, 0.24, color=c, label=lab if i == 0 else None, edgecolor='white', linewidth=1.5)
        ax.text(i + (j - 1) * 0.26, g + (0.12 if g >= 0 else -0.12), f'{g:+.1f}', ha='center', va='bottom' if g >= 0 else 'top', fontsize=8.5)
ax.axhline(0, color=TXT2, lw=0.8); ax.set_xticks(range(3)); ax.set_xticklabels(['FY24', 'FY25', 'FY26']); ax.set_ylabel('PAT growth on today\'s list minus\ngrowth the index actually had, pp')
ax.legend(frameon=False, loc='upper right'); ax.set_ylim(-1.5, 3.6)
title(fig, 'Chart 3. Today\'s index list flatters past NSE100 profit growth by up to 2.8pp',
      'Bars = PAT growth on today\'s members minus PAT growth on the members at each March end. For Nifty 50 the gap stays under 1pp.\nWhy it matters: consensus FY27-29E can only be built on today\'s members, so compare it with history built the same way, or accept this gap.')
fig.savefig(OUT + 'chart3-todays-list-flatters-history.png', dpi=200); plt.close()

# Chart 4: P/E history with scenario multiples
fig, ax = plt.subplots(figsize=(10, 5.8)); fig.subplots_adjust(top=0.78, bottom=0.12, left=0.08, right=0.9)
ys = sorted(PE_HIST); ax.plot(ys, [PE_HIST[y] for y in ys], color=BLUE, lw=2.5, marker='o', ms=6)
for y in ys: ax.text(y, PE_HIST[y] + 0.35, f'{PE_HIST[y]:.1f}', ha='center', fontsize=8.5)
ax.hlines(PE_PRE, 2016, 2019, color=GREY, ls='--', lw=1.5); ax.text(2017.1, PE_PRE - 0.75, f'2016-19 average {PE_PRE:.1f}x', fontsize=8.5, color=TXT2)
ax.hlines(PE_POST, 2020, 2025, color=GREY, ls='--', lw=1.5); ax.text(2021.5, PE_POST - 0.6, f'2020-25 average {PE_POST:.1f}x', fontsize=8.5, color=TXT2)
for n, c in (('Bear', ORANGE), ('Base', GREY), ('Bull', AQUA)):
    pe = run(n)['pe']; ax.plot(2027, pe, 'D', color=c, ms=9); ax.text(2027.2, pe, f'{n} {pe:.1f}x', va='center', fontsize=9)
ax.set_xticks(ys + [2027]); ax.set_xticklabels([f'Dec-{str(y)[2:]}' for y in ys] + ['Dec-27']); ax.set_ylabel('P/E on next fiscal year\'s profit, x'); ax.set_ylim(13, 25)
title(fig, 'Chart 4. Each case uses a multiple the market has already averaged for years',
      'NSE200 P/E each December on the following fiscal year\'s consensus profit (Dec-26 is on FY27). Nifty today is 19.2x on our FY27E EPS.\nBear = 2016-19 average, base = today, bull = 2020-25 average.')
fig.savefig(OUT + 'chart4-pe-history-and-cases.png', dpi=200); plt.close()

# Chart 5: Nifty path and Dec-27 cases
rows = list(csv.reader(open(HERE + '/../../tests/test-07-equity-risk-premium/raw/nifty_monthend_pe_nse.csv')))[1:]
rows = [r for r in rows if r[0] >= '2022-01']
xi = list(range(len(rows))); lv = [float(r[2]) for r in rows]
fig, ax = plt.subplots(figsize=(10, 6)); fig.subplots_adjust(top=0.78, bottom=0.12, left=0.09, right=0.8)
ax.plot(xi, lv, color=BLUE, lw=2)
x0 = xi[-1]; x1 = x0 + 12
for n, c in (('Bull', AQUA), ('Base', GREY), ('Bear', ORANGE)):
    r = run(n); ax.plot([x0, x1], [NIFTY_NOW, r['target']], color=c, lw=1.8, ls='--'); ax.plot(x1, r['target'], 'o', color=c, ms=9)
    ax.text(x1 + 1, r['target'], f"{n}  {round(r['target'],-2):,.0f}  ({r['upside']*100:+.0f}%)\nEPS {r['eps28']:,.0f} × {r['pe']:.1f}x", va='center', fontsize=9, color=TXT)
ax.plot(x0, NIFTY_NOW, 'o', color=BLUE, ms=7); ax.text(x0 - 1, NIFTY_NOW + 900, f'{NIFTY_NOW:,.0f}\n(8 Dec 2026)', ha='right', fontsize=8.5)
tk = [i for i, r in enumerate(rows) if r[0].endswith('-01')] + [x1]
ax.set_xticks(tk); ax.set_xticklabels([rows[i][0][:4] if i < len(rows) else 'Dec-27' for i in tk]); ax.set_ylabel('Nifty 50'); ax.set_xlim(0, x1 + 1)
ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f'{v:,.0f}'))
title(fig, 'Chart 5. Dec-2027 Nifty: bear 24,700, base 28,800, bull 32,400',
      'Target = FY28E Nifty EPS × P/E. Bear: FY28 core margin falls 88bps, FY27 commodity profit adds only its 3-year average, P/E 17.0x.\nBase: core margin flat in FY28, P/E unchanged at 19.2x. Bull: consensus in full, P/E 21.3x. Month-end closes, NSE.')
fig.savefig(OUT + 'chart5-nifty-dec27-cases.png', dpi=200); plt.close()
print('charts done')
