import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm
from matplotlib.patches import Patch
from data import *
OUT = os.path.dirname(os.path.abspath(__file__)) + '/charts/'
BLUE, ORANGE, AQUA, GREY = '#257de0', '#f47230', '#00b894', '#9a9a9a'
TXT, TXT2, GRID = '#191919', '#666666', '#e6e6e6'
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 10, 'axes.edgecolor': GRID, 'axes.labelcolor': TXT2, 'xtick.color': TXT2, 'ytick.color': TXT2, 'axes.spines.top': False, 'axes.spines.right': False, 'axes.grid': True, 'grid.color': GRID, 'grid.linewidth': 0.6, 'axes.axisbelow': True})
SRC = 'Source: Bloomberg BEST via Sai\'s Nifty.xlsx (16 Dec 2026). FY24-26 = index members at each March end; FY27E-29E = today\'s members, consensus. Full (not free-float) profits.'
GC = {'Financials': BLUE, 'Commodities': ORANGE, 'Core': AQUA}
def title(fig, t, s):
    fig.text(0.01, 0.975, t, fontsize=13, weight='bold', color=TXT, va='top'); fig.text(0.01, 0.925, s, fontsize=9.5, color=TXT2, va='top'); fig.text(0.01, 0.012, SRC, fontsize=7, color=TXT2)

# A
a, h, f = chart_a()
fig, ax = plt.subplots(figsize=(10, 7.5)); fig.subplots_adjust(top=0.82, bottom=0.1, left=0.09, right=0.97)
ax.plot([-2, 40], [-2, 40], color=GREY, ls='--', lw=1.2); ax.text(33, 34.5, 'same share as history', color=TXT2, fontsize=8.5, rotation=0)
off = {'Banks': (-2.2, 1.3), 'OMCs': (0.6, -1.2), 'Energy': (0.6, 0.2), 'NBFC': (0.6, 0.3), 'Automobiles': (0.6, 0.35), 'Communication': (0.6, -0.5), 'Metals': (0.6, 0), 'IT': (0.6, -0.3), 'Transport & Logistics': (0.6, 0.1), 'Utilities': (0.6, -0.5), 'Industrials': (0.6, -0.1), 'Health Care': (-1.9, 0.9)}
for s, g, hv, fv, hs, fs in a:
    ax.plot(hs * 100, fs * 100, 'o', color=GC[g], ms=10, mec='white', mew=2, zorder=3)
    if s in off: ax.text(hs * 100 + off[s][0], fs * 100 + off[s][1], s, fontsize=9, color=TXT, va='center')
ax.set_xlabel(f'Share of Nifty profit increase, FY24-26 actual (total {h:,} bn)'); ax.set_ylabel(f'Share of Nifty profit increase, FY27E-29E consensus (total {f:,} bn)')
ax.set_xlim(-2, 40); ax.set_ylim(-2, 36)
ax.legend(handles=[Patch(color=c, label=k) for k, c in GC.items()], frameon=False, loc='upper left', bbox_to_anchor=(0, 1.0))
title(fig, 'Chart A. Banks + OMCs: 47% of Nifty profit gains in FY24-26, 30% in FY27-29E',
      'Each dot is a sub-sector: its share of the total profit increase in FY24-26 (across) and in FY27E-29E (up). Above the line = consensus\nexpects it to carry more than it did. Banks: 37% → 30%. OMCs: 10% → 0%. Energy: 3% → 9%. Transport: 0% → 5%. NBFC: 6% → 10%.')
fig.savefig(OUT + 'chartA-delivered-vs-expected.png', dpi=200); plt.close()

# B
b = chart_b()
fig, (ax, ax2) = plt.subplots(1, 2, figsize=(12, 6), gridspec_kw={'width_ratios': [1.5, 1]}); fig.subplots_adjust(top=0.78, bottom=0.12, left=0.07, right=0.98, wspace=0.35)
x = range(len(b))
for j, (lab, c, i0, i1) in enumerate([('Nifty 50', BLUE, 1, 2), ('Next 50 (NSE100 minus Nifty 50)', ORANGE, 3, 4)]):
    for i, r in enumerate(b):
        g = (r[i1] / r[i0] - 1) * 100
        ax.bar(i + (j - 0.5) * 0.36, g, 0.34, color=c, label=lab if i == 0 else None, alpha=0.6 if i >= 3 else 1, hatch='//' if i >= 3 else None, edgecolor='white', linewidth=1.5)
        ax.text(i + (j - 0.5) * 0.36, g + (0.8 if g >= 0 else -0.8), f'{g:.0f}', ha='center', va='bottom' if g >= 0 else 'top', fontsize=8.5)
ax.axhline(0, color=TXT2, lw=0.8); ax.axvline(2.5, color=GREY, ls='--', lw=1)
ax.set_xticks(list(x)); ax.set_xticklabels([r[0] for r in b]); ax.set_ylabel('PAT growth, %'); ax.legend(frameon=False, loc='upper right'); ax.set_ylim(-9, 44)
subs = sorted([z for z in chart_b_subs('FY27E') if abs(z[1]) >= 20], key=lambda z: z[1])
ax2.barh([s for s, v in subs], [v for s, v in subs], color=[ORANGE if v < 0 else BLUE for s, v in subs], height=0.6)
for i, (s, v) in enumerate(subs): ax2.text(v + (8 if v >= 0 else -8), i, f'{v:+.0f}', va='center', ha='left' if v >= 0 else 'right', fontsize=8.5)
ax2.axvline(0, color=TXT2, lw=0.8); ax2.set_xlabel('Next 50 PAT change in FY27E, INR bn'); ax2.set_xlim(-700, 600); ax2.set_title('Why Next 50 FY27E is only +1%', fontsize=10, color=TXT, loc='left')
title(fig, 'Chart B. Outside the top 50, FY27E profit is flat: OMC losses cancel the metals gain',
      'Next 50 = NSE100 sums minus Nifty 50 sums, same years and same method for both. Next 50 grew faster than the Nifty in FY24 and FY26 and\nshrank in FY25. Consensus has it at +1% in FY27E, then in line with the Nifty. Hatched = consensus.')
fig.savefig(OUT + 'chartB-next50-implied.png', dpi=200); plt.close()

# C
c = chart_c(); tot = {s: sum(v) for s, v in c.items()}
subs = [s for s in sorted(c, key=lambda s: -tot[s]) if any(abs(v) >= 0.05 for v in c[s])]
M = [[c[s][k] for k in range(6)] for s in subs]
cmap = LinearSegmentedColormap.from_list('d', [ORANGE, '#f2f2f2', BLUE])
fig, ax = plt.subplots(figsize=(9, 9)); fig.subplots_adjust(top=0.84, bottom=0.07, left=0.24, right=0.97)
ax.imshow(M, cmap=cmap, norm=TwoSlopeNorm(vmin=-4.5, vcenter=0, vmax=9), aspect='auto')
for i in range(len(subs)):
    for k in range(6):
        v = M[i][k]; ax.text(k, i, f'{v:.1f}', ha='center', va='center', fontsize=9, color='white' if abs(v) >= 4 else TXT)
ax.set_xticks(range(6)); ax.set_xticklabels(ALLY); ax.set_yticks(range(len(subs))); ax.set_yticklabels(subs); ax.xaxis.tick_top(); ax.grid(False)
ax.axvline(2.5, color='white', lw=4)
for sp in ax.spines.values(): sp.set_visible(False)
ax.tick_params(length=0)
title(fig, 'Chart C. Which sub-sectors drove Nifty profit growth, year by year',
      'Contribution to Nifty PAT growth, pp (sub-sector PAT change / last year\'s total PAT). Blue adds, orange subtracts.\nRows sorted by total over FY24-29E. White line splits actual (March-end members) from consensus (today\'s members).')
fig.savefig(OUT + 'chartC-growth-rotation-heatmap.png', dpi=200); plt.close()

# D
fig, ax = plt.subplots(figsize=(10, 6)); fig.subplots_adjust(top=0.78, bottom=0.12, left=0.08, right=0.98)
for j, (idx, lab, col) in enumerate([('Nifty50', 'Nifty 50', BLUE), ('NSE200', 'NSE200', AQUA)]):
    for i, r in enumerate(chart_d(idx)):
        ax.bar(i + (j - 0.5) * 0.36, r[3], 0.34, color=col, label=lab if i == 0 else None, alpha=0.6 if i >= 3 else 1, hatch='//' if i >= 3 else None, edgecolor='white', linewidth=1.5)
        ax.text(i + (j - 0.5) * 0.36, r[3] + 0.15, f'{r[3]}', ha='center', fontsize=9.5, weight='bold')
        ax.text(i + (j - 0.5) * 0.36, 0.35, f'top 3\n{r[4]*100:.0f}%', ha='center', fontsize=7.5, color='white' if i < 3 else TXT)
ax.axvline(2.5, color=GREY, ls='--', lw=1); ax.set_xticks(range(6)); ax.set_xticklabels(ALLY); ax.set_ylabel('Sub-sectors needed for 80% of profit gains'); ax.set_ylim(0, 12.5)
ax.legend(frameon=False, loc='upper left')
title(fig, 'Chart D. Consensus needs more sub-sectors to deliver its growth than history did',
      'Bar = how many sub-sectors, biggest first, make up 80% of the year\'s profit gains (sum of sub-sectors whose profit rose). Inside = top three\'s share.\nNSE200: 6 in each of FY24-26, rising to 9 and 11 in FY28E-29E. Nifty 50: 4-6 in FY24-26, then 6, 7 and 8.')
fig.savefig(OUT + 'chartD-how-narrow-growth-is.png', dpi=200); plt.close()
print('ok')
