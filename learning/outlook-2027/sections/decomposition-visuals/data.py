"""Numbers behind decomposition visuals A-D. Full profits (dashboard basis), INR bn."""
import os, sys
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '../../data/index-constituents')))
from raw.transcribed_historical_constituents import D, SUB, GRP
from raw.transcribed_latest_constituents import L, YEARS
HY = ['FY24', 'FY25', 'FY26']; FY = ['FY27E', 'FY28E', 'FY29E']; ALLY = HY + FY
def deltas(idx):
    """Per sub-sector PAT change each year: history = point-in-time pair (later - earlier); forecast = Prev(t) - Next(t-1). Also base (prior-year total)."""
    rows = D[idx]['rows']; nx = L[idx]['next']['rows']; pv = L[idx]['prev']['rows']
    d = {}; base = {}
    for p, y in enumerate(HY):
        d[y] = [(r[13 + p * 2] or 0) - (r[12 + p * 2] or 0) for r in rows]
        base[y] = sum((r[12 + p * 2] or 0) for r in rows)
    for k, y in enumerate(FY):
        t = 4 + k
        d[y] = [(b[14 + t] or 0) - (a[14 + t - 1] or 0) for a, b in zip(nx, pv)]
        base[y] = sum((a[14 + t - 1] or 0) for a in nx)
    return d, base
def chart_a(idx='Nifty50'):
    d, _ = deltas(idx)
    h_tot = sum(sum(d[y]) for y in HY); f_tot = sum(sum(d[y]) for y in FY)
    out = []
    for i, s in enumerate(SUB):
        h = sum(d[y][i] for y in HY); f = sum(d[y][i] for y in FY)
        if h or f: out.append((s, GRP[i], h, f, h / h_tot, f / f_tot))
    return out, h_tot, f_tot
def chart_b():
    """Next 50 = NSE100 minus Nifty 50, same method for both."""
    out = []
    for p, y in enumerate(HY):
        a100 = sum((r[12 + p * 2] or 0) for r in D['NSE100']['rows']); b100 = sum((r[13 + p * 2] or 0) for r in D['NSE100']['rows'])
        a50 = sum((r[12 + p * 2] or 0) for r in D['Nifty50']['rows']); b50 = sum((r[13 + p * 2] or 0) for r in D['Nifty50']['rows'])
        out.append((y, a50, b50, a100 - a50, b100 - b50))
    for k, y in enumerate(FY):
        t = 4 + k
        a100 = sum((r[14 + t - 1] or 0) for r in L['NSE100']['next']['rows']); b100 = sum((r[14 + t] or 0) for r in L['NSE100']['prev']['rows'])
        a50 = sum((r[14 + t - 1] or 0) for r in L['Nifty50']['next']['rows']); b50 = sum((r[14 + t] or 0) for r in L['Nifty50']['prev']['rows'])
        out.append((y, a50, b50, a100 - a50, b100 - b50))
    return out  # year, nifty earlier, nifty later, next50 earlier, next50 later
def chart_b_subs(y):
    """Sub-sector PAT change, Next 50 = NSE100 change minus Nifty change."""
    d100, _ = deltas('NSE100'); d50, _ = deltas('Nifty50')
    return [(s, d100[y][i] - d50[y][i]) for i, s in enumerate(SUB)]
def chart_c(idx='Nifty50'):
    d, base = deltas(idx)
    return {s: [d[y][i] / base[y] * 100 for y in ALLY] for i, s in enumerate(SUB)}
def chart_d(idx):
    d, _ = deltas(idx); out = []
    for y in ALLY:
        pos = sorted([v for v in d[y] if v > 0], reverse=True); g = sum(pos)
        c = 0; n = 0
        for v in pos:
            c += v; n += 1
            if c >= 0.8 * g: break
        out.append((y, g, sum(d[y]), n, sum(pos[:3]) / g, len(pos)))
    return out  # year, gross gains, net change, n to 80%, top3 share, n sub-sectors with gains
if __name__ == '__main__':
    a, h, f = chart_a(); print('A tot', h, f)
    for r in sorted(a, key=lambda z: -z[5]): print('  %-22s hist %5.0f (%5.1f%%)  fwd %5.0f (%5.1f%%)' % (r[0], r[2], r[4] * 100, r[3], r[5] * 100))
    for r in chart_b(): print('B', r[0], 'Nifty %.1f%%' % ((r[2] / r[1] - 1) * 100), 'Next50 %.1f%%' % ((r[4] / r[3] - 1) * 100), 'next50 base', r[3])
    for idx in ('Nifty50', 'NSE200'):
        for r in chart_d(idx): print('D', idx, r[0], 'gross %.0f net %.0f n80 %d top3 %.0f%% gainers %d' % (r[1], r[2], r[3], r[4] * 100, r[5]))
    print([ (s,round(v)) for s,v in chart_b_subs('FY27E') if abs(v)>20])
