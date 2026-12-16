"""Nifty Dec-2027 bear/base/bull model. Shared by workbook and chart builders."""
import os, sys, csv
DATA = os.path.abspath(os.path.join(os.path.dirname(__file__), '../../data/index-constituents'))
sys.path.insert(0, DATA)
from raw.transcribed_latest_constituents import L, YEARS
from raw.transcribed_historical_constituents import D, GRP, SUB

NIFTY_NOW, PE_TTM, NOW_DATE = 25935.35, 21.13, '8 Dec 2026'   # NSE, tests/test-07 raw
TTM_EPS = NIFTY_NOW / PE_TTM
# NSE200 Dec P/E on next fiscal year profit (Sai's SectorWts, sections/sector-weights/raw)
PE_HIST = {}
with open(os.path.join(os.path.dirname(__file__), '../sector-weights/raw/nse200_sector_fwd_pe_dec16-26.csv')) as f:
    r = list(csv.reader(f)); hdr = r[0]
    for row in r:
        if row[0] == 'Total': PE_HIST = {int('20' + h[3:]): float(v) for h, v in zip(hdr[1:], row[1:])}
PE_PRE = sum(PE_HIST[y] for y in (2016, 2017, 2018, 2019)) / 4
PE_POST = sum(PE_HIST[y] for y in range(2020, 2026)) / 6

nx = L['Nifty50']['next']['rows']; pv = L['Nifty50']['prev']['rows']
def s(src, m, y, sel=None): return sum((r[m * 7 + y] or 0) for r, g in zip(src, GRP) if sel is None or g == sel)
Y27, Y28 = 4, 5
cons = dict(
    pat26_next=s(nx, 2, 3), pat27=s(pv, 2, Y27), pat28=s(pv, 2, Y28),
    comm26=s(nx, 2, 3, 'Commodities'), comm27=s(pv, 2, Y27, 'Commodities'), comm27n=s(nx, 2, Y27, 'Commodities'), comm28=s(pv, 2, Y28, 'Commodities'),
    core_rev27=s(nx, 0, Y27, 'Core'), core_ebitda27=s(nx, 1, Y27, 'Core'), core_rev28=s(pv, 0, Y28, 'Core'), core_ebitda28=s(pv, 1, Y28, 'Core'), core_pat28=s(pv, 2, Y28, 'Core'),
    pat27_next=s(nx, 2, Y27))
m27 = cons['core_ebitda27'] / cons['core_rev27']; m28c = cons['core_ebitda28'] / cons['core_rev28']
pat_to_ebitda28 = cons['core_pat28'] / cons['core_ebitda28']
# Point-in-time Nifty commodities contribution FY24-26 (pp of prior-year PAT)
def pit_comm(idx='Nifty50'):
    rows = D[idx]['rows']; out = []
    for p in range(3):
        base = sum((r[12 + p * 2] or 0) for r in rows)
        out.append(sum(((r[13 + p * 2] or 0) - (r[12 + p * 2] or 0)) for r, g in zip(rows, GRP) if g == 'Commodities') / base)
    return out
COMM_HIST_AVG = sum(pit_comm()) / 3

SCEN = {
 'Bear': dict(margin_bps=-88, comm27='history', pe=PE_PRE,
              why='FY28 core margin falls again (average of FY26 -95bps and FY27E -81bps); FY27 commodity profit adds only its FY24-26 average; P/E back to 2016-19 average'),
 'Base': dict(margin_bps=0, comm27='consensus', pe=None,
              why='FY27 as consensus; FY28 core margin flat instead of +74bps; P/E stays where it is today'),
 'Bull': dict(margin_bps=None, comm27='consensus', pe=PE_POST,
              why='Consensus delivered in full (core margin +74bps in FY28); P/E back to 2020-25 average'),
}
def run(name):
    sc = SCEN[name]
    pat27 = cons['pat27']
    if sc['comm27'] == 'history':
        cut = (cons['comm27'] - cons['comm26']) - COMM_HIST_AVG * cons['pat26_next']
        pat27 -= cut
    else: cut = 0
    g27 = pat27 / cons['pat26_next'] - 1
    m28 = m28c if sc['margin_bps'] is None else m27 + sc['margin_bps'] / 1e4
    core_pat28 = cons['core_rev28'] * m28 * pat_to_ebitda28
    pat28 = cons['pat28'] - (cons['core_pat28'] - core_pat28) - cut
    g28 = pat28 / pat27 - 1
    eps27 = TTM_EPS * (1 + g27) ** 0.5
    eps28 = eps27 * (1 + g28)
    pe = sc['pe'] if sc['pe'] else NIFTY_NOW / (TTM_EPS * (1 + cons['pat27'] / cons['pat26_next'] - 1) ** 0.5)
    tgt = eps28 * pe
    return dict(g27=g27, g28=g28, m28=m28, eps27=eps27, eps28=eps28, pe=pe, target=tgt, upside=tgt / NIFTY_NOW - 1, cut27=cut, core_pat28=core_pat28)
if __name__ == '__main__':
    print('TTM EPS', TTM_EPS, 'm27', m27, 'm28c', m28c, 'PE pre/post/now', PE_PRE, PE_POST, PE_HIST[2026], 'comm hist', pit_comm())
    for n in SCEN: print(n, {k: round(v, 4) for k, v in run(n).items()})
    print('implied PE on cons FY28 EPS', NIFTY_NOW / run('Bull')['eps28'])
