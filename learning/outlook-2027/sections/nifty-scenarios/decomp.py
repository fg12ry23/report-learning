import os, sys
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "../../data/index-constituents")))
from raw.transcribed_historical_constituents import D, SUB, SEC, GRP
from raw.transcribed_latest_constituents import L, YEARS
def pit(idx):
    out={}
    rows=D[idx]['rows']
    for p,yr in enumerate(["FY24","FY25","FY26"]):
        g=lambda m,i,sel=None: sum((r[m*6+p*2+i] or 0) for r,gr in zip(rows,GRP) if sel is None or gr==sel)
        out[yr]=calc(lambda m,i,sel=None: g(m,i,sel), lambda m,i: [r[m*6+p*2+i] for r in rows])
    return out
def lat(idx):
    out={}
    nx=L[idx]['next']['rows']; pv=L[idx]['prev']['rows']
    for y in range(1,7):
        def g(m,i,sel=None):
            src=nx if i==0 else pv; k=m*7+y-1+i
            return sum((r[k] or 0) for r,gr in zip(src,GRP) if sel is None or gr==sel)
        def col(m,i):
            src=nx if i==0 else pv; k=m*7+y-1+i
            return [r[k] for r in src]
        out[YEARS[y]]=calc(g,col)
    return out
def calc(g,col):
    R,E,P=0,1,2
    base=g(P,0)
    d={'PAT':g(P,1)/base-1}
    for s in ("Financials","Commodities","Core"): d[s]=(g(P,1,s)-g(P,0,s))/base
    d['CorePAT']=g(P,1,'Core')/g(P,0,'Core')-1
    d['CoreSales']=g(R,1,'Core')/g(R,0,'Core')-1
    eg=g(E,1,'Core')/g(E,0,'Core')-1
    d['Margin']=(1+eg)/(1+d['CoreSales'])-1
    d['BelowEBITDA']=(1+d['CorePAT'])/(1+eg)-1
    d['MarginChg_bps']=(g(E,1,'Core')/g(R,1,'Core')-g(E,0,'Core')/g(R,0,'Core'))*1e4
    a=col(P,0); b=col(P,1)
    d['sub']=[((y or 0)-(x or 0))/base for x,y in zip(a,b)]
    return d
