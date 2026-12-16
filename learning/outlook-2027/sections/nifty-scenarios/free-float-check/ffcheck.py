import csv, sys
sys.path.insert(0,'/mnt/project-files/learning/outlook-2027/data/index-constituents')
from raw.transcribed_latest_constituents import L
from raw.transcribed_historical_constituents import SUB, GRP
NIFTY="ADE ADSEZ APHS APNT AXSB BJAUT BAF BJFIN BHE BHARTI CIPLA COAL DRRD EIM ETERNAL GRASIM HCLT HDFCB HDFCLIFE HNDL HUVR ICICIBC INDIGO INFO ITC JIOFIN JSTL KMB LT MM MSIL MAXHEALT NEST NTPC ONGC PWGR RELIANCE SBILIFE SHFL SBIN SUNP TCS TATACONS TMPV TATA TECHM TTAN TRENT UTCEM WPRO".split()
r={x['ticker']:x for x in csv.DictReader(open('/mnt/project-files/learning/outlook-2027/sections/sector-weights/raw/nse100_companies_14dec.csv'))}
assert all(t in r for t in NIFTY), [t for t in NIFTY if t not in r]
f=lambda v: float(v) if v not in ('',None) else None
smap={'Transport':'Transport & Logistics'}
yrs=['ni26','ni27','ni28','ni29']
agg={}
for t in NIFTY:
    x=r[t]; s=smap.get(x['sector'],x['sector'])
    a=agg.setdefault(s,[0]*4)
    for i,y in enumerate(yrs): a[i]+= (f(x[y]) or 0)/1000
pv=L['Nifty50']['prev']['rows']
print('%-22s %s'%('subsector','file FY26-29 (bn)  |  Sai prev FY26-29'))
for i,sub in enumerate(SUB):
    sai=[pv[i][14+3+k] for k in range(4)]
    fl=agg.get(sub,[0]*4)
    if any(sai) or any(fl): print('%-22s %s | %s'%(sub,' '.join('%6.0f'%v for v in fl),' '.join('%6s'%(v if v is not None else '-') for v in sai)))
print('TOTAL', [round(sum(a[i] for a in agg.values())) for i in range(4)], [sum((rw[17+k] or 0) for rw in pv) for k in range(4)])
for t in NIFTY:
    x=r[t]
    if any(f(x[y]) is None for y in yrs): print('missing',t,[x[y] for y in yrs])
print('----- free float vs full -----')
N49=[t for t in NIFTY if t!='WPRO']
gmap=dict(zip(SUB,GRP))
rows=[]
for t in N49:
    x=r[t]; v=[f(x[y]) for y in yrs]
    if any(a is None for a in v): continue
    rows.append((t,gmap[smap.get(x['sector'],x['sector'])],float(x['ff_pct'])/100,v,x['sector']))
print('names used',len(rows))
def growth(w, sel=None):
    out=[]
    for k in range(3):
        b=sum((ff if w else 1)*v[k] for t,g,ff,v,s in rows); 
        num=sum((ff if w else 1)*(v[k+1]-v[k]) for t,g,ff,v,s in rows if sel is None or g==sel)
        out.append(num/b*100)
    return out
for sel in (None,'Financials','Commodities','Core'):
    a=growth(False,sel); b=growth(True,sel)
    print('%-12s full %s | ff %s | gap %s'%(sel or 'TOTAL',' '.join('%5.1f'%x for x in a),' '.join('%5.1f'%x for x in b),' '.join('%+5.1f'%(y-x) for x,y in zip(a,b))))
# share of profit vs share of ff profit by group FY26
for g in ('Financials','Commodities','Core'):
    sf=sum(v[0] for t,gg,ff,v,s in rows if gg==g)/sum(v[0] for t,gg,ff,v,s in rows)
    sw=sum(ff*v[0] for t,gg,ff,v,s in rows if gg==g)/sum(ff*v[0] for t,gg,ff,v,s in rows)
    print(g,'share full %.1f%% ff %.1f%%'%(sf*100,sw*100))
# biggest movers: commodities names
for t,g,ff,v,s in sorted(rows,key=lambda z:-(z[3][1]-z[3][0])):
    if g=='Commodities': print(t,s,'ff %.0f%%'%(ff*100),'FY26 %.0f FY27 %.0f chg %.0f'%(v[0]/1000,v[1]/1000,(v[1]-v[0])/1000))
