import csv
R='/mnt/project-files/learning/outlook-2027/tests/test-08-consensus-profit-pool/raw/'
rows=[]
for f in ['nse200_pat_bloomberg_v2_FY06-29.csv','nse200_revenue_bloomberg_v2_FY06-29.csv','nse200_ebitda_bloomberg_v2_FY06-29.csv']:
    rows+=list(csv.DictReader(open(R+f)))
def v(s,b,sub,y):
    for r in rows:
        if r['series']==s and r['basis'].startswith(b) and r['sub_sector']==sub:
            x=r[f'FY{y}']; return float(x) if x not in ('',None,'na') else None
subs=[r['sub_sector'] for r in rows if r['series']=='PAT' and r['basis'].startswith('base')]
print(set(r['series'] for r in rows))
tot=lambda y,b:v('PAT',b,'Total',y)
for y in (24,25,26):
    T0=sum(v('PAT','base',x,y-1) or 0 for x in subs); T1=sum(v('PAT','end',x,y) or 0 for x in subs)
    print(f'\n== FY{y}: total PAT growth {100*(T1/T0-1):.1f}%  (base {T0:.0f} end {T1:.0f})')
    out=[]
    for s in subs:
        if s.startswith('Total'): continue
        p0,p1=v('PAT','base',s,y-1),v('PAT','end',s,y)
        r0,r1=v('Revenue','base',s,y-1),v('Revenue','end',s,y)
        e0,e1=v('EBITDA','base',s,y-1),v('EBITDA','end',s,y)
        if p0 is None or p1 is None: continue
        g=100*(p1/p0-1) if p0>0 else None
        rg=100*(r1/r0-1) if r0 and r1 else None
        dm=100*(e1/r1-e0/r0) if (e0 and e1 and r0 and r1) else None
        out.append((s,(p1-p0)/T0*100,g,rg,dm,p1/T1*100))
    for o in sorted(out,key=lambda o:o[1]):
        print(f"{o[0]:24} contrib {o[1]:+5.1f}pp  PATg {o[2] if o[2] is None else round(o[2],1)}  salesg {o[3] if o[3] is None else round(o[3],1)}  dEBITDAmargin(pp) {o[4] if o[4] is None else round(o[4],2)}  share {o[5]:.1f}%")
print()
FIN={'Banks','NBFC','Insurance','Real Estate'}; COM={'Energy','OMCs','Metals'}
for y in (24,25,26):
    line=f'FY{y}'
    for name,sel in (('Fin',lambda s:s in FIN),('Commod',lambda s:s in COM),('Core',lambda s:s not in FIN|COM)):
        ss=[s for s in subs if sel(s)]
        p0=sum(v('PAT','base',s,y-1) or 0 for s in ss); p1=sum(v('PAT','end',s,y) or 0 for s in ss)
        r0=sum(v('Revenue','base',s,y-1) or 0 for s in ss); r1=sum(v('Revenue','end',s,y) or 0 for s in ss)
        e0=sum(v('EBITDA','base',s,y-1) or 0 for s in ss); e1=sum(v('EBITDA','end',s,y) or 0 for s in ss)
        T0=sum(v('PAT','base',x,y-1) or 0 for x in subs)
        line+=f' | {name}: PAT {100*(p1/p0-1):.1f}% contrib {100*(p1-p0)/T0:.1f}pp sales {100*(r1/r0-1):.1f}% EBITDA {100*(e1/e0-1) if e0 else 0:.1f}% margin {100*(e1/r1-e0/r0) if r0 and e0 else 0:+.2f}pp'
    print(line)
