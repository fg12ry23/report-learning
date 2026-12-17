import os, sys, numpy as np, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "../../data/index-constituents"))
from raw.transcribed_historical_constituents import D, SUB, GRP
from raw.transcribed_latest_constituents import L
IDX = "NSE200"; YRS = ["FY24", "FY25", "FY26", "FY27E", "FY28E", "FY29E"]
rows = D[IDX]["rows"]; nx, pv = L[IDX]["next"]["rows"], L[IDX]["prev"]["rows"]
pit = [[((r[13+2*p] or 0)-(r[12+2*p] or 0))/sum((x[12+2*p] or 0) for x in rows)*100 for r in rows] for p in range(3)]
lat = [[((p[14+y] or 0)-(n[13+y] or 0))/sum((x[13+y] or 0) for x in nx)*100 for n, p in zip(nx, pv)] for y in range(1, 7)]
A = np.array(pit + lat[3:]).T; B = np.array(lat).T
GROUPS3 = [("Financials", [x for x, g in zip(SUB, GRP) if g == "Financials"], "#257de0"),
           ("Core", [x for x, g in zip(SUB, GRP) if g == "Core"], "#00b894"),
           ("Commodities", [x for x, g in zip(SUB, GRP) if g == "Commodities"], "#f47230")]
MODE = sys.argv[1] if len(sys.argv) > 1 else "8"
GROUPS8 = [("Banks", ["Banks"], "#257de0"), ("NBFC, insurance, RE", ["NBFC", "Insurance", "Real Estate"], "#8fbff2"),
          ("OMCs", ["OMCs"], "#f47230"), ("Energy (upstream)", ["Energy"], "#e3a21a"), ("Metals", ["Metals"], "#8e6bd8"),
          ("Autos", ["Automobiles", "Auto Comps"], "#00b894"), ("IT", ["IT"], "#d6456a"),
          ("Rest of core", None, "#9a9a9a")]
GROUPS = GROUPS3 if MODE == "3" else GROUPS8
used = set(s for _, l, _ in GROUPS if l for s in l)
def grp(M):
    out = []
    for _, l, _ in GROUPS:
        idx = [i for i, s in enumerate(SUB) if (s in l if l else s not in used)]
        out.append(M[idx].sum(0))
    return np.array(out)
fig, axes = plt.subplots(1, 2, figsize=(13, 5.8), sharey=True)
x = np.arange(6)
for ax, M, title in ((axes[0], grp(A), "A. Members at the time (FY24-26), today's members (FY27-29E)"), (axes[1], grp(B), "B. Today's members throughout")):
    pos, neg = np.clip(M, 0, None), np.clip(M, None, 0)
    ax.stackplot(x, pos, colors=[c for *_, c in GROUPS], labels=[n for n, *_ in GROUPS], edgecolor="white", linewidth=0.8)
    ax.stackplot(x, neg, colors=[c for *_, c in GROUPS], edgecolor="white", linewidth=0.8)
    tot = M.sum(0)
    ax.plot(x, tot, color="#191919", lw=2, marker="o", ms=6, label="Total PAT growth")
    for xi, t in zip(x, tot): ax.annotate(f"{t:.1f}%", (xi, t), xytext=(14, -14) if t < 8 else (0, 8), textcoords="offset points", ha="center", fontsize=9, weight="bold")
    ax.axhline(0, color="#666666", lw=0.8); ax.axvspan(2.5, 5.3, color="#f5f5f5", zorder=0)
    ax.text(4, -9.3, "Consensus", ha="center", fontsize=9, color="#666666")
    ax.set_xticks(x); ax.set_xticklabels(YRS); ax.set_xlim(-0.2, 5.2); ax.set_ylim(-10, 40)
    ax.set_title(title, loc="left", fontsize=10.5)
    ax.yaxis.grid(True, color="#e6e6e6"); ax.set_axisbelow(True)
    for s in ("top", "right"): ax.spines[s].set_visible(False)
axes[0].set_ylabel("Contribution to PAT growth, pp")
h, l = axes[0].get_legend_handles_labels()
fig.legend(h, l, loc="lower center", ncol=len(GROUPS) + 1, frameon=False, fontsize=9)
fig.suptitle("NSE200: what drives profit growth, FY24 to FY29E", x=0.01, ha="left", fontsize=14, weight="bold")
fig.text(0.01, 0.905, "Contribution = change in sector PAT / prior-year total PAT (like-for-like). Above zero adds, below zero subtracts.", fontsize=9.5, color="#666666")
fig.text(0.01, 0.005, "Source: Bloomberg BEST consensus; Bernstein analysis.", fontsize=8, color="#666666")
fig.tight_layout(rect=(0, 0.07, 1, 0.9)); fig.savefig(os.path.join(HERE, "nse200-pat-contribution-area-3groups.png" if MODE == "3" else "nse200-pat-contribution-area.png"), dpi=200); plt.close()
for nm, M in (("A", grp(A)), ("B", grp(B))):
    print(nm); [print("  %-12s" % n, " ".join("%5.1f" % v for v in r)) for (n, *_), r in zip(GROUPS, M)]
