import os, sys, numpy as np, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.argv = [sys.argv[0], "3"]
src = open(os.path.join(HERE, "build_area.py")).read().split("fig, axes")[0]
exec(src)  # reuses data (A, B), GROUPS3 and grp() from the area chart script
fig, axes = plt.subplots(1, 2, figsize=(13, 5.8), sharey=True)
x = np.arange(6)
for ax, M, title in ((axes[0], grp(A), "A. Members at the time (FY24-26), today's members (FY27-29E)"), (axes[1], grp(B), "B. Today's members throughout")):
    pb = np.zeros(6); nb = np.zeros(6)
    for (name, _, col), r in zip(GROUPS, M):
        p, n = np.clip(r, 0, None), np.clip(r, None, 0)
        ax.bar(x, p, 0.6, bottom=pb, color=col, edgecolor="white", linewidth=2, label=name)
        ax.bar(x, n, 0.6, bottom=nb, color=col, edgecolor="white", linewidth=2)
        for xi, v, b in zip(x, r, np.where(r >= 0, pb, nb)):
            if abs(v) >= 1.5: ax.text(xi, b + v / 2, f"{v:.1f}", ha="center", va="center", fontsize=8.5, color="white")
        pb += p; nb += n
    tot = M.sum(0)
    for xi, t, top in zip(x, tot, pb): ax.text(xi, top + 0.8, f"{t:.1f}%", ha="center", fontsize=10, weight="bold")
    ax.axhline(0, color="#666666", lw=0.8); ax.axvline(2.5, color="#999999", lw=1, ls="--")
    ax.text(4, 36.5, "Consensus", ha="center", fontsize=9, color="#666666"); ax.text(1, 36.5, "Reported", ha="center", fontsize=9, color="#666666")
    ax.set_xticks(x); ax.set_xticklabels(YRS); ax.set_ylim(-7, 38)
    ax.set_title(title, loc="left", fontsize=10.5)
    ax.yaxis.grid(True, color="#e6e6e6"); ax.set_axisbelow(True)
    for s in ("top", "right"): ax.spines[s].set_visible(False)
axes[0].set_ylabel("Contribution to PAT growth, pp")
h, l = axes[0].get_legend_handles_labels()
fig.legend(h, l, loc="lower center", ncol=3, frameon=False, fontsize=10)
fig.suptitle("NSE200: what drives profit growth, FY24 to FY29E", x=0.01, ha="left", fontsize=14, weight="bold")
fig.text(0.01, 0.905, "Contribution = change in bucket PAT / prior-year total PAT (like-for-like). Label on top = total PAT growth.", fontsize=9.5, color="#666666")
fig.text(0.01, 0.005, "Source: Bloomberg BEST consensus; Bernstein analysis.", fontsize=8, color="#666666")
fig.tight_layout(rect=(0, 0.06, 1, 0.9)); fig.savefig(os.path.join(HERE, "nse200-pat-contribution-columns.png"), dpi=200); plt.close()
print("ok")
