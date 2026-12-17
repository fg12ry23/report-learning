import os, sys, numpy as np, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
HERE = os.path.dirname(os.path.abspath(__file__))
sys.argv = [sys.argv[0], "3"]
exec(open(os.path.join(HERE, "build_area.py")).read().split("fig, axes")[0])
GA, GB = grp(A), grp(B)
# positions: FY24-26 pairs, FY27-29 single
pos, data, tags = [], [], []
for j in range(3):
    pos += [j * 1.0 - 0.19, j * 1.0 + 0.19]; data += [GA[:, j], GB[:, j]]; tags += ["At the time", "Today's"]
for j in range(3, 6):
    pos.append(j * 1.0); data.append(GB[:, j]); tags.append("")
W = [0.36] * 6 + [0.5] * 3
fig, ax = plt.subplots(figsize=(11, 6.2))
for k, (x, col_vals, w) in enumerate(zip(pos, data, W)):
    pb = nb = 0.0
    for (name, _, colr), v in zip(GROUPS, col_vals):
        b = pb if v >= 0 else nb
        ax.bar(x, v, w, bottom=b, color=colr, edgecolor="white", linewidth=1.5, label=name if k == 0 else None)
        if abs(v) >= 1.8: ax.text(x, b + v / 2, f"{v:.1f}", ha="center", va="center", fontsize=8, color="white")
        if v >= 0: pb += v
        else: nb += v
    ax.text(x, pb + 0.7, f"{col_vals.sum():.1f}%", ha="center", fontsize=9.5 if w > 0.4 else 8.5, weight="bold")
    if tags[k]: ax.text(x, -8.3, tags[k], ha="center", fontsize=7.5, color="#666666")
ax.axhline(0, color="#666666", lw=0.8); ax.axvline(2.5, color="#999999", lw=1, ls="--")
ax.text(1, 36.5, "Reported: members at the time vs today's members", ha="center", fontsize=9, color="#666666")
ax.text(4, 36.5, "Consensus: today's members", ha="center", fontsize=9, color="#666666")
ax.set_xticks(range(6)); ax.set_xticklabels(YRS); ax.tick_params(axis="x", pad=16)
ax.set_ylim(-9, 38); ax.set_ylabel("Contribution to PAT growth, pp")
ax.yaxis.grid(True, color="#e6e6e6"); ax.set_axisbelow(True)
for s in ("top", "right"): ax.spines[s].set_visible(False)
ax.legend(loc="upper right", bbox_to_anchor=(1, 0.93), frameon=False, ncol=3, fontsize=9.5)
fig.suptitle("NSE200: what drives profit growth, FY24 to FY29E", x=0.01, ha="left", fontsize=14, weight="bold")
fig.text(0.01, 0.915, "Contribution = change in bucket PAT / prior-year total PAT (like-for-like). Label on top = total PAT growth.", fontsize=9.5, color="#666666")
fig.text(0.01, 0.005, "Source: Bloomberg BEST consensus; Bernstein analysis.", fontsize=8, color="#666666")
fig.tight_layout(rect=(0, 0.02, 1, 0.91)); fig.savefig(os.path.join(HERE, "nse200-pat-contribution-columns-paired.png"), dpi=200); plt.close()
print("ok")
