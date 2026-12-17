import json, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
BLUE, ORANGE, AQUA, GREY = "#257de0", "#f47230", "#00b894", "#9a9a9a"
T1, T2, GRID = "#191919", "#666666", "#e6e6e6"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10, "text.color": T1, "axes.labelcolor": T2,
                     "xtick.color": T2, "ytick.color": T2, "axes.edgecolor": GRID})
# Chart 1: FY28 consensus vs what was delivered FY24-26 (point-in-time Nifty)
levers = [("Financials PAT growth, %", [34.5, 11.0, 5.6], 16.6, "Within range\n(FY24 may include HDFC merger)"),
          ("Core sales growth, %", [10.0, 5.0, 9.8], 11.7, "Above best year"),
          ("Core EBITDA margin change, bps", [72, 46, -95], 74, "At best year"),
          ("Commodities PAT growth, %", [17.7, -1.4, 10.8], -1.4, "At worst year (ONGC falls)")]
fig, axes = plt.subplots(4, 1, figsize=(8, 6.2))
for ax, (name, hist, cons, verdict) in zip(axes, levers):
    lo, hi = min(hist + [cons]), max(hist + [cons]); pad = (hi - lo) * 0.15
    ax.hlines(0, min(hist), max(hist), color=GRID, lw=8, zorder=1)
    rng = hi - lo
    for j, (v, yr) in enumerate(zip(hist, ["FY24", "FY25", "FY26"])):
        ax.plot(v, 0, "o", ms=9, color=GREY, mec="white", mew=2, zorder=2)
        close = any(abs(v - w) < 0.04 * rng for k, w in enumerate(hist) if k < j)
        ax.annotate(yr, (v, 0), xytext=(0, 9 if close else -16), textcoords="offset points", ha="center", fontsize=8, color=T2)
    ax.plot(cons, 0, "D", ms=10, color=ORANGE, mec="white", mew=2, zorder=3)
    ax.annotate(f"FY28E {cons:g}", (cons, 0), xytext=(0, 10), textcoords="offset points", ha="center", fontsize=9, color=T1, weight="bold")
    ax.set_xlim(lo - pad, hi + pad); ax.set_ylim(-1, 1); ax.set_yticks([])
    for s in ("top", "right", "left"): ax.spines[s].set_visible(False)
    ax.set_title(f"{name}  ·  {verdict}", loc="left", fontsize=10, color=T1, pad=2)
fig.suptitle("FY28 consensus vs what Nifty actually delivered in FY24-26", x=0.02, ha="left", fontsize=13, weight="bold")
fig.text(0.02, 0.925, "Grey = delivered (point-in-time constituents); orange = FY28 consensus (today's constituents)", fontsize=9, color=T2)
fig.text(0.02, 0.01, "Source: Bloomberg BEST consensus; Bernstein analysis. Core = ex financials and commodities.", fontsize=8, color=T2)
fig.tight_layout(rect=(0, 0.03, 1, 0.91)); fig.savefig("chart1-fy28-consensus-vs-history.png", dpi=200); plt.close()

# Chart 2: FY28 EPS growth by bucket, Bear / Base / Bull, with FY29 EPS
c = json.load(open("cases.json")); cases = ["Bear", "Base", "Bull"]
parts = [("Financials", "Contribution: Financials", BLUE), ("Core", "Contribution: Core", AQUA), ("Commodities", "Contribution: Commodities", ORANGE)]
fig, ax = plt.subplots(figsize=(7, 4.6))
for i, cs in enumerate(cases):
    pos = neg = 0
    for lab, key, col in parts:
        v = c[cs][key][1] * 100
        if v >= 0: ax.bar(i, v, bottom=pos, color=col, width=0.55, edgecolor="white", linewidth=2, label=lab if i == 0 else None); pos += v
        else: ax.bar(i, v, bottom=neg, color=col, width=0.55, edgecolor="white", linewidth=2, label=lab if i == 0 else None); neg += v
    tot = c[cs]["EPS growth"][1] * 100; eps = c[cs]["EPS"][2]
    ax.text(i, pos + 0.4, f"{tot:.1f}%", ha="center", fontsize=11, weight="bold")
    ax.text(i, pos + 1.6, f"FY29 EPS {eps:,.0f}", ha="center", fontsize=9, color=T2)
ax.axhline(0, color=T2, lw=0.8)
ax.set_xticks(range(3)); ax.set_xticklabels(cases, fontsize=11)
ax.set_ylabel("Contribution to FY28 EPS growth, pp"); ax.set_ylim(-1.5, 19.5)
ax.yaxis.grid(True, color=GRID); ax.set_axisbelow(True)
for s in ("top", "right"): ax.spines[s].set_visible(False)
ax.legend(frameon=False, ncol=3, loc="upper left", fontsize=9)
fig.suptitle("Nifty FY28 EPS growth: bear 9.8%, base 13.5%, bull 15.5%", x=0.02, ha="left", fontsize=13, weight="bold")
fig.text(0.02, 0.01, "Weights = free-float profit shares. Source: Bloomberg BEST consensus; Bernstein analysis.", fontsize=8, color=T2)
fig.tight_layout(rect=(0, 0.03, 1, 0.95)); fig.savefig("chart2-fy28-eps-growth-cases.png", dpi=200); plt.close()
print("ok")
