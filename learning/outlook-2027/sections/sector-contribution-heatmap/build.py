"""NSE200 PAT growth contribution by sub-sector (pp), FY24-FY29E.
Contribution(t) = (sector PAT(t) - sector PAT(t-1)) / total PAT(t-1), like-for-like pairs.
Panel A: point-in-time members for FY24-26, today's members for FY27-29E. Panel B: today's members throughout."""
import os, sys
import numpy as np, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "../../data/index-constituents"))
from raw.transcribed_historical_constituents import D, SUB
from raw.transcribed_latest_constituents import L
IDX = "NSE200"; YRS = ["FY24", "FY25", "FY26", "FY27E", "FY28E", "FY29E"]
# point-in-time: PAT block cols 12..17, pairs (earlier, later)
rows = D[IDX]["rows"]
pit = []
for p in range(3):
    base = sum((r[12 + 2 * p] or 0) for r in rows)
    pit.append([((r[13 + 2 * p] or 0) - (r[12 + 2 * p] or 0)) / base * 100 for r in rows])
nx, pv = L[IDX]["next"]["rows"], L[IDX]["prev"]["rows"]
lat = []
for y in range(1, 7):  # FY24..FY29E ; PAT cols 14..20
    base = sum((n[14 + y - 1] or 0) for n in nx)
    lat.append([((p[14 + y] or 0) - (n[14 + y - 1] or 0)) / base * 100 for n, p in zip(nx, pv)])
A = np.array(pit + lat[3:]).T   # sub x 6
B = np.array(lat).T
order = np.argsort(-B[:, 3:].sum(1))
subs = [SUB[i] for i in order]; A, B = A[order], B[order]
tA, tB = A.sum(0), B.sum(0)

cmap = LinearSegmentedColormap.from_list("div", ["#f47230", "#fbe3d6", "#f2f2f2", "#d5e6fa", "#257de0"])
norm = TwoSlopeNorm(vmin=-4, vcenter=0, vmax=4)
fig, axes = plt.subplots(1, 2, figsize=(13, 9.2), sharey=True)
for ax, M, tot, title in ((axes[0], A, tA, "A. Members at the time (FY24-26), today's members (FY27-29E)"),
                          (axes[1], B, tB, "B. Today's members throughout")):
    data = np.vstack([M, tot])
    ax.imshow(np.clip(data, -4, 4), cmap=cmap, norm=norm, aspect="auto")
    for i in range(data.shape[0]):
        for j in range(data.shape[1]):
            v = data[i, j]
            ax.text(j, i, f"{v:.1f}", ha="center", va="center", fontsize=8.5,
                    color="white" if abs(v) >= 3 else "#191919", weight="bold" if i == len(subs) else "normal")
    ax.axvline(2.5, color="#191919", lw=1.5)
    ax.axhline(len(subs) - 0.5, color="#191919", lw=1)
    ax.set_xticks(range(6)); ax.set_xticklabels(YRS)
    ax.xaxis.tick_top(); ax.tick_params(length=0)
    ax.set_title(title, fontsize=10.5, loc="left", pad=26)
    for s in ax.spines.values(): s.set_visible(False)
axes[0].set_yticks(range(len(subs) + 1)); axes[0].set_yticklabels(subs + ["Total PAT growth"])
axes[0].get_yticklabels()[-1].set_weight("bold")
fig.suptitle("NSE200: who contributes to profit growth, pp of total PAT growth", x=0.01, ha="left", fontsize=14, weight="bold")
fig.text(0.01, 0.938, "Blue adds to growth, orange subtracts. Sorted by FY27-29E contribution. Line marks reported vs consensus.", fontsize=9.5, color="#666666")
fig.text(0.01, 0.01, "Contribution = change in sector PAT / prior-year total PAT, like-for-like companies. Colour capped at ±4pp. Source: Bloomberg BEST consensus; Bernstein analysis.", fontsize=8, color="#666666")
fig.tight_layout(rect=(0, 0.02, 1, 0.93)); fig.savefig(os.path.join(HERE, "nse200-pat-contribution-heatmap.png"), dpi=200); plt.close()

wb = Workbook(); ws = wb.active; ws.title = "README"
ws["A1"] = "NSE200 PAT growth contribution by sub-sector, pp"; ws["A1"].font = Font(bold=True, size=13)
ws["A3"] = "Contribution(t) = (sub-sector PAT(t) - PAT(t-1)) / total PAT(t-1). Like-for-like: earlier year = companies with next-year data, later year = companies with prior-year data."
ws["A4"] = "Sheet A: point-in-time members for FY24-26 (index at end-Mar 2024/25/26), today's members for FY27-29E. Sheet B: today's members for all years."
ws["A5"] = "Sources: Sai's Bloomberg sheets (Historical constituents, Nifty Data), transcribed 16 Dec 2026. Built by build.py."
for name, M, tot in (("A_point_in_time", A, tA), ("B_todays_members", B, tB)):
    s = wb.create_sheet(name); s.append(["Sub-sector"] + YRS)
    for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
    for sub, r in zip(subs, M): s.append([sub] + [round(float(v), 2) for v in r])
    s.append(["Total PAT growth"] + [round(float(v), 2) for v in tot])
    for c in s[s.max_row]: c.font = Font(bold=True)
    s.column_dimensions["A"].width = 24
wb.save(os.path.join(HERE, "nse200-pat-contribution.xlsx"))
print("totals A", np.round(tA, 1), "B", np.round(tB, 1))
