"""Results figures (trial or final). Usage: python -I make_results_figs.py <Schedule_Final.xlsx> <Results.xlsx> <out_dir>"""
import sys, os, collections, openpyxl
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap, BoundaryNorm
sys.stdout.reconfigure(encoding="utf-8")
SCHED, RES, OUT = sys.argv[1:4]; os.makedirs(OUT, exist_ok=True)
plt.rcParams.update({"font.family": "Arial", "font.size": 8, "svg.fonttype": "none", "axes.edgecolor": "#666666", "axes.linewidth": 0.6,
                     "xtick.color": "#666666", "ytick.color": "#191919", "xtick.major.width": 0.6, "ytick.major.width": 0})
INK, INK2, GRID = "#191919", "#666666", "#e5e5e5"
C_BEYOND, C_WINDOW, C_UNST = "#257de0", "#f47230", "#b3b3b3"
RAMP = ["#f2f2f2", "#cce3fd", "#9dc8f7", "#6aabf1", "#338ced", "#2370cd", "#1757ac", "#0f4a96", "#0e3d7e"]
W = 16 / 2.54
def save(fig, name):
    for ext in ("png", "pdf", "svg"):
        fig.savefig(os.path.join(OUT, f"{name}.{ext}"), dpi=600 if ext == "png" else None, bbox_inches="tight", pad_inches=0.03)
    plt.close(fig)
# ---------- Figure 2: when quiet hours take place ----------
DAYS = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]
ws = openpyxl.load_workbook(SCHED, read_only=True)["Windows"]
START, NB = 420, 30
grid = [[set() for _ in range(NB)] for _ in DAYS]; cases = set()
def hm(t): h, m = map(int, t.split(":")); return h * 60 + m
for r in list(ws.iter_rows(values_only=True))[1:]:
    r = tuple(r) + (None,) * 16
    if not r[0] or r[14] != "Y" or not r[9] or not r[10]: continue
    days = [d for d, v in zip(DAYS, r[2:9]) if v]
    if not days: continue
    s, e = hm(r[9]), hm(r[10]); cases.add(r[0])
    for di, d in enumerate(DAYS):
        if d in days:
            for b in range(NB):
                b0 = START + 30 * b
                if b0 < e and b0 + 30 > s: grid[di][b].add(r[0])
M = [[len(c) for c in row] for row in grid]; vmax = max(max(r) for r in M)
cmap = ListedColormap(RAMP[: min(len(RAMP), vmax + 1)] if vmax + 1 <= len(RAMP) else RAMP)
bounds = list(range(0, min(vmax, len(RAMP) - 1) + 2)); bounds[-1] = max(vmax + 1, bounds[-1])
norm = BoundaryNorm([b - 0.5 for b in bounds], cmap.N)
fig, ax = plt.subplots(figsize=(W, 2.3))
ax.imshow(M, aspect="auto", cmap=cmap, norm=norm, interpolation="nearest")
for i in range(7):
    for j in range(NB):
        if M[i][j]:
            ax.text(j, i, str(M[i][j]), ha="center", va="center", fontsize=6, color="white" if M[i][j] >= 4 else INK)
ax.set_xticks([b - 0.5 for b in range(2, NB + 1, 4)]); ax.set_xticklabels([f"{START // 60 + b // 2:02d}:00" for b in range(2, NB + 1, 4)])
ax.set_yticks(range(7)); ax.set_yticklabels(DAYS)
ax.set_xticks([b - 0.5 for b in range(NB + 1)], minor=True); ax.set_yticks([i - 0.5 for i in range(8)], minor=True)
ax.grid(which="minor", color="white", linewidth=1.2); ax.tick_params(which="minor", length=0); ax.tick_params(axis="x", length=2)
for s in ax.spines.values(): s.set_visible(False)
ax.set_xlabel("Local time", color=INK2)
save(fig, "fig2_quiet_hour_timing"); print("fig2 cases", len(cases), "max", vmax)
# ---------- Figure 3: temporal groups by support family ----------
wb = openpyxl.load_workbook(RES, read_only=True)
fam = collections.OrderedDict(); LABEL = {"B1":"Visual","B2":"Auditory","B3":"Olfactory","B4":"Other sensory","B5":"Spatial","B6":"Wayfinding and information",
     "B7":"Quiet or recovery space","B8":"Personal equipment","B9":"Staff","B10":"Operational adjustments"}
for r in list(wb["RQ1_RQ3_Supports"].iter_rows(min_row=4, values_only=True)):
    if not r[0]: continue
    f = r[0].split(".")[0]; t1, t2, t3, t4, t5, t6 = [x or 0 for x in r[3:9]]
    a = fam.setdefault(f, [0, 0, 0]); a[0] += t1 + t4; a[1] += t2 + t3; a[2] += t5 + t6
cases_f = {r[0]: r[3] for r in list(wb["RQ1_Families"].iter_rows(min_row=4, values_only=True)) if r[0]}
rows = [(f, v) for f, v in fam.items() if sum(v)]; empty = [LABEL[f] for f, v in fam.items() if not sum(v)]
rows.sort(key=lambda x: sum(x[1]))
fig, ax = plt.subplots(figsize=(W, 2.9))
y = range(len(rows)); left = [0] * len(rows)
for k, (col, lab) in enumerate([(C_BEYOND, "Also outside the window (T1/T4)"), (C_WINDOW, "Window-bound (T2/T3)"), (C_UNST, "Timing not stated (T5/T6)")]):
    vals = [v[k] for _, v in rows]
    ax.barh(list(y), vals, left=left, color=col, height=0.62, edgecolor="white", linewidth=1.0, label=lab)
    left = [a + b for a, b in zip(left, vals)]
for i, (f, v) in enumerate(rows):
    ax.text(sum(v) + 1.2, i, f"{sum(v)}", va="center", fontsize=7, color=INK)
ax.set_yticks(list(y)); ax.set_yticklabels([f"{LABEL[f]} ({f}; {cases_f.get(f, 0)} case{'' if cases_f.get(f, 0) == 1 else 's'})" for f, _ in rows])
ax.set_xlabel("Documented support records (case × subtype)", color=INK2)
ax.xaxis.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
for s in ("top", "right", "left"): ax.spines[s].set_visible(False)
ax.set_xlim(0, max(sum(v) for _, v in rows) * 1.08)
ax.legend(loc="lower right", frameon=False, fontsize=7, handlelength=1.2)
save(fig, "fig3_temporal_by_family"); print("fig3 empty families:", empty)
# ---------- Figure 4: communication and access ----------
LBL = {"C1.01":"Audience named","C1.02":"Framed as need or support","C1.03":"Framed as inclusion or access","C1.04":"Framed as calm or comfort",
       "C1.05":"Framed as corporate commitment","C2.01":"Open to everyone stated","C3.01":"Shopper asked to check hours or stores",
       "C3.02":"Shopper asked to plan or prepare","C3.03":"Other shopper action requested","C4.01":"Staff contact required for a support",
       "C4.02":"Diagnosis or self-declaration required","C4.03":"Registration or booking required","C4.04":"Local or holiday exception",
       "C4.05":"Provision hedged (e.g., 'where possible')","C4.06":"Other stated condition","C5.01":"Voluntary identifier (e.g., lanyard)",
       "C5.02":"Voluntary communication mechanism (e.g., card)"}
GROUP = [("Audience and framing", ["C1.01","C1.02","C1.03","C1.04","C1.05","C2.01"]), ("Shopper tasks", ["C3.01","C3.02","C3.03"]),
         ("Access conditions", ["C4.01","C4.02","C4.03","C4.04","C4.05","C4.06"]), ("Voluntary mechanisms", ["C5.01","C5.02"])]
val = {r[0]: r[2] for r in list(wb["RQ2_Communication"].iter_rows(min_row=4, values_only=True)) if r[0]}
n = 30
items = []
for g, ks in GROUP:
    items.append((g, None))
    items += [(LBL[k], val.get(k, 0)) for k in ks]
fig, ax = plt.subplots(figsize=(W, 4.2))
ypos = list(range(len(items)))[::-1]
for yy, (lab, v) in zip(ypos, items):
    if v is None:
        ax.text(-0.5, yy, lab, ha="right", va="center", fontsize=8, fontweight="bold", color=INK); continue
    ax.hlines(yy, 0, v, color=C_BEYOND, linewidth=2)
    ax.plot(v, yy, "o", color=C_BEYOND, markersize=4.5, markeredgecolor="white", markeredgewidth=0.8)
    ax.text(v + 0.6, yy, str(v), va="center", fontsize=7, color=INK)
ax.set_yticks([yy for yy, (_, v) in zip(ypos, items) if v is not None]); ax.set_yticklabels([lab for lab, v in items if v is not None])
ax.set_xlim(0, n + 2); ax.set_xticks([0, 5, 10, 15, 20, 25, 30]); ax.set_xlabel(f"Cases (of {n}) in which the documents state it", color=INK2)
ax.xaxis.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
for s in ("top", "right", "left"): ax.spines[s].set_visible(False)
save(fig, "fig4_communication_access"); print("fig4 ok")
