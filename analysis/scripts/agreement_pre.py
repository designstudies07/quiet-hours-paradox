"""Agreement before reconciliation. Usage: agreement_pre.py <A_main_pre.xlsx> <B_main.xlsx> <A_pilot.xlsx> <B_pilot.xlsx> <out.xlsx>"""
import sys, collections, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
AM, BM, AP, BP, OUT = sys.argv[1:6]
PILOT = {"UKI01","UKI02","UKI04","ANA01"}
GRP = {"T1":"G1","T4":"G1","T2":"G2","T3":"G2","T5":"G3","T6":"G3"}
def load(p):
    out = {}
    for ws in openpyxl.load_workbook(p, read_only=True).worksheets:
        rows = list(ws.iter_rows(values_only=True)); hdr = next((r for r in rows[:4] if r and "_id" in r), None)
        if not hdr: continue
        i = hdr.index("_id")
        for r in rows:
            if len(r) > i and r[0] and r[i] and r[i] != "_id": out[(r[0], r[i])] = (r[3] or "").strip()
    return out
def kappa(pairs):
    n = len(pairs); po = sum(a == b for a, b in pairs) / n
    ca = collections.Counter(a for a, _ in pairs); cb = collections.Counter(b for _, b in pairs)
    pe = sum(ca[k] * cb[k] for k in set(ca) | set(cb)) / n / n
    return n, round(100 * po, 1), round((po - pe) / (1 - pe), 2)
A = load(AM); B = load(BM); Ap = load(AP); Bp = load(BP)
def block(a, b, keys):
    g = lambda v: GRP.get(v[:2], v); rows = []
    for lab, ks, f in [("All rows (R excluded)", keys, str), ("Block A", [k for k in keys if k[1][0] == "A"], str),
                       ("Block B, six temporal categories", [k for k in keys if k[1][0] == "B"], str),
                       ("Block B, three groups", [k for k in keys if k[1][0] == "B"], g), ("Block C", [k for k in keys if k[1][0] == "C"], str)]:
        rows.append([lab, *kappa([(f(a[k]), f(b[k])) for k in ks])])
    return rows
main = [k for k in A if k in B and k[0] not in PILOT and k[1] != "R.rutin"]
pil = [k for k in Ap if k in Bp and k[1] != "R.rutin"]
FN = "Times New Roman"; f11 = Font(name=FN, size=11); f11b = Font(name=FN, size=11, bold=True); f14b = Font(name=FN, size=14, bold=True)
thin = Side(style="thin", color="000000"); box = Border(left=thin, right=thin, top=thin, bottom=thin); grey = PatternFill("solid", fgColor="D9D9D9")
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Agreement"
ws["A1"] = "Inter-coder agreement before reconciliation"; ws["A1"].font = f14b
r = 3
for title, rows in [("Pilot (4 cases)", block(Ap, Bp, pil)), (f"Main coding ({len({k[0] for k in main})} cases)", block(A, B, main))]:
    ws.cell(r, 1, title).font = f11b; r += 1
    for j, h in enumerate(["Rows","n","% agreement","Cohen's kappa"], 1):
        c = ws.cell(r, j, h); c.font = f11b; c.fill = grey; c.border = box
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1): c = ws.cell(r, j, v); c.font = f11; c.border = box
        r += 1
    r += 1
ws.column_dimensions["A"].width = 36
for c in "BCD": ws.column_dimensions[c].width = 13
wb.save(OUT)
for t, rows in [("pilot", block(Ap, Bp, pil)), ("main", block(A, B, main))]: print(t, rows)
