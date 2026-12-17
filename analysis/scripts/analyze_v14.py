"""Results tables from a coded form (codebook v1.4/v1.5).
Usage: python -I analyze_v14.py <coded_form.xlsx> <Schedule_Final.xlsx> <out.xlsx> [<second_form.xlsx> for agreement]
The coded form may be Coder A's, Coder B's or the reconciled form; the ID column is found from the header '_id'."""
import sys, os, re, collections, statistics
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
FORM, SCHED, OUT = sys.argv[1:4]; SECOND = sys.argv[4] if len(sys.argv) > 4 else None
ENGLISH_ONLY = ["UKI01","UKI02","UKI03","UKI04","UKI05","UKI06","UKI07","ANA01","ANA06","ANA07","ANA08"]
T = ["T1 Tamamlayıcı","T2 Açıkça sessiz saatle sınırlı","T3 Yalnızca sessiz saatle anlatılıyor","T4 Yalnızca sessiz saat dışında","T5 Zamanı belirtilmemiş","T6 Çelişkili"]
TS = {t[:2]: t for t in T}
EV = ["Bilgi bulunamadı","Açıkça sunulmuyor","Belirsiz"]
GRP = {"T1":"Beyond the window (T1/T4)","T4":"Beyond the window (T1/T4)","T2":"Window-bound (T2/T3)","T3":"Window-bound (T2/T3)","T5":"Timing unclear (T5/T6)","T6":"Timing unclear (T5/T6)"}

def load(path):
    wb = openpyxl.load_workbook(path, read_only=True); data = {}; label = {}; names = {}
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        hdr = next((r for r in rows[:4] if r and "_id" in r), None)
        if not hdr: continue
        idc = hdr.index("_id")
        for r in rows:
            if len(r) > idc and r[0] and r[idc] and r[idc] != "_id":
                data[(r[0], r[idc])] = (r[3] or "").strip(); label[r[idc]] = r[2]
                names[r[0]] = ws.title.replace("PİLOT ", "")
    return data, label, names
D, LAB, NAMES = load(FORM)
CASES = sorted({c for c, _ in D}, key=lambda c: ({"UKI":0,"ANA":1,"EUT":2}[c[:3]], c))
CODES = []
for c, k in D:
    if k not in CODES: CODES.append(k)
BCODES = [k for k in CODES if k.startswith("B")]; CCODES = [k for k in CODES if k.startswith("C")]
FN = "Times New Roman"; f11 = Font(name=FN, size=11, color="000000"); f11b = Font(name=FN, size=11, bold=True, color="000000"); f14b = Font(name=FN, size=14, bold=True, color="000000")
thin = Side(style="thin", color="000000"); box = Border(left=thin, right=thin, top=thin, bottom=thin); grey = PatternFill("solid", fgColor="D9D9D9")
wb = openpyxl.Workbook(); wb.remove(wb.active)
def sheet(title, heading, header, rows, widths=None, note=None):
    ws = wb.create_sheet(title); ws["A1"] = heading; ws["A1"].font = f14b; r0 = 3
    if note: ws["A2"] = note; ws["A2"].font = f11
    for j, h in enumerate(header, 1):
        c = ws.cell(r0, j, h); c.font = f11b; c.fill = grey; c.border = box; c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v); c.font = f11; c.border = box; c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate(widths or [14] * len(header), 1): ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(r0 + 1, 2)
    return ws
def hm(t): h, m = map(int, t.split(":")); return h * 60 + m
# ---------- RQ1 schedule ----------
sw = openpyxl.load_workbook(SCHED, read_only=True)["Windows"]; win = collections.defaultdict(list)
DAYS = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]
for r in list(sw.iter_rows(values_only=True))[1:]:
    r = tuple(r) + (None,) * 16
    if r[0]: win[r[0]].append(dict(days=[d for d, v in zip(DAYS, r[2:9]) if v], start=r[9], end=r[10], dur=r[11], use=r[14], note=r[15]))
rows = []; mins = []
for c in CASES:
    ws_ = [w for w in win.get(c, []) if w["use"] == "Y"]
    if not ws_:
        reason = "; ".join(sorted({w["note"] for w in win.get(c, []) if w["note"]})) or "no explicit weekly schedule"
        rows.append([c, NAMES.get(c, ""), None, None, None, None, None, None, None, D.get((c, "A3")), D.get((c, "A4")), D.get((c, "A5")), reason]); continue
    per_store = all(not w["days"] for w in ws_)
    days = set(); total = 0; bands = set()
    for w in ws_:
        n = 1 if per_store else len(w["days"]); days |= set(w["days"])
        dur = (hm(w["end"]) - hm(w["start"])) if w["start"] and w["end"] else (w["dur"] or 0)
        total += dur * n
        if w["start"] and w["end"]:
            s, e = hm(w["start"]), hm(w["end"])
            if s < 720: bands.add("morning")
            if s < 1020 and e > 720: bands.add("midday/afternoon")
            if e > 1020: bands.add("evening")
        else: bands.add("morning")
    nd = 1 if per_store else len(days); mins.append(total)
    rows.append([c, NAMES.get(c, ""), nd, total, "Y" if per_store or days & set(DAYS[:5]) else "N", "per store" if per_store else ("Y" if days & {"Sat","Sun"} else "N"),
                 "Y" if "morning" in bands else "N", "Y" if "midday/afternoon" in bands else "N", "Y" if "evening" in bands else "N",
                 D.get((c, "A3")), D.get((c, "A4")), D.get((c, "A5")), "; ".join(sorted({w["note"] for w in ws_ if w["note"]}))])
summ = [["Cases with derived weekly figures", len(mins)], ["Minutes per week: median", statistics.median(mins) if mins else None],
        ["Minutes per week: min–max", f"{min(mins)}–{max(mins)}" if mins else None],
        ["Cases with weekend coverage", sum(1 for r in rows if r[5] == "Y")], ["Cases with an evening window", sum(1 for r in rows if r[8] == "Y")],
        ["Cases with a morning window", sum(1 for r in rows if r[6] == "Y")]]
ws = sheet("RQ1_Schedule", "RQ1 – Temporal availability and store coverage", ["Case","Chain","Days/week","Minutes/week","Weekday","Weekend","Morning","Midday/afternoon","Evening","A3 coverage","A4 store-specific","A5 service restriction","Note"],
           rows, [8,24,9,10,9,9,9,11,9,24,14,14,40])
r = len(rows) + 6
for a, b in summ: ws.cell(r, 1, a).font = f11b; ws.cell(r, 4, b).font = f11; r += 1
cov = collections.Counter(D.get((c, "A3")) for c in CASES)
for a, b in cov.most_common(): ws.cell(r, 1, f"A3: {a}").font = f11b; ws.cell(r, 4, b).font = f11; r += 1
# ---------- RQ1/RQ3 supports ----------
def tcount(cases, code):
    cnt = collections.Counter(D.get((c, code), "") for c in cases); return cnt
rows = []
for k in BCODES:
    cnt = tcount(CASES, k); doc = sum(cnt[t] for t in T)
    rows.append([k, LAB.get(k, ""), doc] + [cnt[t] for t in T] + [cnt[e] for e in EV])
sheet("RQ1_RQ3_Supports", "Documented supports by subtype and temporal category (cases)", ["Code","Subtype","Cases documented (T1–T6)"] + [t[:2] for t in T] + ["Not found","Explicitly not offered","Unclear"],
      rows, [12,36,12,6,6,6,6,6,6,10,12,10])
fam = collections.OrderedDict()
for k in BCODES:
    f = k.split(".")[0]; fam.setdefault(f, []).append(k)
rows = []
for f, ks in fam.items():
    docc = sum(1 for c in CASES if any(D.get((c, k), "")[:2] in TS for k in ks))
    rows.append([f, LAB.get(ks[0], "").split("·")[0].strip(), len(ks), docc])
sheet("RQ1_Families", "Support families: cases with at least one documented subtype", ["Family","Label","Subtypes","Cases (of %d)" % len(CASES)], rows, [8,30,10,14])
# temporal distribution
allt = collections.Counter(); grp = collections.Counter(); percase = []
for c in CASES:
    cc = collections.Counter()
    for k in BCODES:
        v = D.get((c, k), "")[:2]
        if v in TS: allt[v] += 1; grp[GRP[v]] += 1; cc[GRP[v]] += 1
    n = sum(cc.values())
    percase.append([c, NAMES.get(c, ""), n] + [cc[g] for g in ("Beyond the window (T1/T4)","Window-bound (T2/T3)","Timing unclear (T5/T6)")] +
                   [round(100 * cc["Window-bound (T2/T3)"] / n) if n else None])
rows = [[TS[t], allt[t], round(100 * allt[t] / sum(allt.values()), 1)] for t in ["T1","T2","T3","T4","T5","T6"]]
rows += [[g, grp[g], round(100 * grp[g] / sum(grp.values()), 1)] for g in ("Beyond the window (T1/T4)","Window-bound (T2/T3)","Timing unclear (T5/T6)")]
sheet("RQ3_Temporal", "RQ3 – Temporal categories of documented supports (all case × subtype records)", ["Category","Records","%"], rows, [40,10,8])
sheet("RQ3_PerCase", "RQ3 – Temporal groups per case", ["Case","Chain","Documented supports","Beyond the window","Window-bound","Timing unclear","% window-bound"], percase, [8,24,12,12,12,12,12])
# ---------- RQ2 ----------
rows = []
for k in CCODES:
    cnt = tcount(CASES, k); rows.append([k, LAB.get(k, ""), cnt["Bilgi bulundu"], cnt["Açıkça yok"], cnt["Bilgi bulunamadı"], cnt["Belirsiz"]])
sheet("RQ2_Communication", "RQ2 – Communication and access conditions (cases)", ["Code","Indicator","Documented","Explicitly absent","Not found","Unclear"], rows, [10,44,11,11,11,10])
rows = []
for c in CASES:
    a = D.get((c, "A1")) == "Bilgi bulundu" and D.get((c, "A2")) == "Bilgi bulundu"
    b = D.get((c, "A3")) not in (None, "", "Bilgi bulunamadı", "Belirsiz") or D.get((c, "A4")) == "Bilgi bulundu"
    cc = any(D.get((c, k), "")[:2] in TS for k in BCODES)
    n = sum([a, b, cc]); rows.append([c, NAMES.get(c, ""), "Y" if a else "N", "Y" if b else "N", "Y" if cc else "N", "complete" if n == 3 else "partial" if n else "none"])
ws = sheet("RQ2_AdvanceInfo", "RQ2 – Advance information (derived): (a) when, (b) which stores, (c) what changes", ["Case","Chain","(a) When","(b) Which stores","(c) What changes","Case"], rows, [8,24,10,14,14,10])
cnt = collections.Counter(r[5] for r in rows); r0 = len(rows) + 6
for i, k in enumerate(("complete","partial","none")): ws.cell(r0 + i, 1, k).font = f11b; ws.cell(r0 + i, 3, cnt[k]).font = f11
rows = [[c, NAMES.get(c, ""), D.get((c, "R.rutin"))] for c in CASES]
ws = sheet("R_Routines", "Routine references (counted; not in agreement statistics)", ["Case","Chain","R"], rows, [8,24,16])
ws.cell(len(rows) + 6, 1, "Cases with routine reference").font = f11b; ws.cell(len(rows) + 6, 3, sum(1 for r in rows if r[2] == "Bilgi bulundu")).font = f11
# ---------- sensitivity ----------
eng = [c for c in CASES if c in ENGLISH_ONLY]; rows = []
for k in BCODES:
    ca = sum(1 for c in CASES if D.get((c, k), "")[:2] in TS); ce = sum(1 for c in eng if D.get((c, k), "")[:2] in TS)
    rows.append([k, LAB.get(k, ""), ca, round(100 * ca / len(CASES)), ce, round(100 * ce / len(eng)) if eng else None])
sheet("Sensitivity_English", f"Sensitivity analysis: all cases (n = {len(CASES)}) vs cases documented only in English (n = {len(eng)})",
      ["Code","Subtype","All: cases","All: %","English-only: cases","English-only: %"], rows, [12,36,10,8,14,14])
# ---------- agreement ----------
if SECOND:
    D2, _, _ = load(SECOND)
    def kappa(pairs):
        n = len(pairs); po = sum(a == b for a, b in pairs) / n
        ca = collections.Counter(a for a, _ in pairs); cb = collections.Counter(b for _, b in pairs)
        pe = sum(ca[k] * cb[k] for k in set(ca) | set(cb)) / n / n
        return po, (po - pe) / (1 - pe) if pe < 1 else None
    g3 = lambda v: GRP.get(v[:2], v)
    keys = [k for k in D if k in D2 and k[1] != "R.rutin"]
    rows = []
    for lab, ks, f in [("All rows (R excluded)", keys, None), ("Block A", [k for k in keys if k[1][0] == "A"], None),
                       ("Block B, six temporal categories", [k for k in keys if k[1][0] == "B"], None),
                       ("Block B, three groups", [k for k in keys if k[1][0] == "B"], g3), ("Block C", [k for k in keys if k[1][0] == "C"], None)]:
        po, kp = kappa([((f or str)(D[k]), (f or str)(D2[k])) for k in ks]); rows.append([lab, len(ks), round(100 * po, 1), round(kp, 2) if kp is not None else None])
    sheet("Agreement", "Inter-coder agreement (before reconciliation)", ["Rows","n","% agreement","Cohen's kappa"], rows, [36,8,12,12])
wb.save(OUT); print("saved", OUT)
