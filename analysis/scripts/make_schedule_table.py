"""Usage: python make_schedule_table.py [out.xlsx]. Builds the schedule table: one row per scheduled window, from the coded A1/A2 fields (current schedule, codebook rules 4 and 17)."""
import sys, os, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
sys.stdout.reconfigure(encoding="utf-8")
OUT=sys.argv[1] if len(sys.argv) > 1 else "schedule_windows.xlsx"
D=["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]
WD=["Mon","Tue","Wed","Thu","Fri"]; ALL=D
# case, window, days, start, end, duration_min (if no clock times), modality, scope, weekly (Y/N), note
W=[
("UKI01",1,["Wed","Sat"],"09:00","10:00",None,"all changes","chain","Y",""),
("UKI02",1,WD,"14:00","15:00",None,"all changes","chain","Y",""),
("UKI02",2,["Sat"],"09:00","10:00",None,"all changes","chain","Y",""),
("UKI02",3,["Sun"],None,None,60,"all changes","chain","Y","first hour after opening (relative; counted as stated, morning band)"),
("UKI03",1,["Mon","Tue","Wed","Thu"],"14:00","15:00",None,"all changes","chain","Y",""),
("UKI04",1,["Tue"],"18:00","20:00",None,"all changes","chain","Y",""),
("UKI05",1,["Tue"],"18:00","20:00",None,"all changes","chain","Y",""),
("UKI06",1,["Tue"],"18:30","20:30",None,"all changes","chain","Y",""),
("UKI07",1,["Tue"],"18:00","21:00",None,"all changes","store (Tubbercurry)","N","store-level schedules"),
("UKI07",2,["Tue"],"18:30","21:00",None,"all changes","store (Abbeyleix)","N","store-level schedules"),
("ANA01",1,WD,"10:30","11:30",None,"sound","chain (866 stores)","Y",""),
("ANA01",2,["Tue"],"10:30","11:30",None,"sound and lighting","selected (406 stores)","N","overlaps window 1; not added"),
("ANA05",1,[],None,None,None,"all changes","store","N","days and times set by each store; not documented"),
("ANA06",1,ALL,"08:00","10:00",None,"all changes","chain","Y",""),
("ANA07",1,["Mon","Tue","Wed"],None,"10:00",None,"all changes","chain","N","opening to 10:00; duration not stated"),
("ANA08",1,[],"19:00","20:00",None,"all changes","store (one day per store)","Y","one day per week at each store; counted per store"),
("EUT01",1,["Mon"],"14:00","15:00",None,"all changes","chain","Y",""),
("EUT02",1,WD,"14:00","16:00",None,"all changes","chain","Y","'en semaine' (2023, 2024); 2022 'chaque jour' recorded as earlier"),
("EUT03",1,ALL,"15:00","16:00",None,"all changes","chain (hypermarkets)","Y",""),
("EUT04",1,ALL,"09:00","10:00",None,"all changes","listed stores (22)","Y",""),
("EUT05",1,["Fri"],"08:00","10:00",None,"all changes","chain","Y",""),
("EUT05",2,["Sat"],"19:00","21:00",None,"all changes","chain","Y",""),
("EUT06",1,["Tue"],"15:00","17:00",None,"all changes","chain","Y",""),
("EUT07",1,["Mon"],"19:00","21:00",None,"all changes","chain","Y",""),
("EUT07",2,["Thu"],"17:00","19:00",None,"all changes","chain","Y",""),
("EUT07",3,["Sat"],"18:00","20:00",None,"all changes","chain","Y",""),
("EUT08",1,["Tue"],"09:00","12:00",None,"all changes","chain","Y",""),
("EUT09",1,["Wed"],"08:00","10:00",None,"all changes","chain","Y",""),
("EUT09",2,["Sat"],"17:00","19:00",None,"all changes","chain","Y",""),
("EUT10",1,[],None,None,60,"all changes","store (122 listed)","N","days and start times vary by store"),
("EUT11",1,[],"16:00","18:00",None,"all changes","listed stores","N","monthly (last Tuesday)"),
("EUT12",1,["Mon"],"12:00","13:00",None,"all changes","chain","Y",""),
("EUT13",1,["Mon"],"12:00","13:00",None,"all changes","hypermarkets and supermarkets","Y",""),
("EUT14",1,["Tue"],"15:00","17:00",None,"all changes","chain","Y",""),
("EUT15",1,ALL,"11:00","12:00",None,"all changes","chain","Y",""),
("EUT16",1,["Tue"],"15:00","17:00",None,"all changes","chain","Y",""),
("EUT16",2,["Thu"],"18:30","20:00",None,"all changes","chain","Y",""),
("EUT17",1,ALL,"15:00","17:00",None,"all changes","chain","Y",""),
("EUT18",1,[],None,None,None,"all changes","store (5 named)","N","store-level schedules"),
]
FN="Times New Roman"; f11=Font(name=FN,size=11,color="000000"); f11b=Font(name=FN,size=11,bold=True,color="000000")
thin=Side(style="thin",color="000000"); box=Border(left=thin,right=thin,top=thin,bottom=thin); grey=PatternFill("solid",fgColor="D9D9D9")
wb=openpyxl.Workbook(); ws=wb.active; ws.title="Windows"
H=["Case","Window"]+D+["Start","End","Duration (min, no clock times)","Modality","Scope","Use in weekly figures (Y/N)","Note"]
for j,h in enumerate(H,1):
    c=ws.cell(1,j,h); c.font=f11b; c.fill=grey; c.border=box; c.alignment=Alignment(wrap_text=True,vertical="top")
for i,(cs,w,days,s,e,dur,mod,scope,use,note) in enumerate(W,2):
    vals=[cs,w]+[("x" if d in days else None) for d in D]+[s,e,dur,mod,scope,use,note]
    for j,v in enumerate(vals,1):
        c=ws.cell(i,j,v); c.font=f11; c.border=box
for j,wd in enumerate([8,7]+[5]*7+[8,8,14,18,24,12,50],1): ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=wd
ws.freeze_panes="C2"
n=wb.create_sheet("Notes"); 
for i,t in enumerate(["Current schedule per case after codebook rules 4 and 17 (newest dated official document; stated changes replace earlier schedules).",
    "Weekly figures are derived only where a weekly schedule is explicit (column 'Use in weekly figures' = Y). Monthly and store-by-store schedules are not converted.",
    "A window ending at 17:00 is not counted as evening. Durations without clock times are counted as stated.",
    "Built from the A1/A2 fields of Coder A's form; check against the reconciled A1/A2 fields before final use."],1):
    n.cell(i,1,t).font=f11
n.column_dimensions["A"].width=120
wb.save(OUT); print("windows",len(W))
