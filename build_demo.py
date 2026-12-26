import random, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, Reference
from openpyxl.utils import get_column_letter as L

random.seed(7)
N_FSN = 40
cats = ["Fiction","Self-Help","Kids","Academic"]
fsns = [f"FSN{1000+i}" for i in range(N_FSN)]
titles = [f"Book Title {i+1:02d}" for i in range(N_FSN)]
fcat = [cats[i % 4] for i in range(N_FSN)]
price = [random.choice([99,129,149,199,249,299,399]) for _ in range(N_FSN)]
weight = [random.random()**2 + .05 for _ in range(N_FSN)]
hourw = [1,1,.5,.3,.3,.5,1.5,3,5,6,7,7,7.5,7,6,5,5,5.5,6,6.5,6,4,3,2]
today = dt.date(2026,1,15)

wb = Workbook()
H = PatternFill("solid", fgColor="1F3864"); HF = Font(bold=True, color="FFFFFF")
def hdr(ws,row,n):
    for c in range(1,n+1):
        x=ws.cell(row,c); x.fill=H; x.font=HF; x.alignment=Alignment(horizontal="center",wrap_text=True)

def raw(name, day, maxhour, scale):
    ws = wb.create_sheet(name)
    ws.append(["order_date","category","fsn","title","gmv","units","day","hour"])
    hdr(ws,1,8)
    rows = 0
    for h in range(0,maxhour+1):
        n = int(hourw[h]*scale*random.uniform(.85,1.15))
        for f in random.choices(range(N_FSN), weights=weight, k=n):
            u = random.choices([1,2,3],[85,12,3])[0]
            ws.append([day, "Book", fsns[f], titles[f], round(price[f]*u*random.uniform(.95,1.0)), u, day, h])
    for r in ws.iter_rows(min_row=2,min_col=1,max_col=1):
        r[0].number_format="yyyy-mm-dd"
    for r in ws.iter_rows(min_row=2,min_col=7,max_col=7):
        r[0].number_format="yyyy-mm-dd"
    for c,w in zip("ABCDEFGH",[12,10,10,18,8,7,12,6]): ws.column_dimensions[c].width=w
    ws.freeze_panes="A2"
    return ws

# --- README / Dashboard
ws = wb.active; ws.title="Dashboard"
ws["A1"]="Hourly Sales Tracker - Today vs D-1 vs D-2 (SYNTHETIC DATA)"; ws["A1"].font=Font(bold=True,size=14)
ws["A2"]="Cutoff hour (edit):"; ws["B2"]=13; ws["B2"].fill=PatternFill("solid",fgColor="FFF2CC")
ws["A4"]="KPI"; ws["B4"]="Today till cutoff"; ws["C4"]="D-1 till cutoff"; ws["D4"]="D-2 till cutoff"; ws["E4"]="vs D-1"; ws["F4"]="vs D-2"; ws["G4"]="D-1 full day"; ws["H4"]="Projected today"
hdr(ws,4,8)
def tot(sheet,col,cut=True):
    if cut: return f"=SUMIFS({sheet}!${col}:${col},{sheet}!$H:$H,\"<=\"&$B$2)"
    return f"=SUM({sheet}!${col}:${col})"
ws["A5"]="GMV"; ws["B5"]=tot("Raw_Today","E"); ws["C5"]=tot("Raw_D1","E"); ws["D5"]=tot("Raw_D2","E")
ws["A6"]="Units"; ws["B6"]=tot("Raw_Today","F"); ws["C6"]=tot("Raw_D1","F"); ws["D6"]=tot("Raw_D2","F")
ws["A7"]="ASP"; 
for c in "BCD": ws[f"{c}7"]=f"=IFERROR({c}5/{c}6,0)"
for r in (5,6,7):
    ws[f"E{r}"]=f"=IFERROR(B{r}/C{r}-1,0)"; ws[f"F{r}"]=f"=IFERROR(B{r}/D{r}-1,0)"
    ws[f"E{r}"].number_format=ws[f"F{r}"].number_format="0.0%"
ws["G5"]=tot("Raw_D1","E",False); ws["G6"]=tot("Raw_D1","F",False)
ws["H5"]="=IFERROR(B5*G5/C5,0)"; ws["H6"]="=IFERROR(B6*G6/C6,0)"
for c in "BCDGH":
    for r in (5,6,7): ws[f"{c}{r}"].number_format="#,##0"
ws["A9"]="Projection = Today till cutoff x (D-1 full day / D-1 till cutoff). All data is randomly generated; no real business figures."
ws["A9"].font=Font(italic=True,color="808080")
for c,w in zip("ABCDEFGH",[22,16,16,16,10,10,14,16]): ws.column_dimensions[c].width=w

# --- raw sheets
raw("Raw_Today", today, 13, 55)
raw("Raw_D1", today-dt.timedelta(1), 23, 55)
raw("Raw_D2", today-dt.timedelta(2), 23, 55)

# --- Hourly
hs = wb.create_sheet("Hourly")
hs.append(["Hour","Today GMV","D-1 GMV","D-2 GMV","Today Units","D-1 Units","D-2 Units"]); hdr(hs,1,7)
for h in range(24):
    r=h+2
    hs.append([h]+[f"=SUMIFS({s}!${c}:${c},{s}!$H:$H,$A{r})" for c in "E" for s in ("Raw_Today","Raw_D1","Raw_D2")]
                 +[f"=SUMIFS({s}!$F:$F,{s}!$H:$H,$A{r})" for s in ("Raw_Today","Raw_D1","Raw_D2")])
hs.append(["Total"]+[f"=SUM({L(c)}2:{L(c)}25)" for c in range(2,8)])
ch = LineChart(); ch.title="Hourly GMV"; ch.y_axis.title="GMV"; ch.x_axis.title="Hour"; ch.height=8; ch.width=18
ch.add_data(Reference(hs,min_col=2,max_col=4,min_row=1,max_row=25),titles_from_data=True)
ch.set_categories(Reference(hs,min_col=1,min_row=2,max_row=25))
wb["Dashboard"].add_chart(ch,"A11")

# --- FSN summary
fs = wb.create_sheet("FSN_Summary")
fs.append(["FSN","Title","Category","Today GMV","Today Units","Today ASP","D-1 GMV","D-1 Units","D-2 GMV","D-2 Units",
           "GMV vs D-1","Units vs D-1","GMV vs D-2","D-1 Full-day GMV","Projected GMV"]); hdr(fs,1,15)
for i in range(N_FSN):
    r=i+2
    cut=lambda s,c: f"=SUMIFS({s}!${c}:${c},{s}!$C:$C,$A{r},{s}!$H:$H,\"<=\"&Dashboard!$B$2)"
    fs.append([fsns[i], f"=INDEX(Raw_D1!$D:$D,MATCH($A{r},Raw_D1!$C:$C,0))", fcat[i],
        cut("Raw_Today","E"), cut("Raw_Today","F"), f"=IFERROR(D{r}/E{r},0)",
        cut("Raw_D1","E"), cut("Raw_D1","F"), cut("Raw_D2","E"), cut("Raw_D2","F"),
        f"=IFERROR(D{r}/G{r}-1,0)", f"=IFERROR(E{r}/H{r}-1,0)", f"=IFERROR(D{r}/I{r}-1,0)",
        f"=SUMIFS(Raw_D1!$E:$E,Raw_D1!$C:$C,$A{r})", f"=IFERROR(D{r}*N{r}/G{r},0)"])
    for c in (11,12,13): fs.cell(r,c).number_format="0.0%"
    fs.cell(r,15).number_format="#,##0"
fs.freeze_panes="C2"; fs.auto_filter.ref=f"A1:O{N_FSN+1}"
fs.column_dimensions["B"].width=18
for c in range(4,16): fs.column_dimensions[L(c)].width=12

# --- README
rd = wb.create_sheet("README",0)
for t in ["Hourly Sales Tracker (sanitized demo)",
 "Purpose: compare Today vs D-1 vs D-2 sales (GMV, units, ASP) up to a cutoff hour and project end-of-day.",
 "Data: fully synthetic (random). FSN codes, titles and values are fictional.",
 "Tabs: Dashboard (KPIs + chart, change cutoff in B2) | Hourly (SUMIFS by hour) | FSN_Summary (SUMIFS/INDEX-MATCH per item) | Raw_* (daily transactions).",
 "Techniques: SUMIFS, INDEX/MATCH, IFERROR, % variance, run-rate projection, chart, filters."]:
    rd.append([t])
rd["A1"].font=Font(bold=True,size=14); rd.column_dimensions["A"].width=120
wb.save("sanitized/Hourly_Sales_Tracker_Demo.xlsx")
print("ok")
