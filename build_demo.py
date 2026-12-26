import random, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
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
TODAY_MAX_HOUR = 13

wb = Workbook()
NAVY = "17365D"
BLUE = "2F75B5"
PALE_BLUE = "DDEBF7"
LIGHT = "F3F6FA"
MID_GREY = "64748B"
WHITE = "FFFFFF"
GREEN_FILL = "E2F0D9"
GREEN_FONT = "38761D"
RED_FILL = "FCE4D6"
RED_FONT = "C00000"
THIN_GREY = Side(style="thin", color="D9E2F3")
H = PatternFill("solid", fgColor=NAVY); HF = Font(bold=True, color=WHITE)

def hdr(ws,row,n):
    for c in range(1,n+1):
        x=ws.cell(row,c); x.fill=H; x.font=Font(bold=True,color=WHITE,size=10)
        x.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=30

def variance_colors(ws, cell_range):
    ws.conditional_formatting.add(cell_range, CellIsRule(
        operator="greaterThanOrEqual", formula=["0"],
        fill=PatternFill("solid", fgColor=GREEN_FILL), font=Font(color=GREEN_FONT,bold=True)))
    ws.conditional_formatting.add(cell_range, CellIsRule(
        operator="lessThan", formula=["0"],
        fill=PatternFill("solid", fgColor=RED_FILL), font=Font(color=RED_FONT,bold=True)))

def raw(name, day, maxhour, scale):
    ws = wb.create_sheet(name)
    ws.append(["Order Date","Category","FSN","Title","GMV","Units","Business Date","Hour"])
    hdr(ws,1,8)
    for h in range(0,maxhour+1):
        n = int(hourw[h]*scale*random.uniform(.85,1.15))
        for f in random.choices(range(N_FSN), weights=weight, k=n):
            u = random.choices([1,2,3],[85,12,3])[0]
            ws.append([day, "Book", fsns[f], titles[f], round(price[f]*u*random.uniform(.95,1.0)), u, day, h])
    for r in ws.iter_rows(min_row=2,min_col=1,max_col=1):
        r[0].number_format="yyyy-mm-dd"
    for r in ws.iter_rows(min_row=2,min_col=7,max_col=7):
        r[0].number_format="yyyy-mm-dd"
    for r in range(2,ws.max_row+1):
        ws.cell(r,5).number_format="#,##0"
        ws.cell(r,6).number_format="#,##0"
    for c,w in zip("ABCDEFGH",[14,14,12,20,14,10,16,8]): ws.column_dimensions[c].width=w
    ws.freeze_panes="A2"
    ws.sheet_view.showGridLines=False
    ws.sheet_properties.tabColor="94A3B8"
    table = Table(displayName=name.replace("_",""), ref=f"A1:H{ws.max_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)
    return ws

# --- Executive dashboard
ws = wb.active; ws.title="Dashboard"
ws.sheet_view.showGridLines=False
ws.sheet_properties.tabColor=BLUE
ws.merge_cells("A1:H1")
ws["A1"]="HOURLY SALES TRACKER"
ws["A1"].fill=PatternFill("solid",fgColor=NAVY)
ws["A1"].font=Font(bold=True,size=20,color=WHITE)
ws["A1"].alignment=Alignment(vertical="center")
ws.row_dimensions[1].height=38
ws.merge_cells("A2:H2")
ws["A2"]=f"REPORTING DATE: {today.strftime('%d %b %Y').upper()}  |  D-1 = prior day  |  D-2 = two days prior  |  SYNTHETIC DATA"
ws["A2"].font=Font(size=11,color=MID_GREY,italic=True)
ws["A2"].alignment=Alignment(vertical="center")
ws.row_dimensions[2].height=24

ws["A4"]="CUTOFF HOUR"
ws["A4"].fill=PatternFill("solid",fgColor=BLUE)
ws["A4"].font=Font(bold=True,color=WHITE)
ws["A4"].alignment=Alignment(horizontal="center",vertical="center")
ws["B4"]=13
ws["B4"].fill=PatternFill("solid",fgColor="FFF2CC")
ws["B4"].font=Font(bold=True,size=12,color=NAVY)
ws["B4"].alignment=Alignment(horizontal="center",vertical="center")
ws["B4"].border=Border(left=THIN_GREY,right=THIN_GREY,top=THIN_GREY,bottom=THIN_GREY)
ws.merge_cells("C4:H4")
ws["C4"]=f"Edit the yellow cell (0-{TODAY_MAX_HOUR}) to update all cutoff comparisons."
ws["C4"].font=Font(size=10,color=MID_GREY,italic=True)
ws["C4"].alignment=Alignment(vertical="center")
ws.row_dimensions[4].height=28
cutoff_validation=DataValidation(type="whole",operator="between",formula1="0",formula2=str(TODAY_MAX_HOUR))
cutoff_validation.error=f"Enter a whole hour from 0 to {TODAY_MAX_HOUR}."
cutoff_validation.errorTitle="Invalid cutoff hour"
cutoff_validation.prompt=f"Today's synthetic data is available through hour {TODAY_MAX_HOUR}."
cutoff_validation.promptTitle="Cutoff hour"
cutoff_validation.showErrorMessage=True
cutoff_validation.showInputMessage=True
ws.add_data_validation(cutoff_validation)
cutoff_validation.add(ws["B4"])

ws.merge_cells("A6:H6")
ws["A6"]="SALES PERFORMANCE AT SELECTED CUTOFF"
ws["A6"].fill=PatternFill("solid",fgColor=NAVY)
ws["A6"].font=Font(bold=True,color=WHITE,size=11)
ws["A6"].alignment=Alignment(vertical="center")
ws.row_dimensions[6].height=25
today_label=today.strftime("%d %b")
d1_label=(today-dt.timedelta(1)).strftime("%d %b")
d2_label=(today-dt.timedelta(2)).strftime("%d %b")
for c,label in enumerate(["Metric",f"Today - {today_label}",f"D-1 - {d1_label}",f"D-2 - {d2_label}","vs D-1","vs D-2",f"D-1 full day - {d1_label}","Today EOD estimate"],1):
    ws.cell(7,c,label)
hdr(ws,7,8)
ws.row_dimensions[7].height=40

def tot(sheet,col,cut=True):
    if cut: return f"=SUMIFS({sheet}!${col}:${col},{sheet}!$H:$H,\"<=\"&$B$4)"
    return f"=SUM({sheet}!${col}:${col})"
ws["A8"]="GMV"; ws["B8"]=tot("Raw_Today","E"); ws["C8"]=tot("Raw_D1","E"); ws["D8"]=tot("Raw_D2","E")
ws["A9"]="Units"; ws["B9"]=tot("Raw_Today","F"); ws["C9"]=tot("Raw_D1","F"); ws["D9"]=tot("Raw_D2","F")
ws["A10"]="ASP"; 
for c in "BCD": ws[f"{c}10"]=f"=IFERROR({c}8/{c}9,0)"
for r in (8,9,10):
    ws[f"E{r}"]=f"=IFERROR(B{r}/C{r}-1,0)"; ws[f"F{r}"]=f"=IFERROR(B{r}/D{r}-1,0)"
    ws[f"E{r}"].number_format=ws[f"F{r}"].number_format="0.0%"
ws["G8"]=tot("Raw_D1","E",False); ws["G9"]=tot("Raw_D1","F",False)
ws["H8"]="=IFERROR(B8*G8/C8,0)"; ws["H9"]="=IFERROR(B9*G9/C9,0)"
for c in "BCDGH":
    ws[f"{c}8"].number_format="#,##0"
    ws[f"{c}9"].number_format="#,##0"
    ws[f"{c}10"].number_format="#,##0.00"
for r in range(8,11):
    ws.row_dimensions[r].height=27
    ws[f"A{r}"].fill=PatternFill("solid",fgColor=PALE_BLUE)
    ws[f"A{r}"].font=Font(bold=True,color=NAVY)
    ws[f"A{r}"].alignment=Alignment(vertical="center")
    for c in range(2,9):
        cell=ws.cell(r,c)
        cell.alignment=Alignment(horizontal="center",vertical="center")
        cell.border=Border(bottom=THIN_GREY)
        if c == 2: cell.fill=PatternFill("solid",fgColor=LIGHT)
ws["H8"].fill=PatternFill("solid",fgColor=GREEN_FILL)
ws["H9"].fill=PatternFill("solid",fgColor=GREEN_FILL)
variance_colors(ws,"E8:F10")
ws.merge_cells("A12:H12")
ws["A12"]="HOURLY GMV TREND  |  Today is shown through the selected cutoff; D-1 and D-2 show the full day"
ws["A12"].fill=PatternFill("solid",fgColor=NAVY)
ws["A12"].font=Font(bold=True,color=WHITE,size=11)
ws["A12"].alignment=Alignment(vertical="center",wrap_text=True)
ws.row_dimensions[12].height=30
for c,w in zip("ABCDEFGH",[18,18,18,18,12,12,18,18]): ws.column_dimensions[c].width=w
ws.merge_cells("A33:H34")
ws["A33"]="HOW TO READ THIS: Green variance = above the comparison day; red = below. Today estimate scales GMV and units by D-1's full-day-to-cutoff ratio. Synthetic data only—use this demo to explore the layout, not for business decisions."
ws["A33"].fill=PatternFill("solid",fgColor=LIGHT)
ws["A33"].font=Font(size=10,color=MID_GREY,italic=True)
ws["A33"].alignment=Alignment(wrap_text=True,vertical="center")
ws.row_dimensions[33].height=30
ws.row_dimensions[34].height=24
ws.freeze_panes="B7"

# --- raw sheets
raw("Raw_Today", today, TODAY_MAX_HOUR, 55)
raw("Raw_D1", today-dt.timedelta(1), 23, 55)
raw("Raw_D2", today-dt.timedelta(2), 23, 55)

# --- Hourly comparison
hs = wb.create_sheet("Hourly")
hs.sheet_view.showGridLines=False
hs.sheet_properties.tabColor=BLUE
hs.append(["Hour","Today GMV","D-1 GMV","D-2 GMV","Today Units","D-1 Units","D-2 Units"]); hdr(hs,1,7)
for h in range(24):
    r=h+2
    hs.append([h]+[f'=IF($A{r}<=Dashboard!$B$4,SUMIFS(Raw_Today!$E:$E,Raw_Today!$H:$H,$A{r}),"")',
                   f"=SUMIFS(Raw_D1!$E:$E,Raw_D1!$H:$H,$A{r})",
                   f"=SUMIFS(Raw_D2!$E:$E,Raw_D2!$H:$H,$A{r})"]
                 +[f"=SUMIFS({s}!$F:$F,{s}!$H:$H,$A{r})" for s in ("Raw_Today","Raw_D1","Raw_D2")])
    hs.cell(r,5, f'=IF($A{r}<=Dashboard!$B$4,SUMIFS(Raw_Today!$F:$F,Raw_Today!$H:$H,$A{r}),"")')
hs.append(["Total"]+[f"=SUM({L(c)}2:{L(c)}25)" for c in range(2,8)])
for r in range(2,27):
    for c in range(2,8): hs.cell(r,c).number_format="#,##0"
    if r < 26: hs.cell(r,1).number_format='0" h"'
for c,w in zip("ABCDEFG",[12,16,16,16,16,16,16]): hs.column_dimensions[c].width=w
hs.freeze_panes="B2"
hs.auto_filter.ref="A1:G25"
for c in range(1,8): hs.cell(26,c).fill=PatternFill("solid",fgColor=PALE_BLUE); hs.cell(26,c).font=Font(bold=True,color=NAVY)

ch = LineChart(); ch.title="Hourly GMV"; ch.y_axis.title="GMV"; ch.x_axis.title="Hour"; ch.height=9; ch.width=22
ch.style=13
ch.display_blanks="gap"
ch.legend.position="b"
ch.y_axis.numFmt="#,##0"
ch.add_data(Reference(hs,min_col=2,max_col=4,min_row=1,max_row=25),titles_from_data=True)
ch.set_categories(Reference(hs,min_col=1,min_row=2,max_row=25))
for series,color in zip(ch.series,[BLUE,"70AD47","A5A5A5"]):
    series.graphicalProperties.line.solidFill=color
    series.graphicalProperties.line.width=26000
    series.smooth=False
wb["Dashboard"].add_chart(ch,"A13")

# --- FSN summary
fs = wb.create_sheet("FSN_Summary")
fs.sheet_view.showGridLines=False
fs.sheet_properties.tabColor=BLUE
fs.append(["FSN","Title","Category","GMV Today","Units Today","ASP Today","GMV D-1","Units D-1","GMV D-2","Units D-2",
           "GMV vs D-1","Units vs D-1","GMV vs D-2","D-1 Full-day GMV","GMV Estimate"]); hdr(fs,1,15)
for i in range(N_FSN):
    r=i+2
    cut=lambda s,c: f"=SUMIFS({s}!${c}:${c},{s}!$C:$C,$A{r},{s}!$H:$H,\"<=\"&Dashboard!$B$4)"
    fs.append([fsns[i], f"=INDEX(Raw_D1!$D:$D,MATCH($A{r},Raw_D1!$C:$C,0))", fcat[i],
        cut("Raw_Today","E"), cut("Raw_Today","F"), f"=IFERROR(D{r}/E{r},0)",
        cut("Raw_D1","E"), cut("Raw_D1","F"), cut("Raw_D2","E"), cut("Raw_D2","F"),
        f"=IFERROR(D{r}/G{r}-1,0)", f"=IFERROR(E{r}/H{r}-1,0)", f"=IFERROR(D{r}/I{r}-1,0)",
        f"=SUMIFS(Raw_D1!$E:$E,Raw_D1!$C:$C,$A{r})", f"=IFERROR(D{r}*N{r}/G{r},0)"])
    for c in (4,7,9,14,15): fs.cell(r,c).number_format="#,##0"
    for c in (5,8,10): fs.cell(r,c).number_format="#,##0"
    fs.cell(r,6).number_format="#,##0.00"
    for c in (11,12,13): fs.cell(r,c).number_format="0.0%"
fs.freeze_panes="D2"; fs.auto_filter.ref=f"A1:O{N_FSN+1}"
fs.column_dimensions["A"].width=12
fs.column_dimensions["B"].width=20
fs.column_dimensions["C"].width=16
for c in range(4,16): fs.column_dimensions[L(c)].width=15
fs.row_dimensions[1].height=42
variance_colors(fs,f"K2:M{N_FSN+1}")
fs.auto_filter.ref=f"A1:O{N_FSN+1}"

# --- Quick guide
rd = wb.create_sheet("Guide")
rd.sheet_view.showGridLines=False
rd.sheet_properties.tabColor="70AD47"
rd.merge_cells("A1:B1")
rd["A1"]="HOW TO USE THIS TRACKER"
rd["A1"].fill=PatternFill("solid",fgColor=NAVY)
rd["A1"].font=Font(bold=True,size=16,color=WHITE)
rd["A1"].alignment=Alignment(vertical="center")
rd.row_dimensions[1].height=34
guide_rows=[
    ("Purpose","Compare GMV, units, and ASP for today against the prior two days, then view a simple end-of-day estimate."),
    ("Comparison days","D-1 is the prior day; D-2 is two days prior. The reporting date is shown on the Dashboard."),
    ("Cutoff",f"On Dashboard, change the yellow cutoff-hour cell (0-{TODAY_MAX_HOUR}). All cutoff comparisons update from that hour."),
    ("Variances","Green means above the comparison day; red means below. Values are percentage changes."),
    ("Estimate","Today's estimate scales results to the cutoff by D-1's full-day-to-cutoff ratio. It is directional, not a forecast."),
    ("Tabs","Dashboard is the leadership view; Hourly shows the hourly trend; FSN_Summary shows item-level detail; Raw_* contains generated transactions."),
    ("Data note","All data is randomly generated and fictional. Do not interpret it as real company or customer data."),
]
rd.append(["Topic","Explanation"])
hdr(rd,2,2)
for topic,explanation in guide_rows: rd.append([topic,explanation])
for r in range(3,3+len(guide_rows)):
    rd.cell(r,1).fill=PatternFill("solid",fgColor=PALE_BLUE)
    rd.cell(r,1).font=Font(bold=True,color=NAVY)
    for c in range(1,3):
        rd.cell(r,c).alignment=Alignment(vertical="top",wrap_text=True)
        rd.cell(r,c).border=Border(bottom=THIN_GREY)
    rd.row_dimensions[r].height=38
rd.column_dimensions["A"].width=18
rd.column_dimensions["B"].width=100
rd.freeze_panes="A3"

wb.active=wb.sheetnames.index("Dashboard")
wb.calculation.fullCalcOnLoad=True
wb.calculation.forceFullCalc=True
wb.save("sanitized/Hourly_Sales_Tracker_Executive_Demo.xlsx")
print("ok")
