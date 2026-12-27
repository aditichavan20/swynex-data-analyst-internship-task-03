"""Step 2 - Build Excel workbook: Data, Dashboard (dropdown filters + formulas + charts), Reconciliation."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import LineChart, BarChart, Reference
from kpi_baseline import kpis

c = pd.read_csv("data/processed/retail-sales-clean.csv")
F = "Arial"; BLUE = Font(name=F, color="0000FF"); B = Font(name=F, bold=True); N = Font(name=F)
HDR = PatternFill("solid", fgColor="14213D"); HF = Font(name=F, bold=True, color="FFFFFF")
YEL = PatternFill("solid", fgColor="FFFF00")
wb = Workbook()

# ---------- Data ----------
ds = wb.active; ds.title = "Data"
cols = ["order_id","date","region","category","quantity","unit_price","unit_cost","returned","month","revenue","cogs"]
for j, h in enumerate(cols, 1):
    x = ds.cell(1, j, h); x.font = HF; x.fill = HDR
for i, r in enumerate(c.itertuples(index=False), 2):
    vals = [r.order_id, pd.Timestamp(r.date).to_pydatetime(), r.region, r.category, r.quantity, r.unit_price, r.unit_cost, r.returned, r.month]
    for j, v in enumerate(vals, 1): ds.cell(i, j, v).font = N
    ds.cell(i, 2).number_format = "yyyy-mm-dd"
    ds.cell(i, 10, f"=E{i}*F{i}").font = N; ds.cell(i, 11, f"=E{i}*G{i}").font = N
    for j in (6, 7, 10, 11): ds.cell(i, j).number_format = "#,##0.00"
L = len(c) + 1
for col, w in zip("ABCDEFGHIJK", [11,12,9,13,9,11,11,9,10,12,12]): ds.column_dimensions[col].width = w
ds.freeze_panes = "A2"; ds.auto_filter.ref = f"A1:K{L}"
R = lambda col: f"Data!${col}$2:${col}${L}"

# ---------- Dashboard ----------
d = wb.create_sheet("Dashboard", 0)
d["A1"] = "Retail KPI Dashboard - SYNTHETIC practice data"; d["A1"].font = Font(name=F, bold=True, size=16)
d["A2"] = f'="Date range: "&TEXT(MIN(Data!$B$2:$B${L}),"yyyy-mm-dd")&" to "&TEXT(MAX(Data!$B$2:$B${L}),"yyyy-mm-dd")&"  |  Amounts in source units (currency not specified in source)"'
d["A2"].font = N
d["A3"] = "Choose filters (yellow cells) - dropdowns. Select All to clear a filter."; d["A3"].font = Font(name=F, italic=True)
d["A4"], d["B4"] = "Region", "All"; d["A5"], d["B5"] = "Month", "All"
for a in ("A4", "A5"): d[a].font = B
for a in ("B4", "B5"): d[a].fill = YEL; d[a].font = BLUE
dv1 = DataValidation(type="list", formula1='"All,East,North,South,West"', allow_blank=False)
months = sorted(c.month.unique())
dv2 = DataValidation(type="list", formula1='"All,' + ",".join(months) + '"', allow_blank=False)
d.add_data_validation(dv1); d.add_data_validation(dv2); dv1.add("B4"); dv2.add("B5")
d["D4"] = '=IF(B4="All","*",B4)'; d["D5"] = '=IF(B5="All","*",B5)'
d["C4"], d["C5"] = "criteria ->", "criteria ->"
for a in ("C4","C5","D4","D5"): d[a].font = Font(name=F, color="808080", size=9)
rc, mc = "$D$4", "$D$5"
base = f"{R('C')},{rc},{R('I')},{mc}"
d["A7"], d["B7"], d["C7"], d["D7"] = "Net sales", "Gross profit", "Margin %", "Return rate"
d["A8"] = f"=SUMIFS({R('J')},{base},{R('H')},0)"
d["B8"] = f"=A8-SUMIFS({R('K')},{base},{R('H')},0)"
d["C8"] = "=IF(A8=0,0,B8/A8)"
d["D8"] = f"=IF(COUNTIFS({base})=0,0,COUNTIFS({base},{R('H')},1)/COUNTIFS({base}))"
d["A9"] = f'=COUNTIFS({base})'; d["B9"] = "<- orders in selection"
d["A10"] = '=IF(A9=0,"NO DATA for the selected filters - use All to reset","")'; d["A10"].font = Font(name=F, bold=True, color="C00000")
for a in ("A7","B7","C7","D7"): d[a].font = HF; d[a].fill = HDR; d[a].alignment = Alignment(horizontal="center")
for a, nf in (("A8","#,##0"),("B8","#,##0"),("C8","0.0%"),("D8","0.0%")):
    d[a].number_format = nf; d[a].font = Font(name=F, bold=True, size=16); d[a].alignment = Alignment(horizontal="center")
d["A9"].font = N; d["B9"].font = Font(name=F, color="808080", size=9)
# chart tables
d["A13"], d["B13"], d["C13"] = "Month (Region filter applies)", "Net sales", "Gross profit"
for i, m in enumerate(months, 14):
    d.cell(i, 1, m).font = N
    cr = f"{R('C')},{rc},{R('I')},$A{i}"
    d.cell(i, 2, f"=SUMIFS({R('J')},{cr},{R('H')},0)"); d.cell(i, 3, f"=B{i}-SUMIFS({R('K')},{cr},{R('H')},0)")
    for j in (2, 3): d.cell(i, j).number_format = "#,##0"; d.cell(i, j).font = N
cats = sorted(c.category.unique()); r0 = 14 + len(months) + 2
d.cell(r0, 1, "Category (both filters apply)"); d.cell(r0, 2, "Net sales"); d.cell(r0, 3, "Gross profit"); d.cell(r0, 4, "Margin %")
for i, k in enumerate(cats, r0 + 1):
    d.cell(i, 1, k).font = N
    cr = f"{base},{R('D')},$A{i}"
    d.cell(i, 2, f"=SUMIFS({R('J')},{cr},{R('H')},0)"); d.cell(i, 3, f"=B{i}-SUMIFS({R('K')},{cr},{R('H')},0)")
    d.cell(i, 4, f"=IF(B{i}=0,0,C{i}/B{i})")
    for j, nf in ((2,"#,##0"),(3,"#,##0"),(4,"0.0%")): d.cell(i, j).number_format = nf; d.cell(i, j).font = N
regs = ["East","North","South","West"]; r1 = r0 + len(cats) + 3
d.cell(r1, 1, "Region (Month filter applies)"); d.cell(r1, 2, "Net sales")
for i, g in enumerate(regs, r1 + 1):
    d.cell(i, 1, g).font = N
    d.cell(i, 2, f"=SUMIFS({R('J')},{R('C')},$A{i},{R('I')},{mc},{R('H')},0)"); d.cell(i, 2).number_format = "#,##0"; d.cell(i, 2).font = N
for rr in (13, r0, r1):
    for j in range(1, 5):
        x = d.cell(rr, j)
        if x.value: x.font = HF; x.fill = HDR
def style(ch, title):
    ch.title = title; ch.roundedCorners = False; ch.legend.overlay = False; ch.title.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 7.5; ch.width = 13
lc = LineChart(); style(lc, "Monthly net sales & gross profit")
lc.add_data(Reference(d, min_col=2, max_col=3, min_row=13, max_row=13 + len(months)), titles_from_data=True)
lc.set_categories(Reference(d, min_col=1, min_row=14, max_row=13 + len(months))); d.add_chart(lc, "F2")
bc = BarChart(); style(bc, "Category margin %"); bc.legend = None
bc.add_data(Reference(d, min_col=4, min_row=r0, max_row=r0 + len(cats)), titles_from_data=True)
bc.set_categories(Reference(d, min_col=1, min_row=r0 + 1, max_row=r0 + len(cats))); bc.y_axis.number_format = "0%"; d.add_chart(bc, "F18")
rb = BarChart(); style(rb, "Regional comparison - net sales"); rb.legend = None
rb.add_data(Reference(d, min_col=2, min_row=r1, max_row=r1 + 4), titles_from_data=True)
rb.set_categories(Reference(d, min_col=1, min_row=r1 + 1, max_row=r1 + 4)); d.add_chart(rb, "F34")
d.column_dimensions["A"].width = 30
for col in "BCD": d.column_dimensions[col].width = 16

# ---------- Reconciliation (matches dashboard-validation.xlsx template columns A-E) ----------
z = wb.create_sheet("Reconciliation")
z.merge_cells("A1:E1"); z["A1"] = "SWYNEX TECHNOLOGIES | DASHBOARD VALIDATION"; z["A1"].font = Font(name=F, bold=True, size=13)
z["A2"] = "expected_* = independent pandas baseline (scripts/kpi_baseline.py, independent pandas calculation checked against completed Task 02 totals, hardcoded, blue). actual_* = live SUMIFS on Data sheet (black). Tolerance 0.005."
z["A2"].font = Font(name=F, italic=True, size=9)
heads = ["filter","expected_net_sales","actual_net_sales","difference","status","region_criteria","month_criteria",
         "expected_gross_profit","actual_gross_profit","gp_diff","gp_status","expected_return_rate","actual_return_rate","rr_diff","rr_status"]
for j, h in enumerate(heads, 1):
    x = z.cell(3, j, h); x.font = HF; x.fill = HDR
cases = [("All","All","All")] + [(g,g,"All") for g in regs] + [(m,"All",m) for m in months] + \
        [(f"{g} | {m}", g, m) for g in regs for m in months]
for i, (name, g, m) in enumerate(cases, 4):
    sub = c[(c.region == g if g != "All" else True) & (c.month == m if m != "All" else True)] if (g != "All" or m != "All") else c
    k = kpis(sub)
    z.cell(i, 1, name).font = N
    z.cell(i, 6, "*" if g == "All" else g).font = N; z.cell(i, 7, "*" if m == "All" else m).font = N
    b = f"{R('C')},$F{i},{R('I')},$G{i}"
    z.cell(i, 2, float(k["net_sales"])).font = BLUE
    z.cell(i, 3, f"=SUMIFS({R('J')},{b},{R('H')},0)")
    z.cell(i, 4, f"=C{i}-B{i}"); z.cell(i, 5, f'=IF(ABS(D{i})<0.005,"PASS","FAIL")')
    z.cell(i, 8, float(k["gross_profit"])).font = BLUE
    z.cell(i, 9, f"=C{i}-SUMIFS({R('K')},{b},{R('H')},0)")
    z.cell(i, 10, f"=I{i}-H{i}"); z.cell(i, 11, f'=IF(ABS(J{i})<0.005,"PASS","FAIL")')
    z.cell(i, 12, float(k["return_rate"])).font = BLUE
    z.cell(i, 13, f"=COUNTIFS({b},{R('H')},1)/COUNTIFS({b})")
    z.cell(i, 14, f"=M{i}-L{i}"); z.cell(i, 15, f'=IF(ABS(N{i})<0.000001,"PASS","FAIL")')
    for j in (2,3,4,8,9,10): z.cell(i, j).number_format = "#,##0.00"
    for j in (12,13): z.cell(i, j).number_format = "0.00%"
    z.cell(i, 14).number_format = "0.0000%"
    for j in (3,4,5,9,10,11,13,14,15): z.cell(i, j).font = N
last = 3 + len(cases)
z.cell(last + 2, 1, "Overall result").font = B
z.cell(last + 2, 2, f'=IF(COUNTIF(E4:E{last},"FAIL")+COUNTIF(K4:K{last},"FAIL")+COUNTIF(O4:O{last},"FAIL")=0,"ALL "&COUNTA(A4:A{last})&" FILTERS RECONCILE","MISMATCH FOUND")').font = B
z.freeze_panes = "B4"
z.column_dimensions["A"].width = 18
for col in "BCDEFGHIJKLMNO": z.column_dimensions[col].width = 17
wb.save("dashboard/kpi-dashboard-workbook.xlsx"); print("saved", len(cases), "reconciliation cases")
