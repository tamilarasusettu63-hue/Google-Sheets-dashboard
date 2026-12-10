"""Builds sales_dashboard.xlsx (opens in Excel and Google Sheets). Sample (synthetic) data, fixed seed."""
import datetime as dt
import numpy as np
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

rng = np.random.default_rng(5)
FONT = "Arial"
BLUE_IN = Font(name=FONT, color="0000FF")                    # hardcoded inputs
BASE = Font(name=FONT)
BOLD = Font(name=FONT, bold=True)
HEAD_FILL = PatternFill("solid", fgColor="1E3A8A")
HEAD_FONT = Font(name=FONT, bold=True, color="FFFFFF")
KPI_FILL = PatternFill("solid", fgColor="EFF6FF")
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="CBD5E1")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
INR = '"₹"#,##0'

N_ORD, N_CUST = 300, 40
REGIONS = ["North", "South", "East", "West"]
CATS = ["Electronics", "Clothing", "Home"]
PRODUCTS = {"Laptop": ("Electronics", 55000), "Headphones": ("Electronics", 3200),
            "T-Shirt": ("Clothing", 700), "Jeans": ("Clothing", 1800),
            "Lamp": ("Home", 1500), "Cushion": ("Home", 450)}
P_WEIGHTS = [0.05, 0.2, 0.25, 0.2, 0.15, 0.15]
SEGMENTS = ["Retail", "Corporate"]

wb = Workbook()
dash = wb.active; dash.title = "Dashboard"
data = wb.create_sheet("Data")
cust = wb.create_sheet("Customers")
notes = wb.create_sheet("Notes")

def header(ws, row, col, labels):
    for i, t in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=t)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ---------------- Customers (lookup table) ----------------
header(cust, 1, 1, ["Customer ID", "Name", "Segment", "City"])
first = ["Asha", "Ravi", "Meena", "John", "Priya", "Kumar", "Sana", "Arjun", "Divya", "Imran"]
cities = ["Chennai", "Bengaluru", "Mumbai", "Delhi"]
for i in range(N_CUST):
    r = i + 2
    vals = [f"C{i+1:03d}", f"{first[i % 10]} {chr(65 + i // 10)}.", SEGMENTS[int(rng.random() < 0.3)], cities[i % 4]]
    for j, v in enumerate(vals):
        c = cust.cell(row=r, column=j + 1, value=v); c.font = BLUE_IN
for col, w in zip("ABCD", [13, 16, 13, 13]): cust.column_dimensions[col].width = w
cust.freeze_panes = "A2"

# ---------------- Data (orders) ----------------
header(data, 1, 1, ["Order ID", "Date", "Customer ID", "Region", "Product", "Category", "Qty", "Unit Price",
                    "Revenue", "Segment", "Size"])
start = dt.date(2026, 1, 1)
dates = sorted(start + dt.timedelta(days=int(d)) for d in rng.integers(0, 334, N_ORD))
prods = list(PRODUCTS)
for i, d in enumerate(dates):
    r = i + 2
    p = prods[rng.choice(len(prods), p=P_WEIGHTS)]
    row_vals = [1001 + i, d, f"C{rng.integers(1, N_CUST + 1):03d}", REGIONS[rng.choice(4, p=[.25, .35, .15, .25])],
                p, PRODUCTS[p][0], int(rng.integers(1, 5)), PRODUCTS[p][1]]
    for j, v in enumerate(row_vals):
        c = data.cell(row=r, column=j + 1, value=v); c.font = BLUE_IN
    data.cell(row=r, column=2).number_format = "dd-mmm-yyyy"
    data.cell(row=r, column=8).number_format = INR
    data.cell(row=r, column=9, value=f"=G{r}*H{r}").number_format = INR
    data.cell(row=r, column=10, value=f"=VLOOKUP(C{r},Customers!$A$2:$D${N_CUST+1},3,FALSE)")
    data.cell(row=r, column=11, value=f'=IF(I{r}>=Dashboard!$C$7,"Big","Regular")')
    for j in (9, 10, 11): data.cell(row=r, column=j).font = BASE
LAST = N_ORD + 1
for col, w in zip("ABCDEFGHIJK", [10, 13, 13, 10, 13, 13, 6, 12, 13, 11, 10]): data.column_dimensions[col].width = w
data.freeze_panes = "A2"
data.auto_filter.ref = f"A1:K{LAST}"
data.conditional_formatting.add(f"K2:K{LAST}", FormulaRule(formula=['$K2="Big"'], fill=PatternFill("solid", bgColor="FDE68A")))

def rng_(col): return f"Data!${col}$2:${col}${LAST}"
REV, DATE, REG, CAT, SEG, SIZE = rng_("I"), rng_("B"), rng_("D"), rng_("F"), rng_("J"), rng_("K")

# ---------------- Dashboard ----------------
dash.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGHIJ", [17, 15, 15, 15, 15, 3, 15, 15, 13, 12]): dash.column_dimensions[col].width = w
dash["A1"] = "Sales Dashboard 2026"; dash["A1"].font = Font(name=FONT, bold=True, size=20, color="1E3A8A")
dash["A2"] = "Sample (synthetic) data. Blue = typed inputs, black = formulas, yellow = cell you can change."
dash["A2"].font = Font(name=FONT, italic=True, color="64748B")

kpis = [("A", "Total revenue", f"=SUM({REV})", INR), ("C", "Orders", f"=COUNTA({rng_('A')})", "#,##0"),
        ("E", "Avg order value", f"=AVERAGE({REV})", INR), ("G", "Big orders", f'=COUNTIF({SIZE},"Big")', "#,##0"),
        ("I", "Top region", "=INDEX($A$11:$A$14,MATCH(MAX($B$11:$B$14),$B$11:$B$14,0))", "@")]
for col, label, f, fmt in kpis:
    nxt = chr(ord(col) + 1)
    dash[f"{col}4"] = label; dash[f"{col}4"].font = Font(name=FONT, size=10, color="64748B")
    dash[f"{col}5"] = f; dash[f"{col}5"].font = Font(name=FONT, bold=True, size=16, color="1E3A8A"); dash[f"{col}5"].number_format = fmt
    for rr in (4, 5):
        for cc in (col, nxt):
            dash[f"{cc}{rr}"].fill = KPI_FILL
dash["A7"] = "Big order threshold"; dash["A7"].font = BOLD
dash["C7"] = 30000; dash["C7"].font = BLUE_IN; dash["C7"].fill = INPUT_FILL; dash["C7"].number_format = INR; dash["C7"].border = BOX
dash["D7"] = "An order at or above this revenue is flagged Big (IF formula in Data!K)"; dash["D7"].font = Font(name=FONT, italic=True, size=9, color="64748B")

def title(cell, text):
    dash[cell] = text; dash[cell].font = Font(name=FONT, bold=True, size=12, color="1E3A8A")

# A. revenue by region
title("A9", "Revenue by region (SUMIFS, COUNTIF)")
header(dash, 10, 1, ["Region", "Revenue", "Orders", "Avg order", "% of total"])
for i, reg in enumerate(REGIONS):
    r = 11 + i
    dash[f"A{r}"] = reg
    dash[f"B{r}"] = f"=SUMIFS({REV},{REG},$A{r})"
    dash[f"C{r}"] = f"=COUNTIF({REG},$A{r})"
    dash[f"D{r}"] = f"=IF(C{r}=0,0,B{r}/C{r})"
    dash[f"E{r}"] = f"=B{r}/$B$15"
dash["A15"] = "Total"; dash["B15"] = "=SUM(B11:B14)"; dash["C15"] = "=SUM(C11:C14)"
dash["D15"] = "=IF(C15=0,0,B15/C15)"; dash["E15"] = "=SUM(E11:E14)"
for r in range(11, 16):
    dash[f"B{r}"].number_format = INR; dash[f"D{r}"].number_format = INR
    dash[f"C{r}"].number_format = "#,##0"; dash[f"E{r}"].number_format = "0.0%"
    for c in "ABCDE":
        dash[f"{c}{r}"].border = BOX; dash[f"{c}{r}"].font = BOLD if r == 15 else BASE

# B. region x category grid (pivot-style)
title("A17", "Region x category (pivot-style SUMIFS)")
header(dash, 18, 1, ["Region"] + CATS + ["Total"])
for i, reg in enumerate(REGIONS):
    r = 19 + i
    dash[f"A{r}"] = reg
    for j, cat in enumerate(CATS):
        col = "BCD"[j]
        dash[f"{col}{r}"] = f"=SUMIFS({REV},{REG},$A{r},{CAT},{col}$18)"
    dash[f"E{r}"] = f"=SUM(B{r}:D{r})"
dash["A23"] = "Total"
for col in "BCDE": dash[f"{col}23"] = f"=SUM({col}19:{col}22)"
for r in range(19, 24):
    for c in "ABCDE":
        dash[f"{c}{r}"].border = BOX; dash[f"{c}{r}"].font = BOLD if (r == 23 or c in "AE") else BASE
        if c != "A": dash[f"{c}{r}"].number_format = INR

# C. segment (via VLOOKUP column)
title("A25", "By customer segment (Segment comes from VLOOKUP)")
header(dash, 26, 1, ["Segment", "Revenue", "Orders", "Avg order"])
for i, sg in enumerate(SEGMENTS):
    r = 27 + i
    dash[f"A{r}"] = sg
    dash[f"B{r}"] = f"=SUMIFS({REV},{SEG},$A{r})"
    dash[f"C{r}"] = f"=COUNTIF({SEG},$A{r})"
    dash[f"D{r}"] = f"=IF(C{r}=0,0,B{r}/C{r})"
dash["A29"] = "Total"; dash["B29"] = "=SUM(B27:B28)"; dash["C29"] = "=SUM(C27:C28)"; dash["D29"] = "=IF(C29=0,0,B29/C29)"
for r in range(27, 30):
    dash[f"B{r}"].number_format = INR; dash[f"D{r}"].number_format = INR; dash[f"C{r}"].number_format = "#,##0"
    for c in "ABCD":
        dash[f"{c}{r}"].border = BOX; dash[f"{c}{r}"].font = BOLD if r == 29 else BASE

# D. monthly trend
title("G9", "Monthly revenue and change")
header(dash, 10, 7, ["Month", "Revenue", "MoM %", "Trend"])
for m in range(11):
    r = 11 + m
    c = dash[f"G{r}"]; c.value = dt.date(2026, m + 1, 1); c.number_format = "mmm yyyy"; c.font = BLUE_IN
    dash[f"H{r}"] = f'=SUMIFS({REV},{DATE},">="&G{r},{DATE},"<"&EDATE(G{r},1))'
    dash[f"H{r}"].number_format = INR
    if m == 0:
        dash[f"I{r}"] = "-"; dash[f"J{r}"] = "-"
        dash[f"I{r}"].alignment = dash[f"J{r}"].alignment = Alignment(horizontal="center")
    else:
        dash[f"I{r}"] = f"=IF(H{r-1}=0,0,H{r}/H{r-1}-1)"; dash[f"I{r}"].number_format = "0.0%"
        dash[f"J{r}"] = f'=IF(I{r}<0,"Down","Up")'
    for cc in "GHIJ":
        dash[f"{cc}{r}"].border = BOX
        if cc != "G": dash[f"{cc}{r}"].font = BASE
dash["G22"] = "Total"; dash["H22"] = "=SUM(H11:H21)"; dash["H22"].number_format = INR
for cc in "GH": dash[f"{cc}22"].font = BOLD; dash[f"{cc}22"].border = BOX
dash["G23"] = "Check vs total revenue:"; dash["G23"].font = Font(name=FONT, italic=True, size=9, color="64748B")
dash["I23"] = '=IF(ROUND(H22-A5,0)=0,"OK","Mismatch")'; dash["I23"].font = BOLD

# conditional formatting
dash.conditional_formatting.add("B11:B14", DataBarRule(start_type="num", start_value=0, end_type="max", color="60A5FA"))
dash.conditional_formatting.add("B19:D22", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="2563EB"))
dash.conditional_formatting.add("I12:I21", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="DC2626", bold=True)))
dash.conditional_formatting.add("J12:J21", FormulaRule(formula=['$J12="Down"'], fill=PatternFill("solid", bgColor="FECACA")))
dash.conditional_formatting.add("J12:J21", FormulaRule(formula=['$J12="Up"'], fill=PatternFill("solid", bgColor="BBF7D0")))

# charts
bar = BarChart(); bar.type = "col"; bar.title = "Revenue by region"; bar.style = 10
bar.add_data(Reference(dash, min_col=2, min_row=10, max_row=14), titles_from_data=True)
bar.set_categories(Reference(dash, min_col=1, min_row=11, max_row=14))
bar.legend = None; bar.height, bar.width = 7.5, 13
bar.y_axis.title = "Revenue (₹)"; bar.y_axis.numFmt = '#,##0'; bar.y_axis.majorGridlines = None
line = LineChart(); line.title = "Monthly revenue"; line.style = 12
line.add_data(Reference(dash, min_col=8, min_row=10, max_row=21), titles_from_data=True)
line.set_categories(Reference(dash, min_col=7, min_row=11, max_row=21))
line.legend = None; line.height, line.width = 7.5, 13
for s in line.series: s.smooth = False
line.y_axis.title = "Revenue (₹)"; line.y_axis.numFmt = '#,##0'; line.x_axis.number_format = "mmm"
for ch in (bar, line):
    ch.roundedCorners = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.title.overlay = False; ch.y_axis.title.overlay = False
dash.add_chart(bar, "A32"); dash.add_chart(line, "G32")
dash.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
dash.page_setup.orientation = "portrait"; dash.page_setup.fitToWidth = 1; dash.page_setup.fitToHeight = 1

# ---------------- Notes ----------------
rows = [
 ("Sales Dashboard: notes", None),
 ("Purpose", "Quick analysis of 300 sample orders (Jan to Nov 2026). The data is synthetic, made for practice."),
 ("", ""),
 ("Where each skill is used", ""),
 ("Sort and filter", "Data sheet: filter arrows on row 1 (Data > Create a filter in Google Sheets). Header row is frozen."),
 ("SUM, AVERAGE, COUNTIF", "Dashboard KPI row and Revenue by region."),
 ("SUMIFS", "Revenue by region, region x category grid, segment table and monthly revenue."),
 ("IF", "Data!K flags Big orders using the threshold in Dashboard!C7. Dashboard trend column flags Up or Down."),
 ("VLOOKUP", "Data!J pulls each customer's Segment from the Customers sheet. XLOOKUP does the same job: =XLOOKUP(C2, Customers!A:A, Customers!C:C)."),
 ("Pivot-style summary", "The region x category grid uses SUMIFS so it updates by formula. See below for a real pivot table."),
 ("Conditional formatting", "Data bars on region revenue, colour scale on the grid, red font on negative MoM, green/red Up/Down cells, amber Big orders."),
 ("", ""),
 ("Assumptions", ""),
 ("Data", "Synthetic. Dates, regions, products and prices are made up, not real sales."),
 ("Big order threshold", "30,000, typed in Dashboard!C7 (yellow). Change it and the Big flags and KPI update."),
 ("Months", "November is the last month with data. December is not included."),
 ("", ""),
 ("Add a real pivot table (Google Sheets)", ""),
 ("1", "Click any cell in the Data sheet, then Insert > Pivot table > Create (new sheet)."),
 ("2", "Rows: Region. Columns: Category. Values: Revenue, Summarize by SUM."),
 ("3", "Compare the result with the region x category grid on the Dashboard. The totals should match."),
 ("", ""),
 ("Colour legend", "Blue text = typed inputs. Black text = formulas. Yellow fill = a cell you can change."),
]
for i, (a, b) in enumerate(rows, start=1):
    notes[f"A{i}"] = a
    if b is not None: notes[f"B{i}"] = b
    notes[f"A{i}"].font = BOLD; notes[f"B{i}"].font = BASE
    notes[f"B{i}"].alignment = Alignment(wrap_text=True, vertical="top"); notes[f"A{i}"].alignment = Alignment(vertical="top", wrap_text=True)
notes["A1"].font = Font(name=FONT, bold=True, size=14, color="1E3A8A")
for i in (4, 13, 18): notes[f"A{i}"].font = Font(name=FONT, bold=True, color="1E3A8A", size=12)
notes.column_dimensions["A"].width = 34; notes.column_dimensions["B"].width = 95

data.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
data.page_setup.orientation = "landscape"; data.page_setup.fitToWidth = 1; data.page_setup.fitToHeight = 0
data.print_title_rows = "1:1"
wb.save("sales_dashboard.xlsx")
print("saved")
