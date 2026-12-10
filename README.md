# Google Sheets Dashboard

## What I did
I built a sales dashboard in a spreadsheet using 300 sample orders and a
separate customer list. I sorted and filtered the data first to get a feel for
it. Then I used formulas to build the dashboard: SUM, AVERAGE and COUNTIF for
the headline numbers, SUMIFS for revenue by region, by category and by month,
and IF to flag big orders and months where revenue went down. I used VLOOKUP
to bring each customer's segment (Retail or Corporate) into the orders sheet
from the Customers sheet. I made a pivot-style table of region by category,
added conditional formatting (data bars, a colour scale and red/green flags),
and finished with two charts. The file is `sales_dashboard.xlsx`, and it
opens in both Excel and Google Sheets.

## Files
- `sales_dashboard.xlsx`  - the workbook (Dashboard, Data, Customers and Notes sheets)
- `build_workbook.py`     - the script that created the workbook and its sample data
- `screenshots/`          - pictures of the dashboard and the data sheet
- `Notes` sheet inside the workbook explains each formula and how to add a real pivot table

## How to open it in Google Sheets
1. Upload `sales_dashboard.xlsx` to Google Drive.
2. Right-click it, then Open with > Google Sheets.
3. Formulas, conditional formatting and charts carry over. If a chart looks different, adjust it with Insert > Chart.

## What I found in the data (sample data, not real)
- Total revenue is 3,124,500 from 300 orders. West and South are almost equal at the top.
- Electronics is about 80% of revenue.
- Only 19 orders are Big (30,000 or more), and they are all laptops, but they make up about 63% of revenue.
- Monthly revenue jumps up and down a lot, because a few laptop orders can change a whole month.

## What I learned
- SUMIFS is the most useful formula for a dashboard, because one formula
  copied across a grid can fill a whole summary table.
- A pivot table and a SUMIFS table give the same answer. The pivot is faster
  to build, and the SUMIFS table updates by formula and is easier to control.
  I built the SUMIFS version and wrote the pivot steps in the Notes sheet.
- VLOOKUP joins two tables by a shared ID, like a join in SQL. It needs the
  exact match option (FALSE), or it can return the wrong row. XLOOKUP does the
  same thing in a simpler way.
- Put assumptions in their own cell. The Big order threshold is one yellow
  cell, so changing it updates the flags and the count without editing any formula.
- Add a check cell. The monthly total is compared with total revenue and shows
  "OK", so I know my formulas agree with each other.
- Conditional formatting helps people spot problems quickly, but too many
  colours can make a dashboard harder to read.
- Percent changes can mislead when the numbers are lumpy. A drop of 73% looked
  scary until I saw it was just one month without a laptop sale.
