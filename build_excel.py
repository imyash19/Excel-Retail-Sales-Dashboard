import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo

df = pd.read_csv("data/sales_data.csv")
regions = sorted(df.Region.unique())
categories = sorted(df.Category.unique())
months = sorted(df.OrderDate.str[:7].unique())

wb = Workbook()

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True, name="Arial")
TITLE_FONT = Font(bold=True, size=16, name="Arial", color="1F4E78")
LABEL_FONT = Font(bold=True, name="Arial")
BODY_FONT = Font(name="Arial")
thin = Side(style="thin", color="D9D9D9")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

# ---------- Raw Data sheet ----------
ws = wb.active
ws.title = "Raw Data"
for c, col in enumerate(df.columns, 1):
    cell = ws.cell(row=1, column=c, value=col)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
for r, row in enumerate(df.itertuples(index=False), 2):
    for c, val in enumerate(row, 1):
        ws.cell(row=r, column=c, value=val).font = BODY_FONT
for c, col in enumerate(df.columns, 1):
    ws.column_dimensions[get_column_letter(c)].width = max(12, len(col)+4)

last_row = len(df) + 1
tab = Table(displayName="SalesData", ref=f"A1:L{last_row}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
ws.add_table(tab)
ws.freeze_panes = "A2"

# ---------- Summary sheet ----------
ws2 = wb.create_sheet("Summary")
ws2["B2"] = "Retail Sales Performance — Summary Dashboard"
ws2["B2"].font = TITLE_FONT

# KPI cards
ws2["B4"] = "Total Revenue"; ws2["B5"] = "=SUM('Raw Data'!J2:J%d)" % last_row
ws2["D4"] = "Total Profit"; ws2["D5"] = "=SUM('Raw Data'!L2:L%d)" % last_row
ws2["F4"] = "Total Orders"; ws2["F5"] = "=COUNTA('Raw Data'!A2:A%d)" % last_row
ws2["H4"] = "Avg Order Value"; ws2["H5"] = "=H5" if False else "=B5/F5"
for cell in ["B4","D4","F4","H4"]:
    ws2[cell].font = LABEL_FONT
for cell in ["B5","D5","F5","H5"]:
    ws2[cell].font = Font(bold=True, size=14, name="Arial", color="1F4E78")
ws2["B5"].number_format = '"₹"#,##0'
ws2["D5"].number_format = '"₹"#,##0'
ws2["H5"].number_format = '"₹"#,##0'

# Region x Category revenue matrix (SUMIFS)
start_row = 8
ws2.cell(row=start_row, column=2, value="Revenue by Region & Category").font = LABEL_FONT
hdr_row = start_row + 1
ws2.cell(row=hdr_row, column=2, value="Region")
for j, cat in enumerate(categories, start=3):
    ws2.cell(row=hdr_row, column=j, value=cat)
ws2.cell(row=hdr_row, column=3+len(categories), value="Total")
for c in range(2, 4+len(categories)):
    cell = ws2.cell(row=hdr_row, column=c)
    cell.font = HEADER_FONT; cell.fill = HEADER_FILL; cell.border = BORDER

for i, reg in enumerate(regions):
    r = hdr_row + 1 + i
    ws2.cell(row=r, column=2, value=reg).font = BODY_FONT
    for j, cat in enumerate(categories, start=3):
        col_letter = get_column_letter(j)
        formula = (f"=SUMIFS('Raw Data'!$J$2:$J${last_row},"
                   f"'Raw Data'!$C$2:$C${last_row},$B{r},"
                   f"'Raw Data'!$E$2:$E${last_row},{col_letter}${hdr_row})")
        cell = ws2.cell(row=r, column=j, value=formula)
        cell.number_format = '"₹"#,##0'
        cell.border = BORDER
    total_col = 3+len(categories)
    tot_formula = f"=SUM({get_column_letter(3)}{r}:{get_column_letter(2+len(categories))}{r})"
    cell = ws2.cell(row=r, column=total_col, value=tot_formula)
    cell.number_format = '"₹"#,##0'; cell.font = LABEL_FONT; cell.border = BORDER

table_bottom = hdr_row + len(regions)

# Monthly revenue trend
mstart = table_bottom + 3
ws2.cell(row=mstart, column=2, value="Monthly Revenue Trend").font = LABEL_FONT
ws2.cell(row=mstart+1, column=2, value="Month").font = HEADER_FONT
ws2.cell(row=mstart+1, column=3, value="Revenue").font = HEADER_FONT
ws2.cell(row=mstart+1, column=2).fill = HEADER_FILL
ws2.cell(row=mstart+1, column=3).fill = HEADER_FILL
for i, m in enumerate(months):
    r = mstart+2+i
    ws2.cell(row=r, column=2, value=m)
    formula = (f"=SUMPRODUCT(('Raw Data'!$B$2:$B${last_row}>=DATE({m[:4]},{int(m[5:7])},1))*"
               f"('Raw Data'!$B$2:$B${last_row}<EDATE(DATE({m[:4]},{int(m[5:7])},1),1))*"
               f"'Raw Data'!$J$2:$J${last_row})")
    cell = ws2.cell(row=r, column=3, value=formula)
    cell.number_format = '"₹"#,##0'
month_bottom = mstart+1+len(months)

# Sales rep leaderboard
lstart = mstart
ws2.cell(row=lstart, column=6, value="Sales Rep Leaderboard").font = LABEL_FONT
ws2.cell(row=lstart+1, column=6, value="Rep").font = HEADER_FONT
ws2.cell(row=lstart+1, column=7, value="Revenue").font = HEADER_FONT
ws2.cell(row=lstart+1, column=8, value="Profit").font = HEADER_FONT
for c in (6,7,8):
    ws2.cell(row=lstart+1, column=c).fill = HEADER_FILL
reps = sorted(df.SalesRep.unique())
for i, rep in enumerate(reps):
    r = lstart+2+i
    ws2.cell(row=r, column=6, value=rep)
    ws2.cell(row=r, column=7, value=f"=SUMIF('Raw Data'!$D$2:$D${last_row},F{r},'Raw Data'!$J$2:$J${last_row})").number_format='"₹"#,##0'
    ws2.cell(row=r, column=8, value=f"=SUMIF('Raw Data'!$D$2:$D${last_row},F{r},'Raw Data'!$L$2:$L${last_row})").number_format='"₹"#,##0'

for col, w in zip("BCDEFGH",[16,14,14,14,16,14,14]):
    ws2.column_dimensions[col].width = w

# ---- Charts ----
bar = BarChart()
bar.title = "Revenue by Region & Category"
bar.y_axis.title = "Revenue (₹)"
bar.style = 10
data_ref = Reference(ws2, min_col=3, max_col=2+len(categories), min_row=hdr_row, max_row=table_bottom)
cats_ref = Reference(ws2, min_col=2, min_row=hdr_row+1, max_row=table_bottom)
bar.add_data(data_ref, titles_from_data=True)
bar.set_categories(cats_ref)
bar.width, bar.height = 16, 9
ws2.add_chart(bar, f"B{table_bottom+2+len(months)+3}")

line = LineChart()
line.title = "Monthly Revenue Trend"
line.style = 12
data_ref2 = Reference(ws2, min_col=3, min_row=mstart+1, max_row=month_bottom)
cats_ref2 = Reference(ws2, min_col=2, min_row=mstart+2, max_row=month_bottom)
line.add_data(data_ref2, titles_from_data=True)
line.set_categories(cats_ref2)
line.width, line.height = 16, 9
ws2.add_chart(line, f"F{table_bottom+2+len(months)+3}")

pie = PieChart()
pie.title = "Revenue Share by Category"
tot_row_start = hdr_row+1
cat_ref = Reference(ws2, min_col=3, max_col=2+len(categories), min_row=hdr_row, max_row=hdr_row)
# use total-per-category via a small helper table instead
helper_row = table_bottom + 2
ws2.cell(row=helper_row, column=2, value="Category Totals").font = LABEL_FONT
for j, cat in enumerate(categories):
    ws2.cell(row=helper_row+1+j, column=2, value=cat)
    col_letter = get_column_letter(3+j)
    formula = f"=SUM({col_letter}{hdr_row+1}:{col_letter}{table_bottom})"
    ws2.cell(row=helper_row+1+j, column=3, value=formula).number_format='"₹"#,##0'
pie_data = Reference(ws2, min_col=3, min_row=helper_row+1, max_row=helper_row+len(categories))
pie_cats = Reference(ws2, min_col=2, min_row=helper_row+1, max_row=helper_row+len(categories))
pie.add_data(pie_data)
pie.set_categories(pie_cats)
pie.width, pie.height = 12, 9
ws2.add_chart(pie, f"J{table_bottom+2}")

wb.save("Retail_Sales_Dashboard.xlsx")
print("saved")
