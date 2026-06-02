import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

# Load data
df = pd.read_csv('employees.csv')

# Create workbook
wb = Workbook()

# ── Sheet 1: Raw Data ──
ws1 = wb.active
ws1.title = "Employee Data"

header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill("solid", fgColor="2E75B6")

for col, header in enumerate(df.columns, 1):
    cell = ws1.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")

for row in df.itertuples(index=False):
    ws1.append(list(row))

# ── Sheet 2: Summary ──
ws2 = wb.create_sheet("Summary")

ws2["A1"] = "MIS REPORT SUMMARY"
ws2["A1"].font = Font(bold=True, size=14, color="2E75B6")

summary_data = [
    ["Metric", "Value"],
    ["Total Employees", len(df)],
    ["Total Sales", df["Sales"].sum()],
    ["Average Sales", round(df["Sales"].mean(), 2)],
    ["Average Attendance %", round(df["Attendance"].mean(), 2)],
    ["Average Salary", round(df["Salary"].mean(), 2)],
    ["Top Performer", df.loc[df["Sales"].idxmax(), "Name"]],
]

for row in summary_data:
    ws2.append(row)

for cell in ws2["A"]:
    cell.font = Font(bold=True)
ws2.column_dimensions["A"].width = 25
ws2.column_dimensions["B"].width = 20
ws2["A1"].font = Font(bold=True, size=14, color="2E75B6")

# ── Sheet 3: Chart ──
ws3 = wb.create_sheet("Sales Chart")

ws3.append(["Name", "Sales"])
for _, row in df.iterrows():
    ws3.append([row["Name"], row["Sales"]])

chart = BarChart()
chart.title = "Employee Sales Performance"
chart.y_axis.title = "Sales (₹)"
chart.x_axis.title = "Employee"

data = Reference(ws3, min_col=2, min_row=1, max_row=len(df)+1)
cats = Reference(ws3, min_col=1, min_row=2, max_row=len(df)+1)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.shape = 4
ws3.add_chart(chart, "D2")

# Save
wb.save("MIS_Report.xlsx")
print("✅ MIS Report generated successfully!")