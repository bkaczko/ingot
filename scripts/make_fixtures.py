"""Builds tests/fixtures/openpyxl-budget.xlsx. Run with any Python that has openpyxl.

ironcalc-budget.xlsx is the same workbook after IronCalc calculated and saved it, so its formulas have cached values.
"""
import datetime, openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Budget"
ws.append(["Category", "Jan", "Feb", "Total", "Share"])
for row in [("Rent", 1500, 1500), ("Food", 420.5, 380.25), ("Fun", 200, 260)]:
    ws.append(row)
for r in range(2, 5):
    ws[f"D{r}"] = f"=SUM(B{r}:C{r})"
    ws[f"E{r}"] = f"=D{r}/SUM($D$2:$D$4)"
    for c in "BCD":
        ws[f"{c}{r}"].number_format = '"$"#,##0.00'
    ws[f"E{r}"].number_format = "0.0%"
ws["A6"], ws["B6"] = "Paid on", datetime.date(2026, 1, 31)
ws["B6"].number_format = "yyyy-mm-dd"
ws["A7"], ws["B7"] = "Reviewed", True
ws["A2"].comment = Comment("fixed lease", "me")
chart = BarChart()
chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
ws.add_chart(chart, "G2")
s2 = wb.create_sheet("Net Worth")
s2["A1"], s2["B1"] = "Checking", 5200
s2["A2"], s2["B2"] = "Budget total", "=SUM(Budget!D2:D4)"
wb.save("tests/fixtures/openpyxl-budget.xlsx")
