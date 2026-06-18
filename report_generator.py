import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font

df = pd.read_csv("input/sales_data.csv")

df["Total"] = df["Quantity"] * df["Price"]

report_path = "reports/sales_report.xlsx"

with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Sales Report", index=False)

wb = load_workbook(report_path)
ws = wb["Sales Report"]

for cell in ws[1]:
    cell.font = Font(bold=True)

wb.save(report_path)

print("Report Generated Successfully!")