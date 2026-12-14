"""
Excel Report Automation
Author: Sivakumar S

Merges every branch sales Excel file in a folder into ONE consolidated,
formatted report with 4 sheets:
  1. All Sales        - every row from every file, with Branch and Amount
  2. By Branch        - total qty and revenue per branch
  3. By Product       - total qty and revenue per product
  4. Monthly Pivot    - revenue by month x branch, with an Excel bar chart

Usage:
    python src/build_report.py <input_folder> <output.xlsx>
"""
import sys
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def load_all(folder):
    frames = []
    for f in sorted(Path(folder).glob("*.xlsx")):
        df = pd.read_excel(f)
        df["Branch"] = f.stem.replace("sales_", "").title()
        frames.append(df)
        print(f"  read {f.name}: {len(df)} rows")
    data = pd.concat(frames, ignore_index=True)
    data["Date"] = pd.to_datetime(data["Date"])
    data["Amount"] = data["Qty"] * data["Unit Price"]
    return data[["Date", "Branch", "Product", "Qty", "Unit Price", "Amount"]]


def style(ws, money_cols=()):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.alignment = Alignment(horizontal="center")
    headers = [c.value for c in ws[1]]
    for i, h in enumerate(headers, 1):
        letter = get_column_letter(i)
        ws.column_dimensions[letter].width = max(14, len(str(h)) + 4)
        if h in money_cols:
            for cell in ws[letter][1:]:
                cell.number_format = "#,##0"
    ws.freeze_panes = "A2"


def add_total_row(ws):
    last = ws.max_row
    ws.cell(row=last + 1, column=1, value="TOTAL").font = Font(bold=True)
    for col in range(2, ws.max_column + 1):
        letter = get_column_letter(col)
        c = ws.cell(row=last + 1, column=col, value=f"=SUM({letter}2:{letter}{last})")
        c.font = Font(bold=True)
        c.number_format = "#,##0"


def build(folder, out):
    data = load_all(folder)
    by_branch = data.groupby("Branch")[["Qty", "Amount"]].sum().reset_index()
    by_product = (data.groupby("Product")[["Qty", "Amount"]].sum()
                  .sort_values("Amount", ascending=False).reset_index())
    pivot = (data.assign(Month=data["Date"].dt.strftime("%Y-%m"))
             .pivot_table(index="Month", columns="Branch", values="Amount", aggfunc="sum", fill_value=0)
             .reset_index())

    with pd.ExcelWriter(out, engine="openpyxl") as w:
        data.to_excel(w, "All Sales", index=False)
        by_branch.to_excel(w, "By Branch", index=False)
        by_product.to_excel(w, "By Product", index=False)
        pivot.to_excel(w, "Monthly Pivot", index=False)

    wb = load_workbook(out)
    style(wb["All Sales"], ["Unit Price", "Amount"])
    for cell in wb["All Sales"]["A"][1:]:
        cell.number_format = "DD-MM-YYYY"
    for name in ["By Branch", "By Product"]:
        style(wb[name], ["Qty", "Amount"])
        add_total_row(wb[name])
    ws = wb["Monthly Pivot"]
    style(ws, [c.value for c in ws[1]][1:])
    chart = BarChart()
    chart.title = "Monthly Revenue by Branch"
    chart.y_axis.title = "Revenue"
    chart.add_data(Reference(ws, min_col=2, max_col=ws.max_column, min_row=1, max_row=ws.max_row), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    chart.width, chart.height = 18, 9
    ws.add_chart(chart, "G2")
    wb.save(out)

    print(f"Merged {len(data)} rows from {data['Branch'].nunique()} branches")
    print(f"Total revenue: {data['Amount'].sum():,.0f}")
    print(f"Saved -> {out}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python src/build_report.py <input_folder> <output.xlsx>")
        sys.exit(1)
    build(sys.argv[1], sys.argv[2])
