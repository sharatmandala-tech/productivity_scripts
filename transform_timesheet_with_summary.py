#!/usr/bin/env python3
"""
transform_timesheet_with_summary.py

Usage:
    python3 transform_timesheet_with_summary.py

Inputs (expected in same folder):
 - New_PM_Time_Sheet_Report.xlsx
 - Project.xlsx     (Sheet1 must contain Week Start Date, Period, Week, PRJ, Project type, Loyalty PRJ, Loyalty Project Type)

Output:
 - Merch Timesheet_YYYYMMDD_HHMMSS.xlsx

What this version adds:
 - Creates a second worksheet named "summary"
 - Builds a pivot-style summary from worksheet "Sheet"
 - Layout requested by user:
     Filter field: Period
     Column field: CapEx Eligibility
     Row fields: Merch Project Type, Cost Center Code
     Values: Sum of USD Amount

Notes:
 - This script creates a normal Excel worksheet containing the aggregated pivot result.
 - It does not create a native interactive Excel PivotTable object, because openpyxl does not
   reliably author new PivotTable definitions from scratch.
"""

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import pandas as pd
from datetime import datetime, date
import math
import os
import sys

# === CONFIG ===
SRC = "New_PM_Time_Sheet_Report.xlsx"
PROJ = "Project.xlsx"
OUT_DIR = "."
DATA_SHEET_NAME = "Sheet"
SUMMARY_SHEET_NAME = "summary"


# === helpers ===
def to_date_only(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        dt = pd.to_datetime(v, errors="coerce")
        if pd.isna(dt):
            return None
        return dt.date()
    except Exception:
        return None


def is_blank(x):
    return x is None or (isinstance(x, float) and math.isnan(x)) or (isinstance(x, str) and x.strip() == "")


def auto_fit_columns(ws):
    for col_cells in ws.columns:
        max_length = 0
        col_idx = col_cells[0].column
        for cell in col_cells:
            try:
                value = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, len(value))
            except Exception:
                pass
        adjusted = min(max(max_length + 2, 12), 30)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted


# === load project lookups (small file) ===
if not os.path.exists(PROJ):
    print(f"ERROR: Project file not found: {PROJ}", file=sys.stderr)
    sys.exit(2)

proj_df = pd.read_excel(PROJ, sheet_name="Sheet1", engine="openpyxl")
proj_df.columns = proj_df.columns.str.strip()

if "Week Start Date" not in proj_df.columns:
    print("ERROR: Project.xlsx Sheet1 must contain 'Week Start Date' column", file=sys.stderr)
    sys.exit(2)

proj_df["Week Start Date"] = pd.to_datetime(proj_df["Week Start Date"], errors="coerce").dt.date
period_map = proj_df.set_index("Week Start Date")["Period"].to_dict() if "Period" in proj_df.columns else {}
week_map = proj_df.set_index("Week Start Date")["Week"].to_dict() if "Week" in proj_df.columns else {}
merch_map = proj_df.set_index("PRJ")["Project type"].to_dict() if "PRJ" in proj_df.columns and "Project type" in proj_df.columns else {}
loyalty_map = proj_df.set_index("Loyalty PRJ")["Loyalty Project Type"].to_dict() if "Loyalty PRJ" in proj_df.columns and "Loyalty Project Type" in proj_df.columns else {}

# === Open source workbook in streaming mode ===
if not os.path.exists(SRC):
    print(f"ERROR: Source timesheet not found: {SRC}", file=sys.stderr)
    sys.exit(2)

wb = load_workbook(filename=SRC, read_only=True, data_only=True)
ws = wb.active
rows = ws.iter_rows(values_only=True)

try:
    header = next(rows)
except StopIteration:
    print("ERROR: Source timesheet appears empty.", file=sys.stderr)
    sys.exit(2)

header = [h.strip() if isinstance(h, str) else h for h in header]

# Required columns
required = ["Time Sheet Start Date", "Time Sheet End Date", "Time Sheet Amount", "Currency", "Cost Center Code", "Task Code"]
for c in required:
    if c not in header:
        print(f"ERROR: Source missing required column: '{c}'", file=sys.stderr)
        sys.exit(2)

# Indices for insertion
end_idx = header.index("Time Sheet End Date") + 1
cc_idx = header.index("Cost Center Code") + 1

# Build output header (first row is header)
new_header = list(header)
new_header[end_idx:end_idx] = ["Period", "Week"]
if cc_idx >= end_idx:
    cc_idx += 2
new_header[cc_idx:cc_idx] = ["USD Amount", "Merch Project Type", "Loyalty Project Type", "CapEx Eligibility"]

# Prepare normal workbook (not write_only, because we will add summary sheet)
out_wb = Workbook()
out_ws = out_wb.active
out_ws.title = DATA_SHEET_NAME
out_ws.append(new_header)

# Header styling
header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
header_font = Font(bold=True)
thin_gray = Side(style="thin", color="D9D9D9")
header_border = Border(bottom=thin_gray)

for cell in out_ws[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.border = header_border
    cell.alignment = Alignment(horizontal="center", vertical="center")

# Logic constants
capex_set = {"PT002", "PT003", "PT004"}
currency_map = {"USD": 1.0, "CAD": 0.7, "PHP": 0.017}

rows_written = 0
rows_skipped_no_merch = 0
output_rows = []

# Iterate source rows
for r in rows:
    row_dict = {h: val for h, val in zip(header, r)}

    # Period & Week from Project.xlsx where Time Sheet Start Date == Week Start Date (date-only)
    ts_start = to_date_only(row_dict.get("Time Sheet Start Date"))
    period_val = period_map.get(ts_start)
    week_val = week_map.get(ts_start)

    # USD Amount
    amt = row_dict.get("Time Sheet Amount")
    cur = row_dict.get("Currency")
    usd_amt = None
    if cur in currency_map and amt is not None:
        try:
            usd_amt = amt * currency_map[cur]
        except Exception:
            usd_amt = None

    # Merch/Loyalty project type mapping using Cost Center Code
    cc = row_dict.get("Cost Center Code")
    merch_type = merch_map.get(cc) if cc in merch_map else None
    loyalty_type = loyalty_map.get(cc) if cc in loyalty_map else None

    # CapEx eligibility from Task Code
    task_code = row_dict.get("Task Code")
    capex_elig = "CapEx" if task_code in capex_set else "Opex"

    # Delete rows with blank Merch Project Type
    if is_blank(merch_type):
        rows_skipped_no_merch += 1
        continue

    # Build out row matching new_header
    out_row = []
    for col in new_header:
        if col in header:
            out_row.append(row_dict.get(col))
        elif col == "Period":
            out_row.append(period_val)
        elif col == "Week":
            out_row.append(week_val)
        elif col == "USD Amount":
            out_row.append(usd_amt)
        elif col == "Merch Project Type":
            out_row.append(merch_type)
        elif col == "Loyalty Project Type":
            out_row.append(loyalty_type)
        elif col == "CapEx Eligibility":
            out_row.append(capex_elig)
        else:
            out_row.append(None)

    out_ws.append(out_row)
    output_rows.append(out_row)
    rows_written += 1

# Freeze/filter on data sheet
out_ws.freeze_panes = "A2"
out_ws.auto_filter.ref = out_ws.dimensions

# Number formats for key columns
header_positions = {name: idx + 1 for idx, name in enumerate(new_header)}
if "USD Amount" in header_positions:
    col_idx = header_positions["USD Amount"]
    for row in range(2, out_ws.max_row + 1):
        out_ws.cell(row=row, column=col_idx).number_format = '$#,##0.00;[Red]($#,##0.00)'

auto_fit_columns(out_ws)

# === Build summary sheet ===
summary_ws = out_wb.create_sheet(SUMMARY_SHEET_NAME)

# Title / filter area
summary_ws["A1"] = "Summary"
summary_ws["A1"].font = Font(bold=True, size=14)
summary_ws["A3"] = "Filter"
summary_ws["B3"] = "Period"
summary_ws["C3"] = "(All)"
for cell in (summary_ws["A3"], summary_ws["B3"], summary_ws["C3"]):
    cell.font = Font(bold=True)
    cell.fill = PatternFill(fill_type="solid", fgColor="F2F2F2")

if output_rows:
    data_df = pd.DataFrame(output_rows, columns=new_header)
    data_df["USD Amount"] = pd.to_numeric(data_df["USD Amount"], errors="coerce").fillna(0)

    pivot_df = pd.pivot_table(
        data_df,
        index=["Merch Project Type", "Cost Center Code"],
        columns=["CapEx Eligibility"],
        values="USD Amount",
        aggfunc="sum",
        fill_value=0,
        margins=True,
        margins_name="Grand Total",
    )

    pivot_df = pivot_df.reset_index()
    pivot_df.columns.name = None

    # Ensure common expected columns exist in stable order
    desired_cols = ["Merch Project Type", "Cost Center Code"]
    for c in ["CapEx", "Opex", "Grand Total"]:
        if c in pivot_df.columns:
            desired_cols.append(c)
    pivot_df = pivot_df[desired_cols]

    start_row = 5
    for col_num, col_name in enumerate(pivot_df.columns, start=1):
        cell = summary_ws.cell(row=start_row, column=col_num, value=col_name)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = header_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row_vals in enumerate(pivot_df.itertuples(index=False), start=start_row + 1):
        for c_idx, value in enumerate(row_vals, start=1):
            cell = summary_ws.cell(row=r_idx, column=c_idx, value=value)
            cell.alignment = Alignment(vertical="center")
            if c_idx >= 3 and isinstance(value, (int, float)):
                cell.number_format = '$#,##0.00;[Red]($#,##0.00)'

    summary_ws.freeze_panes = f"A{start_row + 1}"
    summary_ws.auto_filter.ref = f"A{start_row}:{get_column_letter(summary_ws.max_column)}{summary_ws.max_row}"
else:
    summary_ws["A5"] = "No rows available to summarize."

# Style the grand total row if present
for row in range(1, summary_ws.max_row + 1):
    first_val = summary_ws.cell(row=row, column=1).value
    second_val = summary_ws.cell(row=row, column=2).value
    if first_val == "Grand Total" or second_val == "Grand Total":
        for col in range(1, summary_ws.max_column + 1):
            cell = summary_ws.cell(row=row, column=col)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(fill_type="solid", fgColor="E2F0D9")

# Widths
summary_ws.column_dimensions["A"].width = 24
summary_ws.column_dimensions["B"].width = 18
summary_ws.column_dimensions["C"].width = 14
summary_ws.column_dimensions["D"].width = 14
summary_ws.column_dimensions["E"].width = 16
auto_fit_columns(summary_ws)

# Save file
os.makedirs(OUT_DIR, exist_ok=True)
ts = datetime.now().strftime("%Y%m%d_%H%M%S")
out_filename = os.path.join(OUT_DIR, f"Merch Timesheet_{ts}.xlsx")
out_wb.save(out_filename)

print("DONE")
print("Output file:", out_filename)
print("Rows written:", rows_written)
print("Rows skipped (no Merch Project Type):", rows_skipped_no_merch)
print("Summary sheet created:", SUMMARY_SHEET_NAME)
