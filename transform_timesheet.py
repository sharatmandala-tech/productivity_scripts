#!/usr/bin/env python3
"""
transform_timesheet.py

Usage:
    python transform_timesheet.py

Inputs (expected in same folder):
 - New_PM_Time_Sheet_Report.xlsx
 - Project.xlsx     (Sheet1 must contain Week Start Date, Period, Week, PRJ, Project type, Loyalty PRJ, Loyalty Project Type)

Output:
 - /mnt/data/Merch Timesheet_YYYYMMDD_HHMMSS.xlsx  (or same folder as script if run locally)
"""

from openpyxl import load_workbook, Workbook
import pandas as pd
from datetime import datetime, date
import math
import os
import sys

# === CONFIG ===
SRC = "New_PM_Time_Sheet_Report.xlsx"
PROJ = "Project.xlsx"
OUT_DIR = "."  # change to desired output folder

# === helpers ===
def to_date_only(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        return pd.to_datetime(v, errors="coerce").date()
    except Exception:
        return None

def is_blank(x):
    return x is None or (isinstance(x, float) and math.isnan(x)) or (isinstance(x, str) and x.strip() == "")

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

# Prepare write-only workbook
out_wb = Workbook(write_only=True)
out_ws = out_wb.create_sheet()
out_ws.append(new_header)

# Logic constants
capex_set = {"PT002", "PT003", "PT004"}
currency_map = {"USD": 1.0, "CAD": 0.7, "PHP": 0.017}

rows_written = 0
rows_skipped_no_merch = 0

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
    rows_written += 1

# Save file
ts = datetime.now().strftime("%Y%m%d_%H%M%S")
out_filename = os.path.join(OUT_DIR, f"Merch Timesheet_{ts}.xlsx")
out_wb.save(out_filename)

print("DONE")
print("Output file:", out_filename)
print("Rows written:", rows_written)
print("Rows skipped (no Merch Project Type):", rows_skipped_no_merch)

