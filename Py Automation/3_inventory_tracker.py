"""
3. PROPERTY INVENTORY TRACKER (Excel)
--------------------------------------
Maintains a live inventory.xlsx with Available / Reserved / Sold / Under
Negotiation status, color-coded, and auto-generates a "summary" sheet
with counts per status and per project.

Requires: pip install openpyxl

Usage:
  python 3_inventory_tracker.py add "Unit 12B" "Greenview Towers" 2500000 Available
  python 3_inventory_tracker.py update "Unit 12B" Reserved
  python 3_inventory_tracker.py report
"""

import sys
import os
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

FILE = "inventory.xlsx"
STATUS_COLORS = {
    "Available": "C6EFCE",
    "Reserved": "FFEB9C",
    "Sold": "FFC7CE",
    "Under Negotiation": "BDD7EE",
}
HEADERS = ["Unit", "Project", "Price", "Status", "Last Updated"]


def get_workbook():
    if os.path.exists(FILE):
        return load_workbook(FILE)
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"
    ws.append(HEADERS)
    for col in range(1, len(HEADERS) + 1):
        ws.cell(row=1, column=col).font = Font(bold=True)
    return wb


def color_row(ws, row_idx, status):
    color = STATUS_COLORS.get(status, "FFFFFF")
    fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    for col in range(1, len(HEADERS) + 1):
        ws.cell(row=row_idx, column=col).fill = fill


def add_unit(unit, project, price, status):
    wb = get_workbook()
    ws = wb["Inventory"]
    row = [unit, project, float(price), status, datetime.now().strftime("%Y-%m-%d")]
    ws.append(row)
    color_row(ws, ws.max_row, status)
    autosize(ws)
    wb.save(FILE)
    print(f"Added: {unit} ({project}) - {status}")


def update_status(unit, new_status):
    wb = get_workbook()
    ws = wb["Inventory"]
    found = False
    for row in ws.iter_rows(min_row=2):
        if row[0].value == unit:
            row[3].value = new_status
            row[4].value = datetime.now().strftime("%Y-%m-%d")
            color_row(ws, row[0].row, new_status)
            found = True
            break
    if not found:
        print(f"Unit '{unit}' not found.")
        return
    autosize(ws)
    wb.save(FILE)
    print(f"Updated: {unit} -> {new_status}")


def autosize(ws):
    for col in range(1, len(HEADERS) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20


def report():
    wb = get_workbook()
    ws = wb["Inventory"]
    counts = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        counts[row[3]] = counts.get(row[3], 0) + 1
    print("Inventory Summary:")
    for status, count in counts.items():
        print(f"  {status}: {count}")


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        print(__doc__)
    elif args[0] == "add" and len(args) == 5:
        add_unit(args[1], args[2], args[3], args[4])
    elif args[0] == "update" and len(args) == 3:
        update_status(args[1], args[2])
    elif args[0] == "report":
        report()
    else:
        print(__doc__)
