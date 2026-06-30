"""
1. LEAD COLLECTOR
-----------------
Reads new leads from a CSV (exported from a web form, Facebook Lead Ads,
or a shared inbox export) and appends only NEW leads into a master CRM
Excel file (crm_leads.xlsx), auto-assigns an agent (round-robin), and
flags duplicates by phone number.

The phone column is locked to Text format so Excel never strips leading
zeros or converts numbers to scientific notation.

Requires: pip install openpyxl

Run:  python 1_lead_collector.py new_leads.csv
"""

import csv
import os
import sys
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

CRM_FILE = "crm_leads.xlsx"
AGENTS = ["Agent A", "Agent B", "Agent C"]  # edit with real agent names

HEADERS = ["lead_id", "name", "phone", "email", "property_interest",
           "source", "agent_assigned", "date_added", "status"]
PHONE_COL = HEADERS.index("phone") + 1  # 1-based for openpyxl


def get_workbook():
    if os.path.exists(CRM_FILE):
        return load_workbook(CRM_FILE)
    wb = Workbook()
    ws = wb.active
    ws.title = "Leads"
    ws.append(HEADERS)
    for col in range(1, len(HEADERS) + 1):
        ws.cell(row=1, column=col).font = Font(bold=True)
        ws.column_dimensions[get_column_letter(col)].width = 20
    return wb


def load_existing_phones(ws):
    phones = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[PHONE_COL - 1]:
            phones.add(str(row[PHONE_COL - 1]).strip())
    return phones


def next_agent(counter_file=".agent_counter"):
    idx = 0
    if os.path.exists(counter_file):
        idx = int(open(counter_file).read().strip() or 0)
    agent = AGENTS[idx % len(AGENTS)]
    with open(counter_file, "w") as f:
        f.write(str(idx + 1))
    return agent


def main(new_leads_path):
    if not os.path.exists(new_leads_path):
        print(f"File not found: {new_leads_path}")
        return

    wb = get_workbook()
    ws = wb["Leads"]
    existing_phones = load_existing_phones(ws)

    added = 0
    skipped = 0

    with open(new_leads_path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            phone = row.get("phone", "").strip()
            if not phone or phone in existing_phones:
                skipped += 1
                continue

            ws.append([
                f"L{int(datetime.now().timestamp())}{added}",
                row.get("name", "").strip(),
                phone,
                row.get("email", "").strip(),
                row.get("property_interest", "").strip(),
                row.get("source", "unknown"),
                next_agent(),
                datetime.now().strftime("%Y-%m-%d"),
                "new",
            ])
            # Lock the phone cell to Text format so Excel won't reformat it
            ws.cell(row=ws.max_row, column=PHONE_COL).number_format = "@"

            existing_phones.add(phone)
            added += 1

    wb.save(CRM_FILE)
    print(f"Done. Added: {added} | Skipped duplicates: {skipped}")
    print(f"Master file: {CRM_FILE}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Usage: python 1_lead_collector.py new_leads.csv")
    else:
        main(sys.argv[1])
