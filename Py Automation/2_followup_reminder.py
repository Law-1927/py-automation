"""
2. FOLLOW-UP REMINDER GENERATOR
--------------------------------
Reads crm_leads.xlsx (produced by 1_lead_collector.py) and figures out
which leads are due for a Day 1 / 3 / 7 / 14 follow-up TODAY, based on
date_added. Outputs a simple "today's follow-ups" CSV and prints
ready-to-send messages.

Requires: pip install openpyxl

Run:  python 2_followup_reminder.py
"""

import csv
import os
from datetime import datetime, date
from openpyxl import load_workbook

CRM_FILE = "crm_leads.xlsx"
OUTPUT_FILE = "followups_today.csv"
INTERVALS = [1, 3, 7, 14]  # days after date_added to follow up

HEADERS = ["lead_id", "name", "phone", "email", "property_interest",
           "source", "agent_assigned", "date_added", "status"]

TEMPLATE = ("Hi {name}! Just checking if you're still interested in "
            "{property_interest}. Let us know if you'd like to schedule a viewing!")


def main():
    if not os.path.exists(CRM_FILE):
        print(f"{CRM_FILE} not found. Run 1_lead_collector.py first.")
        return

    wb = load_workbook(CRM_FILE)
    ws = wb["Leads"]
    today = date.today()
    due_today = []

    for values in ws.iter_rows(min_row=2, values_only=True):
        row = dict(zip(HEADERS, values))
        if not row.get("name"):
            continue
        if (row.get("status") or "").lower() in ("closed", "lost"):
            continue
        try:
            added = datetime.strptime(str(row["date_added"]), "%Y-%m-%d").date()
        except (ValueError, TypeError, KeyError):
            continue

        days_passed = (today - added).days
        if days_passed in INTERVALS:
            row["followup_day"] = days_passed
            row["message"] = TEMPLATE.format(
                name=row.get("name", "there"),
                property_interest=row.get("property_interest", "the property")
            )
            due_today.append(row)

    if not due_today:
        print("No follow-ups due today.")
        return

    fieldnames = list(due_today[0].keys())
    with open(OUTPUT_FILE, "w", newline="", encoding="utf-8") as out:
        writer = csv.DictWriter(out, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(due_today)

    print(f"{len(due_today)} follow-up(s) due today. Saved to {OUTPUT_FILE}\n")
    for r in due_today:
        print(f"- [{r['agent_assigned']}] {r['name']} ({r['phone']}) -> {r['message']}")


if __name__ == "__main__":
    main()
