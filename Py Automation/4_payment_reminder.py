"""
4. PAYMENT REMINDER TRACKER
-----------------------------
Tracks reservation fees and monthly amortization due dates from
payments.csv and prints/exports who is due today, overdue, or due
within the next N days. Designed to be run daily (e.g. via Task
Scheduler / cron).

payments.csv columns expected:
buyer_name, phone, payment_type, amount, due_date (YYYY-MM-DD), status

Run:  python 4_payment_reminder.py
"""

import csv
import os
from datetime import date, datetime, timedelta

FILE = "payments.csv"
LOOKAHEAD_DAYS = 3


def main():
    if not os.path.exists(FILE):
        print(f"{FILE} not found. Create it with columns: "
              "buyer_name, phone, payment_type, amount, due_date, status")
        return

    today = date.today()
    overdue, due_today, upcoming = [], [], []

    with open(FILE, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if row.get("status", "").lower() == "paid":
                continue
            try:
                due = datetime.strptime(row["due_date"], "%Y-%m-%d").date()
            except (ValueError, KeyError):
                continue

            diff = (due - today).days
            if diff < 0:
                overdue.append(row)
            elif diff == 0:
                due_today.append(row)
            elif 0 < diff <= LOOKAHEAD_DAYS:
                upcoming.append(row)

    def show(label, rows):
        print(f"\n{label} ({len(rows)})")
        for r in rows:
            print(f"  - {r['buyer_name']} | {r['payment_type']} | "
                  f"₱{r['amount']} | due {r['due_date']} | {r['phone']}")

    show("OVERDUE", overdue)
    show("DUE TODAY", due_today)
    show(f"DUE IN NEXT {LOOKAHEAD_DAYS} DAYS", upcoming)


if __name__ == "__main__":
    main()
