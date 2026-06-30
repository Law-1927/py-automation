# Realty Automation Toolkit — User Guide

5 standalone Python scripts. Each reads/writes plain CSV or Excel files, so no
database or paid tools are needed — just Python.

## 0. One-time setup

1. Install Python 3.10+ if you don't have it (check with `python --version`).
2. Open PowerShell / terminal in the `realty_automation` folder.
3. Install the one extra library used by the inventory tracker:
   ```
   pip install openpyxl
   ```
   (Optional, only if you later switch script 5 to real .docx output:
   `pip install python-docx`)

Keep all 5 scripts in the same folder — they read/write CSV files that live
next to them (`crm_leads.csv`, `inventory.xlsx`, `payments.csv`, etc).

---

## 1. Lead Collector — `1_lead_collector.py`

**What it does:** Takes a CSV of new leads (exported from a Facebook Lead Ad,
your website contact form, or a shared spreadsheet) and merges only the new,
non-duplicate ones into a master `crm_leads.xlsx`, auto-assigning an agent.
The phone column is locked to Text format on write, so Excel will never
strip leading zeros or turn numbers into scientific notation when you open
it — no import wizard needed.

**How to turn it on:**
1. Export your new leads to a CSV with at least these columns: `name, phone,
   email, property_interest, source`. (Filename can be anything — you pass
   it as an argument.)
2. Run:
   ```
   python 1_lead_collector.py new_leads.csv
   ```
3. Check `crm_leads.xlsx` — it grows every time you run this with a new
   export. Open it directly by double-click; phone numbers display correctly.
4. Edit the `AGENTS` list near the top of the script to match your real team.

**To automate it daily:** schedule it with Windows Task Scheduler, pointing
the "Start a program" action at `python.exe` with argument
`1_lead_collector.py new_leads.csv`.

---

## 2. Follow-up Reminder — `2_followup_reminder.py`

**What it does:** Scans `crm_leads.xlsx` and flags any lead that's exactly 1,
3, 7, or 14 days old (i.e., due for a scripted follow-up), then prints
ready-to-send messages and saves them to `followups_today.csv`.

**How to turn it on:**
1. Make sure `crm_leads.xlsx` exists (run script 1 first).
2. Run:
   ```
   python 2_followup_reminder.py
   ```
3. Copy the printed messages into Messenger/SMS/email, or open
   `followups_today.csv` and do a mail-merge.

**To automate it daily:** add a Task Scheduler job that runs this every
morning at e.g. 9 AM — you'll get a fresh list of who to message that day.

---

## 3. Property Inventory Tracker — `3_inventory_tracker.py`

**What it does:** Maintains a color-coded `inventory.xlsx` (green=Available,
yellow=Reserved, red=Sold, blue=Under Negotiation) and a quick status report.

**How to turn it on:**
- Add a new unit:
  ```
  python 3_inventory_tracker.py add "Unit 12B" "Greenview Towers" 2500000 Available
  ```
- Change a unit's status:
  ```
  python 3_inventory_tracker.py update "Unit 12B" Reserved
  ```
- Get a summary count:
  ```
  python 3_inventory_tracker.py report
  ```
- Open `inventory.xlsx` any time in Excel to see the full color-coded list.

---

## 4. Payment Reminder Tracker — `4_payment_reminder.py`

**What it does:** Reads `payments.csv` and tells you who is overdue, due
today, or due within the next 3 days.

**How to turn it on:**
1. Create `payments.csv` with columns: `buyer_name, phone, payment_type,
   amount, due_date, status` (due_date format: `YYYY-MM-DD`, status either
   blank/`unpaid` or `paid`).
2. Run:
   ```
   python 4_payment_reminder.py
   ```
3. Update each row's `status` to `paid` once collected so it stops showing up.

**To automate it daily:** Task Scheduler, run every morning — gives you a
daily collections to-do list automatically.

---

## 5. Document Generator — `5_doc_generator.py`

**What it does:** Fills a text template (e.g. a reservation form) with each
row of a client CSV and outputs one finished file per client.

**How to turn it on:**
1. Create `template.txt`, e.g.:
   ```
   RESERVATION FORM
   Name: {name}
   Property: {property}
   Price: {price}
   Date: {date}
   ```
2. Create `clients.csv` with matching columns: `name, property, price, date`.
3. Run:
   ```
   python 5_doc_generator.py template.txt clients.csv
   ```
4. Find the filled forms inside the new `generated_docs/` folder, one `.txt`
   per client. (For real Word/PDF output, this can be upgraded to use
   `python-docx` — happy to do that version if you want actual `.docx` files
   instead of `.txt`.)

---

## Suggested daily routine

| Time | Script | Purpose |
|---|---|---|
| Morning | `4_payment_reminder.py` | See who to chase for payment |
| Morning | `2_followup_reminder.py` | See which leads need a nudge |
| As leads come in | `1_lead_collector.py` | Merge new leads into CRM |
| As units move | `3_inventory_tracker.py update ...` | Keep inventory current |
| When closing a deal | `5_doc_generator.py` | Auto-fill the paperwork |

Chain scripts 4 and 2 into one `.bat` or PowerShell file if you want a single
double-click "morning briefing":
```powershell
python 4_payment_reminder.py
python 2_followup_reminder.py
```
Save as `morning_briefing.ps1` and run with `powershell -File morning_briefing.ps1`.
