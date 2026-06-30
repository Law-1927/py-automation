"""
5. DOCUMENT GENERATOR (Reservation Form / Receipt)
-----------------------------------------------------
Fills a plain-text or .docx template with client data from a CSV and
generates one output file per row. Great for reservation forms,
acknowledgement receipts, etc.

Requires (only if using .docx templates): pip install python-docx

template.txt example:
    RESERVATION FORM
    Name: {name}
    Property: {property}
    Price: {price}
    Date: {date}

clients.csv columns: name, property, price, date

Run:  python 5_doc_generator.py template.txt clients.csv
"""

import csv
import os
import sys
from string import Template


def fill_txt_template(template_path, data_path):
    with open(template_path, encoding="utf-8") as f:
        template = Template(f.read().replace("{", "${").replace("}", "}"))

    os.makedirs("generated_docs", exist_ok=True)
    count = 0

    with open(data_path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            try:
                filled = template.substitute(row)
            except KeyError as e:
                print(f"Missing column {e} for row {row}; skipped.")
                continue

            safe_name = row.get("name", f"doc_{count}").replace(" ", "_")
            out_path = os.path.join("generated_docs", f"{safe_name}.txt")
            with open(out_path, "w", encoding="utf-8") as out:
                out.write(filled)
            count += 1

    print(f"Generated {count} document(s) in ./generated_docs/")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python 5_doc_generator.py template.txt clients.csv")
    else:
        fill_txt_template(sys.argv[1], sys.argv[2])
