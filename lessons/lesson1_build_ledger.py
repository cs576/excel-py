"""Lesson 1 -- Build a general journal from scratch.

Goal: learn the three objects you touch in almost every openpyxl script:

    Workbook  -> the .xlsx file
    Worksheet -> a single tab inside it
    Cell      -> ws["A1"], or ws.cell(row=1, column=1)

We record a handful of accounting transactions (a "general journal") and
save them to output/lesson1_ledger.xlsx.

Run it:  python lessons/lesson1_build_ledger.py
"""

from pathlib import Path

from openpyxl import Workbook

# Where the generated file goes. We resolve paths relative to this file so
# the script works no matter which directory you run it from.
OUTPUT = Path(__file__).resolve().parent.parent / "output" / "lesson1_ledger.xlsx"

# A tiny chart of transactions: (date, account, description, debit, credit).
# In double-entry accounting every transaction has a debit side and a
# credit side, and across the whole journal they must be equal.
JOURNAL = [
    ("2026-01-05", "Cash",              "Owner investment",       10000, 0),
    ("2026-01-05", "Owner's Equity",    "Owner investment",       0,     10000),
    ("2026-01-10", "Office Supplies",   "Bought supplies",        450,   0),
    ("2026-01-10", "Cash",              "Bought supplies",        0,     450),
    ("2026-01-18", "Cash",              "Consulting revenue",     3200,  0),
    ("2026-01-18", "Service Revenue",   "Consulting revenue",     0,     3200),
    ("2026-01-25", "Rent Expense",      "January office rent",    1200,  0),
    ("2026-01-25", "Cash",              "January office rent",    0,     1200),
]


def main() -> None:
    wb = Workbook()          # a new workbook always starts with one sheet
    ws = wb.active           # grab that first sheet...
    ws.title = "Journal"     # ...and give it a meaningful name

    # Header row. Assigning to ws["A1"] sets the cell's value.
    headers = ["Date", "Account", "Description", "Debit", "Credit"]
    ws.append(headers)       # append() writes a whole row in one call

    # Write each transaction as a row.
    for entry in JOURNAL:
        ws.append(list(entry))

    OUTPUT.parent.mkdir(exist_ok=True)
    wb.save(OUTPUT)
    print(f"Wrote {len(JOURNAL)} journal entries to {OUTPUT}")


if __name__ == "__main__":
    main()
