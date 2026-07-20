"""Lesson 2 -- Live Excel formulas and a trial balance.

The most important trick when using Python "as a macro engine": you can
write real Excel formula strings into cells. When the file is opened in
Excel/LibreOffice, Excel evaluates them -- so the totals stay live and
recalculate if someone edits a number.

    ws["D10"] = "=SUM(D2:D9)"      # <- a formula, not a Python computation

We rebuild the journal from Lesson 1, add SUM totals, and add a formula
that checks debits == credits (the "trial balance" sanity check).

Run it:  python lessons/lesson2_formulas_and_totals.py
"""

from pathlib import Path

from openpyxl import Workbook

from _bootstrap import add_src_to_path

add_src_to_path()
from accounting import is_balanced  # noqa: E402

OUTPUT = Path(__file__).resolve().parent.parent / "output" / "lesson2_totals.xlsx"

JOURNAL = [
    ("2026-01-05", "Cash",            "Owner investment",   10000, 0),
    ("2026-01-05", "Owner's Equity",  "Owner investment",   0,     10000),
    ("2026-01-10", "Office Supplies", "Bought supplies",    450,   0),
    ("2026-01-10", "Cash",            "Bought supplies",    0,     450),
    ("2026-01-18", "Cash",            "Consulting revenue", 3200,  0),
    ("2026-01-18", "Service Revenue", "Consulting revenue", 0,     3200),
    ("2026-01-25", "Rent Expense",    "January office rent",1200,  0),
    ("2026-01-25", "Cash",            "January office rent",0,     1200),
]


def main() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Trial Balance"

    ws.append(["Date", "Account", "Description", "Debit", "Credit"])
    for entry in JOURNAL:
        ws.append(list(entry))

    # Data occupies rows 2..(1 + len). The totals go on the next row.
    first_data_row = 2
    last_data_row = 1 + len(JOURNAL)
    total_row = last_data_row + 1

    ws.cell(row=total_row, column=3, value="TOTAL")
    # Column D = Debit, column E = Credit. Build the SUM range as a string.
    ws.cell(row=total_row, column=4,
            value=f"=SUM(D{first_data_row}:D{last_data_row})")
    ws.cell(row=total_row, column=5,
            value=f"=SUM(E{first_data_row}:E{last_data_row})")

    # A formula that turns green "BALANCED" text on when the two totals match.
    check_row = total_row + 1
    ws.cell(row=check_row, column=3, value="Check")
    ws.cell(row=check_row, column=4,
            value=f'=IF(D{total_row}=E{total_row},"BALANCED","OUT OF BALANCE")')

    wb.save(OUTPUT)

    # We can *also* verify in Python, without opening Excel, using the shared
    # accounting module. This proves the formula's answer ahead of time.
    debits = [e[3] for e in JOURNAL]
    credits = [e[4] for e in JOURNAL]
    ok = is_balanced(debits, credits)
    print(f"Wrote {OUTPUT}")
    print(f"Totals: debits={sum(debits):,.2f}  credits={sum(credits):,.2f}")
    print(f"Trial balance {'BALANCED' if ok else 'OUT OF BALANCE'} (checked in Python)")


if __name__ == "__main__":
    main()
