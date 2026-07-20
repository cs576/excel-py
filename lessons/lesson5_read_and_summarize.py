"""Lesson 5 -- Read an existing workbook and summarize it.

So far we've *written* files. Just as often you need to *read* one someone
else produced and roll it up. Here we open the journal from Lesson 1, group
every entry by account, and write an account summary sheet showing net
movement per account.

    load_workbook(path)            # open an existing file
    ws.iter_rows(values_only=True) # stream rows as plain tuples

Run it:  python lessons/lesson5_read_and_summarize.py
"""

from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"
SOURCE = OUTPUT_DIR / "lesson1_ledger.xlsx"
SUMMARY = OUTPUT_DIR / "lesson5_summary.xlsx"


def ensure_source_exists() -> None:
    """Lesson 5 reads Lesson 1's output. If you haven't run Lesson 1 yet,
    build it now so this script is self-contained."""
    if not SOURCE.exists():
        import lesson1_build_ledger

        lesson1_build_ledger.main()


def main() -> None:
    ensure_source_exists()

    wb_in = load_workbook(SOURCE, data_only=True)
    ws_in = wb_in["Journal"]

    # Accumulate debits and credits per account.
    debit_by_account: dict[str, float] = defaultdict(float)
    credit_by_account: dict[str, float] = defaultdict(float)

    rows = ws_in.iter_rows(min_row=2, values_only=True)  # skip the header row
    for _date, account, _desc, debit, credit in rows:
        debit_by_account[account] += debit or 0
        credit_by_account[account] += credit or 0

    # Build the summary workbook.
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Account Summary"
    ws_out.append(["Account", "Total Debit", "Total Credit", "Net (Dr - Cr)"])

    for account in sorted(set(debit_by_account) | set(credit_by_account)):
        dr = debit_by_account[account]
        cr = credit_by_account[account]
        ws_out.append([account, dr, cr, dr - cr])

    wb_out.save(SUMMARY)

    print(f"Read {SOURCE.name}, summarized {len(debit_by_account)} accounts.")
    print(f"Wrote {SUMMARY}")
    for account in sorted(set(debit_by_account) | set(credit_by_account)):
        net = debit_by_account[account] - credit_by_account[account]
        print(f"  {account:<18} net {net:>10,.2f}")


if __name__ == "__main__":
    main()
