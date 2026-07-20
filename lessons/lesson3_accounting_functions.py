"""Lesson 3 -- Real accounting functions: depreciation & loan amortization.

This is where the "python as macro" idea pays off. Computing an
amortization schedule with pure Excel formulas is fiddly; in Python it's a
simple loop (already written in src/accounting.py). We compute the schedule
in Python and lay it out on two worksheets.

Run it:  python lessons/lesson3_accounting_functions.py
"""

from pathlib import Path

from openpyxl import Workbook

from _bootstrap import add_src_to_path

add_src_to_path()
from accounting import (  # noqa: E402
    loan_amortization,
    monthly_payment,
    straight_line_depreciation,
)

OUTPUT = Path(__file__).resolve().parent.parent / "output" / "lesson3_functions.xlsx"


def build_depreciation_sheet(wb: Workbook) -> None:
    ws = wb.active
    ws.title = "Depreciation"

    # A delivery van: costs 45,000, worth 5,000 after 5 years.
    cost, salvage, life = 45_000, 5_000, 5
    ws.append(["Straight-line depreciation of a delivery van"])
    ws.append(["Cost", cost])
    ws.append(["Salvage value", salvage])
    ws.append(["Useful life (years)", life])
    ws.append([])  # blank spacer row

    ws.append(["Year", "Depreciation", "Accumulated", "Book value"])
    for row in straight_line_depreciation(cost, salvage, life):
        ws.append([row.year, row.depreciation, row.accumulated, row.book_value])


def build_loan_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet("Loan Amortization")

    # A small business loan: 20,000 at 6% APR over 12 months.
    principal, rate, months = 20_000, 0.06, 12
    pmt = monthly_payment(principal, rate, months)

    ws.append(["Loan amortization schedule"])
    ws.append(["Principal", principal])
    ws.append(["Annual rate", rate])
    ws.append(["Term (months)", months])
    ws.append(["Monthly payment", round(pmt, 2)])
    ws.append([])

    ws.append(["Period", "Payment", "Interest", "Principal", "Balance"])
    for row in loan_amortization(principal, rate, months):
        ws.append([row.period, row.payment, row.interest, row.principal, row.balance])


def main() -> None:
    wb = Workbook()
    build_depreciation_sheet(wb)
    build_loan_sheet(wb)
    wb.save(OUTPUT)
    print(f"Wrote depreciation + amortization schedules to {OUTPUT}")


if __name__ == "__main__":
    main()
