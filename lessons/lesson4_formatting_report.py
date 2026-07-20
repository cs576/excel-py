"""Lesson 4 -- Formatting: a presentable income statement.

Raw numbers in a grid are hard to read. openpyxl gives you the same
formatting tools Excel does: fonts, fills, borders, number formats, merged
cells and column widths. We build a small monthly income statement and
style it like something you'd actually hand to a manager.

Key objects:  Font, PatternFill, Alignment, Border/Side, and the
`number_format` string (e.g. '#,##0.00' or '$#,##0.00').

Run it:  python lessons/lesson4_formatting_report.py
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUTPUT = Path(__file__).resolve().parent.parent / "output" / "lesson4_report.xlsx"

CURRENCY = "$#,##0.00"

# Reusable style objects. Define once, apply many times.
TITLE_FONT = Font(size=16, bold=True, color="FFFFFF")
TITLE_FILL = PatternFill("solid", fgColor="1F4E78")   # dark blue
HEADER_FONT = Font(bold=True)
TOTAL_FONT = Font(bold=True)
TOP_BORDER = Border(top=Side(style="thin"))
DOUBLE_TOP = Border(top=Side(style="double"))

REVENUE = [("Consulting revenue", 3200), ("Product sales", 1850)]
EXPENSES = [("Rent expense", 1200), ("Office supplies", 450), ("Utilities", 180)]


def main() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Income Statement"

    # --- Title banner, merged across both columns -------------------------
    ws.merge_cells("A1:B1")
    title = ws["A1"]
    title.value = "Acme Consulting -- Income Statement (January 2026)"
    title.font = TITLE_FONT
    title.fill = TITLE_FILL
    title.alignment = Alignment(horizontal="center")

    row = 3

    def section(label: str, items: list[tuple[str, float]]) -> int:
        """Write a header, the line items, and a bold subtotal. Returns the
        row number of the subtotal so we can reference it later."""
        nonlocal row
        ws.cell(row=row, column=1, value=label).font = HEADER_FONT
        row += 1
        first = row
        for name, amount in items:
            ws.cell(row=row, column=1, value=name)
            c = ws.cell(row=row, column=2, value=amount)
            c.number_format = CURRENCY
            row += 1
        # Subtotal with a live SUM formula and a top border.
        ws.cell(row=row, column=1, value=f"Total {label}").font = TOTAL_FONT
        subtotal = ws.cell(row=row, column=2, value=f"=SUM(B{first}:B{row - 1})")
        subtotal.number_format = CURRENCY
        subtotal.font = TOTAL_FONT
        subtotal.border = TOP_BORDER
        subtotal_row = row
        row += 2  # leave a blank row after the section
        return subtotal_row

    revenue_row = section("Revenue", REVENUE)
    expense_row = section("Expenses", EXPENSES)

    # --- Net income = total revenue - total expenses ----------------------
    ws.cell(row=row, column=1, value="NET INCOME").font = Font(bold=True, size=12)
    net = ws.cell(row=row, column=2, value=f"=B{revenue_row}-B{expense_row}")
    net.number_format = CURRENCY
    net.font = Font(bold=True, size=12)
    net.border = DOUBLE_TOP

    # --- Column widths so nothing is clipped ------------------------------
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 16

    wb.save(OUTPUT)
    print(f"Wrote a formatted income statement to {OUTPUT}")


if __name__ == "__main__":
    main()
