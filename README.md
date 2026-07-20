# Python for Excel Accounting — A Hands-On Demo

Learn to drive Excel from Python to automate accounting tasks. Think of
Python here as your **macro engine**: instead of writing VBA inside Excel,
you write Python that builds, formats, calculates, and reads `.xlsx`
workbooks — no Excel installation required.

## "Macro" vs. VBA — what this demo does

Classic Excel macros are written in VBA and live *inside* the workbook.
This demo takes the more common modern approach: an **external Python
script** that produces and manipulates the workbook using the
[`openpyxl`](https://openpyxl.readthedocs.io/) library. You get two ways to
put numbers on a sheet, and the lessons use both:

| Approach | How | When to use |
| --- | --- | --- |
| **Compute in Python** | Do the math in Python, write the final numbers into cells | Complex logic (amortization, grouping), reproducible results |
| **Live Excel formulas** | Write formula strings like `"=SUM(D2:D9)"` into cells | You want the workbook to recalculate when a user edits it |

> Want *true* VBA-style macros that run buttons inside Excel? That's the
> [`xlwings`](https://www.xlwings.org/) library, which requires a real Excel
> install (Windows/macOS). See [Where to go next](#where-to-go-next).

📄 **Visual guides** (open in a browser):
> - [docs/how-python-and-excel-connect.html](docs/how-python-and-excel-connect.html)
>   — how Python objects map onto Excel rows, columns, and formulas (the
>   openpyxl / file-generation approach used by the lessons).
> - [docs/build-a-python-macro-for-excel.html](docs/build-a-python-macro-for-excel.html)
>   — step-by-step: build a macro Excel can *run* on a button, using
>   `xlwings` (needs Excel installed).

## Setup

```bash
# From the project root:
python -m pip install -r requirements.txt   # installs openpyxl
```

If your system Python blocks installs ("externally managed"), either create
a virtual environment (`python -m venv .venv && source .venv/bin/activate`)
or install for your user with `python -m pip install --user openpyxl`.

## Run it

```bash
python run_all.py                 # run every lesson, regenerate all output
# or run a single lesson:
python lessons/lesson1_build_ledger.py
```

Generated workbooks land in [output/](output/). Open them in Excel,
LibreOffice, or Google Sheets.

## The lessons

Work through them in order — each builds on the last.

1. **[Build a ledger](lessons/lesson1_build_ledger.py)** — the three core
   objects (`Workbook`, worksheet, cell). Write a double-entry general
   journal to a new file.
2. **[Formulas & totals](lessons/lesson2_formulas_and_totals.py)** — embed
   live `=SUM(...)` and `=IF(...)` formulas; build a trial-balance check.
3. **[Accounting functions](lessons/lesson3_accounting_functions.py)** —
   compute a straight-line **depreciation** schedule and a **loan
   amortization** table in Python, then lay them out on sheets.
4. **[Formatting a report](lessons/lesson4_formatting_report.py)** — fonts,
   fills, borders, currency number formats, merged cells: a presentable
   income statement.
5. **[Read & summarize](lessons/lesson5_read_and_summarize.py)** — open an
   existing workbook, group entries by account, and write a summary.

## How the project is organized

```
excel-py/
├── src/accounting.py     # pure accounting math — NO Excel code (easy to test)
├── lessons/              # the five tutorial scripts
├── tests/                # tests for the accounting math
├── output/               # generated .xlsx files (git-ignored)
├── run_all.py            # run every lesson
└── requirements.txt
```

The most important design idea: **separate the accounting logic from the
Excel plumbing.** `src/accounting.py` knows nothing about spreadsheets — it
takes numbers in and returns numbers out — so it's trivial to test and reuse.
The lesson scripts handle the Excel side and call into it.

## Run the tests

```bash
python tests/test_accounting.py     # standalone, no extra deps
# or, if you have pytest:
python -m pytest
```

## Where to go next

- **Charts:** `openpyxl.chart` adds bar/line/pie charts to a sheet.
- **Pandas:** `df.to_excel(...)` / `pd.read_excel(...)` for tabular data.
- **True in-Excel macros:** [`xlwings`](https://www.xlwings.org/) lets you
  write Python that runs from a button inside Excel (needs Excel installed).
- **Templates:** load a formatted template with `load_workbook`, fill in the
  numbers, save a copy — great for recurring monthly reports.
