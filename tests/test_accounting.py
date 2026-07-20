"""Tests for the pure accounting logic.

Because src/accounting.py has no Excel dependency, we can test it fast with
plain assertions -- no spreadsheet needed. Run with:

    python -m pytest        (if pytest is installed)
    python tests/test_accounting.py   (runs the same checks standalone)
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from accounting import (  # noqa: E402
    is_balanced,
    loan_amortization,
    monthly_payment,
    straight_line_depreciation,
)


def test_straight_line_depreciation():
    rows = straight_line_depreciation(cost=45_000, salvage=5_000, life_years=5)
    assert len(rows) == 5
    assert rows[0].depreciation == 8_000          # (45000-5000)/5
    assert round(rows[-1].book_value, 2) == 5_000  # ends at salvage value
    assert round(rows[-1].accumulated, 2) == 40_000


def test_monthly_payment_matches_known_value():
    # 20,000 at 6% APR over 12 months -> ~1,721.33/month.
    pmt = monthly_payment(20_000, 0.06, 12)
    assert round(pmt, 2) == 1_721.33


def test_zero_interest_loan_splits_evenly():
    assert monthly_payment(1_200, 0.0, 12) == 100


def test_amortization_pays_off_to_zero():
    rows = loan_amortization(20_000, 0.06, 12)
    assert len(rows) == 12
    assert round(rows[-1].balance, 2) == 0.0
    # Total principal repaid equals the original loan.
    total_principal = sum(r.principal for r in rows)
    assert round(total_principal, 2) == 20_000


def test_is_balanced():
    assert is_balanced([100, 50], [150])
    assert not is_balanced([100], [90])


def _run_all():
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print(f"  ok  {name}")
    print("All tests passed.")


if __name__ == "__main__":
    _run_all()
