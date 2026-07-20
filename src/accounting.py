"""Pure-Python accounting calculations.

A key idea in this demo: keep the *accounting logic* separate from the
*Excel plumbing*. The functions below know nothing about spreadsheets --
they take numbers in and give numbers out. That makes them easy to test,
easy to reuse, and easy to reason about. The lesson scripts import these
and pour the results into a worksheet.
"""

from __future__ import annotations

from dataclasses import dataclass


# ---------------------------------------------------------------------------
# Depreciation
# ---------------------------------------------------------------------------

@dataclass
class DepreciationRow:
    year: int
    depreciation: float
    accumulated: float
    book_value: float


def straight_line_depreciation(
    cost: float, salvage: float, life_years: int
) -> list[DepreciationRow]:
    """Straight-line depreciation schedule.

    The asset loses the same amount of value every year:

        annual expense = (cost - salvage) / life_years
    """
    if life_years <= 0:
        raise ValueError("life_years must be positive")
    if salvage > cost:
        raise ValueError("salvage value cannot exceed cost")

    annual = (cost - salvage) / life_years
    rows: list[DepreciationRow] = []
    accumulated = 0.0
    book_value = cost
    for year in range(1, life_years + 1):
        accumulated += annual
        book_value -= annual
        rows.append(DepreciationRow(year, annual, accumulated, book_value))
    return rows


# ---------------------------------------------------------------------------
# Loan amortization
# ---------------------------------------------------------------------------

@dataclass
class AmortizationRow:
    period: int
    payment: float
    interest: float
    principal: float
    balance: float


def monthly_payment(principal: float, annual_rate: float, months: int) -> float:
    """Fixed monthly payment for a fully-amortizing loan (like Excel PMT).

        payment = P * r / (1 - (1 + r) ** -n)

    where r is the *monthly* rate and n is the number of months.
    """
    if months <= 0:
        raise ValueError("months must be positive")
    r = annual_rate / 12
    if r == 0:  # interest-free loan: just split the principal evenly
        return principal / months
    return principal * r / (1 - (1 + r) ** -months)


def loan_amortization(
    principal: float, annual_rate: float, months: int
) -> list[AmortizationRow]:
    """Full amortization schedule: how each payment splits into interest
    and principal, and how the balance shrinks to zero."""
    payment = monthly_payment(principal, annual_rate, months)
    r = annual_rate / 12
    rows: list[AmortizationRow] = []
    balance = principal
    for period in range(1, months + 1):
        interest = balance * r
        principal_paid = payment - interest
        balance -= principal_paid
        # Guard against tiny floating-point drift on the final payment.
        if period == months:
            principal_paid += balance
            balance = 0.0
        rows.append(AmortizationRow(period, payment, interest, principal_paid, balance))
    return rows


# ---------------------------------------------------------------------------
# Journal / ledger helpers
# ---------------------------------------------------------------------------

def is_balanced(debits: list[float], credits: list[float]) -> bool:
    """A set of journal entries is balanced when total debits == total
    credits. We round to cents to avoid float noise."""
    return round(sum(debits), 2) == round(sum(credits), 2)
