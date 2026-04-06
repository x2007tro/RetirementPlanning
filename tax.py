"""
Flat effective tax rate calculations.
Two rates: working years and retirement years.
"""


def tax_working(gross_income: float, rate_pct: float) -> float:
    """Apply flat effective tax rate during working years."""
    return gross_income * (rate_pct / 100.0)


def tax_retirement(gross_income: float, rate_pct: float) -> float:
    """Apply flat effective tax rate during retirement."""
    return gross_income * (rate_pct / 100.0)


def net_of_tax(gross_income: float, rate_pct: float) -> float:
    """Return income after flat tax."""
    return gross_income * (1.0 - rate_pct / 100.0)
