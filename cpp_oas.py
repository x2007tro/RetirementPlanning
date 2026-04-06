"""
CPP and OAS benefit calculations.
Applies early/late adjustments and CPI indexing from 2025 base amounts.
"""


def cpp_annual_benefit(
    avg_monthly_benefit_2025: float,
    start_age: int,
    cpi_rate: float,
    years_from_2025_to_start: int,
    early_reduction_pct_per_month: float = 0.6,
    late_increase_pct_per_month: float = 0.7,
) -> float:
    """
    Calculate annual CPP benefit at the given start age.
    Benefit CPI-indexed from 2025 to start year, then adjusted for early/late take-up.
    """
    # Index the 2025 monthly benefit forward to the start year
    monthly = avg_monthly_benefit_2025 * ((1 + cpi_rate / 100.0) ** years_from_2025_to_start)

    if start_age < 65:
        months_early = (65 - start_age) * 12
        factor = 1.0 - (early_reduction_pct_per_month / 100.0) * months_early
        monthly *= max(factor, 0.0)
    elif start_age > 65:
        months_late = (start_age - 65) * 12
        factor = 1.0 + (late_increase_pct_per_month / 100.0) * months_late
        monthly *= factor

    return monthly * 12


def oas_annual_benefit(
    monthly_benefit_2025: float,
    start_age: int,
    cpi_rate: float,
    years_from_2025_to_start: int,
) -> float:
    """
    Calculate annual OAS benefit.
    OAS minimum start age is 65. Deferral to age 70 increases by 0.6%/month (max 36%).
    If start_age < 65, returns 0 (OAS not available).
    """
    if start_age < 65:
        return 0.0

    monthly = monthly_benefit_2025 * ((1 + cpi_rate / 100.0) ** years_from_2025_to_start)

    if start_age > 65:
        months_deferred = min((start_age - 65) * 12, 60)  # cap at 70
        monthly *= (1.0 + 0.006 * months_deferred)

    return monthly * 12
