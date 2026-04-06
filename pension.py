"""
BC Public Service Pension Plan (PSPP) benefit calculations.

Handles full career, early exit (vested), and early exit (unvested) paths.
PSPP pensionable earnings = base salary only (no bonus).
"""

from datetime import date
from typing import Optional


def years_of_service(enrolment_date: date, exit_date: date) -> float:
    """Calculate years of pensionable service."""
    return (exit_date - enrolment_date).days / 365.25


def best_5_avg_salary(
    base_salary_at_enrolment: float,
    salary_growth_rate: float,
    years_enrol_to_exit: int,
) -> float:
    """
    Calculate best 5 consecutive years average salary.
    Since salary grows monotonically, the best 5 = the last 5 years before exit.
    """
    if years_enrol_to_exit <= 0:
        return base_salary_at_enrolment

    salaries = [
        base_salary_at_enrolment * ((1 + salary_growth_rate) ** y)
        for y in range(years_enrol_to_exit + 1)
    ]
    last_5 = salaries[-min(5, len(salaries)):]
    return sum(last_5) / len(last_5)


def pension_adjustment(accrual_rate: float, salary: float) -> float:
    """
    Pension Adjustment (PA) — reduces RRSP room.
    PA = (9 x accrual_rate x salary) - 600
    accrual_rate is a decimal (e.g. 0.0185).
    """
    return max(0, (9 * accrual_rate * salary) - 600)


def calculate_pspp_benefit(
    enrolment_date: date,
    exit_date: date,
    exit_type: str,
    retirement_age: int,
    base_salary_at_enrolment: float,
    salary_growth_rate: float,
    accrual_rate_pct: float,
    cpp_integration_rate_pct: float,
    ympe_2025: float,
    cpi_rate: float,
    early_reduction_pct_per_year: float = 3.0,
    rule_of_85_eligible: bool = True,
    deferred_pension_start_age: int = 65,
    bridge_end_age: int = 65,
    early_retirement_min_age: int = 55,
) -> dict:
    """
    Calculate PSPP pension benefit.

    Returns dict with all pension components:
    - annual_pension: annual pension after reductions (nominal at exit/retirement)
    - bridge_benefit: annual bridge (payable from retirement to bridge_end_age)
    - gross_pension: before CPP integration offset and reductions
    - cpp_offset: CPP integration offset amount
    - years_of_service: pensionable service years
    - best_5_avg: best 5-year average salary (nominal)
    - early_reduction_pct: total reduction applied (0 if none)
    - rule_of_85_met: bool
    - rule_of_85_margin: age + service - 85
    - pension_start_age: when pension payments begin
    - pension_adjustment: PA for RRSP room
    - deferred: True if early exit with deferred pension
    """
    yos = years_of_service(enrolment_date, exit_date)
    years_enrol_to_exit = int((exit_date - enrolment_date).days / 365.25)

    best_5 = best_5_avg_salary(
        base_salary_at_enrolment, salary_growth_rate, years_enrol_to_exit
    )

    accrual = accrual_rate_pct / 100.0
    cpp_int = cpp_integration_rate_pct / 100.0

    # Gross pension = accrual_rate x years_of_service x best_5_avg
    gross = accrual * yos * best_5

    # CPP integration offset: reduced accrual on earnings below YMPE
    # Grow YMPE to exit year
    years_to_exit = max(0, exit_date.year - 2025)
    ympe_at_exit = ympe_2025 * ((1 + cpi_rate / 100.0) ** years_to_exit)
    cpp_offset = cpp_int * yos * min(best_5, ympe_at_exit)

    # Annual pension after CPP integration (this is the lifetime pension)
    annual_pension = gross - cpp_offset

    # Bridge benefit = CPP offset, payable from retirement to age 65
    # Compensates for CPP integration until CPP starts at 65
    bridge = cpp_offset

    # PA for RRSP room (uses current year salary, not best_5)
    current_salary = base_salary_at_enrolment * ((1 + salary_growth_rate) ** years_enrol_to_exit)
    pa = pension_adjustment(accrual, current_salary)

    # Rule of 85
    rule85_sum = retirement_age + yos
    rule85_margin = rule85_sum - 85
    rule85_met = rule_of_85_eligible and rule85_sum >= 85

    result = {
        'gross_pension': gross,
        'cpp_offset': cpp_offset,
        'annual_pension': annual_pension,
        'bridge_benefit': bridge,
        'years_of_service': yos,
        'best_5_avg': best_5,
        'early_reduction_pct': 0.0,
        'rule_of_85_met': rule85_met,
        'rule_of_85_margin': rule85_margin,
        'pension_start_age': retirement_age,
        'pension_adjustment': pa,
        'deferred': False,
    }

    # ── Exit type handling ──

    if exit_type == 'early_exit_unvested':
        result['annual_pension'] = 0.0
        result['bridge_benefit'] = 0.0
        result['pension_start_age'] = None
        return result

    if exit_type == 'early_exit_vested':
        # Frozen pension at exit date, payable at deferred_pension_start_age
        # No bridge benefit for early leavers
        result['pension_start_age'] = deferred_pension_start_age
        result['bridge_benefit'] = 0.0
        result['deferred'] = True
        return result

    # ── Full career: check for early retirement reduction ──

    if rule85_met:
        # No reduction — Rule of 85 satisfied
        pass
    elif retirement_age >= 65:
        # No reduction at 65+
        pass
    elif retirement_age >= 60 and yos >= 25:
        # Unreduced at 60 with 25+ years of service
        pass
    else:
        # Early retirement reduction applies
        if retirement_age >= 60:
            qualifying_age = 65
        elif rule_of_85_eligible:
            qualifying_age = min(65, int(85 - yos))
        else:
            qualifying_age = 65

        years_early = max(0, qualifying_age - retirement_age)
        reduction = years_early * (early_reduction_pct_per_year / 100.0)
        result['early_reduction_pct'] = reduction
        result['annual_pension'] = annual_pension * (1 - reduction)
        result['bridge_benefit'] = bridge * (1 - reduction)

    return result
