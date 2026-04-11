"""
Year-by-year cash flow projection engine.

Table structure (per README):
  C1:  Family surplus (combined Ke + Casey income - all household expenses)
  C2:  Surplus distribution (allocation to each account)
  C3:  Rey RESP
  C4:  Jey RESP
  C5:  Casey TFSA
  C6:  Ke TFSA
  C7:  Casey RRSP
  C8:  Ke RRSP
  C9:  Casey Non-reg
  C10: Ke Non-reg (no new contributions)
  Section D: Investment holdings detail
  E1:  Real estate snapshot at retirement
  E2:  Real estate annual growth per property
  E3:  Mortgage amortization per property
  Section B: PSPP pension detail
"""

import math
from datetime import date
from typing import Dict, List, Optional
from dataclasses import dataclass, field

from loader import ModelData, FamilyMember, Mortgage, Property
from pension import calculate_pspp_benefit, pension_adjustment
from cpp_oas import cpp_annual_benefit, oas_annual_benefit


from datetime import datetime as _dt
BASE_YEAR = _dt.now().year        # Projection starts this calendar year
START_YEAR = BASE_YEAR - 1        # Tables open with prior-year snapshot row


def inflate(amount: float, cpi: float, years: int) -> float:
    return amount * ((1 + cpi / 100.0) ** years)

def deflate(amount: float, cpi: float, years: int) -> float:
    if years <= 0:
        return amount
    return amount / ((1 + cpi / 100.0) ** years)


# ═══════════════════════════════════════════════════════════════════════
# Data structures
# ═══════════════════════════════════════════════════════════════════════

@dataclass
class FamilySurplusRow:
    """C1: Family-level combined surplus."""
    year: int
    ke_age: int = 0
    casey_age: int = 0
    ke_gross: float = 0.0
    casey_gross: float = 0.0
    combined_gross: float = 0.0
    tax: float = 0.0
    combined_net: float = 0.0
    exp_day_to_day: float = 0.0
    exp_education: float = 0.0
    exp_vacation: float = 0.0
    exp_healthcare: float = 0.0
    exp_one_time: float = 0.0
    exp_cherrilee: float = 0.0
    exp_rent_archangel: float = 0.0
    exp_rent_stmary: float = 0.0
    exp_rent_delora: float = 0.0
    exp_rent_mcclure: float = 0.0
    total_expenses: float = 0.0
    family_surplus: float = 0.0
    event: str = ''

@dataclass
class DistributionRow:
    """C2: How surplus flows to each account."""
    year: int
    ke_age: int = 0
    surplus: float = 0.0
    rey_resp: float = 0.0
    cesg_rey: float = 0.0
    jey_resp: float = 0.0
    cesg_jey: float = 0.0
    casey_tfsa: float = 0.0
    ke_tfsa: float = 0.0
    casey_rrsp: float = 0.0
    ke_rrsp: float = 0.0
    casey_nonreg: float = 0.0
    ke_nonreg: float = 0.0  # Always 0 per README
    event: str = ''

@dataclass
class AccountBalanceRow:
    """C3-C10: Per-account balance table."""
    year: int
    age: int = 0
    beginning_balance: float = 0.0
    transfer_in: float = 0.0
    asset_growth: float = 0.0
    ending_balance: float = 0.0
    event: str = ''

@dataclass
class RespRow:
    """C3/C4: RESP table (extends AccountBalanceRow with CESG)."""
    year: int
    child_age: int = 0
    beginning_balance: float = 0.0
    contribution: float = 0.0
    cesg: float = 0.0
    asset_growth: float = 0.0
    ending_balance: float = 0.0
    event: str = ''

@dataclass
class ContribRoomRow:
    """Section E contribution room."""
    year: int
    member_id: str = ''
    tfsa_opening: float = 0.0
    tfsa_new: float = 0.0
    tfsa_used: float = 0.0
    tfsa_closing: float = 0.0
    rrsp_opening: float = 0.0
    rrsp_new: float = 0.0
    rrsp_pa: float = 0.0
    rrsp_used: float = 0.0
    rrsp_closing: float = 0.0

@dataclass
class MortgageAmortRow:
    year: int
    beginning_balance: float = 0.0
    annual_payment: float = 0.0
    annual_interest: float = 0.0
    annual_principal: float = 0.0
    ending_balance: float = 0.0

@dataclass
class PropertyYearRow:
    year: int
    property_value: float = 0.0
    outstanding_mortgage: float = 0.0
    net_equity: float = 0.0
    gross_rental_income: float = 0.0
    mortgage_payments: float = 0.0
    property_tax: float = 0.0
    insurance: float = 0.0
    utilities: float = 0.0
    property_management: float = 0.0
    maintenance: float = 0.0
    total_expenses: float = 0.0
    net_rental_income: float = 0.0

@dataclass
class PropertySnapshot:
    property_id: str = ''
    gross_rental_nominal: float = 0.0
    gross_rental_real: float = 0.0
    mortgage_payments_nominal: float = 0.0
    property_tax_nominal: float = 0.0
    insurance_nominal: float = 0.0
    utilities_nominal: float = 0.0
    property_management_nominal: float = 0.0
    maintenance_nominal: float = 0.0
    total_expenses_nominal: float = 0.0
    net_rental_nominal: float = 0.0
    net_rental_real: float = 0.0
    property_value_nominal: float = 0.0
    property_value_real: float = 0.0
    outstanding_mortgage: float = 0.0
    net_equity_nominal: float = 0.0
    net_equity_real: float = 0.0

@dataclass
class PensionDetail:
    member_id: str = ''
    enrolment_date: date = None
    exit_date: date = None
    years_of_service: float = 0.0
    best_5_avg_real: float = 0.0
    best_5_avg_nominal: float = 0.0
    gross_pension_real: float = 0.0
    gross_pension_nominal: float = 0.0
    cpp_offset: float = 0.0
    bridge_annual_real: float = 0.0
    bridge_annual_nominal: float = 0.0
    early_reduction_pct: float = 0.0
    early_reduction_dollar: float = 0.0
    rule_of_85_check: float = 0.0
    rule_of_85_met: bool = False
    final_annual_pension_real: float = 0.0
    final_annual_pension_nominal: float = 0.0
    pension_start_age: int = 0
    deferred: bool = False

@dataclass
class CppDetail:
    """B2: CPP calculation detail per member."""
    member_id: str = ''
    monthly_benefit_2025: float = 0.0
    start_age: int = 0
    cpi_rate: float = 0.0
    years_to_start: int = 0
    indexed_monthly: float = 0.0
    early_late_adjustment: str = ''
    adjustment_months: int = 0
    adjustment_factor: float = 1.0
    adjusted_monthly: float = 0.0
    annual_benefit: float = 0.0

@dataclass
class OasDetail:
    """B3: OAS calculation detail per member."""
    member_id: str = ''
    monthly_benefit_2025: float = 0.0
    start_age: int = 0
    cpi_rate: float = 0.0
    years_to_start: int = 0
    indexed_monthly: float = 0.0
    deferral_months: int = 0
    deferral_factor: float = 1.0
    adjusted_monthly: float = 0.0
    annual_benefit: float = 0.0
    note: str = ''

@dataclass
class ProjectionResult:
    # C1: Family surplus
    c1_family_surplus: List[FamilySurplusRow] = field(default_factory=list)
    # C2: Distribution
    c2_distribution: List[DistributionRow] = field(default_factory=list)
    # C3-C10: Account balance tables (keyed by C-label)
    account_tables: Dict[str, List] = field(default_factory=dict)
    # Section B1: PSPP pension details
    pension_details: Dict[str, PensionDetail] = field(default_factory=dict)
    # Section B2: CPP details
    cpp_details: Dict[str, CppDetail] = field(default_factory=dict)
    # Section B3: OAS details
    oas_details: Dict[str, OasDetail] = field(default_factory=dict)
    # E1: Property snapshots at retirement
    property_snapshots: Dict[str, PropertySnapshot] = field(default_factory=dict)
    # E2: Property annual growth
    property_annual: Dict[str, List[PropertyYearRow]] = field(default_factory=dict)
    # E3: Mortgage amortization
    mortgage_amort: Dict[str, List[MortgageAmortRow]] = field(default_factory=dict)
    # Contribution room tracking
    contrib_room: List[ContribRoomRow] = field(default_factory=list)
    # CPP/OAS per member (annual amounts)
    cpp_annual: Dict[str, float] = field(default_factory=dict)
    oas_annual: Dict[str, float] = field(default_factory=dict)
    # RRSP annuity per member
    rrsp_annuity: Dict[str, float] = field(default_factory=dict)
    # Aggregated at Ke's retirement
    net_rental_income_nominal: float = 0.0
    re_equity_nominal: float = 0.0
    resp_balance_nominal: float = 0.0
    overrides: dict = field(default_factory=dict)


# ═══════════════════════════════════════════════════════════════════════
# E3: Mortgage amortization
# ═══════════════════════════════════════════════════════════════════════

def _build_mortgage_amort(mortgage: Mortgage, end_year: int) -> List[MortgageAmortRow]:
    rows = []
    if not mortgage or mortgage.principal <= 0:
        return rows
    monthly_rate = mortgage.interest_rate / 12.0
    balance = mortgage.principal
    start_year = mortgage.first_payment_date.year

    for year in range(start_year, end_year + 1):
        if balance <= 0.01:
            break
        beg = balance
        yr_int = yr_prin = 0.0
        for _ in range(12):
            if balance <= 0.01:
                break
            interest = balance * monthly_rate
            if mortgage.mortgage_payment_frequency == 'bi-weekly':
                monthly_pmt = mortgage.mortgage_payment_amount * 26 / 12
            else:
                monthly_pmt = mortgage.mortgage_payment_amount
            prin = min(max(monthly_pmt - interest, 0), balance)
            yr_int += interest
            yr_prin += prin
            balance -= prin
        rows.append(MortgageAmortRow(year=year, beginning_balance=beg,
            annual_payment=yr_int + yr_prin, annual_interest=yr_int,
            annual_principal=yr_prin, ending_balance=max(0, balance)))
    return rows


# ═══════════════════════════════════════════════════════════════════════
# E2: Real estate annual growth
# ═══════════════════════════════════════════════════════════════════════

def _build_property_annual(prop, mortgage, monthly_rent, amort_rows, cpi, re_growth, end_year, ownership, prop_exp=None, vacancy_rate=0.0):
    amort_by_yr = {r.year: r for r in amort_rows}
    if prop_exp is not None:
        base_tax = prop_exp.property_tax
        base_ins = prop_exp.insurance
        base_util = prop_exp.utilities
        base_repair = prop_exp.repair_maintenance
    else:
        # Fallback estimates if no property_expenses data
        base_tax = prop.appraisal_value * 0.01
        base_ins = prop.appraisal_value * 0.003
        base_util = 0
        base_repair = 0
    rows = []
    for year in range(START_YEAR, end_year + 1):
        yrs = max(0, year - BASE_YEAR)
        cpi_f = (1 + cpi / 100.0) ** yrs
        re_f = (1 + re_growth / 100.0) ** yrs
        pv = prop.appraisal_value * re_f * ownership
        a = amort_by_yr.get(year)
        mtg_bal = (a.ending_balance if a else 0.0) * ownership
        mtg_pmt = (a.annual_payment if a else 0.0) * ownership
        gr = monthly_rent * 12 * cpi_f * ownership * (1 - vacancy_rate)
        pt = base_tax * cpi_f * ownership
        ins = base_ins * cpi_f * ownership
        ut = base_util * cpi_f * ownership
        mg = 0  # property management — currently not tracked separately
        mt = base_repair * cpi_f * ownership
        te = mtg_pmt + pt + ins + ut + mg + mt
        rows.append(PropertyYearRow(year=year, property_value=pv,
            outstanding_mortgage=mtg_bal, net_equity=pv - mtg_bal,
            gross_rental_income=gr, mortgage_payments=mtg_pmt,
            property_tax=pt, insurance=ins, utilities=ut,
            property_management=mg, maintenance=mt,
            total_expenses=te, net_rental_income=gr - te))
    return rows


# ═══════════════════════════════════════════════════════════════════════
# Main projection
# ═══════════════════════════════════════════════════════════════════════

def run_projection(data: ModelData, overrides: dict = None) -> ProjectionResult:
    result = ProjectionResult()
    if overrides:
        result.overrides = overrides

    # ── Assumptions ──
    cpi = data.get_assumption('cpi_inflation_rate_pct')
    salary_growth = data.get_assumption('base_salary_growth_rate_pct')
    inv_return = data.get_assumption('nominal_investment_return_pct')
    tax_working = data.get_assumption('effective_tax_rate_working_pct')
    rrsp_annuity_rate = data.get_assumption('rrsp_annuity_rate_pct')
    re_growth = data.get_assumption('re_growth_rate_pct')
    re_vacancy = data.get_assumption('re_vacancy_rate') / 100.0
    tfsa_limit_2025 = data.get_assumption('tfsa_annual_limit_2025')
    rrsp_limit_2025 = data.get_assumption('rrsp_annual_limit_2025')
    resp_contrib = data.get_assumption('resp_annual_contribution')
    cesg_annual = data.get_assumption('resp_cesg_annual_match')
    cesg_lifetime = data.get_assumption('resp_cesg_lifetime_limit')
    resp_lifetime = data.get_assumption('resp_lifetime_contribution_limit')
    cpp_monthly_2025 = data.get_assumption('cpp_avg_monthly_benefit_2025')
    oas_monthly_2025 = data.get_assumption('oas_monthly_benefit_2025')
    ke_cpp_start = int(data.get_assumption('ke_cpp_start_age'))
    casey_cpp_start = int(data.get_assumption('casey_cpp_start_age'))
    ke_oas_start = int(data.get_assumption('ke_oas_start_age'))
    casey_oas_start = int(data.get_assumption('casey_oas_start_age'))
    cpp_early_red = data.get_assumption('cpp_early_reduction_pct_per_month')
    cpp_late_inc = data.get_assumption('cpp_late_increase_pct_per_month')
    ke_life = int(data.get_assumption('ke_life_expectancy_age'))
    casey_life = int(data.get_assumption('casey_life_expectancy_age'))

    accrual_rate_pct = data.get_pspp('benefit_accrual_rate_pct')
    cpp_int_rate_pct = data.get_pspp('cpp_integration_rate_pct')
    ympe_2025 = data.get_pspp('ympe_2025')
    early_red_pyr = data.get_pspp('early_retirement_reduction_pct_per_year')
    rule_85 = data.get_pspp('rule_of_85_eligible') == 'y'
    bridge_end_age = int(data.get_pspp('bridge_benefit_end_age'))
    deferred_age = int(data.get_pspp('early_exit_deferred_pension_start_age'))

    ke = data.members['ke']
    casey = data.members['casey']
    children = {cid: data.members[cid] for cid in ['rey', 'jey']}
    end_year = max(ke.date_of_birth.year + ke_life, casey.date_of_birth.year + casey_life)
    ke_retire_yr = ke.retirement_year
    casey_retire_yr = casey.retirement_year

    # ── E3: Mortgage amortization ──
    for mg_id, mg in data.mortgages.items():
        result.mortgage_amort[mg_id] = _build_mortgage_amort(mg, end_year)

    # ── E2: Real estate annual ──
    for prop_id, prop in data.properties.items():
        mg = data.mortgage_for_property(prop_id)
        amort = result.mortgage_amort.get(mg.id, []) if mg else []
        tenants = data.tenants_for_property(prop_id)
        rent = sum(t.expected_rent_monthly for t in tenants)
        if prop_id == 'Cherrilee':
            rent = 0
        own = 0.5 if prop_id == 'McClure' else 1.0
        prop_exp = data.property_expenses.get(prop_id)
        result.property_annual[prop_id] = _build_property_annual(
            prop, mg, rent, amort, cpi, re_growth, end_year, own, prop_exp, re_vacancy)

    # ── E1: RE snapshot at Ke's retirement ──
    yrs_retire = ke_retire_yr - BASE_YEAR
    for prop_id, annual in result.property_annual.items():
        for row in annual:
            if row.year == ke_retire_yr:
                result.property_snapshots[prop_id] = PropertySnapshot(
                    property_id=prop_id,
                    gross_rental_nominal=row.gross_rental_income,
                    gross_rental_real=deflate(row.gross_rental_income, cpi, yrs_retire),
                    mortgage_payments_nominal=row.mortgage_payments,
                    property_tax_nominal=row.property_tax,
                    insurance_nominal=row.insurance,
                    utilities_nominal=row.utilities,
                    property_management_nominal=row.property_management,
                    maintenance_nominal=row.maintenance,
                    total_expenses_nominal=row.total_expenses,
                    net_rental_nominal=row.net_rental_income,
                    net_rental_real=deflate(row.net_rental_income, cpi, yrs_retire),
                    property_value_nominal=row.property_value,
                    property_value_real=deflate(row.property_value, cpi, yrs_retire),
                    outstanding_mortgage=row.outstanding_mortgage,
                    net_equity_nominal=row.net_equity,
                    net_equity_real=deflate(row.net_equity, cpi, yrs_retire))
                break

    # ── Section B: PSPP ──
    for member in [ke, casey]:
        if not member.pspp_enrolled:
            continue
        exit_dt = member.pspp_exit_date or member.retirement_date
        exit_type = member.pspp_exit_type or 'full_career'
        yrs_since = BASE_YEAR - member.pspp_enrolment_date.year
        sal_enrol = (member.current_annual_base_salary / ((1 + salary_growth / 100.0) ** yrs_since)
                     if member.current_annual_base_salary > 0 else 0.0)
        pspp = calculate_pspp_benefit(
            enrolment_date=member.pspp_enrolment_date, exit_date=exit_dt,
            exit_type=exit_type, retirement_age=member.retirement_age,
            base_salary_at_enrolment=sal_enrol,
            salary_growth_rate=salary_growth / 100.0,
            accrual_rate_pct=accrual_rate_pct,
            cpp_integration_rate_pct=cpp_int_rate_pct,
            ympe_2025=ympe_2025, cpi_rate=cpi,
            early_reduction_pct_per_year=early_red_pyr,
            rule_of_85_eligible=rule_85,
            deferred_pension_start_age=deferred_age,
            bridge_end_age=bridge_end_age)
        yr = member.retirement_year - BASE_YEAR
        nom_p = pspp['annual_pension']
        nom_b = pspp['bridge_benefit']
        if pspp['deferred']:
            yrs_to_start = pspp['pension_start_age'] - member.age_at(exit_dt)
            nom_p = pspp['annual_pension'] * ((1 + cpi / 100.0) ** yrs_to_start)
            yr_start = (member.date_of_birth.year + pspp['pension_start_age']) - BASE_YEAR
            real_p = deflate(nom_p, cpi, yr_start)
        else:
            real_p = deflate(nom_p, cpi, yr)
        result.pension_details[member.id] = PensionDetail(
            member_id=member.id, enrolment_date=member.pspp_enrolment_date,
            exit_date=exit_dt, years_of_service=pspp['years_of_service'],
            best_5_avg_real=deflate(pspp['best_5_avg'], cpi, yr),
            best_5_avg_nominal=pspp['best_5_avg'],
            gross_pension_real=deflate(pspp['gross_pension'], cpi, yr),
            gross_pension_nominal=pspp['gross_pension'],
            cpp_offset=pspp['cpp_offset'],
            bridge_annual_real=deflate(nom_b, cpi, yr),
            bridge_annual_nominal=nom_b,
            early_reduction_pct=pspp['early_reduction_pct'],
            early_reduction_dollar=pspp['gross_pension'] * pspp['early_reduction_pct'],
            rule_of_85_check=pspp['rule_of_85_margin'],
            rule_of_85_met=pspp['rule_of_85_met'],
            final_annual_pension_real=real_p,
            final_annual_pension_nominal=nom_p,
            pension_start_age=pspp['pension_start_age'],
            deferred=pspp['deferred'])

    # ── CPP / OAS ──
    for member, cs, os_ in [(ke, ke_cpp_start, ke_oas_start), (casey, casey_cpp_start, casey_oas_start)]:
        yrs_to_cpp = member.date_of_birth.year + cs - 2025
        yrs_to_oas = member.date_of_birth.year + os_ - 2025

        # CPP calculation with detail
        cpp_indexed_monthly = cpp_monthly_2025 * ((1 + cpi / 100.0) ** yrs_to_cpp)
        if cs < 65:
            cpp_adj_months = (65 - cs) * 12
            cpp_adj_type = 'Early reduction'
            cpp_factor = max(0.0, 1.0 - (cpp_early_red / 100.0) * cpp_adj_months)
        elif cs > 65:
            cpp_adj_months = (cs - 65) * 12
            cpp_adj_type = 'Late increase'
            cpp_factor = 1.0 + (cpp_late_inc / 100.0) * cpp_adj_months
        else:
            cpp_adj_months = 0
            cpp_adj_type = 'None (age 65)'
            cpp_factor = 1.0
        cpp_adjusted_monthly = cpp_indexed_monthly * cpp_factor
        cpp_ann = cpp_adjusted_monthly * 12

        result.cpp_annual[member.id] = cpp_ann
        result.cpp_details[member.id] = CppDetail(
            member_id=member.id, monthly_benefit_2025=cpp_monthly_2025,
            start_age=cs, cpi_rate=cpi, years_to_start=yrs_to_cpp,
            indexed_monthly=cpp_indexed_monthly,
            early_late_adjustment=cpp_adj_type, adjustment_months=cpp_adj_months,
            adjustment_factor=cpp_factor, adjusted_monthly=cpp_adjusted_monthly,
            annual_benefit=cpp_ann)

        # OAS calculation with detail
        if os_ < 65:
            oas_ann = 0.0
            result.oas_details[member.id] = OasDetail(
                member_id=member.id, monthly_benefit_2025=oas_monthly_2025,
                start_age=os_, cpi_rate=cpi, years_to_start=yrs_to_oas,
                note='OAS not available before age 65')
        else:
            oas_indexed_monthly = oas_monthly_2025 * ((1 + cpi / 100.0) ** yrs_to_oas)
            oas_defer_months = min((os_ - 65) * 12, 60) if os_ > 65 else 0
            oas_factor = 1.0 + 0.006 * oas_defer_months
            oas_adjusted_monthly = oas_indexed_monthly * oas_factor
            oas_ann = oas_adjusted_monthly * 12
            result.oas_details[member.id] = OasDetail(
                member_id=member.id, monthly_benefit_2025=oas_monthly_2025,
                start_age=os_, cpi_rate=cpi, years_to_start=yrs_to_oas,
                indexed_monthly=oas_indexed_monthly,
                deferral_months=oas_defer_months, deferral_factor=oas_factor,
                adjusted_monthly=oas_adjusted_monthly, annual_benefit=oas_ann)

        result.oas_annual[member.id] = oas_ann if os_ >= 65 else 0.0

    # ── Property annual lookups for household expense ──
    cherrilee_annual_by_yr = {}
    for row in result.property_annual.get('Cherrilee', []):
        cherrilee_annual_by_yr[row.year] = row

    # Investment properties (everything except Cherrilee) — per-property net rent by year
    invest_prop_ids = [pid for pid in result.property_annual if pid != 'Cherrilee']
    invest_annual_by_prop_yr: Dict[str, Dict[int, float]] = {}
    for pid in invest_prop_ids:
        by_yr = {}
        for row in result.property_annual[pid]:
            by_yr[row.year] = row.net_rental_income
        invest_annual_by_prop_yr[pid] = by_yr

    def household_expenses(year):
        cats = {
            'day_to_day': 0.0, 'education': 0.0, 'vacation': 0.0,
            'healthcare': 0.0, 'one_time': 0.0,
        }
        for exp in data.expenses:
            if exp.shock_scenario_only:
                continue
            m = data.members.get(exp.linked_member_id)
            if not m:
                continue
            age = m.age_in_year(year)
            if exp.start_age <= age <= exp.end_age:
                amt = inflate(exp.annual_amount, cpi, max(0, year - BASE_YEAR))
                cat = exp.category if exp.category in cats else 'day_to_day'
                cats[cat] += amt
        # Add Cherrilee total expense from property growth table
        ch = cherrilee_annual_by_yr.get(year)
        cherrilee_exp = ch.total_expenses if ch else 0.0
        # Per-property negative net rental income (only when < 0)
        rent_by_prop = {}
        neg_rent_total = 0.0
        for pid in invest_prop_ids:
            nri = invest_annual_by_prop_yr[pid].get(year, 0.0)
            val = abs(nri) if nri < 0 else 0.0
            rent_by_prop[pid] = val
            neg_rent_total += val
        total = sum(cats.values()) + cherrilee_exp + neg_rent_total
        return {**cats, 'cherrilee': cherrilee_exp, 'rent_by_prop': rent_by_prop,
                'neg_rent_total': neg_rent_total, 'total': total}

    # ── Account starting balances ──
    bals = {
        'rey_resp': data.account_balances.get('rey_resp', 0.0),
        'jey_resp': data.account_balances.get('jey_resp', 0.0),
        'casey_tfsa': data.account_balances.get('casey_tfsa', 0.0),
        'ke_tfsa': data.account_balances.get('ke_tfsa', 0.0),
        'casey_rrsp': data.account_balances.get('casey_rrsp', 0.0),
        'ke_rrsp': data.account_balances.get('ke_rrsp', 0.0),
        'casey_nonreg': data.account_balances.get('casey_nonreg', 0.0),
        'ke_nonreg': data.account_balances.get('ke_nonreg', 0.0),
    }

    # Contribution room
    casey_tfsa_room = data.accounts['casey_tfsa'].contribution_room_remaining
    ke_tfsa_room = data.accounts['ke_tfsa'].contribution_room_remaining
    casey_rrsp_room = data.accounts['casey_rrsp'].contribution_room_remaining
    ke_rrsp_room = data.accounts['ke_rrsp'].contribution_room_remaining

    # RESP cumulative tracking
    resp_cum_contrib = {'rey': 0.0, 'jey': 0.0}
    resp_cum_cesg = {'rey': 0.0, 'jey': 0.0}
    resp_end = {'rey': children['rey'].date_of_birth.year + 18,
                'jey': children['jey'].date_of_birth.year + 18}

    # ── Initialize C-table lists ──
    c_tables = {k: [] for k in ['C3', 'C4', 'C5', 'C6', 'C7', 'C8', 'C9', 'C10']}
    c_acct_map = {
        'C3': 'rey_resp', 'C4': 'jey_resp',
        'C5': 'casey_tfsa', 'C6': 'ke_tfsa',
        'C7': 'casey_rrsp', 'C8': 'ke_rrsp',
        'C9': 'casey_nonreg', 'C10': 'ke_nonreg',
    }

    # 2025 starting balance rows
    for c_label, acct_id in c_acct_map.items():
        if c_label in ('C3', 'C4'):
            child_id = 'rey' if c_label == 'C3' else 'jey'
            c_tables[c_label].append(RespRow(
                year=START_YEAR, child_age=children[child_id].age_in_year(START_YEAR),
                beginning_balance=bals[acct_id], ending_balance=bals[acct_id],
                event='Starting balance'))
        else:
            mid = acct_id.split('_')[0]
            c_tables[c_label].append(AccountBalanceRow(
                year=START_YEAR, age=data.members[mid].age_in_year(START_YEAR),
                beginning_balance=bals[acct_id], ending_balance=bals[acct_id],
                event='Starting balance'))

    # ── Year-by-year projection ──
    for year in range(BASE_YEAR, end_year + 1):
        yrs = year - BASE_YEAR
        ke_working = year < ke_retire_yr
        casey_working = year < casey_retire_yr
        anyone_working = ke_working or casey_working

        # ── C1: Family surplus ──
        ke_salary = ke.current_annual_base_salary * ((1 + salary_growth / 100.0) ** yrs) if ke_working and ke.current_annual_base_salary > 0 else 0.0
        casey_salary = casey.current_annual_base_salary * ((1 + salary_growth / 100.0) ** yrs) if casey_working and casey.current_annual_base_salary > 0 else 0.0
        # Parental leave: Casey's salary reduced by $60k in 2026 and 2027
        if year in (2026, 2027):
            casey_salary = max(0, casey_salary - 60000)
        ke_gross = ke_salary + ke_salary * ke.performance_bonus_pct_of_base if ke_working else 0.0
        casey_gross = casey_salary + casey_salary * casey.performance_bonus_pct_of_base if casey_working else 0.0
        combined_gross = ke_gross + casey_gross
        tax = combined_gross * (tax_working / 100.0)
        combined_net = combined_gross - tax
        exp_breakdown = household_expenses(year)
        total_exp = exp_breakdown['total']
        surplus = combined_net - total_exp

        events = []
        if year == ke_retire_yr:
            events.append('Ke retires')
        if year == casey_retire_yr:
            events.append('Casey retires')
        for cid, child in children.items():
            if year == child.date_of_birth.year + 18:
                events.append(f'{child.name} turns 18')
        if surplus < 0 and anyone_working:
            events.append('DEFICIT')

        result.c1_family_surplus.append(FamilySurplusRow(
            year=year, ke_age=ke.age_in_year(year), casey_age=casey.age_in_year(year),
            ke_gross=ke_gross, casey_gross=casey_gross,
            combined_gross=combined_gross, tax=tax, combined_net=combined_net,
            exp_day_to_day=exp_breakdown['day_to_day'],
            exp_education=exp_breakdown['education'],
            exp_vacation=exp_breakdown['vacation'],
            exp_healthcare=exp_breakdown['healthcare'],
            exp_one_time=exp_breakdown['one_time'],
            exp_cherrilee=exp_breakdown['cherrilee'],
            exp_rent_archangel=exp_breakdown['rent_by_prop'].get('Archangel', 0.0),
            exp_rent_stmary=exp_breakdown['rent_by_prop'].get('StMary', 0.0),
            exp_rent_delora=exp_breakdown['rent_by_prop'].get('Delora', 0.0),
            exp_rent_mcclure=exp_breakdown['rent_by_prop'].get('McClure', 0.0),
            total_expenses=total_exp, family_surplus=surplus,
            event=' | '.join(events)))

        # ── Contribution room updates ──
        if year > BASE_YEAR:
            yrs_from_2025 = year - 2025
            nom_tfsa = tfsa_limit_2025 * ((1 + cpi / 100.0) ** yrs_from_2025)
            tfsa_new = math.floor(nom_tfsa / 500) * 500
            casey_tfsa_room += tfsa_new
            ke_tfsa_room += tfsa_new

            for mid, working, salary in [
                ('casey', casey_working, casey_salary),
                ('ke', ke_working, ke_salary)
            ]:
                if working and salary > 0:
                    prior_sal = data.members[mid].current_annual_base_salary * (
                        (1 + salary_growth / 100.0) ** (yrs - 1))
                    # Parental leave: Casey's prior year salary reduced in 2026-2027
                    if mid == 'casey' and (year - 1) in (2026, 2027):
                        prior_sal = max(0, prior_sal - 60000)
                    pa = 0.0
                    if data.members[mid].pspp_enrolled:
                        pa = pension_adjustment(accrual_rate_pct / 100.0, prior_sal)
                    rrsp_cap = rrsp_limit_2025 * ((1 + cpi / 100.0) ** yrs_from_2025)
                    new_room = max(0, min(prior_sal * 0.18 - pa, rrsp_cap))
                    if mid == 'casey':
                        casey_rrsp_room += new_room
                    else:
                        ke_rrsp_room += new_room
        else:
            tfsa_new = 0

        # ── C2: Distribute surplus ──
        # Order: Rey RESP → Jey RESP → Casey TFSA → Ke TFSA → Casey RRSP → Ke RRSP → Casey non-reg
        remaining = max(0, surplus) if anyone_working else 0.0
        dist = DistributionRow(year=year, ke_age=ke.age_in_year(year), surplus=surplus)

        # Rey RESP
        if year <= resp_end['rey'] and resp_cum_contrib['rey'] + resp_contrib <= resp_lifetime:
            amt = min(remaining, resp_contrib)
            dist.rey_resp = amt
            remaining -= amt
        # Jey RESP
        if year <= resp_end['jey'] and resp_cum_contrib['jey'] + resp_contrib <= resp_lifetime:
            amt = min(remaining, resp_contrib)
            dist.jey_resp = amt
            remaining -= amt
        # Casey TFSA
        amt = min(remaining, max(0, casey_tfsa_room))
        dist.casey_tfsa = amt
        casey_tfsa_room -= amt
        remaining -= amt
        # Ke TFSA
        amt = min(remaining, max(0, ke_tfsa_room))
        dist.ke_tfsa = amt
        ke_tfsa_room -= amt
        remaining -= amt
        # Casey RRSP
        amt = min(remaining, max(0, casey_rrsp_room))
        dist.casey_rrsp = amt
        casey_rrsp_room -= amt
        remaining -= amt
        # Ke RRSP
        amt = min(remaining, max(0, ke_rrsp_room))
        dist.ke_rrsp = amt
        ke_rrsp_room -= amt
        remaining -= amt
        # Casey non-reg (all remaining)
        dist.casey_nonreg = remaining
        dist.event = ' | '.join(events)

        # ── C3-C4: RESP with CESG ──
        for c_label, child_id in [('C3', 'rey'), ('C4', 'jey')]:
            acct_id = c_acct_map[c_label]
            bal = bals[acct_id]
            contrib_from_dist = dist.rey_resp if child_id == 'rey' else dist.jey_resp
            cesg = 0.0
            if contrib_from_dist > 0:
                resp_cum_contrib[child_id] += contrib_from_dist
                if resp_cum_cesg[child_id] + cesg_annual <= cesg_lifetime:
                    cesg = cesg_annual
                    resp_cum_cesg[child_id] += cesg
            # Record CESG on distribution row
            if child_id == 'rey':
                dist.cesg_rey = cesg
            else:
                dist.cesg_jey = cesg
            growth = bal * (inv_return / 100.0)
            new_bal = bal + growth + contrib_from_dist + cesg
            ev = ''
            if year == resp_end[child_id]:
                ev = f'{children[child_id].name} turns 18'
            c_tables[c_label].append(RespRow(
                year=year, child_age=children[child_id].age_in_year(year),
                beginning_balance=bal, contribution=contrib_from_dist,
                cesg=cesg, asset_growth=growth, ending_balance=new_bal, event=ev))
            bals[acct_id] = new_bal

        result.c2_distribution.append(dist)

        # ── C5-C10: Account balance tables ──
        transfers = {
            'C5': dist.casey_tfsa, 'C6': dist.ke_tfsa,
            'C7': dist.casey_rrsp, 'C8': dist.ke_rrsp,
            'C9': dist.casey_nonreg, 'C10': 0.0,  # Ke non-reg: no contributions
        }
        for c_label in ['C5', 'C6', 'C7', 'C8', 'C9', 'C10']:
            acct_id = c_acct_map[c_label]
            mid = acct_id.split('_')[0]
            bal = bals[acct_id]
            xfer = transfers[c_label]
            growth = bal * (inv_return / 100.0)
            new_bal = bal + growth + xfer
            ev = ''
            if c_label in ('C7', 'C8'):
                member = ke if mid == 'ke' else casey
                if year == member.retirement_year:
                    ev = 'Annuitized'
                    result.rrsp_annuity[mid] = bal * (rrsp_annuity_rate / 100.0)
            if year == ke_retire_yr and 'ke' in acct_id:
                ev = ev or 'Ke retires'
            if year == casey_retire_yr and 'casey' in acct_id:
                ev = ev or 'Casey retires'
            c_tables[c_label].append(AccountBalanceRow(
                year=year, age=data.members[mid].age_in_year(year),
                beginning_balance=bal, transfer_in=xfer,
                asset_growth=growth, ending_balance=new_bal, event=ev))
            bals[acct_id] = new_bal

        # ── Section E: Contribution room ──
        for mid, tr, tn in [('casey', casey_tfsa_room, tfsa_new), ('ke', ke_tfsa_room, tfsa_new)]:
            rrsp_r = casey_rrsp_room if mid == 'casey' else ke_rrsp_room
            result.contrib_room.append(ContribRoomRow(
                year=year, member_id=mid,
                tfsa_opening=tr + (dist.casey_tfsa if mid == 'casey' else dist.ke_tfsa) - tn,
                tfsa_new=tn,
                tfsa_used=dist.casey_tfsa if mid == 'casey' else dist.ke_tfsa,
                tfsa_closing=tr,
                rrsp_closing=rrsp_r))

    result.account_tables = c_tables

    # ── Aggregate at Ke's retirement ──
    total_rent = total_eq = 0.0
    for pid, snap in result.property_snapshots.items():
        if pid != 'Cherrilee':
            total_rent += snap.net_rental_nominal
        total_eq += snap.net_equity_nominal
    result.net_rental_income_nominal = total_rent
    result.re_equity_nominal = total_eq

    # RESP balance at Ke's retirement
    resp_bal = 0.0
    for c_label in ['C3', 'C4']:
        for row in c_tables[c_label]:
            if row.year == ke_retire_yr:
                resp_bal += row.ending_balance
                break
    result.resp_balance_nominal = resp_bal

    # ── Reconciliation ──
    _reconcile(data, result)
    return result


def _reconcile(data, result):
    errors = []
    tol = 1.0
    ke_retire = data.members['ke'].retirement_year
    casey_retire = data.members['casey'].retirement_year

    def _bal_at(c_label, year):
        for r in result.account_tables.get(c_label, []):
            if r.year == year:
                return r.ending_balance
        return 0.0

    def _beg_at(c_label, year):
        for r in result.account_tables.get(c_label, []):
            if r.year == year:
                return r.beginning_balance
        return 0.0

    # RRSP annuity: (C8 beg + C7 beg at retirement year) × rate
    rate = data.get_assumption('rrsp_annuity_rate_pct')
    expected = (_beg_at('C8', ke_retire) + _beg_at('C7', casey_retire)) * (rate / 100.0)
    actual = sum(result.rrsp_annuity.values())
    if abs(expected - actual) > tol:
        errors.append(f"RRSP annuity: expected {expected:,.0f}, got {actual:,.0f}")

    # RESP: C3 + C4 at Ke's retirement
    resp_check = _bal_at('C3', ke_retire) + _bal_at('C4', ke_retire)
    if abs(resp_check - result.resp_balance_nominal) > tol:
        errors.append(f"RESP balance: C3+C4={resp_check:,.0f}, result={result.resp_balance_nominal:,.0f}")

    # E2 ← E3 mortgage consistency
    for mg_id, amort in result.mortgage_amort.items():
        pid = data.mortgages[mg_id].property_id
        own = 0.5 if pid == 'McClure' else 1.0
        e2 = result.property_annual.get(pid, [])
        aby = {r.year: r for r in amort}
        for row in e2:
            a = aby.get(row.year)
            if a and abs(row.outstanding_mortgage - a.ending_balance * own) > tol:
                errors.append(f"E2/E3 {pid} yr {row.year}: mtg mismatch")

    # E1 ← E2
    for pid, snap in result.property_snapshots.items():
        for row in result.property_annual.get(pid, []):
            if row.year == ke_retire:
                if abs(snap.net_rental_nominal - row.net_rental_income) > tol:
                    errors.append(f"E1/E2 {pid}: rental mismatch")
                break

    if errors:
        print("\n=== RECONCILIATION ERRORS ===")
        for e in errors:
            print(f"  ERROR: {e}")
        raise ValueError(f"Reconciliation failed with {len(errors)} error(s)")
