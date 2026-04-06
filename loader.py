"""
Reads all Excel sheets and holdings CSVs into structured Python objects.
Source of truth: retirement_plan_final.xlsx
"""

import os
import csv
from datetime import datetime, date
from dataclasses import dataclass, field
from typing import List, Dict, Optional
import openpyxl


WORKBOOK_PATH = os.path.join(os.path.dirname(__file__), 'retirement_plan_final.xlsx')
HOLDINGS_DIR = os.path.join(os.path.dirname(__file__), 'holdings')


@dataclass
class FamilyMember:
    id: str
    name: str
    relationship: str
    date_of_birth: date
    province_of_residence: str
    employer: Optional[str]
    employed_date: Optional[date]
    current_annual_base_salary: float
    performance_bonus_pct_of_base: float
    pspp_enrolled: bool
    pspp_enrolment_date: Optional[date]
    pspp_exit_date: Optional[date]
    pspp_exit_type: Optional[str]
    retirement_date: Optional[date]

    @property
    def age_at(self):
        """Return a function that computes age at a given date."""
        def _age(d):
            return d.year - self.date_of_birth.year - (
                (d.month, d.day) < (self.date_of_birth.month, self.date_of_birth.day)
            )
        return _age

    def age_in_year(self, year: int) -> int:
        return year - self.date_of_birth.year

    @property
    def retirement_year(self) -> Optional[int]:
        return self.retirement_date.year if self.retirement_date else None

    @property
    def retirement_age(self) -> Optional[int]:
        if self.retirement_date:
            return self.age_at(self.retirement_date)
        return None


@dataclass
class InvestmentAccount:
    id: str
    member_id: str
    account_type: str  # RRSP, TFSA, Non-Registered, RESP
    contribution_room_remaining: float
    snapshot_date: Optional[date]
    ownership_share: float  # 1.0 for individual, 0.5 for shared RESP
    holdings_file: Optional[str]


@dataclass
class Expense:
    id: str
    category: str
    description: str
    annual_amount: float  # real 2026 dollars
    linked_member_id: str
    start_age: int
    end_age: int
    shock_scenario_only: bool


@dataclass
class Property:
    id: str
    province: str
    municipality: str
    ownership: str
    purchase_price: float
    purchase_date: date
    appraisal_value: float
    no_of_units: int


@dataclass
class Mortgage:
    id: str
    property_id: str
    status: str
    lender: str
    interest_rate: float
    interest_rate_type: str
    principal: float
    mortgage_term_months: int
    amortization_period_months: int
    first_payment_date: date
    mortgage_payment_amount: float
    mortgage_payment_frequency: str  # 'monthly' or 'bi-weekly'


@dataclass
class Tenant:
    id: str
    property_id: str
    unit: str
    expected_rent_monthly: float
    current: bool


@dataclass
class PropertyExpense:
    id: str  # property_id
    property_tax: float  # annual
    insurance: float
    power: float
    water: float
    garbage: float
    natural_gas: float
    lawn_care: float
    repair_maintenance: float

    @property
    def utilities(self) -> float:
        return self.power + self.water + self.garbage + self.natural_gas + self.lawn_care


@dataclass
class PsppParam:
    id: str
    parameter: str
    value: object
    value_type: str
    applies_to: str
    shockable: bool


@dataclass
class Assumption:
    id: str
    category: str
    parameter: str
    base_case_value: object
    unit: str
    shockable: bool


@dataclass
class RetirementTarget:
    id: str
    category: str
    description: str
    target_value: object  # float or str ('y')
    unit: str
    nominal_or_real: str
    linked_member_id: str
    shockable: bool


@dataclass
class Scenario:
    scenario_id: str
    category: str
    description: str
    include_in_summary: bool


@dataclass
class ScenarioOverride:
    scenario_id: str
    table: str
    parameter: str
    override_value: str  # always stored as string — cast at apply time


@dataclass
class ModelData:
    """Container for all loaded data."""
    members: Dict[str, FamilyMember] = field(default_factory=dict)
    accounts: Dict[str, InvestmentAccount] = field(default_factory=dict)
    expenses: List[Expense] = field(default_factory=list)
    properties: Dict[str, Property] = field(default_factory=dict)
    mortgages: Dict[str, Mortgage] = field(default_factory=dict)
    tenants: List[Tenant] = field(default_factory=list)
    property_expenses: Dict[str, PropertyExpense] = field(default_factory=dict)
    pspp_params: Dict[str, PsppParam] = field(default_factory=dict)
    assumptions: Dict[str, object] = field(default_factory=dict)
    targets: List[RetirementTarget] = field(default_factory=list)
    scenarios: List[Scenario] = field(default_factory=list)
    scenario_overrides: Dict[str, List[ScenarioOverride]] = field(default_factory=dict)
    account_balances: Dict[str, float] = field(default_factory=dict)

    def get_assumption(self, parameter: str):
        """Look up an assumption by parameter name, return base_case_value."""
        for a in self.assumptions.values():
            if a.parameter == parameter:
                return a.base_case_value
        raise KeyError(f"Assumption '{parameter}' not found")

    def get_pspp(self, parameter: str):
        """Look up a PSPP parameter by name, return value."""
        for p in self.pspp_params.values():
            if p.parameter == parameter:
                return p.value
        raise KeyError(f"PSPP parameter '{parameter}' not found")

    def get_target(self, category: str) -> RetirementTarget:
        for t in self.targets:
            if t.category == category:
                return t
        raise KeyError(f"Target category '{category}' not found")

    def tenants_for_property(self, property_id: str) -> List[Tenant]:
        return [t for t in self.tenants if t.property_id == property_id and t.current]

    def mortgage_for_property(self, property_id: str) -> Optional[Mortgage]:
        for m in self.mortgages.values():
            if m.property_id == property_id and m.status == 'active':
                return m
        return None


def _to_date(val) -> Optional[date]:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    return None


def _to_float(val, default=0.0) -> float:
    if val is None:
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


def _to_bool(val) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, str):
        return val.strip().lower() in ('y', 'yes', 'true', '1')
    return False


def _read_sheet(wb, sheet_name: str) -> list:
    """Read a sheet into a list of dicts keyed by header row."""
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h).strip() if h else f'col_{i}' for i, h in enumerate(rows[0])]
    result = []
    for row in rows[1:]:
        if row[0] is None:
            continue
        result.append(dict(zip(headers, row)))
    return result


def load_all(workbook_path: str = WORKBOOK_PATH) -> ModelData:
    """Load all data from the Excel workbook and holdings CSVs."""
    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    data = ModelData()

    # Family members
    for r in _read_sheet(wb, 'family_members'):
        m = FamilyMember(
            id=r['id'],
            name=r['name'],
            relationship=r['relationship'],
            date_of_birth=_to_date(r['date_of_birth']),
            province_of_residence=r.get('province_of_residence', 'BC'),
            employer=r.get('employer'),
            employed_date=_to_date(r.get('employed_date')),
            current_annual_base_salary=_to_float(r.get('current_annual_base_salary')),
            performance_bonus_pct_of_base=_to_float(r.get('performance_bonus_pct_of_base')),
            pspp_enrolled=_to_bool(r.get('pspp_enrolled')),
            pspp_enrolment_date=_to_date(r.get('pspp_enrolment_date')),
            pspp_exit_date=_to_date(r.get('pspp_exit_date')),
            pspp_exit_type=r.get('pspp_exit_type'),
            retirement_date=_to_date(r.get('retirement_date')),
        )
        data.members[m.id] = m

    # Investment accounts
    for r in _read_sheet(wb, 'investment_accounts'):
        a = InvestmentAccount(
            id=r['id'],
            member_id=r['member_id'],
            account_type=r['account_type'],
            contribution_room_remaining=_to_float(r.get('contribution_room_remaining')),
            snapshot_date=_to_date(r.get('snapshot_date')),
            ownership_share=_to_float(r.get('ownership', r.get('ownership_share')), 1.0),
            holdings_file=r.get('holdings_file'),
        )
        data.accounts[a.id] = a

    # Expected expenses
    for r in _read_sheet(wb, 'expected_expenses'):
        e = Expense(
            id=r['id'],
            category=r['category'],
            description=r['description'],
            annual_amount=_to_float(r['annual_amount']),
            linked_member_id=r['linked_member_id'],
            start_age=int(r['start_age']),
            end_age=int(r['end_age']),
            shock_scenario_only=_to_bool(r.get('shock_scenario_only')),
        )
        data.expenses.append(e)

    # Properties
    for r in _read_sheet(wb, 'properties'):
        p = Property(
            id=r['id'],
            province=r.get('province', ''),
            municipality=r.get('municipalilty', r.get('municipality', '')),
            ownership=r.get('ownership', ''),
            purchase_price=_to_float(r.get('purchase_price')),
            purchase_date=_to_date(r.get('purchase_date')),
            appraisal_value=_to_float(r.get('appraisal_value')),
            no_of_units=int(_to_float(r.get('no_of_units'), 1)),
        )
        data.properties[p.id] = p

    # Mortgages
    for r in _read_sheet(wb, 'mortgages'):
        mg = Mortgage(
            id=r['id'],
            property_id=r['property_id'],
            status=r.get('status', 'active'),
            lender=r.get('lender', ''),
            interest_rate=_to_float(r.get('interest_rate')),
            interest_rate_type=r.get('interest_rate_type', ''),
            principal=_to_float(r.get('principal')),
            mortgage_term_months=int(_to_float(r.get('mortgage_term_months'))),
            amortization_period_months=int(_to_float(r.get('amortization_period_months'))),
            first_payment_date=_to_date(r.get('first_payment_date')),
            mortgage_payment_amount=_to_float(r.get('mortgage_payment_amount')),
            mortgage_payment_frequency=r.get('mortgage_payment_frequency', 'monthly'),
        )
        data.mortgages[mg.id] = mg

    # Tenants
    for r in _read_sheet(wb, 'tenants'):
        t = Tenant(
            id=r['id'],
            property_id=r['property_id'],
            unit=r.get('unit', ''),
            expected_rent_monthly=_to_float(r.get('expected_rent_monthly')),
            current=_to_bool(r.get('current')),
        )
        data.tenants.append(t)

    # Property expenses
    if 'property_expenses' in wb.sheetnames:
        for r in _read_sheet(wb, 'property_expenses'):
            pe = PropertyExpense(
                id=r['id'],
                property_tax=_to_float(r.get('property_tax_expected_monthly_pymt')) * 12,
                insurance=_to_float(r.get('insurance_expected_monthly_pymt')) * 12,
                power=_to_float(r.get('power_bill_expected_monthly_pymt')) * 12,
                water=_to_float(r.get('utility_water_expected_monthly_pymt')) * 12,
                garbage=_to_float(r.get('garbage_collection_expected_monthly_pymt')) * 12,
                natural_gas=_to_float(r.get('natural_gas_expected_monthly_pymt')) * 12,
                lawn_care=_to_float(r.get('lawn_care_expected_monthly_pymt')) * 12,
                repair_maintenance=_to_float(r.get('repair_and_maintenance_expected_monthly_payment')) * 12,
            )
            data.property_expenses[pe.id] = pe

    # PSPP benefit formula
    for r in _read_sheet(wb, 'pspp_benefit_formula'):
        p = PsppParam(
            id=r['id'],
            parameter=r['parameter'],
            value=r['value'],
            value_type=r.get('value_type', ''),
            applies_to=r.get('applies_to', 'all'),
            shockable=_to_bool(r.get('shockable')),
        )
        data.pspp_params[p.parameter] = p

    # Key assumptions
    for r in _read_sheet(wb, 'key_assumptions'):
        a = Assumption(
            id=r['id'],
            category=r['category'],
            parameter=r['parameter'],
            base_case_value=r['base_case_value'],
            unit=r.get('unit', ''),
            shockable=_to_bool(r.get('shockable')),
        )
        data.assumptions[a.parameter] = a

    # Retirement targets
    for r in _read_sheet(wb, 'retirement_targets'):
        t = RetirementTarget(
            id=r['id'],
            category=r['category'],
            description=r['description'],
            target_value=r['target_value'],
            unit=r.get('unit', ''),
            nominal_or_real=r.get('nominal_or_real', 'real'),
            linked_member_id=r.get('linked_member_id', 'ke'),
            shockable=_to_bool(r.get('shockable')),
        )
        data.targets.append(t)

    # Scenarios
    for r in _read_sheet(wb, 'scenarios'):
        s = Scenario(
            scenario_id=r['scenario_id'],
            category=r.get('category', ''),
            description=r.get('description', ''),
            include_in_summary=_to_bool(r.get('include_in_summary')),
        )
        data.scenarios.append(s)

    # Scenario overrides
    if 'scenario_overrides' in wb.sheetnames:
        for r in _read_sheet(wb, 'scenario_overrides'):
            so = ScenarioOverride(
                scenario_id=r['scenario_id'],
                table=r.get('table', ''),
                parameter=r.get('parameter', ''),
                override_value=str(r.get('override_value', '')),
            )
            if so.scenario_id not in data.scenario_overrides:
                data.scenario_overrides[so.scenario_id] = []
            data.scenario_overrides[so.scenario_id].append(so)

    wb.close()

    # Load portfolio balances from holdings CSVs
    from portfolio import load_all_balances
    data.account_balances = load_all_balances(data.accounts, HOLDINGS_DIR)

    return data


if __name__ == '__main__':
    d = load_all()
    print("Family members:", list(d.members.keys()))
    print("Accounts:", list(d.accounts.keys()))
    print("Expenses:", len(d.expenses))
    print("Properties:", list(d.properties.keys()))
    print("Mortgages:", list(d.mortgages.keys()))
    print("Tenants:", len(d.tenants))
    print("Assumptions:", len(d.assumptions))
    print("Targets:", len(d.targets))
    print("Scenarios:", len(d.scenarios))
    print("\nAccount balances:")
    for k, v in d.account_balances.items():
        print(f"  {k}: ${v:,.2f}")
