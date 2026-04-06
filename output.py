"""
Formats and prints results to terminal + writes retirement_output.xlsx.
All sections: Summary Tables 1-3, Sections A, B, C1-C10, D (holdings), E1-E3.
"""

from typing import Dict, List
from openpyxl import Workbook
from openpyxl.styles import Font

from loader import ModelData, HOLDINGS_DIR
from portfolio import parse_holdings_detail, _find_holdings_file
from projection import (
    ProjectionResult, PensionDetail, CppDetail, OasDetail, PropertySnapshot,
    RespRow, AccountBalanceRow, FamilySurplusRow, DistributionRow,
    deflate, inflate, BASE_YEAR,
)


# C-label to account_id mapping
C_ACCT_MAP = {
    'C3': 'rey_resp', 'C4': 'jey_resp',
    'C5': 'casey_tfsa', 'C6': 'ke_tfsa',
    'C7': 'casey_rrsp', 'C8': 'ke_rrsp',
    'C9': 'casey_nonreg', 'C10': 'ke_nonreg',
}


NUM_FMT = '#,##0'


def _fmt(val: float) -> str:
    if val < 0:
        return f"-${abs(val):,.0f}"
    return f"${val:,.0f}"


def _set_cell(ws, row, col, val):
    """Write a value to a cell; round floats to nearest dollar with comma format."""
    if isinstance(val, float):
        cell = ws.cell(row, col, round(val))
        cell.number_format = NUM_FMT
    else:
        ws.cell(row, col, val)


def _pf(passed: bool) -> str:
    return "PASS" if passed else "FAIL"


def _bal_at(result, c_label, year):
    for r in result.account_tables.get(c_label, []):
        if r.year == year:
            return r.ending_balance
    return 0.0


def _beg_at(result, c_label, year):
    for r in result.account_tables.get(c_label, []):
        if r.year == year:
            return r.beginning_balance
    return 0.0


# ═══════════════════════════════════════════════════════════════════════
# Build summary dict from projection result
# ═══════════════════════════════════════════════════════════════════════

def build_summary(data: ModelData, result: ProjectionResult) -> dict:
    """Build Summary Tables 1, 2, 3 — all derived from C3-C10 and E1."""

    cpi = data.get_assumption('cpi_inflation_rate_pct')
    tax_retire = data.get_assumption('effective_tax_rate_retirement_pct')
    rrsp_annuity_rate = data.get_assumption('rrsp_annuity_rate_pct')
    inv_return = data.get_assumption('nominal_investment_return_pct')
    re_growth = data.get_assumption('re_growth_rate_pct')

    ke = data.members['ke']
    casey = data.members['casey']
    ke_retire_yr = ke.retirement_year
    casey_retire_yr = casey.retirement_year
    yrs_to_ke_retire = ke_retire_yr - BASE_YEAR
    ke_life = int(data.get_assumption('ke_life_expectancy_age'))
    life_exp_year = ke.date_of_birth.year + ke_life
    yrs_to_life = life_exp_year - BASE_YEAR

    # ── Wealth snapshot from C5-C10 ──
    tfsa_nom = _bal_at(result, 'C6', ke_retire_yr) + _bal_at(result, 'C5', ke_retire_yr)
    nonreg_nom = _bal_at(result, 'C10', ke_retire_yr) + _bal_at(result, 'C9', ke_retire_yr)
    liquid_nom = tfsa_nom + nonreg_nom
    liquid_real = deflate(liquid_nom, cpi, yrs_to_ke_retire)

    # RESP from C3+C4 at Ke's retirement
    resp_nom = _bal_at(result, 'C3', ke_retire_yr) + _bal_at(result, 'C4', ke_retire_yr)
    resp_real = deflate(resp_nom, cpi, yrs_to_ke_retire)

    # RRSP annuity from beginning balance at retirement year
    ke_rrsp_bal = _beg_at(result, 'C8', ke_retire_yr)
    casey_rrsp_bal = _beg_at(result, 'C7', casey_retire_yr)
    rrsp_annuity_nom = (ke_rrsp_bal + casey_rrsp_bal) * (rrsp_annuity_rate / 100.0)
    rrsp_annuity_real = deflate(rrsp_annuity_nom, cpi, yrs_to_ke_retire)

    # ── Pension income ──
    ke_pension_nom = 0.0
    casey_pension_nom = 0.0
    ke_pd = result.pension_details.get('ke')
    casey_pd = result.pension_details.get('casey')
    bridge_end = int(data.get_pspp('bridge_benefit_end_age'))

    if ke_pd:
        ke_pension_nom = ke_pd.final_annual_pension_nominal
        if ke.retirement_age < bridge_end:
            ke_pension_nom += ke_pd.bridge_annual_nominal
    if casey_pd:
        casey_pension_nom = casey_pd.final_annual_pension_nominal
        if casey.retirement_age < bridge_end:
            casey_pension_nom += casey_pd.bridge_annual_nominal

    # CPP + OAS
    ke_cpp = result.cpp_annual.get('ke', 0.0)
    ke_oas = result.oas_annual.get('ke', 0.0)
    casey_cpp = result.cpp_annual.get('casey', 0.0)
    casey_oas = result.oas_annual.get('casey', 0.0)

    ke_total_pension = ke_pension_nom + ke_cpp + ke_oas
    casey_total_pension = casey_pension_nom + casey_cpp + casey_oas

    # Net rental income (from E1, investment properties only)
    net_rental_nom = result.net_rental_income_nominal

    # ── Total retirement income ──
    total_gross_nom = ke_total_pension + casey_total_pension + rrsp_annuity_nom + net_rental_nom
    taxable_nom = ke_total_pension + casey_total_pension + rrsp_annuity_nom + net_rental_nom
    tax_nom = taxable_nom * (tax_retire / 100.0)
    net_nom = total_gross_nom - tax_nom
    net_real = deflate(net_nom, cpi, yrs_to_ke_retire)

    # RE equity (from E1)
    re_equity_nom = result.re_equity_nominal
    re_equity_real = deflate(re_equity_nom, cpi, yrs_to_ke_retire)

    # ── Total expenses at retirement (from C1) ──
    total_expense_nom = 0.0
    for row in result.c1_family_surplus:
        if row.year == ke_retire_yr:
            total_expense_nom = row.total_expenses
            break
    total_expense_real = deflate(total_expense_nom, cpi, yrs_to_ke_retire)

    # ── Mortgage-free check ──
    mortgage_free = True
    for mg_id, amort in result.mortgage_amort.items():
        for row in amort:
            if row.year == ke_retire_yr and row.ending_balance > 0.01:
                mortgage_free = False
                break

    # ── Estate at life expectancy ──
    yrs_retire_to_death = life_exp_year - ke_retire_yr
    liquid_at_life_nom = liquid_nom * ((1 + inv_return / 100.0) ** yrs_retire_to_death)

    re_at_life_nom = 0.0
    for prop_id, annual in result.property_annual.items():
        for row in annual:
            if row.year == life_exp_year:
                re_at_life_nom += row.net_equity
                break
        else:
            if annual:
                last = annual[-1]
                extra_yrs = life_exp_year - last.year
                re_at_life_nom += last.net_equity * ((1 + re_growth / 100.0) ** extra_yrs)

    estate_nom = liquid_at_life_nom + re_at_life_nom
    estate_real = deflate(estate_nom, cpi, yrs_to_life)

    # ── Pass/fail ──
    income_target = data.get_target('income')
    liquidity_target = data.get_target('liquidity')
    estate_target = data.get_target('estate')

    income_thresh = income_target.target_value * 12  # monthly -> annual
    liquidity_thresh = liquidity_target.target_value
    estate_thresh = estate_target.target_value

    # OAS clawback risk
    oas_threshold = 90000
    ke_gross_indiv = ke_total_pension + rrsp_annuity_nom / 2
    casey_gross_indiv = casey_total_pension + rrsp_annuity_nom / 2

    tr = tax_retire / 100.0
    return {
        # Table 1
        'annual_income_real': net_real,
        'liquid_cash_real': liquid_real,
        'resp_balance_real': resp_real,
        're_equity_real': re_equity_real,
        # Table 2
        'income_pass': net_real >= income_thresh,
        'income_actual': net_real,
        'income_threshold': income_thresh,
        'liquidity_pass': liquid_real >= liquidity_thresh,
        'liquidity_actual': liquid_real,
        'liquidity_threshold': liquidity_thresh,
        'mortgage_pass': mortgage_free,
        'estate_pass': estate_real >= estate_thresh,
        'estate_actual': estate_real,
        'estate_threshold': estate_thresh,
        # Table 3 — income sources
        'ke_pension_gross_nom': ke_total_pension,
        'ke_pension_tax_nom': ke_total_pension * tr,
        'ke_pension_net_nom': ke_total_pension * (1 - tr),
        'ke_pension_net_real': deflate(ke_total_pension * (1 - tr), cpi, yrs_to_ke_retire),
        'casey_pension_gross_nom': casey_total_pension,
        'casey_pension_tax_nom': casey_total_pension * tr,
        'casey_pension_net_nom': casey_total_pension * (1 - tr),
        'casey_pension_net_real': deflate(casey_total_pension * (1 - tr), cpi, yrs_to_ke_retire),
        'rrsp_annuity_gross_nom': rrsp_annuity_nom,
        'rrsp_annuity_tax_nom': rrsp_annuity_nom * tr,
        'rrsp_annuity_net_nom': rrsp_annuity_nom * (1 - tr),
        'rrsp_annuity_net_real': deflate(rrsp_annuity_nom * (1 - tr), cpi, yrs_to_ke_retire),
        'net_rental_gross_nom': net_rental_nom,
        'net_rental_tax_nom': net_rental_nom * tr if net_rental_nom > 0 else 0,
        'net_rental_net_nom': net_rental_nom * (1 - tr) if net_rental_nom > 0 else net_rental_nom,
        'net_rental_net_real': deflate(net_rental_nom * (1 - tr) if net_rental_nom > 0 else net_rental_nom, cpi, yrs_to_ke_retire),
        'total_gross_nom': total_gross_nom,
        'total_tax_nom': tax_nom,
        'total_net_nom': net_nom,
        'total_net_real': net_real,
        'total_expense_nom': total_expense_nom,
        'total_expense_real': total_expense_real,
        # Table 3 — wealth snapshot
        'tfsa_nom': tfsa_nom,
        'tfsa_real': deflate(tfsa_nom, cpi, yrs_to_ke_retire),
        'nonreg_nom': nonreg_nom,
        'nonreg_real': deflate(nonreg_nom, cpi, yrs_to_ke_retire),
        'liquid_nom': liquid_nom,
        'liquid_real': liquid_real,
        'resp_nom': resp_nom,
        'resp_real': resp_real,
        're_equity_nom': re_equity_nom,
        're_equity_real': re_equity_real,
        'total_wealth_nom': liquid_nom + resp_nom + re_equity_nom,
        'total_wealth_real': liquid_real + resp_real + re_equity_real,
        # Warnings
        'ke_oas_clawback': deflate(ke_gross_indiv, cpi, yrs_to_ke_retire) > oas_threshold,
        'casey_oas_clawback': deflate(casey_gross_indiv, cpi, yrs_to_ke_retire) > oas_threshold,
        'ke_pension_detail': ke_pd,
        'casey_pension_detail': casey_pd,
    }


# ═══════════════════════════════════════════════════════════════════════
# Terminal output
# ═══════════════════════════════════════════════════════════════════════

def print_terminal(data: ModelData, summaries: Dict[str, dict], labels: Dict[str, str]):
    """Print summary to terminal — same layout as Excel summary sheet."""
    scenarios = list(summaries.keys())
    cw = 18  # column width per scenario
    lw = 40  # label width
    base = summaries[scenarios[0]]

    def _hdr(title):
        print(f"\n{'=' * (lw + 2 + cw * len(scenarios))}")
        print(f"  {title}")
        print(f"{'=' * (lw + 2 + cw * len(scenarios))}")

    def _scen_hdr():
        cols = ''.join(f"{labels.get(s, s)[:cw-1]:>{cw}}" for s in scenarios)
        print(f"  {'':>{lw}} {cols}")
        print(f"  {'-' * lw} {('-' * cw) * len(scenarios)}")

    def _row(label, vals):
        cols = ''.join(f"{v:>{cw}}" for v in vals)
        print(f"  {label:<{lw}} {cols}")

    def _section(title):
        print()
        cols = ''.join(f"{'':>{cw}}" for _ in scenarios)
        print(f"  {title:<{lw}} {cols}")
        print(f"  {'-' * lw} {('-' * cw) * len(scenarios)}")

    # ── Personalized summary ──
    ke = data.members['ke']
    retire_age = ke.retirement_age
    income_real = _fmt(round(base['annual_income_real'], -3))
    liquid_real = _fmt(round(base['liquid_cash_real'], -3))
    re_equity_real = _fmt(round(base['re_equity_real'], -3))
    print(f"\n  Ke, if you and your spouse both retire at age {retire_age}, you are expected to have"
          f" {income_real} of annual net income, liquid cash of {liquid_real}"
          f" and real estate equity of {re_equity_real}."
          f" The amounts are in real terms ({BASE_YEAR} dollars).")

    cpi_pct = data.get_assumption('cpi_inflation_rate_pct')
    sal_pct = data.get_assumption('base_salary_growth_rate_pct')
    re_pct = data.get_assumption('re_growth_rate_pct')
    inv_pct = data.get_assumption('nominal_investment_return_pct')
    vac_pct = data.get_assumption('re_vacancy_rate')
    print(f"  Key assumptions include CPI {cpi_pct}%, salary growth rate {sal_pct}%,"
          f" real estate growth rate {re_pct}%, investment return {inv_pct}%"
          f" and {vac_pct}% vacancy rate.")

    _hdr("SUMMARY")
    _scen_hdr()

    # Table 1
    _section(f'Table 1: Dollar Metrics (real {BASE_YEAR} $)')
    _row('Annual income', [_fmt(summaries[s]['annual_income_real']) for s in scenarios])
    _row('Liquid cash at retirement', [_fmt(summaries[s]['liquid_cash_real']) for s in scenarios])
    _row('RESP balance at retirement', [_fmt(summaries[s]['resp_balance_real']) for s in scenarios])
    _row('RE equity', [_fmt(summaries[s]['re_equity_real']) for s in scenarios])

    # Table 2
    _section('Table 2: Pass/Fail')
    _row(f"Net income >= {_fmt(base['income_threshold'])}",
         [f"{_pf(summaries[s]['income_pass'])} {_fmt(summaries[s]['income_actual'])}" for s in scenarios])
    _row(f"Liquidity >= {_fmt(base['liquidity_threshold'])}",
         [f"{_pf(summaries[s]['liquidity_pass'])} {_fmt(summaries[s]['liquidity_actual'])}" for s in scenarios])
    _row('Mortgage-free',
         [_pf(summaries[s]['mortgage_pass']) for s in scenarios])
    _row(f"Estate >= {_fmt(base['estate_threshold'])}",
         [f"{_pf(summaries[s]['estate_pass'])} {_fmt(summaries[s]['estate_actual'])}" for s in scenarios])

    # Table 3
    _section('Table 3: Income Sources')
    for label, key in [
        ('Ke pension gross (nominal)', 'ke_pension_gross_nom'),
        ('Casey pension gross (nominal)', 'casey_pension_gross_nom'),
        ('RRSP annuity gross (nominal)', 'rrsp_annuity_gross_nom'),
        ('Net rental gross (nominal)', 'net_rental_gross_nom'),
        ('Total gross (nominal)', 'total_gross_nom'),
        ('Total tax (nominal)', 'total_tax_nom'),
        ('Total net (nominal)', 'total_net_nom'),
        (f'Total net (real {BASE_YEAR} $)', 'total_net_real'),
        ('Total expense (nominal)', 'total_expense_nom'),
        (f'Total expense (real {BASE_YEAR} $)', 'total_expense_real'),
    ]:
        _row(label, [_fmt(summaries[s][key]) for s in scenarios])

    # Wealth Snapshot (nominal)
    _section('Wealth Snapshot (nominal)')
    for label, key in [
        ('TFSA', 'tfsa_nom'),
        ('Non-registered', 'nonreg_nom'),
        ('Liquid cash (TFSA + non-reg)', 'liquid_nom'),
        ('RESP', 'resp_nom'),
        ('RE equity', 're_equity_nom'),
        ('Total wealth', 'total_wealth_nom'),
    ]:
        _row(label, [_fmt(summaries[s][key]) for s in scenarios])

    # Wealth Snapshot (real)
    _section(f'Wealth Snapshot (real {BASE_YEAR} $)')
    for label, key in [
        ('Liquid cash', 'liquid_real'),
        ('RESP', 'resp_real'),
        ('RE equity', 're_equity_real'),
    ]:
        _row(label, [_fmt(summaries[s][key]) for s in scenarios])

    # ── Warnings ──
    print(f"\n{'=' * 80}")
    print("  WARNINGS")
    print(f"{'=' * 80}")

    if base.get('ke_oas_clawback'):
        print("  ! Ke: OAS clawback risk \u2014 projected individual income > ~$90,000")
    if base.get('casey_oas_clawback'):
        print("  ! Casey: OAS clawback risk \u2014 projected individual income > ~$90,000")

    ke_pd = base.get('ke_pension_detail')
    if ke_pd and isinstance(ke_pd, PensionDetail):
        margin = ke_pd.rule_of_85_check
        if ke_pd.rule_of_85_met:
            print(f"  Ke: Rule of 85 met (margin = {margin:.1f} years)")
        elif abs(margin) < 1:
            print(f"  ! Ke: Rule of 85 NEAR-MISS (margin = {margin:.1f} years)")

    casey_pd = base.get('casey_pension_detail')
    if casey_pd and isinstance(casey_pd, PensionDetail):
        margin = casey_pd.rule_of_85_check
        if casey_pd.rule_of_85_met:
            print(f"  Casey: Rule of 85 met (margin = {margin:.1f} years)")
        elif abs(margin) < 1:
            print(f"  ! Casey: Rule of 85 NEAR-MISS (margin = {margin:.1f} years)")

    cherrilee_mortgage_in_expenses = any(
        'cherrilee' in e.description.lower() and 'mortgage' in e.description.lower()
        for e in data.expenses
    )
    if not cherrilee_mortgage_in_expenses:
        print("  NOTE: Cherrilee total expense (from property growth table) added as household expense")

    print()


# ═══════════════════════════════════════════════════════════════════════
# Excel output
# ═══════════════════════════════════════════════════════════════════════

def write_excel(
    data: ModelData,
    result: ProjectionResult,
    summary: dict,
    scenario_id: str,
    wb: Workbook,
    write_details: bool = True,
):
    """Write summary sheet + (optionally) investment account growth sheet."""

    bold = Font(bold=True)
    cpi = data.get_assumption('cpi_inflation_rate_pct')
    ke = data.members['ke']
    retire_year = ke.retirement_year
    yrs_to_retire = retire_year - BASE_YEAR

    # ── Summary sheet (metrics as rows, scenarios as columns) ──
    if 'summary' not in wb.sheetnames:
        ws = wb.create_sheet('summary')
    else:
        ws = wb['summary']

    # Row labels (written once with the first scenario)
    row_labels = [
        f'--- Table 1: Dollar Metrics (real {BASE_YEAR} $) ---',
        'Annual income',
        'Liquid cash at retirement',
        'RESP balance at retirement',
        'RE equity',
        '',
        '--- Table 2: Pass/Fail ---',
        f"Net income >= {_fmt(summary['income_threshold'])}",
        f"Liquidity >= {_fmt(summary['liquidity_threshold'])}",
        'Mortgage-free',
        f"Estate >= {_fmt(summary['estate_threshold'])}",
        '',
        '--- Table 3: Income Sources ---',
        'Ke pension gross (nominal)',
        'Casey pension gross (nominal)',
        'RRSP annuity gross (nominal)',
        'Net rental gross (nominal)',
        'Total gross (nominal)',
        'Total tax (nominal)',
        'Total net (nominal)',
        f'Total net (real {BASE_YEAR} $)',
        'Total expense (nominal)',
        f'Total expense (real {BASE_YEAR} $)',
        '',
        '--- Wealth Snapshot (nominal) ---',
        'TFSA',
        'Non-registered',
        'Liquid cash (TFSA + non-reg)',
        'RESP',
        'RE equity',
        'Total wealth',
        '',
        f'--- Wealth Snapshot (real {BASE_YEAR} $) ---',
        'Liquid cash',
        'RESP',
        'RE equity',
    ]

    row_values = [
        '',
        summary['annual_income_real'],
        summary['liquid_cash_real'],
        summary['resp_balance_real'],
        summary['re_equity_real'],
        '',
        '',
        f"{_pf(summary['income_pass'])} {_fmt(summary['income_actual'])}",
        f"{_pf(summary['liquidity_pass'])} {_fmt(summary['liquidity_actual'])}",
        _pf(summary['mortgage_pass']),
        f"{_pf(summary['estate_pass'])} {_fmt(summary['estate_actual'])}",
        '',
        '',
        summary['ke_pension_gross_nom'],
        summary['casey_pension_gross_nom'],
        summary['rrsp_annuity_gross_nom'],
        summary['net_rental_gross_nom'],
        summary['total_gross_nom'],
        summary['total_tax_nom'],
        summary['total_net_nom'],
        summary['total_net_real'],
        summary['total_expense_nom'],
        summary['total_expense_real'],
        '',
        '',
        summary['tfsa_nom'],
        summary['nonreg_nom'],
        summary['liquid_nom'],
        summary['resp_nom'],
        summary['re_equity_nom'],
        summary['total_wealth_nom'],
        '',
        '',
        summary['liquid_real'],
        summary['resp_real'],
        summary['re_equity_real'],
    ]

    # Determine which column to write to
    # Column 1 = labels, column 2+ = scenario values
    col = 2
    while ws.cell(2, col).value is not None:
        col += 1

    # Write labels in column 1 (only once)
    if col == 2:
        for i, label in enumerate(row_labels):
            if label:
                ws.cell(3 + i, 1, label)

    # Write scenario header and values
    ws.cell(2, col, scenario_id).font = bold
    for i, val in enumerate(row_values):
        if val != '':
            _set_cell(ws, 3 + i, col, val)

    if not write_details:
        return

    # ── Investment account growth sheet ──
    name = f'investment account growth'
    if name in wb.sheetnames:
        ds = wb[name]
    else:
        ds = wb.create_sheet(name)
    row = 2

    def _title(text):
        nonlocal row
        row += 1
        ds.cell(row, 1, text).font = bold
        row += 1

    def _headers(hdrs):
        nonlocal row
        for c, h in enumerate(hdrs, 1):
            ds.cell(row, c, h).font = bold
        row += 1

    def _data_row(vals):
        nonlocal row
        for c, v in enumerate(vals, 1):
            _set_cell(ds, row, c, v)
        row += 1

    # ── C1: Family Surplus ──
    _title('Section C1 \u2014 Family Surplus')
    _headers(['Year', 'Ke Age', 'Casey Age', 'Ke Gross', 'Casey Gross',
              'Combined Gross', 'Tax', 'Combined Net',
              'Day-to-Day', 'Education', 'Vacation', 'Healthcare',
              'One-Time', 'Cherrilee',
              'Rent-Archangel', 'Rent-StMary', 'Rent-Delora', 'Rent-McClure',
              'Total Expenses', 'Family Surplus', 'Event'])
    for r in result.c1_family_surplus:
        if r.year > retire_year + 2:
            break
        _data_row([r.year, r.ke_age, r.casey_age, r.ke_gross, r.casey_gross,
                    r.combined_gross, r.tax, r.combined_net,
                    r.exp_day_to_day, r.exp_education, r.exp_vacation,
                    r.exp_healthcare, r.exp_one_time, r.exp_cherrilee,
                    r.exp_rent_archangel, r.exp_rent_stmary,
                    r.exp_rent_delora, r.exp_rent_mcclure,
                    r.total_expenses, r.family_surplus, r.event])

    # ── C2: Surplus Distribution ──
    _title('Section C2 \u2014 Surplus Distribution')
    _headers(['Year', 'Ke Age', 'Surplus', 'Rey RESP', 'CESG (Rey)',
              'Jey RESP', 'CESG (Jey)', 'Casey TFSA', 'Ke TFSA',
              'Casey RRSP', 'Ke RRSP', 'Casey Non-reg', 'Ke Non-reg', 'Event'])
    for r in result.c2_distribution:
        if r.year > retire_year + 2:
            break
        _data_row([r.year, r.ke_age, r.surplus, r.rey_resp, r.cesg_rey,
                    r.jey_resp, r.cesg_jey, r.casey_tfsa, r.ke_tfsa,
                    r.casey_rrsp, r.ke_rrsp, r.casey_nonreg, r.ke_nonreg, r.event])

    # ── C3-C4: RESP tables ──
    c_resp_labels = {'C3': 'Rey RESP', 'C4': 'Jey RESP'}
    for c_label in ['C3', 'C4']:
        table = result.account_tables.get(c_label, [])
        if not table:
            continue
        _title(f'Section {c_label} \u2014 {c_resp_labels[c_label]}')
        _headers(['Year', 'Child Age', 'Beg Balance', 'Contribution', 'CESG',
                   'Asset Growth', 'End Balance', 'Event'])
        for r in table:
            _data_row([r.year, r.child_age, r.beginning_balance, r.contribution,
                        r.cesg, r.asset_growth, r.ending_balance, r.event])

    # ── C5-C10: Account balance tables ──
    c_labels = {
        'C5': 'Casey TFSA', 'C6': 'Ke TFSA',
        'C7': 'Casey RRSP', 'C8': 'Ke RRSP',
        'C9': 'Casey Non-reg', 'C10': 'Ke Non-reg',
    }
    hdrs = ['Year', 'Age', 'Beg Balance', 'Transfer In', 'Asset Growth', 'End Balance', 'Event']

    for c_label in ['C5', 'C6', 'C7', 'C8', 'C9', 'C10']:
        table = result.account_tables.get(c_label, [])
        if not table:
            continue
        acct_id = C_ACCT_MAP[c_label]
        mid = acct_id.split('_')[0]
        member = data.members[mid]
        max_yr = (member.retirement_year or 2050) + 5

        _title(f'Section {c_label} \u2014 {c_labels[c_label]}')
        _headers(hdrs)
        for r in table:
            if r.year > max_yr:
                break
            _data_row([r.year, r.age, r.beginning_balance, r.transfer_in,
                        r.asset_growth, r.ending_balance, r.event])

    # C11 written to dedicated tab (see write_contribution_room)
    # E1 written to dedicated tab (see write_re_snapshot)
    # E2 and E3 written to dedicated tabs (see write_mortgage_schedule, write_property_growth)


def write_contribution_room(data: ModelData, result: ProjectionResult, wb: Workbook):
    """Write TFSA/RRSP contribution room to a dedicated tab, split by Ke and Casey."""
    bold = Font(bold=True)
    sheet_name = 'contribution room'
    if sheet_name in wb.sheetnames:
        return
    ws = wb.create_sheet(sheet_name)
    row = 2

    hdrs = ['Year', 'TFSA Open', 'TFSA New', 'TFSA Used', 'TFSA Close', 'RRSP Close']

    for mid, label in [('ke', 'Ke'), ('casey', 'Casey')]:
        member = data.members[mid]
        retire_yr = member.retirement_year

        row += 1
        ws.cell(row, 1, f'{label} \u2014 TFSA / RRSP Contribution Room').font = bold
        row += 1
        for c, h in enumerate(hdrs, 1):
            ws.cell(row, c, h).font = bold
        row += 1

        for cr in result.contrib_room:
            if cr.member_id != mid:
                continue
            if cr.year > retire_yr:
                continue
            for c, v in enumerate([cr.year, cr.tfsa_opening, cr.tfsa_new,
                                    cr.tfsa_used, cr.tfsa_closing, cr.rrsp_closing], 1):
                _set_cell(ws, row, c, v)
            row += 1


def write_re_snapshot(data: ModelData, result: ProjectionResult, wb: Workbook):
    """Write real estate snapshot at retirement to a dedicated tab."""
    bold = Font(bold=True)
    cpi = data.get_assumption('cpi_inflation_rate_pct')
    ke = data.members['ke']
    retire_year = ke.retirement_year
    yrs_to_retire = retire_year - BASE_YEAR

    sheet_name = 'RE snapshot at retirement'
    if sheet_name in wb.sheetnames:
        return
    ws = wb.create_sheet(sheet_name)
    row = 2

    ws.cell(row, 1, 'Section E1 \u2014 Real Estate Snapshot at Retirement').font = bold
    row += 1

    hdrs = ['Property', 'Gross Rent Nom', 'Gross Rent Real', 'Mortgage Pmt',
            'Property Tax', 'Insurance', 'Utilities', 'Mgmt', 'Maintenance',
            'Total Expenses', 'Net Rental Nom', 'Net Rental Real',
            'Property Value Nom', 'Property Value Real',
            'Outstanding Mortgage', 'Net Equity Nom', 'Net Equity Real']
    for c, h in enumerate(hdrs, 1):
        ws.cell(row, c, h).font = bold
    row += 1

    totals = {k: 0.0 for k in ['gross_nom', 'gross_real', 'mtg', 'tax', 'ins', 'util',
              'mgmt', 'maint', 'tot_exp', 'net_nom', 'net_real', 'pv_nom', 'pv_real',
              'mtg_bal', 'eq_nom', 'eq_real']}

    for prop_id in ['Archangel', 'StMary', 'Delora', 'McClure', 'Cherrilee']:
        sn = result.property_snapshots.get(prop_id)
        if not sn:
            continue
        note = ' (50% share)' if prop_id == 'McClure' else ''
        note += ' (owner-occupied)' if prop_id == 'Cherrilee' else ''
        vals = [
            prop_id + note,
            sn.gross_rental_nominal, sn.gross_rental_real,
            sn.mortgage_payments_nominal, sn.property_tax_nominal,
            sn.insurance_nominal, sn.utilities_nominal, sn.property_management_nominal,
            sn.maintenance_nominal, sn.total_expenses_nominal,
            sn.net_rental_nominal, sn.net_rental_real,
            sn.property_value_nominal, sn.property_value_real,
            sn.outstanding_mortgage, sn.net_equity_nominal, sn.net_equity_real,
        ]
        for c, v in enumerate(vals, 1):
            _set_cell(ws, row, c, v)
        row += 1

        totals['gross_nom'] += sn.gross_rental_nominal
        totals['gross_real'] += sn.gross_rental_real
        totals['mtg'] += sn.mortgage_payments_nominal
        totals['tax'] += sn.property_tax_nominal
        totals['ins'] += sn.insurance_nominal
        totals['util'] += sn.utilities_nominal
        totals['mgmt'] += sn.property_management_nominal
        totals['maint'] += sn.maintenance_nominal
        totals['tot_exp'] += sn.total_expenses_nominal
        totals['net_nom'] += sn.net_rental_nominal
        totals['net_real'] += sn.net_rental_real
        totals['pv_nom'] += sn.property_value_nominal
        totals['pv_real'] += sn.property_value_real
        totals['mtg_bal'] += sn.outstanding_mortgage
        totals['eq_nom'] += sn.net_equity_nominal
        totals['eq_real'] += sn.net_equity_real

    tot_vals = ['TOTAL',
                totals['gross_nom'], totals['gross_real'], totals['mtg'],
                totals['tax'], totals['ins'], totals['util'], totals['mgmt'],
                totals['maint'], totals['tot_exp'], totals['net_nom'], totals['net_real'],
                totals['pv_nom'], totals['pv_real'], totals['mtg_bal'],
                totals['eq_nom'], totals['eq_real']]
    for c, v in enumerate(tot_vals, 1):
        _set_cell(ws, row, c, v)
        ws.cell(row, c).font = bold


def write_mortgage_schedule(data: ModelData, result: ProjectionResult, wb: Workbook):
    """Write all mortgage amortization tables to a dedicated 'mortgage payment schedule' tab."""
    bold = Font(bold=True)
    sheet_name = 'mortgage payment schedule'
    if sheet_name in wb.sheetnames:
        return  # already written
    ws = wb.create_sheet(sheet_name)
    row = 2

    for mg_id in sorted(result.mortgage_amort.keys()):
        amort = result.mortgage_amort[mg_id]
        prop_id = data.mortgages[mg_id].property_id
        row += 1
        ws.cell(row, 1, f'Mortgage {mg_id} ({prop_id})').font = bold
        row += 1
        for c, h in enumerate(['Year', 'Beg Balance', 'Annual Payment', 'Interest', 'Principal', 'End Balance'], 1):
            ws.cell(row, c, h).font = bold
        row += 1
        total_interest = 0.0
        total_principal = 0.0
        for r in amort:
            for c, v in enumerate([r.year, r.beginning_balance, r.annual_payment,
                                    r.annual_interest, r.annual_principal, r.ending_balance], 1):
                _set_cell(ws, row, c, v)
            row += 1
            total_interest += r.annual_interest
            total_principal += r.annual_principal
        for c, v in enumerate(['TOTAL', '', total_interest + total_principal,
                                total_interest, total_principal, ''], 1):
            _set_cell(ws, row, c, v)
        row += 1


def write_property_growth(data: ModelData, result: ProjectionResult, wb: Workbook):
    """Write all property annual growth tables to a dedicated 'property growth' tab."""
    bold = Font(bold=True)
    sheet_name = 'property growth'
    if sheet_name in wb.sheetnames:
        return  # already written
    ws = wb.create_sheet(sheet_name)
    row = 2

    hdrs = ['Year', 'Prop Value', 'Mortgage Bal', 'Net Equity',
            'Gross Rent', 'Mortgage Pmt', 'Prop Tax', 'Insurance',
            'Utilities', 'Mgmt', 'Maintenance', 'Total Exp', 'Net Rental']

    for prop_id in ['Archangel', 'StMary', 'Delora', 'McClure', 'Cherrilee']:
        annual = result.property_annual.get(prop_id, [])
        if not annual:
            continue
        note = ' (50%)' if prop_id == 'McClure' else ''
        row += 1
        ws.cell(row, 1, f'{prop_id}{note} Annual Growth').font = bold
        row += 1
        for c, h in enumerate(hdrs, 1):
            ws.cell(row, c, h).font = bold
        row += 1
        for r in annual:
            if r.year < BASE_YEAR or r.year > 2086:
                continue
            for c, v in enumerate([r.year, r.property_value, r.outstanding_mortgage, r.net_equity,
                                    r.gross_rental_income, r.mortgage_payments, r.property_tax,
                                    r.insurance, r.utilities, r.property_management,
                                    r.maintenance, r.total_expenses, r.net_rental_income], 1):
                _set_cell(ws, row, c, v)
            row += 1


def write_expense_at_retirement(data: ModelData, result: ProjectionResult, wb: Workbook):
    """Write expense schedule at retirement to a dedicated tab."""
    bold = Font(bold=True)
    sheet_name = 'expense at retirement'
    if sheet_name in wb.sheetnames:
        return
    ws = wb.create_sheet(sheet_name)
    row = 2

    cpi = data.get_assumption('cpi_inflation_rate_pct')
    ke = data.members['ke']
    retire_year = ke.retirement_year
    yrs_to_retire = retire_year - BASE_YEAR

    ws.cell(row, 1, 'Section A \u2014 Expense Schedule at Retirement').font = bold
    row += 1
    for c, h in enumerate(['Category', 'Expense', f'Annual Real ({BASE_YEAR} $)',
                            'Annual Nominal (Retire $)', 'Active Until Age'], 1):
        ws.cell(row, c, h).font = bold
    row += 1

    total_real = 0.0
    total_nom = 0.0
    for exp in data.expenses:
        if exp.shock_scenario_only:
            continue
        m = data.members.get(exp.linked_member_id)
        if not m:
            continue
        age_at_retire = m.age_in_year(retire_year)
        if not (exp.start_age <= age_at_retire <= exp.end_age):
            continue
        nom = inflate(exp.annual_amount, cpi, yrs_to_retire)
        for c, v in enumerate([exp.category, exp.description, exp.annual_amount, nom, exp.end_age], 1):
            _set_cell(ws, row, c, v)
        row += 1
        total_real += exp.annual_amount
        total_nom += nom

    # Cherrilee expense from property growth table
    cherrilee_real = 0.0
    cherrilee_nom = 0.0
    for r in result.property_annual.get('Cherrilee', []):
        if r.year == retire_year:
            cherrilee_nom = r.total_expenses
            cherrilee_real = deflate(cherrilee_nom, cpi, yrs_to_retire)
            break
    for c, v in enumerate(['cherrilee', 'Cherrilee property (from property growth)',
                            cherrilee_real, cherrilee_nom, ''], 1):
        _set_cell(ws, row, c, v)
    row += 1
    total_real += cherrilee_real
    total_nom += cherrilee_nom

    # Total row
    row += 1
    for c, v in enumerate(['', 'TOTAL', total_real, total_nom, ''], 1):
        _set_cell(ws, row, c, v)
        ws.cell(row, c).font = bold


def write_pension_calculation(data: ModelData, result: ProjectionResult, wb: Workbook):
    """Write PSPP, CPP and OAS calculation details to a dedicated tab."""
    bold = Font(bold=True)
    sheet_name = 'pension payment calculation'
    if sheet_name in wb.sheetnames:
        return
    ws = wb.create_sheet(sheet_name)
    row = 2

    def _title(text):
        nonlocal row
        row += 1
        ws.cell(row, 1, text).font = bold
        row += 1

    def _headers(hdrs):
        nonlocal row
        for c, h in enumerate(hdrs, 1):
            ws.cell(row, c, h).font = bold
        row += 1

    def _data_row(vals):
        nonlocal row
        for c, v in enumerate(vals, 1):
            _set_cell(ws, row, c, v)
        row += 1

    # ── B1: PSPP Detail ──
    _title('Section B1 \u2014 PSPP Calculation Detail')
    for mid, pd in result.pension_details.items():
        _title(f'{mid.upper()} PSPP')
        details = [
            ('Enrolment date', str(pd.enrolment_date)),
            ('Exit/retirement date', str(pd.exit_date)),
            ('Years of service', f'{pd.years_of_service:.2f}'),
            (f'Best 5-yr avg (real {BASE_YEAR} $)', round(pd.best_5_avg_real, 0)),
            ('Best 5-yr avg (nominal)', round(pd.best_5_avg_nominal, 0)),
            ('Gross pension (nominal)', round(pd.gross_pension_nominal, 0)),
            ('CPP integration offset', round(pd.cpp_offset, 0)),
            ('Bridge benefit (nominal/yr)', round(pd.bridge_annual_nominal, 0)),
            ('Early retirement reduction', f'{pd.early_reduction_pct:.1%}' if pd.early_reduction_pct else 'None'),
            ('Early reduction $ impact', round(pd.early_reduction_dollar, 0)),
            ('Rule of 85: age + service', f'{pd.rule_of_85_check:.1f}'),
            ('Rule of 85 met', 'Yes' if pd.rule_of_85_met else 'No'),
            (f'Final pension (real {BASE_YEAR} $)', round(pd.final_annual_pension_real, 0)),
            ('Final pension (nominal)', round(pd.final_annual_pension_nominal, 0)),
            ('Pension start age', pd.pension_start_age),
            ('Deferred pension', 'Yes' if pd.deferred else 'No'),
        ]
        for label, val in details:
            _data_row([label, val])

    # ── B2: CPP Detail ──
    _title('Section B2 \u2014 CPP Calculation Detail')
    _headers(['', 'Ke', 'Casey'])
    ke_cpp = result.cpp_details.get('ke')
    casey_cpp = result.cpp_details.get('casey')
    if ke_cpp and casey_cpp:
        for label, ke_val, casey_val in [
            ('Monthly benefit (2025 $)', f'${ke_cpp.monthly_benefit_2025:,.0f}', f'${casey_cpp.monthly_benefit_2025:,.0f}'),
            ('Start age', ke_cpp.start_age, casey_cpp.start_age),
            ('CPI rate', f'{ke_cpp.cpi_rate:.1f}%', f'{casey_cpp.cpi_rate:.1f}%'),
            ('Years from 2025 to start', ke_cpp.years_to_start, casey_cpp.years_to_start),
            ('Indexed monthly (start year $)', f'${ke_cpp.indexed_monthly:,.0f}', f'${casey_cpp.indexed_monthly:,.0f}'),
            ('Adjustment type', ke_cpp.early_late_adjustment, casey_cpp.early_late_adjustment),
            ('Adjustment months', ke_cpp.adjustment_months, casey_cpp.adjustment_months),
            ('Adjustment factor', f'{ke_cpp.adjustment_factor:.4f}', f'{casey_cpp.adjustment_factor:.4f}'),
            ('Adjusted monthly', f'${ke_cpp.adjusted_monthly:,.0f}', f'${casey_cpp.adjusted_monthly:,.0f}'),
            ('Annual benefit', f'${ke_cpp.annual_benefit:,.0f}', f'${casey_cpp.annual_benefit:,.0f}'),
        ]:
            _data_row([label, ke_val, casey_val])

    # ── B3: OAS Detail ──
    _title('Section B3 \u2014 OAS Calculation Detail')
    _headers(['', 'Ke', 'Casey'])
    ke_oas = result.oas_details.get('ke')
    casey_oas = result.oas_details.get('casey')
    if ke_oas and casey_oas:
        for label, ke_val, casey_val in [
            ('Monthly benefit (2025 $)', f'${ke_oas.monthly_benefit_2025:,.0f}', f'${casey_oas.monthly_benefit_2025:,.0f}'),
            ('Start age', ke_oas.start_age, casey_oas.start_age),
            ('CPI rate', f'{ke_oas.cpi_rate:.1f}%', f'{casey_oas.cpi_rate:.1f}%'),
            ('Years from 2025 to start', ke_oas.years_to_start, casey_oas.years_to_start),
            ('Indexed monthly (start year $)',
             f'${ke_oas.indexed_monthly:,.0f}' if ke_oas.indexed_monthly else 'N/A',
             f'${casey_oas.indexed_monthly:,.0f}' if casey_oas.indexed_monthly else 'N/A'),
            ('Deferral months', ke_oas.deferral_months, casey_oas.deferral_months),
            ('Deferral factor', f'{ke_oas.deferral_factor:.4f}', f'{casey_oas.deferral_factor:.4f}'),
            ('Adjusted monthly',
             f'${ke_oas.adjusted_monthly:,.0f}' if ke_oas.adjusted_monthly else 'N/A',
             f'${casey_oas.adjusted_monthly:,.0f}' if casey_oas.adjusted_monthly else 'N/A'),
            ('Annual benefit', f'${ke_oas.annual_benefit:,.0f}', f'${casey_oas.annual_benefit:,.0f}'),
            ('Note', ke_oas.note or '', casey_oas.note or ''),
        ]:
            _data_row([label, ke_val, casey_val])


def write_holdings_detail(data: ModelData, wb: Workbook):
    """Write investment holdings detail (C0) to a dedicated 'investment holdings' tab."""
    import os
    bold = Font(bold=True)
    sheet_name = 'investment holdings'
    if sheet_name in wb.sheetnames:
        return
    ws = wb.create_sheet(sheet_name)
    row = 2

    # RESP: shared file
    resp_file = None
    for name in ['rjey_resp_holding.csv', 'family_resp_holding.csv', 'resp_holding.csv']:
        path = os.path.join(HOLDINGS_DIR, name)
        if os.path.exists(path):
            resp_file = path
            break

    c0_accounts = [
        ('C3', 'rey_resp', 'Rey RESP'),
        ('C4', 'jey_resp', 'Jey RESP'),
        ('C5', 'casey_tfsa', 'Casey TFSA'),
        ('C6', 'ke_tfsa', 'Ke TFSA'),
        ('C7', 'casey_rrsp', 'Casey RRSP'),
        ('C8', 'ke_rrsp', 'Ke RRSP'),
        ('C9', 'casey_nonreg', 'Casey Non-reg'),
        ('C10', 'ke_nonreg', 'Ke Non-reg'),
    ]

    for c_label, acct_id, acct_name in c0_accounts:
        acct = data.accounts.get(acct_id)
        if not acct:
            continue

        if acct.account_type == 'RESP' and resp_file:
            filepath = resp_file
        elif acct.holdings_file:
            filepath = _find_holdings_file(HOLDINGS_DIR, acct.holdings_file)
        else:
            filepath = None

        starting_bal = data.account_balances.get(acct_id, 0.0)
        ownership = acct.ownership_share

        row += 1
        ws.cell(row, 1, f'{c_label} \u2014 {acct_name} (ownership: {ownership:.0%})').font = bold
        row += 1

        if filepath:
            detail = parse_holdings_detail(filepath)
            for c, h in enumerate(['Ticker', 'Shares', 'Price', 'Market Value', '% of Account'], 1):
                ws.cell(row, c, h).font = bold
            row += 1
            raw_total = detail['total']
            for h in detail['holdings']:
                pct = (h['market_value'] / raw_total * 100) if raw_total else 0
                for c, v in enumerate([h['symbol'], h['shares'], h['price'], h['market_value'], f'{pct:.1f}%'], 1):
                    _set_cell(ws, row, c, v)
                row += 1
            if detail['cash_balance'] != 0:
                pct = (detail['cash_balance'] / raw_total * 100) if raw_total else 0
                for c, v in enumerate(['CASH', '', '', detail['cash_balance'], f'{pct:.1f}%'], 1):
                    _set_cell(ws, row, c, v)
                row += 1
            for c, v in enumerate(['TOTAL (raw file)', '', '', raw_total, ''], 1):
                _set_cell(ws, row, c, v)
            row += 1
            if ownership < 1.0:
                for c, v in enumerate([f'x {ownership:.0%} ownership', '', '', raw_total * ownership, ''], 1):
                    _set_cell(ws, row, c, v)
                row += 1
            for c, v in enumerate([f'Starting balance ({c_label})', '', '', starting_bal, ''], 1):
                _set_cell(ws, row, c, v)
            row += 1
        else:
            for c, v in enumerate(['No holdings file found', '', '', starting_bal, ''], 1):
                ws.cell(row, c, v)
            row += 1
