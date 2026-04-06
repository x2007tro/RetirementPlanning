# Family Retirement Planning Model

## Overview

This is a Python-based retirement projection model for Ke and Casey's household. The goal is to determine whether the family can retire at their target retirement dates with sufficient income and liquidity to meet all goals defined in the `retirement_targets` sheet of the input workbook.

All retirement targets — including target monthly net income, liquid cash at retirement, estate value, and education funding — are defined in the Excel workbook and must not be hardcoded in Python. The model reads targets dynamically and evaluates whether each is met under the base case and all shock scenarios.

The model reads from a structured Excel workbook (`retirement_plan_final.xlsx`), projects income and expenses forward to each member's retirement date, and produces a pass/fail scorecard against all targets.

### Usage
```
python main.py                                    # Base case + all included scenarios (default)
python main.py --scenarios all                    # Same as above
python main.py --scenarios job_loss_ke retire_later_65   # Base case + specific scenarios
```

---

## Project Structure

```
/
├── README.md                        # This file
├── retirement_plan_final.xlsx       # All input tables (source of truth)
├── holdings/                        # Yahoo Finance portfolio holdings CSVs
│   ├── ke_rrsp_holding.csv
│   ├── ke_tfsa_holdings.csv
│   ├── casey_rrsp_holdings.csv
│   ├── casey_tfsa_holdings.csv
│   ├── casey_nonreg_holding.csv
│   └── family_resp_holding.csv      # Shared RESP file (50% Rey, 50% Jey)
├── output/                          # Generated output
│   └── retirement_output_YYYYMMDD_HHMMSS.xlsx  # Timestamped Excel output (each run creates a new file)
├── main.py                          # Entry point — runs base case + all scenarios
├── loader.py                        # Reads all Excel sheets into structured objects
├── portfolio.py                     # Parses Yahoo Finance holdings CSVs for market values
├── projection.py                    # Year-by-year cash flow projection engine
├── scenarios.py                     # Applies scenario overrides to cloned data
└── output.py                        # Formats terminal + Excel output
```

---

## Excel Workbook Structure (`retirement_plan_final.xlsx`)

All inputs live in the Excel workbook. **Do not hardcode any values in Python** — always read from the workbook. The workbook has the following sheets:

### `family_members`
One row per family member. Key fields:
- `id` — member identifier (`ke`, `casey`, `rey`, `jey`)
- `date_of_birth` — drives age calculations throughout the model
- `employed_date` — employment start date (for severance/benefits calculations)
- `current_annual_base_salary` — current base salary (placeholder, update with actuals)
- `performance_bonus_pct_of_base` — bonus as a fraction of base (ke=0.40, casey=0.80)
- `pspp_enrolled` — y/n
- `pspp_enrolment_date` — when PSPP accrual started
- `pspp_exit_date` — when PSPP accrual stops (None = work until retirement date). **This is the primary shock lever for "what if I leave the public service early"**
- `pspp_exit_type` — one of: `full_career`, `early_exit_vested`, `early_exit_unvested`, `private_sector_transfer`
- `retirement_date` — date they stop working entirely (ke: 2046-12-03, casey: 2049-12-03)

### `investment_accounts`
One row per investment account. Key fields:
- `id` — account identifier (e.g., `ke_rrsp`, `casey_nonreg`)
- `member_id` — links to `family_members.id`
- `account_type` — `RRSP`, `TFSA`, or `Non-Registered`
- `contribution_room_remaining` — as of `snapshot_date` (populate from CRA My Account)
- `snapshot_date` — reference date for contribution room
- `holdings_file` — filename of the Yahoo Finance holdings CSV in `/holdings/`
- `ownership_share` — fraction of the account balance attributable to this member. `1.0` for all individual accounts. `0.5` for Rey and Jey RESP — each child owns 50% of the shared RESP. Python multiplies the RESP balance by this factor when computing C3 and C4 tables

### `expected_expenses`
One row per expense item. Key fields:
- `annual_amount` — in today's (2026) dollars. Python inflates using CPI assumption.
- `linked_member_id` — whose age drives `start_age`/`end_age` (use child IDs for education expenses)
- `start_age` / `end_age` — age range during which expense is active
- `shock_scenario_only` — if `y`, exclude from base case, include only in shock scenarios

**Pre vs post retirement classification:** Python derives this by comparing `start_age`/`end_age` against the member's retirement age from `family_members`. Do not store this classification in the table.

### `pspp_benefit_formula`
Defines the BC Public Service Pension Plan benefit structure. Key parameters:
- `benefit_accrual_rate_pct` = 1.85% per year of pensionable service
- `cpp_integration_rate_pct` = 0.60% (reduced rate on earnings below YMPE)
- `early_retirement_reduction_pct_per_year` = 3.0% per year before qualifying age
- `rule_of_85_eligible` = y (unreduced pension if age + service years ≥ 85)
- `vesting_min_years_of_service` = 2 years minimum to qualify for deferred pension
- `pension_adjustment_formula` = (9 × accrual_rate × best_avg_salary) − 600

**PSPP pensionable earnings use base salary only — performance bonus does not count.**

### `key_assumptions`
Model-wide parameters. Key fields:
- `base_case_value` — the value used in the base case run
- `shockable` — if `y`, this parameter is varied in scenario analysis

Key assumptions include:
- `cpi_inflation_rate_pct` = 2.0% (Bank of Canada target)
- `base_salary_growth_rate_pct` = 3.0% nominal
- `nominal_investment_return_pct` = 5.0% (single blended rate across all accounts)
- `effective_tax_rate_retirement_pct` = 30.0%
- `re_vacancy_rate` = 10 (percentage applied to all property gross rental income as `rent × (1 - vacancy_rate/100)`)
- `cpp_avg_monthly_benefit_2025` = $831
- `oas_monthly_benefit_2025` = $727
- `tfsa_annual_limit_2025` = $7,000
- `rrsp_annual_limit_2025` = $32,490

### `retirement_targets`
What the family is trying to achieve. Key fields:
- `target_value` — the goal value
- `nominal_or_real` — `real` means in today's (2026) dollars; Python inflates to retirement date. `nominal` means use as-is.
- `shockable` — if `y`, include in sensitivity analysis

Targets:
- Monthly net income in retirement: $10,000 (real)
- Liquid cash at retirement: $1,000,000 (real)
- Mortgage-free at retirement: y
- Minimum estate value at death: $500,000 (real)
- University funding per child: $100,000 (real)

### Real Estate Sheets (`properties`, `mortgages`, `tenants`, `property_expenses`)
Pre-existing tables tracking the real estate portfolio. The model calculates net rental income from these tables as an additional retirement income source. Properties: Archangel, StMary, Delora, McClure, Cherrilee.

### `property_expenses`
Monthly operating expenses per property, read from the workbook and converted to annual (monthly x 12). Columns: `property_tax_expected_monthly_pymt`, `insurance_expected_monthly_pymt`, `power_bill_expected_monthly_pymt`, `utility_water_expected_monthly_pymt`, `garbage_collection_expected_monthly_pymt`, `natural_gas_expected_monthly_pymt`, `lawn_care_expected_monthly_pymt`, `repair_and_maintenance_expected_monthly_payment`. A `utilities` property aggregates power + water + garbage + gas + lawn care. These expenses are used in the property growth table and inflated at CPI each year.

---

## Core Model Logic

### 1. Portfolio Valuation (`portfolio.py`)
- Read holdings CSV for each account (prices embedded in CSV, no live API calls)
- Securities: Current Price x Quantity (included)
- `$$CASH` entries: actual cash balance (included)
- `$$CASH_TX` entries: transaction history (excluded)
- RESP: shared file (`family_resp_holding.csv`), split by `ownership_share` (50% each for Rey and Jey)
- This is the starting balance for projections

### 2. PSPP Pension Calculation (`pension.py`)
For each PSPP member:

**Full career path** (`pspp_exit_type = full_career`):
```
years_of_service = retirement_date - pspp_enrolment_date
best_5_avg = average of highest 5 consecutive years of base salary
annual_pension = (accrual_rate × years_of_service × best_5_avg)
               - (cpp_integration_rate × min(best_5_avg, YMPE) × years_of_service)
```
If retiring before age 65 with < 25 years of service and Rule of 85 not met:
```
reduction = early_retirement_reduction_pct × years_before_qualifying_age
annual_pension = annual_pension × (1 - reduction)
```

**Early exit path** (`pspp_exit_type = early_exit_vested`):
- Pension frozen at `pspp_exit_date` using years of service and salary at that date
- Deferred pension payable at `early_exit_deferred_pension_start_age` (default 65)
- Indexed by CPI between exit date and pension start date
- No bridge benefit

**Early exit unvested** (`pspp_exit_type = early_exit_unvested`):
- Return of contributions only, no pension entitlement

### 3. CPP and OAS (`cpp_oas.py`)
```
cpp_monthly = cpp_avg_monthly_benefit_2025
if start_age < 65:
    cpp_monthly *= (1 - cpp_early_reduction_pct_per_month × months_before_65)
if start_age > 65:
    cpp_monthly *= (1 + cpp_late_increase_pct_per_month × months_after_65)
```
OAS: flat monthly benefit from `key_assumptions`, indexed to CPI quarterly.

### 4. Year-by-Year Projection (`projection.py`)

`BASE_YEAR` is pinned to the current year dynamically (`datetime.now().year`). `START_YEAR = BASE_YEAR - 1` (for starting balance rows).

For each year from BASE_YEAR to `max(life_expectancy)`:
1. **Income sources**: salary (pre-retirement), PSPP pension, CPP, OAS, net rental income, portfolio drawdown (post-retirement)
2. **Expenses**: decomposed into categories (day_to_day, education, vacation, healthcare, one_time) plus Cherrilee total expense from property growth table, plus per-property negative net rental income from investment properties (Archangel, StMary, Delora, McClure). When an investment property's net rental income is negative (expenses exceed rent), the shortfall is added as a household expense. Cherrilee-related items in `expected_expenses` should not duplicate costs already in `property_expenses`.
3. **Savings**: pre-retirement surplus goes into investment accounts. Distribution order: Rey RESP -> Jey RESP -> Casey TFSA -> Ke TFSA -> Casey RRSP -> Ke RRSP -> Casey non-reg. Ke non-reg receives no new contributions.
4. **Portfolio growth**: apply `nominal_investment_return_pct` to all account balances
5. **RRSP room**: new room each year = min(18% of prior year base salary - pension_adjustment, annual_rrsp_limit)
6. **TFSA room**: new room each year = current annual limit (grown by CPI in $500 increments)
7. **Tax**: apply `effective_tax_rate_retirement_pct` to gross retirement income

### 5. Target Evaluation
At each member's `retirement_date`, check:
- [ ] Liquid cash (TFSA + non-registered) ≥ inflated cash target
- [ ] Monthly net income from all sources ≥ inflated income target
- [ ] Outstanding mortgage balances = 0 (if mortgage-free target = y)
- [ ] Projected estate value at life expectancy ≥ inflated estate target
- [ ] Education savings per child ≥ inflated university target by child's age 18

---

## Shock Scenarios

The model must stay fully flexible — every scenario is defined as a set of parameter overrides applied on top of the base case. Scenarios are stackable (e.g., `early_exit_ke` + `low_returns` can run simultaneously).

Each scenario has a `scenario_id` used as the CLI argument. The model applies overrides, runs the full projection, and reports the target scorecard delta vs base case.

---

### Income Shocks

| `scenario_id` | Description | Parameter Override |
|---|---|---|
| `job_loss_ke` | Ke loses job in 5 years, no further salary or PSPP accrual | `ke.retirement_date = today + 5 years`, `ke.pspp_exit_date = today + 5 years`, `ke.pspp_exit_type = early_exit_vested` |
| `job_loss_casey` | Casey loses job in 5 years | `casey.retirement_date = today + 5 years`, `casey.pspp_exit_date = today + 5 years`, `casey.pspp_exit_type = early_exit_vested` |
| `job_loss_both` | Both lose jobs in 5 years | Apply both `job_loss_ke` and `job_loss_casey` overrides |
| `salary_stall_ke` | Ke's salary growth flat for 5 years, then resumes normal | `ke.base_salary_growth_rate_pct = 0.0%` for years 1–5, then revert to assumption |
| `salary_stall_both` | Both salaries flat for 5 years | Apply salary stall to both members |
| `bonus_eliminated_casey` | Casey's bonus eliminated entirely | `casey.performance_bonus_pct_of_base = 0.0` |
| `bonus_eliminated_both` | Both bonuses eliminated | `ke.performance_bonus_pct_of_base = 0.0`, `casey.performance_bonus_pct_of_base = 0.0` |
| `retire_later_62` | Both retire at 62 instead of 60 | `ke.retirement_date = 2048-12-03`, `casey.retirement_date = 2051-12-03` |
| `retire_later_65` | Both retire at 65 | `ke.retirement_date = 2051-12-03`, `casey.retirement_date = 2054-12-03` |

---

### Pension Shocks

| `scenario_id` | Description | Parameter Override |
|---|---|---|
| `pspp_exit_ke` | Ke leaves public service in 5 years, vested | `ke.pspp_exit_date = today + 5 years`, `ke.pspp_exit_type = early_exit_vested` |
| `pspp_exit_casey` | Casey leaves public service in 5 years, vested | `casey.pspp_exit_date = today + 5 years`, `casey.pspp_exit_type = early_exit_vested` |
| `pspp_exit_both` | Both leave public service in 5 years | Apply both pspp exit overrides |
| `pspp_accrual_cut` | PSPP accrual rate reduced (plan amendment) | `benefit_accrual_rate_pct = 1.50%` |
| `pspp_indexing_capped` | PSPP indexing capped at 1% per year | `indexing_rate_pct_assumption = 1.0%`, add `indexing_cap_pct = 1.0%` |
| `cpp_at_60` | Both take CPP at 60 (reduced) | `ke_cpp_start_age = 60`, `casey_cpp_start_age = 60` |
| `cpp_at_70` | Both defer CPP to 70 (enhanced) | `ke_cpp_start_age = 70`, `casey_cpp_start_age = 70` |
| `oas_at_70` | Both defer OAS to 70 (36% increase) | `ke_oas_start_age = 70`, `casey_oas_start_age = 70` |
| `survivor_ke_dies_early` | Ke dies at 70 — Casey receives 60% PSPP survivor benefit, loses Ke's CPP/OAS | Ke income streams end at age 70; Casey receives `survivor_benefit_pct × ke_pspp_annual` |
| `survivor_casey_dies_early` | Casey dies at 70 | Casey income streams end at age 70; Ke receives survivor benefit |

---

### Real Estate Shocks

| `scenario_id` | Description | Parameter Override |
|---|---|---|
| `re_crash_30pct` | Property values drop 30% across all properties | Apply −30% to all `appraisal_value` fields in `properties` sheet. Affects net worth and LTV but not cash flow directly |
| `re_crash_50pct` | Severe crash — values drop 50% | Apply −50% to all `appraisal_value` fields |
| `vacancy_stmary_50pct` | 50% vacancy at StMary (4 of 8 units empty) | Reduce StMary rental income by 50% |
| `vacancy_stmary_full` | StMary fully vacant | StMary rental income = 0 |
| `vacancy_delora` | Delora fully vacant | Delora rental income = 0 |
| `vacancy_mcclure` | McClure fully vacant | McClure rental income = 0 (50% owned, so 50% impact) |
| `vacancy_50%` | 50% vacancy across all investment properties | `re_vacancy_rate = 50` (key_assumptions override) |
| `rate_spike_renewal` | Interest rates spike 2% at next mortgage renewal for all properties | Add 2% to each mortgage's `interest_rate` at renewal date, recalculate payments |
| `capex_hit` | Major capital repair on one property (e.g., roof or foundation) | Add one-time expense of $80,000 in year 3 attributed to largest property |

---

### Investment Shocks

| `scenario_id` | Description | Parameter Override |
|---|---|---|
| `low_returns` | Conservative investment returns | `nominal_investment_return_pct = 3.0%` |
| `dreadful_returns` | Dreadful investment returns — barely beating inflation | `nominal_investment_return_pct = 1.5%` |
| `sequence_of_returns` | Poor returns in first 5 years of retirement, then recovery | Apply `nominal_investment_return_pct = −5.0%` for years 1–5 post-retirement, then revert to base case. This is a critical risk — portfolio drawdown early in retirement when balances are highest |
| `high_returns` | Optimistic scenario | `nominal_investment_return_pct = 7.0%` |

---

### Expense Shocks

| `scenario_id` | Description | Parameter Override |
|---|---|---|
| `high_inflation` | Sustained high inflation for a decade | `cpi_inflation_rate_pct = 4.0%` for years 1–10, then revert to 2.0% |
| `stagflation` | High inflation + low returns simultaneously | `cpi_inflation_rate_pct = 4.0%`, `nominal_investment_return_pct = 2.0%` |
| `no_private_school` | Kids attend public school | Set `exp06` and `exp07` `annual_amount = 0` |
| `long_term_care` | Long-term care required from age 80 | Enable all `shock_scenario_only = y` expenses |
| `long_term_care_early` | Long-term care required from age 75 | Enable shock expenses, shift `start_age` to 75 |
| `child_ongoing_support` | One child requires ongoing financial support beyond age 18 | Add annual expense of $24,000 from child's age 18 to age 35 |
| `private_school_inflation` | Private school costs inflate at 6% instead of CPI | Override CPI growth on `exp06` and `exp07` to 6.0% per year |

---

### Combined Stress Tests

| `scenario_id` | Description | Stacked Scenarios |
|---|---|---|
| `perfect_storm` | Worst-case everything simultaneously | `job_loss_ke` + `re_crash_30pct` + `dreadful_returns` + `high_inflation` + `vacancy_stmary_50pct` |
| `double_exit` | Both leave public service early + low returns | `pspp_exit_both` + `low_returns` |
| `re_meltdown` | Full real estate crash + all vacancies | `re_crash_50pct` + `vacancy_all` + `rate_spike_renewal` |
| `income_collapse` | Job loss + bonus eliminated + salary stall | `job_loss_ke` + `bonus_eliminated_casey` + `salary_stall_both` |
| `retirement_resilience` | Test minimum viable scenario — how bad can it get and still hit targets? | `low_returns` + `high_inflation` + `vacancy_stmary_50pct` + `pspp_exit_ke` |

---

### Implementation Notes for `scenarios.py`

The `scenario_overrides` sheet in the input workbook defines all parameter overrides. Claude Code must read this sheet dynamically — never hardcode scenario logic.

**Sheet structure:** `scenario_id | table | parameter | override_value | entry_datetime | notes`

**How to apply overrides:**
- For each scenario, filter `scenario_overrides` where `scenario_id` matches
- Each row is one parameter override. Apply to the corresponding table and parameter
- `override_value` is always stored as a string — cast to the correct type (float, date, str) based on the target parameter
- For time-varying overrides (pipe-separated), parse the format `value|years:start-end` — e.g. `"0.0|years:1-5,3.0|years:6+"` means 0% for projection years 1–5, then 3% from year 6 onwards
- For `table = meta` and `parameter = stack`, the `override_value` is a comma-separated list of other scenario IDs — merge their override dicts to build the combined scenario. Later entries win on conflict.

**Execution order:**
1. Load base case inputs from all sheets
2. For each scenario: clone base case, apply overrides from `scenario_overrides`, run full projection
3. Output results per scenario

**Output per scenario must show:** delta in annual income vs base case, delta in liquid cash vs base case, and pass/fail change on each target

---

## Output Format

The model produces two output types: **terminal output** (printed tables) and **Excel output** (`retirement_output_YYYYMMDD_HHMMSS.xlsx`). Both are generated on every run. Each run creates a new timestamped file so all versions are preserved.

---

### Scenario Selection

Which scenarios appear in the summary is controlled by the `include_in_summary` column in the `scenarios` sheet of the input workbook. Set to `y` to include, `n` to exclude. The base case always runs and is always included. All included scenarios run by default (no flag needed). Specific scenarios can be selected with `python main.py --scenarios job_loss_ke retire_later_65`.

---

### Main Report (always generated)

The main report is printed to terminal and written to the `summary` sheet in the output Excel file. Layout: metric labels as rows, scenarios as columns. Base case is always the first column.

**Table 1 — Dollar Metrics (all figures real BASE_YEAR $)**

| Metric | Description |
|---|---|
| Annual income | Pension + RRSP annuity + net rental income, after tax |
| Liquid cash at retirement | TFSA + non-reg balance at retirement date |
| RESP balance at retirement | Combined Rey + Jey RESP balance at Ke's retirement date |
| RE equity | Total appraised value - outstanding mortgages across all 5 properties |

**Table 2 — Pass / Fail Scorecard**

| Target | Threshold | Basis |
|---|---|---|
| Net income | >= target from `retirement_targets` sheet | Real, after tax |
| Liquidity | >= target from `retirement_targets` sheet | Real, TFSA + non-reg only |
| Mortgage-free | All mortgages = $0 | At Ke's retirement date |
| Estate | >= target from `retirement_targets` sheet | Real, TFSA + non-reg + RE equity at life expectancy |

**Table 3 — Income Sources**

| Metric |
|---|
| Ke pension gross (nominal) |
| Casey pension gross (nominal) |
| RRSP annuity gross (nominal) |
| Net rental gross (nominal) |
| Total gross / tax / net (nominal) |
| Total net (real) |
| Total expense (nominal and real) |

**Wealth Snapshot (nominal)**

| Metric |
|---|
| TFSA, Non-registered, Liquid cash (TFSA + non-reg) |
| RESP, RE equity, Total wealth |

**Wealth Snapshot (real BASE_YEAR $)**

| Metric |
|---|
| Liquid cash, RESP, RE equity |

Note: RRSP excluded from wealth snapshot — annuitized into income stream above. RESP shown separately from liquid cash — restricted to education use.

---

### Detail Tables (always generated as dedicated Excel tabs)

All detail tables are written to dedicated tabs in the output Excel file on every run.

**Tab: `expense at retirement`**

Expenses active at Ke's retirement age, with a category column. Includes a Cherrilee property line (total expense from property growth table) and a total row.

| Column | Description |
|---|---|
| Category | Expense category (day_to_day, education, vacation, healthcare, one_time, cherrilee) |
| Expense | Description from `expected_expenses` sheet |
| Annual real (BASE_YEAR $) | Base amount |
| Annual nominal (retirement $) | Inflated to retirement year using CPI |
| Active until age | From `end_age` in `expected_expenses` sheet |

**Tab: `pension payment calculation`**

B1 (PSPP), B2 (CPP), B3 (OAS) calculation details side-by-side for Ke and Casey.

**Tab: `investment holdings`**

Per-account holdings detail (C0). Shows ticker, shares, price, market value, % of account. RESP shows raw total then ownership adjustment. Prices are from the holdings CSV (no live API calls).

**Tab: `contribution room`**

TFSA/RRSP contribution room tracking (C11), split into separate tables for Ke and Casey, each showing up to their own retirement year.

| Column | Description |
|---|---|
| Year | Calendar year |
| TFSA Open / New / Used / Close | Room tracking |
| RRSP Close | Remaining RRSP room |

**Tab: `investment account growth`**

Contains C1 (Family Surplus), C2 (Surplus Distribution), and C3-C10 (individual account balance tables).

C1 — Family Surplus columns: Year, Ke Age, Casey Age, Ke Gross, Casey Gross, Combined Gross, Tax, Combined Net, Day-to-Day, Education, Vacation, Healthcare, One-Time, Cherrilee, Rent-Archangel, Rent-StMary, Rent-Delora, Rent-McClure, Total Expenses, Family Surplus, Event. The per-property rent columns show the absolute value of negative net rental income (only when net rent < 0; zero otherwise).

C2 — Surplus Distribution columns: Year, Ke Age, Surplus, Rey RESP, CESG (Rey), Jey RESP, CESG (Jey), Casey TFSA, Ke TFSA, Casey RRSP, Ke RRSP, Casey Non-reg, Ke Non-reg, Event.

C3-C10 — Individual account tables (Rey RESP, Jey RESP, Casey TFSA, Ke TFSA, Casey RRSP, Ke RRSP, Casey Non-reg, Ke Non-reg). Columns: Year, Age, Beg Balance, Transfer In (+ CESG for RESP), Asset Growth, End Balance, Event.

**C1-C10 are the source of truth for all balance figures.** Summary tables aggregate from these.

**Tab: `RE snapshot at retirement`**

Per property at Ke's retirement date: gross rental income, mortgage payments, property tax, insurance, utilities, management, maintenance, total expenses, net rental income, property value, outstanding mortgage, net equity. Total row at bottom. McClure at 50% ownership. Cherrilee is owner-occupied (rent = 0).

**Tab: `property growth`**

Per property, year-by-year from BASE_YEAR to 2086. Gross rental income is adjusted by the `re_vacancy_rate` assumption: `rent × (1 - vacancy_rate/100)`. Expense data sourced from `property_expenses` workbook tab (inflated at CPI). Columns: Year, Prop Value, Mortgage Bal, Net Equity, Gross Rent, Mortgage Pmt, Prop Tax, Insurance, Utilities, Mgmt, Maintenance, Total Exp, Net Rental.

**Tab: `mortgage payment schedule`**

Per mortgage, full amortization schedule to payoff. Columns: Year, Beg Balance, Annual Payment, Interest, Principal, End Balance. Total row shows lifetime interest and principal.

---

### Output Excel File Structure (`output/retirement_output_YYYYMMDD_HHMMSS.xlsx`)

| # | Sheet | Contents |
|---|---|---|
| 1 | `summary` | Tables 1-3, Wealth Snapshots — all scenarios as columns |
| 2 | `expense at retirement` | Expense schedule at Ke's retirement (base case) |
| 3 | `pension payment calculation` | PSPP (B1), CPP (B2), OAS (B3) calculation details (base case) |
| 4 | `investment holdings` | Per-account holdings breakdown from CSVs |
| 5 | `contribution room` | TFSA/RRSP room tracking, Ke and Casey separate (base case) |
| 6 | `investment account growth` | C1 surplus, C2 distribution, C3-C10 account tables (base case) |
| 7 | `RE snapshot at retirement` | Per-property snapshot at retirement (base case) |
| 8 | `property growth` | Per-property annual growth to 2086 (base case) |
| 9 | `mortgage payment schedule` | Per-mortgage amortization schedule (base case) |

All tabs except `summary` always reflect the **base case** scenario. Only the `summary` tab shows all scenarios as columns.

All numbers are rounded to nearest dollar with comma formatting.

---

### Terminal Output

- Opens with a personalized message: "Ke, if you and your spouse both retire at age X, you are expected to have $A of annual net income, liquid cash of $B and real estate equity of $C. The amounts are in real terms (BASE_YEAR dollars)." Amounts rounded to nearest thousand.
- Followed by a key assumptions line: "Key assumptions include CPI x%, salary growth rate y%, real estate growth rate z%, investment return a% and b% vacancy rate."
- Prints the same summary as the Excel `summary` tab (metrics as rows, scenarios as columns)
- Sections: Table 1, Table 2, Table 3, Wealth Snapshot (nominal), Wealth Snapshot (real)
- Inline warnings: OAS clawback risk, Rule of 85 near-miss (margin < 1 year)

---

## Reconciliation Requirements

All tables across summary and detail tabs must reconcile. The following checks must pass before the model output is considered valid. If any check fails, the model must raise an error and halt — do not silently produce inconsistent output.

**Summary Table 3 ← C3–C10 (account balances)**
- TFSA in Summary Table 3 = C6 + C5 ending balance at Ke's retirement date
- Non-reg in Summary Table 3 = C10 + C9 ending balance at Ke's retirement date
- RRSP annuity in Summary Table 3 = (C8 + C7 ending balance at year before retirement) × `rrsp_annuity_rate_pct`
- RESP in Summary Table 3 = C3 + C4 ending balance at Ke's retirement date
- Total liquid cash in Summary Table 3 = TFSA + non-reg (RRSP and RESP excluded from liquid cash)

**C3–C10 ← C2 (transfers)**
- Transfer in column for each account in C3–C10 must equal the corresponding distribution column in C2 for that year
- C1 net surplus must equal sum of all distributions in C2 (excluding CESG which is government-funded)

**Summary Table 1 ← Summary Table 3**
- Annual income in Summary Table 1 = total income (net real) from Summary Table 3
- Liquid cash in Summary Table 1 = total liquid cash (real) from Summary Table 3
- RESP balance in Summary Table 1 = RESP balance (real) from Summary Table 3
- RE equity in Summary Table 1 = total RE net equity (real) from Summary Table 3

**Summary Table 2 ← Summary Table 1**
- Income pass/fail = annual income in Summary Table 1 vs threshold from `retirement_targets`
- Liquid cash pass/fail = liquid cash in Summary Table 1 vs threshold from `retirement_targets`
- Mortgage-free pass/fail = all outstanding mortgage balances = $0 at retirement date (from E3)
- Estate pass/fail = (TFSA + non-reg at life expectancy) + RE equity at life expectancy vs threshold from `retirement_targets`

**Summary ← `RE snapshot at retirement`**
- Net rental income in summary = total net rental income from RE snapshot (sum across all investment properties)
- RE equity in summary = total RE net equity from RE snapshot (sum across all properties)

**`property growth` ← `RE snapshot at retirement`**
- Net rental income in property growth for each property at retirement year = net rental income in RE snapshot for that property
- Property value in property growth at retirement year = property value in RE snapshot for that property
- Net equity in property growth at retirement year = net equity in RE snapshot for that property

**`mortgage payment schedule` ← `property growth`**
- Outstanding mortgage in property growth for each year = ending balance in mortgage schedule for that year and property
- Mortgage payments in property growth for each year = annual payment in mortgage schedule for that year and property

**Nominal ↔ Real consistency**
- Every nominal figure must have a corresponding real figure deflated at `cpi_inflation_rate_pct` over the correct number of years from 2026
- Real figures in Summary Table 1 and 3 must use Ke's retirement date as the deflation reference point (number of years = retirement year - BASE_YEAR)

---

## Key Constraints and Notes

- **Dollar amounts in the input workbook represent current BASE_YEAR values or current government-published rates** — not "real" dollars in the economic sense. Three types exist: (1) current values (salary, account balances, rents, expenses) — Python inflates forward using the appropriate growth rate (CPI, salary growth, RE growth); (2) nominal government-published figures (TFSA limit $7,000, RRSP limit $32,490, CPP $831/month) — Python grows at CPI going forward; (3) rates and percentages — not dollar amounts. The real/nominal distinction applies only to output tables, where every projected figure must have both a nominal (future $) and a real (BASE_YEAR $) column
- **PSPP pensionable earnings = base salary only** — do not include performance bonus
- **OAS and CPP assumed to start at each member's retirement date** — simplification for base case. Actual start age shockable via `cpp_at_60`, `cpp_at_70`, `oas_at_70` scenarios
- **OAS is likely subject to clawback** at projected retirement income levels — flag this in output but do not adjust base case (clawback threshold is ~$90,000 net income per person as of 2025)
- **McClure property is 50% owned** — net income and equity should be halved in calculations
- **Performance bonus does not go into RRSP room calculation** — only base salary counts as earned income for RRSP purposes
- **Tax rates are applied as flat effective rates** — do not model marginal rates by bracket. Two rates: `effective_tax_rate_working_pct` (pre-retirement) and `effective_tax_rate_retirement_pct` (post-retirement)
- **Pre-retirement annual surplus** = (gross salary + bonus) × (1 − `effective_tax_rate_working_pct`) − active pre-retirement expenses. If surplus is negative in any year, the model must flag a deficit — do not silently draw from accounts
- **Family surplus calculated first** (C1) — combined Ke + Casey net income minus all household expenses
- **Surplus distribution order** (C2): Rey RESP → Jey RESP → Casey TFSA → Ke TFSA → Casey RRSP → Ke RRSP → Casey non-reg. All remaining surplus goes to Casey non-reg. Ke non-reg receives no new contributions
- **Household expenses are not split** between Ke and Casey — full expense is deducted from combined family surplus in C1
- **C1–C10 are the source of truth** — Summary tables must aggregate from C1–C10, never compute independently
- **RRSP annuitized at each member's retirement date** — balance × `rrsp_annuity_rate_pct` = fixed annual nominal payout. Payout loses real purchasing power over time as inflation erodes it
- **All targets marked `nominal_or_real = real` must be inflated** to the retirement date before comparing against projections

---

## Dependencies

```
pip install openpyxl pandas yfinance
```

---

## Running the Model

```bash
# Base case only
python main.py

# Base case + all shock scenarios
python main.py --scenarios all

# Specific scenario
python main.py --scenarios early_exit_ke low_returns
```
