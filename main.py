"""
Entry point — runs base case (+ scenarios when implemented).

Usage:
    python main.py                       # Base case only
    python main.py --scenarios all       # Base case + all included scenarios
    python main.py --scenarios low_returns pspp_exit_ke
"""

import argparse
import sys
import os
from datetime import datetime
from openpyxl import Workbook

from loader import load_all
from portfolio import starting_balance_table
from projection import run_projection
from scenarios import apply_overrides
from output import (build_summary, print_terminal, write_excel,
                     write_expense_at_retirement, write_pension_calculation,
                     write_holdings_detail, write_contribution_room,
                     write_re_snapshot, write_mortgage_schedule,
                     write_property_growth)


OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'output')
TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')
TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')
OUTPUT_PATH = os.path.join(OUTPUT_DIR, f'retirement_output_{TIMESTAMP}.xlsx')
DEBUG_PATH = os.path.join(OUTPUT_DIR, f'debugging_{TIMESTAMP}.xlsx')


def main():
    parser = argparse.ArgumentParser(description='Family Retirement Planning Model')
    parser.add_argument('--scenarios', nargs='*', default=None,
                        help='Scenarios to run (use "all" for all included)')
    parser.add_argument('--balances', action='store_true',
                        help='Print starting account balances and exit')
    args = parser.parse_args()

    print("Loading data...")
    data = load_all()

    if args.balances:
        table = starting_balance_table(data.accounts, data.account_balances)
        total = 0.0
        print(f"\n  {'Account':<20} {'Member':<10} {'Type':<16} {'Balance':>12}")
        print(f"  {'-' * 60}")
        for r in table:
            print(f"  {r['account_id']:<20} {r['member_id']:<10} {r['account_type']:<16} ${r['balance']:>11,.2f}")
            total += r['balance']
        print(f"  {'-' * 60}")
        print(f"  {'TOTAL':<48} ${total:>11,.2f}\n")
        return

    # Validate critical inputs
    for mid in ['ke', 'casey']:
        m = data.members[mid]
        if m.current_annual_base_salary == 0:
            print(f"WARNING: {m.name}'s base salary is $0 in workbook — update family_members sheet")

    print(f"\nAccount starting balances:")
    for acct_id, bal in sorted(data.account_balances.items()):
        print(f"  {acct_id}: ${bal:,.2f}")

    # Determine scenarios to run (base_case always first)
    scenario_ids = ['base_case']
    if args.scenarios is None or (args.scenarios and 'all' in args.scenarios):
        # Default: run all scenarios marked include_in_summary
        scenario_ids += [
            s.scenario_id for s in data.scenarios
            if s.include_in_summary and s.scenario_id != 'base_case'
        ]
    elif args.scenarios:
        scenario_ids += args.scenarios

    print(f"\nRunning: {scenario_ids}")

    summaries = {}
    results = {}
    labels = {}

    for sid in scenario_ids:
        # Find scenario description from workbook
        for s in data.scenarios:
            if s.scenario_id == sid:
                labels[sid] = s.description[:30]
                break
        else:
            labels[sid] = sid

        print(f"  {sid}...")

        # Apply scenario overrides to cloned data
        scenario_data = apply_overrides(data, sid)
        result = run_projection(scenario_data)
        summary = build_summary(scenario_data, result)

        results[sid] = result
        summaries[sid] = summary

    # Terminal output
    print_terminal(data, summaries, labels)

    # Excel output — summary workbook
    wb = Workbook()
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']

    for sid in scenario_ids:
        write_excel(data, results[sid], summaries[sid], sid, wb,
                    write_details=False)

    wb.save(OUTPUT_PATH)
    print(f"Summary output: {OUTPUT_PATH}")

    # Excel output — debugging workbook (all detail tabs)
    db = Workbook()
    if 'Sheet' in db.sheetnames:
        del db['Sheet']

    base_result = results['base_case']
    write_excel(data, base_result, summaries['base_case'], 'base_case', db,
                write_details=True)
    # Remove the scenario snapshot tab — debugging only needs detail tabs
    if 'base_case' in db.sheetnames:
        del db['base_case']

    write_expense_at_retirement(data, base_result, db)
    write_pension_calculation(data, base_result, db)
    write_holdings_detail(data, db)
    write_contribution_room(data, base_result, db)
    write_re_snapshot(data, base_result, db)
    write_property_growth(data, base_result, db)
    write_mortgage_schedule(data, base_result, db)

    db.save(DEBUG_PATH)
    print(f"Debug output: {DEBUG_PATH}")


if __name__ == '__main__':
    main()
