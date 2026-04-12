"""
Parse Yahoo Finance holdings CSVs to compute current market value per account.
Uses prices already embedded in the CSV (no live API calls needed).
"""

import os
import csv
import glob
from typing import Dict, Optional


def parse_holdings_csv(filepath: str) -> float:
    """
    Parse a Yahoo Finance portfolio holdings CSV and return total market value.
    Counts securities (Current Price × Quantity) and $$CASH entries.
    $$CASH_TX entries are excluded (transaction history, not holdings).
    """
    if not os.path.exists(filepath):
        return 0.0

    total = 0.0

    with open(filepath, 'r', encoding='utf-8-sig') as f:
        reader = csv.DictReader(f)
        for row in reader:
            symbol = (row.get('Symbol') or '').strip()

            if symbol == '$$CASH_TX':
                continue

            elif symbol == '$$CASH':
                total += _parse_float(row.get('Quantity'))

            elif symbol:
                price = _parse_float(row.get('Current Price'))
                qty = _parse_float(row.get('Quantity'))
                if price > 0 and qty > 0:
                    total += price * qty

    return total


def parse_holdings_detail(filepath: str) -> dict:
    """
    Parse a holdings CSV and return a detailed breakdown.
    Returns dict with:
      'holdings': list of {'symbol', 'shares', 'price', 'market_value'}
      'cash_balance': float ($$CASH entries only — $$CASH_TX excluded)
      'total': float (securities + $$CASH)
    Securities with the same symbol are aggregated.
    """
    result = {'holdings': [], 'cash_balance': 0.0, 'total': 0.0}
    if not os.path.exists(filepath):
        return result

    securities = {}  # symbol -> {'shares': float, 'price': float}
    cash = 0.0

    with open(filepath, 'r', encoding='utf-8-sig') as f:
        reader = csv.DictReader(f)
        for row in reader:
            symbol = (row.get('Symbol') or '').strip()

            if symbol == '$$CASH_TX':
                continue  # Transaction history, not a holding

            elif symbol == '$$CASH':
                cash += _parse_float(row.get('Quantity'))

            elif symbol:
                price = _parse_float(row.get('Current Price'))
                qty = _parse_float(row.get('Quantity'))
                if price > 0 and qty > 0:
                    if symbol in securities:
                        securities[symbol]['shares'] += qty
                    else:
                        securities[symbol] = {'shares': qty, 'price': price}

    sec_total = 0.0
    for sym, info in sorted(securities.items()):
        mv = info['price'] * info['shares']
        sec_total += mv
        result['holdings'].append({
            'symbol': sym,
            'shares': info['shares'],
            'price': info['price'],
            'market_value': mv,
        })

    result['cash_balance'] = cash
    result['total'] = sec_total + cash
    return result


def _parse_float(val) -> float:
    if val is None:
        return 0.0
    try:
        return float(str(val).strip())
    except (ValueError, TypeError):
        return 0.0


def _find_holdings_file(holdings_dir: str, filename: str) -> Optional[str]:
    """Find the actual file on disk, handling naming mismatches."""
    # Try exact match first
    path = os.path.join(holdings_dir, filename)
    if os.path.exists(path):
        return path

    # Try common variations (holding vs holdings, etc.)
    base = filename.replace('.csv', '')
    for variant in [
        base.replace('holdings', 'holding') + '.csv',
        base.replace('holding', 'holdings') + '.csv',
    ]:
        path = os.path.join(holdings_dir, variant)
        if os.path.exists(path):
            return path

    return None


def load_all_balances(accounts: dict, holdings_dir: str) -> Dict[str, float]:
    """
    Load starting balances for all investment accounts from holdings CSVs.
    Returns dict of account_id -> market value.
    """
    balances = {}

    # Map of account_id -> holdings file on disk
    # Handle the shared RESP file (rjey_resp_holding.csv for both rey and jey)
    # Try known RESP file names
    resp_file = None
    for name in ['rjey_resp_holding.csv', 'family_resp_holding.csv', 'resp_holding.csv']:
        path = os.path.join(holdings_dir, name)
        if os.path.exists(path):
            resp_file = path
            break
    resp_total = None

    for acct_id, acct in accounts.items():
        if not acct.holdings_file:
            balances[acct_id] = 0.0
            continue

        # RESP accounts: shared file, apply ownership_share
        if acct.account_type == 'RESP':
            if resp_total is None:
                if resp_file and os.path.exists(resp_file):
                    resp_total = parse_holdings_csv(resp_file)
                else:
                    filepath = _find_holdings_file(holdings_dir, acct.holdings_file)
                    resp_total = parse_holdings_csv(filepath) if filepath else 0.0
            balances[acct_id] = resp_total * acct.ownership_share
            continue

        filepath = _find_holdings_file(holdings_dir, acct.holdings_file)
        if filepath:
            balances[acct_id] = parse_holdings_csv(filepath)
        else:
            balances[acct_id] = 0.0

    return balances


def starting_balance_table(accounts: dict, balances: Dict[str, float]) -> list:
    """
    Return a table of initial account balances.
    Each row is a dict with: account_id, member_id, account_type, balance.
    Sorted by member then account type.
    """
    rows = []
    for acct_id, acct in accounts.items():
        rows.append({
            'account_id': acct_id,
            'member_id': acct.member_id,
            'account_type': acct.account_type,
            'balance': balances.get(acct_id, 0.0),
        })
    rows.sort(key=lambda r: (r['member_id'], r['account_type']))
    return rows


if __name__ == '__main__':
    # Quick test
    from loader import HOLDINGS_DIR
    files = os.listdir(HOLDINGS_DIR)
    print(f"Holdings files: {files}")
    for f in files:
        if f.endswith('.csv'):
            path = os.path.join(HOLDINGS_DIR, f)
            val = parse_holdings_csv(path)
            print(f"  {f}: ${val:,.2f}")
