"""
Scenario engine — reads overrides from the scenario_overrides sheet,
clones ModelData, and applies parameter modifications.
"""

import copy
import re
from datetime import date, datetime
from typing import Dict, List, Optional, Tuple

from loader import ModelData, ScenarioOverride, Expense


def _parse_date(val: str) -> date:
    for fmt in ['%Y-%m-%d', '%Y/%m/%d']:
        try:
            return datetime.strptime(val.strip(), fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Cannot parse date: {val}")


def _parse_time_varying(raw: str) -> list:
    """
    Parse time-varying override values.
    Format: "value|years:start-end,value2|years:start2-end2"
    Returns list of (value_str, start_year_offset, end_year_offset_or_None).
    If no pipe, returns [(raw, None, None)] meaning constant.
    """
    if '|years:' not in raw:
        return [(raw, None, None)]

    parts = []
    # Split on commas that are followed by a value|years pattern
    segments = re.split(r',(?=[\-\d\.\w]+\|years:)', raw)
    for seg in segments:
        seg = seg.strip()
        if '|years:' in seg:
            val_part, years_part = seg.split('|years:', 1)
            years_part = years_part.strip()

            # Parse year range — handles: "1-5", "11+", "retire+1-5", "retire+6+"
            if 'retire+' in years_part:
                # Strip "retire+" prefix, parse remainder
                remainder = years_part.replace('retire+', '')
                if remainder.endswith('+'):
                    s = int(remainder[:-1])
                    parts.append((val_part.strip(), f'retire+{s}', None))
                elif '-' in remainder:
                    s, e = remainder.split('-', 1)
                    parts.append((val_part.strip(), f'retire+{s}', f'retire+{e}'))
                else:
                    s = int(remainder)
                    parts.append((val_part.strip(), f'retire+{s}', f'retire+{s}'))
            elif years_part.endswith('+'):
                start = int(years_part[:-1])
                parts.append((val_part.strip(), start, None))
            elif '-' in years_part:
                s, e = years_part.split('-', 1)
                parts.append((val_part.strip(), int(s), int(e)))
            else:
                parts.append((val_part.strip(), int(years_part), int(years_part)))
        else:
            parts.append((seg.strip(), None, None))
    return parts


def _get_value_for_year(parts: list, projection_year_offset: int, retire_year_offset: int = None) -> Optional[str]:
    """
    Given parsed time-varying parts and the current projection year offset (1-based from BASE_YEAR),
    return the applicable value string, or None if no part matches.
    """
    for val_str, start, end in parts:
        if start is None and end is None:
            return val_str

        # Resolve retire+ references
        def _resolve(v):
            if isinstance(v, str) and 'retire+' in v:
                num = int(v.replace('retire+', ''))
                return (retire_year_offset or 0) + num
            return v

        s = _resolve(start)
        e = _resolve(end)

        if e is None:
            # open-ended: year >= start
            if projection_year_offset >= s:
                return val_str
        else:
            if s <= projection_year_offset <= e:
                return val_str
    return None


def resolve_overrides(data: ModelData, scenario_id: str, _visited: set = None) -> List[ScenarioOverride]:
    """
    Resolve all overrides for a scenario, including meta.stack expansion.
    Returns flat list of ScenarioOverride objects (later entries win on conflict).
    """
    if _visited is None:
        _visited = set()
    if scenario_id in _visited:
        return []
    _visited.add(scenario_id)

    raw = data.scenario_overrides.get(scenario_id, [])
    result = []

    for override in raw:
        if override.table == 'meta' and override.parameter == 'stack':
            # Expand stacked scenarios
            sub_ids = [s.strip() for s in override.override_value.split(',')]
            for sub_id in sub_ids:
                result.extend(resolve_overrides(data, sub_id, _visited))
        else:
            result.append(override)

    return result


def apply_overrides(data: ModelData, scenario_id: str) -> ModelData:
    """
    Clone ModelData and apply all overrides for the given scenario.
    Returns modified clone. Original is untouched.
    """
    if scenario_id == 'base_case':
        return data

    overrides = resolve_overrides(data, scenario_id)
    if not overrides:
        return data

    # Deep copy the mutable parts
    cloned = copy.deepcopy(data)

    for ov in overrides:
        _apply_single(cloned, ov)

    return cloned


def _apply_single(data: ModelData, ov: ScenarioOverride):
    """Apply a single override to the (already cloned) ModelData."""

    table = ov.table
    param = ov.parameter
    raw_val = ov.override_value

    if table == 'family_members':
        # param format: "member_id.field_name"
        member_id, field = param.split('.', 1)
        member = data.members.get(member_id)
        if not member:
            return

        if field in ('retirement_date', 'pspp_exit_date', 'pspp_enrolment_date'):
            setattr(member, field, _parse_date(raw_val))
        elif field in ('performance_bonus_pct_of_base', 'current_annual_base_salary'):
            setattr(member, field, float(raw_val))
        elif field in ('pspp_exit_type',):
            setattr(member, field, raw_val.strip())
        elif field == 'life_end_age':
            # Store as override — projection will check this
            if not hasattr(data, '_overrides'):
                data._overrides = {}
            data._overrides[f'{member_id}.life_end_age'] = int(float(raw_val))

    elif table == 'key_assumptions':
        # param is assumption parameter name, raw_val may be time-varying
        assumption = data.assumptions.get(param)
        if assumption:
            parts = _parse_time_varying(raw_val)
            if len(parts) == 1 and parts[0][1] is None:
                # Simple constant override
                assumption.base_case_value = float(parts[0][0])
            else:
                # Time-varying: store parsed parts for projection to use
                if not hasattr(data, '_time_varying'):
                    data._time_varying = {}
                data._time_varying[param] = parts

    elif table == 'pspp_benefit_formula':
        pspp = data.pspp_params.get(param)
        if pspp:
            try:
                pspp.value = float(raw_val)
            except ValueError:
                pspp.value = raw_val

    elif table == 'properties':
        # param format: "property_id.field" or "all.field"
        prop_id, field = param.split('.', 1)
        targets = list(data.properties.values()) if prop_id == 'all' else [data.properties.get(prop_id)]
        targets = [p for p in targets if p]

        for prop in targets:
            if field == 'appraisal_value_multiplier':
                prop.appraisal_value *= float(raw_val)
            elif field == 'vacancy_rate':
                # Store vacancy rate for projection to use
                if not hasattr(data, '_vacancy'):
                    data._vacancy = {}
                data._vacancy[prop.id] = float(raw_val)
            elif field == 'one_time_capex_year3':
                if not hasattr(data, '_capex'):
                    data._capex = {}
                data._capex[prop.id] = float(raw_val)

        # Handle "largest" property for capex
        if prop_id == 'largest' and field == 'one_time_capex_year3':
            largest = max(data.properties.values(), key=lambda p: p.appraisal_value)
            if not hasattr(data, '_capex'):
                data._capex = {}
            data._capex[largest.id] = float(raw_val)

    elif table == 'mortgages':
        if param == 'all.interest_rate_spike':
            spike = float(raw_val)
            for mg in data.mortgages.values():
                mg.interest_rate += spike

    elif table == 'expected_expenses':
        if param == 'add_row':
            # Format: "annual:24000,linked:rey,start_age:18,end_age:35"
            kv = dict(p.split(':') for p in raw_val.split(','))
            new_id = f'exp_scenario_{len(data.expenses)}'
            exp = Expense(
                id=new_id,
                category='scenario_added',
                description=f'Scenario expense ({kv.get("linked", "?")})',
                annual_amount=float(kv.get('annual', 0)),
                linked_member_id=kv.get('linked', 'ke'),
                start_age=int(kv.get('start_age', 0)),
                end_age=int(kv.get('end_age', 99)),
                shock_scenario_only=False,
            )
            data.expenses.append(exp)
        else:
            # Format: "exp_id.field"
            exp_id, field = param.split('.', 1)
            for exp in data.expenses:
                if exp.id == exp_id:
                    if field == 'annual_amount':
                        exp.annual_amount = float(raw_val)
                    elif field == 'shock_scenario_only':
                        exp.shock_scenario_only = raw_val.strip().lower() in ('y', 'yes', 'true', '1')
                        if raw_val.strip().lower() in ('n', 'no', 'false', '0'):
                            exp.shock_scenario_only = False
                    elif field == 'start_age':
                        exp.start_age = int(float(raw_val))
                    elif field == 'end_age':
                        exp.end_age = int(float(raw_val))
                    elif field == 'cpi_override':
                        # Store for projection to use
                        if not hasattr(data, '_expense_cpi'):
                            data._expense_cpi = {}
                        data._expense_cpi[exp_id] = float(raw_val)
                    break
