"""Inspection fee calculation for the daily editor. Rates come from the active contract."""
from dataclasses import dataclass
import math


@dataclass(frozen=True)
class InspectionFee:
    factor: float
    adjusted_quantity: float
    unit_price: float
    subtotal: int
    material: int
    labor: int
    overhead: int
    technical: int


def _first_factor(condition, options):
    return next((option for option in options if str(option) in condition), 1.0)


def adjustment_factor(method, source, thickness, pipe):
    if method == 'RT':
        return _first_factor(source, (1.3,)) * _first_factor(thickness, (1.4, 2.2))
    if method == 'UT':
        return _first_factor(pipe, (1.2, 1.4, 1.7, 2.0)) * _first_factor(thickness, (1.2,))
    if method == 'PT':
        return _first_factor(pipe, (1.2, 1.4))
    return 1.0


def contract_key(method, material, pipe):
    if method == 'RT':
        return 'RT_3 1/3 x 6"' if '6' in material and '12' not in material else 'RT_3 1/3 x 12"'
    if method == 'PAUT':
        return 'PAUT_' + pipe.partition('(')[0].strip()
    return {'PT': 'PT_PT', 'MT': 'MT_MT'}.get(method, method)


def _percentage(value):
    try:
        rate = float(value) / 100
    except (TypeError, ValueError):
        return 0.0
    return 0.0 if math.isnan(rate) else rate


def calculate_fee(*, method, quantity, source, thickness, pipe, material, location,
                  work_time, overhead_percent, technical_percent, material_cost, labor_cost):
    factor = adjustment_factor(method, source, thickness, pipe)
    key = contract_key(method, material, pipe)
    location = {'열수송관': '열배관', '핫태핑': '열배관', 'PAD': '열배관'}.get(location, location)
    # Older settings use work time as the top-level key.
    rates = labor_cost.get(location, labor_cost).get(work_time, {})
    base_material = material_cost.get(key, material_cost.get(method, 0))
    base_labor = int(factor * rates.get(key, rates.get(method, 0)))
    # Preserve won truncation at each unit-cost step before multiplying by quantity.
    base_overhead = int(base_labor * _percentage(overhead_percent))
    base_technical = int((base_labor + base_overhead) * _percentage(technical_percent))
    unit = base_material + base_labor + base_overhead + base_technical
    return InspectionFee(
        factor=factor, adjusted_quantity=quantity * factor,
        unit_price=unit, subtotal=int(quantity * unit),
        material=int(quantity * base_material), labor=int(quantity * base_labor),
        overhead=int(quantity * base_overhead), technical=int(quantity * base_technical),
    )
