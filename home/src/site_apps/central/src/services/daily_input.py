"""Validation for the daily editor, summary and inspection batch."""
import math


FIELDS = (
    ('cb_daily_site', '현장명'),
    ('cb_daily_test_method', '검사방법'),
    ('ent_daily_inspection_item', '검사품명'),
    ('ent_daily_test_amount', '검사량'),
    ('cb_daily_unit', '단위'),
    ('ent_daily_unit_price', '단가'),
)


def number(value, label, required=False):
    text = str(value).strip().replace(',', '')
    try:
        result = float(text or ('nan' if required else '0'))
        if not math.isfinite(result) or result < 0:
            raise ValueError
        return result
    except ValueError as exc:
        raise ValueError(f'{label}: 0 이상의 숫자를 입력하세요.') from exc


def first_issue(values):
    """Return a field identifier and hint without accessing or changing widgets."""
    for name, label in FIELDS:
        value = values[name].strip()
        if not value:
            return name, f'{label} 입력 필요'
        if name in ('ent_daily_test_amount', 'ent_daily_unit_price'):
            try:
                amount = number(value, label, required=True)
            except ValueError:
                return name, f'{label} · 0 이상의 숫자를 입력하세요'
            if name == 'ent_daily_test_amount' and not amount:
                return name, '검사량 · 0보다 큰 숫자를 입력하세요'
    return None, ''
