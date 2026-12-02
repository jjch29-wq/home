"""SIS H 101 Rev.5 (2021-08-19), KS B 0845:2021, Tables 3 and 8–11."""

import math


KS_IQI_MODES = {
    '강판 맞대기': (9, ('A', 'B')),
    '강관 원주 · 내부 선원': (10, ('A', 'B', 'P1')),
    '강관 원주 · 내부 필름': (10, ('A', 'B', 'P1')),
    '강관 원주 · 이중벽 편면': (10, ('A', 'P1', 'P2')),
    '강관 원주 · 이중벽 양면': (10, ('P1', 'P2')),
    '강판 T 용접': (11, ('F',)),
}

# Upper bounds are inclusive, following the English headings in the procedure.
# Repeated values are carried down from vertically merged cells.
_TABLE_9 = (
    (4, .125, .10), (5, .16, .10), (6.3, .16, .125), (10, .20, .16),
    (12.5, .25, .20), (16, .32, .20), (20, .40, .25), (25, .50, .32),
    (32, .50, .40), (40, .63, .50), (50, .80, .63), (63, .80, .80),
    (80, 1.0, .80), (125, 1.25, 1.0), (200, 1.6, 1.25),
    (320, 2.0, 1.6), (math.inf, 2.5, 2.0),
)
_TABLE_10 = (
    (4, .125, .10, .20, .25), (5, .16, .10, .20, .25), (6.3, .16, .125, .25, .32),
    (10, .20, .16, .32, .40), (12.5, .25, .20, .40, .50), (16, .32, .20, .50, .50),
    (20, .40, .25, .63, .63), (25, .50, .32, .80, .80), (32, .50, .40, 1.0, None),
    (40, .63, .50, 1.25, None), (50, .80, .63, 1.6, None),
)
_TABLE_11 = (
    (10, .20), (12.5, .25), (16, .32), (20, .40), (32, .50),
    (40, .63), (63, .80), (80, 1.0), (100, 1.25),
)
_TABLES = {9: (_TABLE_9, ('A', 'B')), 10: (_TABLE_10, ('A', 'B', 'P1', 'P2')), 11: (_TABLE_11, ('F',))}

_WIRES = (.05, .063, .08, .10, .125, .16, .20, .25, .32, .40, .50, .63, .80,
          1.0, 1.25, 1.6, 2.0, 2.5, 3.2, 4.0, 5.0, 6.3)


def ks_iqi_requirement(mode, grade, thickness, material):
    """Return source table, maximum acceptable identifiable diameter and candidate packs."""
    table, allowed = KS_IQI_MODES[mode]
    if grade not in allowed:
        raise ValueError('선택한 촬영방법에 맞는 상질 구분을 선택하세요.')
    if not math.isfinite(thickness) or thickness <= 0:
        raise ValueError('KS IQI 기준 두께는 0보다 커야 합니다.')
    rows, grades = _TABLES[table]
    column = grades.index(grade) + 1
    diameter = next((row[column] for row in rows if thickness <= row[0]), None)
    if diameter is None:
        raise ValueError(f'표 {table}에 해당 두께·상질의 요구 선경이 없습니다. 승인 절차서를 확인하세요.')
    suffix = {'강재': 'F', '스테인리스': 'S'}[material]
    packs = tuple(f'{code}{suffix}' for code, start in zip(('02', '04', '08', '16', '32', '63'), range(0, 16, 3))
                  if diameter in _WIRES[start:start + 7])
    return table, diameter, packs


def ks_distance_wire(mode, grade, thickness, pipe_table_grade=''):
    table, _ = KS_IQI_MODES[mode]
    if table == 10:
        if grade in ('P1', 'P2') and not pipe_table_grade:
            raise ValueError('표 9의 승인 상질(A/B)을 선택하거나 승인 선지름을 직접 입력하세요.')
        mode = '강판 맞대기'
        grade = pipe_table_grade or grade
    return ks_iqi_requirement(mode, grade, thickness, '강재')[1]


def ks_minimum_sfd(mode, grade, source, object_to_film, wire):
    table, _ = KS_IQI_MODES[mode]
    if min(source, object_to_film, wire) <= 0:
        raise ValueError('f, L2 및 거리식용 선지름은 양수여야 합니다.')
    if table == 9 and grade != 'A':
        raise ValueError('강판 맞대기 B급 거리식은 승인 절차서의 계수를 별도로 확인하세요.')
    factor = source / wire
    if table in (9, 11):
        factor = max(6, 2 * factor)
    return object_to_film * factor


def ks_gradation_requirement(thickness, grade):
    # Table 14, upper bound, A, B, step-wedge type.
    rows = (
        (4, .15, .23, 15), (5, .10, .23, 15), (6.3, .10, .16, 15),
        (10, .081, .12, 15), (12.5, .062, .096, 15), (16, .046, .096, 15),
        (20, .035, .077, 15), (25, .049, .11, 20), (32, .049, .092, 20),
        (40, .032, .077, 20), (50, .060, .12, 25),
    )
    if grade in ('A', 'B') and math.isfinite(thickness) and thickness > 0:
        for upper, a, b, kind in rows:
            if thickness <= upper:
                return (a if grade == 'A' else b), kind
    raise ValueError('표 14 자동 조회는 A·B급, 두께 0 초과 50 mm 이하를 지원합니다.')
