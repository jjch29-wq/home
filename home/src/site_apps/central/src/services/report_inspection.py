"""Inspection detail lines use original RT points, excluding separate REP records."""
import re
from decimal import Decimal
import pandas as pd


def inspection_part_kinds(record):
    """Return the part categories present in a saved inspection record."""
    kinds = []
    for field in ('Joint No.', 'Joint', '품명', '검사품명'):
        value = record.get(field)
        if pd.isna(value):
            continue
        matches = re.findall(r'\b(?:GEAR|PINION|SHAFT)\b', str(value).upper())
        if matches:
            for kind in (matches[-1:] if field in ('Joint No.', 'Joint') else matches):
                if kind not in kinds:
                    kinds.append(kind)
            break
    return kinds


def saved_ndt_report_rows(history, day, company):
    day_key = day.isoformat()
    rows = history.get(day_key, {}).get('ndt_results', [])
    if not isinstance(rows, list) or any(not isinstance(row, dict) for row in rows):
        raise ValueError('저장된 검사결과 형식을 확인해 주세요.')
    company = str(company or '').strip().casefold()
    return [dict(row, Date=day_key) for row in rows
            if company and str(row.get('업체') or '').strip().casefold() == company]


def format_saved_ndt_diameter_memo(history, day, company):
    return format_ndt_diameter_memo(saved_ndt_report_rows(history, day, company), day, company)


def format_ndt_diameter_memo(rows, day, company):
    """Summarize result rows belonging to this daily report."""
    company = str(company or '').strip().casefold()
    if not company:
        return ''
    groups = {}
    for row in rows:
        if str(row.get('Date')) != day.isoformat() or str(row.get('업체') or '').strip().casefold() != company:
            continue
        identifier = str(row.get('Joint No.') or '').upper()
        kinds = re.findall(r'\b(?:GEAR|SHAFT|PINION)\b', identifier)
        quantity = str(row.get('수량') or '').strip().replace(',', '')
        if not kinds or not re.fullmatch(r'\d+(?:\.\d+)?', quantity) or not Decimal(quantity):
            continue
        match = re.search(r'[ΦφØø⌀]\s*(\d+(?:\.\d+)?)', str(row.get('관경') or ''))
        diameter = Decimal(match[1]) if match else None
        project = str(row.get('공사명') or '').strip()
        method = str(row.get('검사방법') or '').strip().upper()
        diameters = groups.setdefault((project, method), {}).setdefault(kinds[-1], {})
        diameters[diameter] = diameters.get(diameter, Decimal(0)) + Decimal(quantity)

    def number(value):
        return format(value.normalize(), 'f')

    lines = []
    for (project, method), types in groups.items():
        parts = []
        for kind, diameters in sorted(types.items()):
            sizes = [f'Φ{number(diameter)} {number(quantity)}ea'
                     for diameter, quantity in sorted((d, q) for d, q in diameters.items() if d is not None)]
            if None in diameters:
                sizes.append(f'직경 미기재 {number(diameters[None])}ea')
            parts.append(f'{kind} {number(sum(diameters.values()))}ea({", ".join(sizes)})')
        label = ' '.join(filter(None, (project, method)))
        lines.append(f'{label} — {" / ".join(parts)}' if label else ' / '.join(parts))
    return '\n'.join(lines)

_INSPECTOR_TITLES = (
    '본부장|부장|차장|과장|대리|주임|기사|선임|수석|책임|팀장|이사|실장|소장|직장|반장|팀원|계장|사원'
)


def inspector_name(value):
    name = str(value).strip()
    if name.lower() in ('', 'nan', 'none', '<na>'):
        return ''
    name = re.sub(rf'^\s*(?:[\[(]\s*)?(?:{_INSPECTOR_TITLES})(?:\s*[])]\s*|[\s/]+)', '', name)
    return re.sub(rf'(?:[\s/]+|\s*[\[(]\s*)(?:{_INSPECTOR_TITLES})\s*[])]?\s*$', '', name).strip()


def inspection_method_shift(row):
    def text(value):
        return '' if pd.isna(value) else str(value).strip()

    method_text = next((text(row.get(c, '')) for c in ('검사방법', 'TestMethod', 'Method', 'NDT')
                        if text(row.get(c, ''))), '').upper()
    match = re.match(r'^(PAUT|RT|UT|MT|PT|HT|VT|LT|ET)(?=$|[^A-Z])', method_text)
    method = match.group(1) if match else method_text

    def classify(value):
        value = value.upper()
        if '주야간' in value:
            return '주야간'
        if '야간' in value or 'NIGHT' in value or value == 'N':
            return '야간'
        if '일반' in value or '주간' in value or value in ('DAY', 'D'):
            return '주간'
        if '휴일' in value:
            return '휴일'
        return ''

    # The inspection's saved work type defines its quantity/price category.
    # Worker hours may span midnight without making the inspection a night-rate job.
    for column in ('작업형태', '근무구분', 'WorkType', 'Shift'):
        shift = classify(text(row.get(column, '')))
        if shift:
            return method, shift
    shift = classify(method_text)
    if shift:
        return method, shift
    shifts = set()
    for i in range(1, 11):
        time = text(row.get('WorkTime' if i == 1 else f'WorkTime{i}', ''))
        marker = re.match(r'^\((주간|야간|휴일|주야간)\)', time)
        if marker:
            shifts.add(marker.group(1))
    if len(shifts) == 1:
        return method, shifts.pop()
    return method, '주야간' if shifts else '미구분'


def infer_length_points(method, pipe, quantity, size_lengths):
    if method not in ('MT', 'PT', 'PAUT') or not pipe or quantity <= 0:
        return 0
    size = pipe.strip().upper()
    length = size_lengths.get(size if size.endswith('A') else f'{size}A', 0)
    if length > 0 and abs(quantity / length - round(quantity / length)) < .05:
        return round(quantity / length)
    return 0


def collect_method_totals(records, *, include_report_fields=False, size_lengths=None):
    """Keep different shifts, units and prices on separate report rows."""
    groups = {}

    def number(value):
        result = pd.to_numeric(str(value).replace(',', ''), errors='coerce')
        return 0.0 if pd.isna(result) else float(result)

    for _, row in records.iterrows():
        method, shift = inspection_method_shift(row)
        if not method:
            continue
        qty = number(row.get('Usage', row.get('검사량', 0)))
        price = number(row.get('단가', 0))
        travel = number(row.get('출장비', 0))
        total = number(row.get('검사비', 0))
        if not any((qty, price, travel, total)):
            continue
        unit = row.get('Unit', row.get('단위', ''))
        unit = '' if pd.isna(unit) else str(unit).strip()
        key = (method, shift, unit, price)
        item = groups.setdefault(key, dict(unit=unit, price=price, qty=0.0, travel=0.0, total=0.0))
        item['qty'] += qty
        item['travel'] += travel
        item['total'] += total
        if include_report_fields:
            kinds = item.setdefault('part_kinds', [])
            for kind in inspection_part_kinds(row):
                if kind not in kinds:
                    kinds.append(kind)
            if unit.upper() == 'M' and qty > 0:
                points = next((value for column in ('조인트수', 'POINT', 'Point')
                               if (value := number(row.get(column))) > 0), 0)
                if not points:
                    for column in ('관경(Inch)', '관경', '규격'):
                        points = infer_length_points(method, str(row.get(column, '')), qty, size_lengths or {})
                        if points:
                            break
                item['points'] = item.get('points', 0) + points
                if not points:
                    item['missing_points'] = True
            for field, columns in (
                ('spec', ('규격', '관경(Inch)', '관경')),
                ('inspectors', ('User', '검사자', '작업자', *(f'User{i}' for i in range(2, 11)))),
            ):
                values = item.setdefault(field, [])
                for column in columns:
                    value = row.get(column)
                    value = '' if pd.isna(value) else str(value).strip()
                    if field == 'inspectors':
                        for person in re.split(r'[,\n]+', value):
                            name = inspector_name(person)
                            if name and name not in values:
                                values.append(name)
                        continue
                    if value and value not in values:
                        values.append(value)
                        if field == 'spec':
                            break
    result = {}
    order = {'주간': 0, '야간': 1, '휴일': 2, '주야간': 3, '미구분': 4}
    for (method, shift, unit, price), item in sorted(groups.items(), key=lambda v: (
            v[0][0], order[v[0][1]], v[0][2], v[0][3])):
        label = f'{method}({shift})'
        key = label if label not in result else f'{label}#{len(result) + 1}'
        result[key] = dict(item, label=label)
        if include_report_fields:
            if result[key].pop('missing_points', False):
                result[key].pop('points', None)
            result[key].update(method=method, shift=shift,
                               spec=', '.join(item['spec']),
                               inspectors=', '.join(item['inspectors']))
    return result


def collect_inspection_details(records, size_lengths):
    def text(value):
        return '' if pd.isna(value) else str(value).strip()

    def numeric(value):
        result = pd.to_numeric(str(value).replace(',', ''), errors='coerce')
        return 0.0 if pd.isna(result) else float(result)

    pipe_col = next((c for c in ('관경(Inch)', '관경') if c in records.columns), '')
    joint_col = next((c for c in ('조인트수', 'POINT', 'Point') if c in records.columns), '')
    if not pipe_col:
        return []
    groups = {}
    for _, row in records.iterrows():
        pipe = text(row.get(pipe_col, '')).upper()
        method, shift = inspection_method_shift(row)
        if not pipe or (method == 'RT' and text(row.get('검사구분', '')).upper() == 'REP'):
            continue
        detail = groups.setdefault((method, pipe, shift), {'points': 0.0, 'quantity': 0.0, 'reject_films': 0.0})
        detail['points'] += numeric(row.get(joint_col, 0)) if joint_col else 0
        detail['quantity'] += numeric(row.get('Usage', 0))
        if method == 'RT':
            detail['reject_films'] += numeric(row.get('불량수', 0))

    def sort_key(item):
        match = re.search(r'\d+(?:\.\d+)?', item[0][1])
        return (item[0][0], item[0][2] == '야간', item[0][2], -(float(match.group()) if match else -1))

    result = []
    for (method, pipe, shift), detail in sorted(groups.items(), key=sort_key):
        if not detail['points']:
            detail['points'] = infer_length_points(method, pipe, detail['quantity'], size_lengths)
        result.append(dict(detail, method=method, pipe_size=pipe, shift=shift))
    return result


def collect_pad_details(date_val, method=None, history_path=None):
    """daily_work_history.json의 ndt_results에서 해당 일자(및 검사방법)의 PAD 작업 세부내역을 집계합니다."""
    try:
        import os
        import json
        if not history_path:
            from site_apps.central.src.data_sync import get_history_path
            history_path = get_history_path()
        if not history_path or not os.path.exists(history_path):
            return []
        with open(history_path, 'r', encoding='utf-8') as f:
            hist = json.load(f)

        date_str = date_val.strftime('%Y-%m-%d') if hasattr(date_val, 'strftime') else str(date_val).strip()
        day_data = hist.get(date_str, {})
        ndt_results = day_data.get('ndt_results', [])
        if not ndt_results:
            return []

        target_method = str(method).strip().upper() if method else ''

        from collections import OrderedDict
        grouped = OrderedDict()
        for r in ndt_results:
            m = str(r.get('검사방법', '')).strip().upper()
            if target_method and m != target_method:
                continue
            wt = str(r.get('작업구분', '')).strip()
            if not wt.startswith('PAD'):
                continue
            pipe = str(r.get('관경', '')).strip()
            if pipe and pipe.isdigit():
                pipe += 'A'
            joint = str(r.get('Joint No.', '')).strip()
            sec = str(r.get('구간', '')).strip()
            shift = str(r.get('근무구분', '')).strip() or '주간'
            len_val = r.get(m, '')
            try:
                l_num = float(str(len_val).replace(',', '').strip())
            except (ValueError, TypeError):
                l_num = 0.0

            key = (wt, pipe, shift)
            if key not in grouped:
                grouped[key] = {
                    'work_type': wt,
                    'pipe_size': pipe,
                    'method': m,
                    'shift': shift,
                    'points': 0,
                    'quantity': 0.0,
                    'joints': [],
                    'sections': []
                }
            grouped[key]['points'] += 1
            grouped[key]['quantity'] += l_num
            if joint and joint not in grouped[key]['joints']:
                grouped[key]['joints'].append(joint)
            if sec and sec not in grouped[key]['sections']:
                grouped[key]['sections'].append(sec)

        return list(grouped.values())
    except Exception as e:
        print(f"Error collecting PAD details: {e}")
        return []

