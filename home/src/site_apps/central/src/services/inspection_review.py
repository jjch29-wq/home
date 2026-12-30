"""Read-only comparison of saved Central quantities and monthly report inputs."""
from collections import defaultdict
from dataclasses import dataclass, field
from math import isfinite

import openpyxl
import pandas as pd

from site_apps.central.src.rt_quantities import corrected_rt_history, rt_counts


METHODS = ('RT', 'PAUT', 'MT', 'PT')
REPORT_KEYS = {
    'PAUT': [f'PAUT_{size}{suffix}' for size in ('300A이상', '250A', '200A', '150A~125A', '100A이하')
             for suffix in ('', '-야간')] + ['PAUT_불가'],
    'RT': [f'RT_{size}{suffix}' for size in ('150A~100A', '80A이하')
           for suffix in ('', '-야간')] + ['RT_불가'],
    'MT': ['MT_전체(주간)', 'MT_전체(야간)'],
    'PT': ['PT_전체(주간)', 'PT_전체(야간)'],
}


def text(value):
    return '' if pd.isna(value) else str(value).strip()


def number(value):
    raw = text(value).replace(',', '')
    result = 0.0 if raw == '-' else float(raw)
    if not isfinite(result) or result < 0:
        raise ValueError(raw)
    return result


@dataclass
class Comparison:
    day: str
    method: str
    values: list = field(default_factory=lambda: [None, None, None])
    details: list = field(default_factory=list)
    issues: list = field(default_factory=list)

    def add(self, source, value, description):
        self.details.append(description)
        try:
            amount = number(value)
            if self.method == 'RT' and not amount.is_integer():
                raise ValueError
            self.values[source] = (self.values[source] or 0) + amount
        except (ValueError, TypeError):
            self.issues.append('수량 확인')

    @property
    def status(self):
        if self.issues:
            return ' · '.join(dict.fromkeys(self.issues))
        if None in self.values:
            return ' / '.join(name + ' 없음' for name, v in zip(('일일 작업', '작업일보', '월간 물량'), self.values) if v is None)
        return '일치' if len({round(v, 4) for v in self.values}) == 1 else '수량 차이'


def compare_month(frame, history, month):
    results = {}
    def get(day, method):
        return results.setdefault((day, method), Comparison(day, method))

    if frame is not None and not frame.empty:
        dates = pd.to_datetime(frame['Date'], errors='coerce', format='mixed').dt.strftime('%Y-%m-%d')
        seen = {}
        for index, row in frame.loc[dates.str.startswith(month + '-', na=False)].iterrows():
            method = text(row.get('검사방법')).upper()
            if method not in METHODS:
                continue
            day = pd.to_datetime(row['Date'], format='mixed').strftime('%Y-%m-%d')
            item = get(day, method)
            unit = text(row.get('Unit')).upper()
            kind = text(row.get('검사구분')).upper()
            amount = row.get('검사량')
            if not text(amount):
                amount = row.get('Usage')
            if method == 'RT' and kind == 'REP' and text(row.get('재검사매수')):
                # A single REP count is copied to every supplier row.
                key = (day, text(row.get('Site')), text(row.get('EntryTime')), text(row.get('ClientRequestID')))
                amount = row['재검사매수']
                if key[2] and key in seen:
                    if text(amount) != seen[key]:
                        item.issues.append('재검 매수 확인')
                    item.details.append(f'일일 작업 [{index}]  같은 재검의 업체 분할 행 · 중복 합산 제외')
                    continue
                if key[2]:
                    seen[key] = text(amount)
            allowed = {'매', '장'} if method == 'RT' else {'M', '미터'}
            info = f"일일 작업 [{index}]  {text(row.get('Site'))}  {text(row.get('EntryTime'))}  {kind}  {text(amount)} {unit}"
            if method != 'RT' and unit in ('M,I/D', 'P,M,I/D'):
                item.issues.append('복합 단위 확인')
                item.add(0, amount, info + '  (m 기준으로 가정 · 단위 확인 필요)')
            elif unit not in allowed:
                item.issues.append('단위 확인')
                item.details.append(info + '  (단위 확인 필요 · 합산 제외)')
            else:
                item.add(0, amount, info)

    corrected = corrected_rt_history({k: v for k, v in history.items() if k[:7] <= month})
    for day, data in sorted(corrected.items()):
        if not day.startswith(month + '-'):
            continue
        for pos, row in enumerate(data.get('ndt_results', []), 1):
            method = text(row.get('검사방법')).upper()
            if method not in METHODS:
                continue
            value = rt_counts(row)[0] if method == 'RT' else row.get(method)
            get(day, method).add(1, value, f"작업일보 {pos}행  {row.get('업체', '')}  {row.get('라인번호', '')}  "
                                 f"{row.get('Joint No.', '')}  {row.get('근무구분', '')}  {text(value)}")
        quantities = data.get('qty_data', {})
        for method, keys in REPORT_KEYS.items():
            for key in keys:
                if key not in quantities:
                    continue
                value = text(quantities[key].get('금일작업')) or '0'
                if (day, method) not in results and value in ('0', '0.0', '0.0000', '-'):
                    continue
                item = get(day, method)
                original = text(history[day]['qty_data'][key].get('금일작업')) or '0'
                info = f'월간 집계  {key}  {value}'
                if method == 'RT' and original != value:
                    info += f'  (저장값 {original} → 보고서 보정값 {value})'
                    try:
                        if number(original) != number(value):
                            item.issues.append('RT 보정 확인')
                    except ValueError:
                        item.issues.append('RT 저장값 확인')
                item.add(2, value, info)
    return [results[k] for k in sorted(results)]


def monthly_totals(rows):
    totals = defaultdict(lambda: [None, None, None])
    for row in rows:
        for i, value in enumerate(row.values):
            if value is not None:
                totals[row.method][i] = (totals[row.method][i] or 0) + value
    return dict(totals)


def read_monthly_file(path):
    """Read the generated 금월 작업 column, never the cumulative column."""
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        method = None
        amounts = {}
        for row in book.active.iter_rows(min_row=375, max_row=425, max_col=11, values_only=True):
            if ''.join(text(row[10]).split()) == '금월작업':
                method = ''
                continue
            if method is None:
                continue
            if text(row[1]).upper() in METHODS:
                method = text(row[1]).upper()
            spec = ''.join(text(row[3]).split())
            if method in ('PAUT', 'RT') and spec == '소계':
                amounts[method] = number(row[10])
            elif method in ('MT', 'PT') and spec in ('전체(주간)', '전체(야간)'):
                amounts[method + spec] = number(row[10])
        return {m: amounts[m] if m in ('RT', 'PAUT') else amounts[m+'전체(주간)'] + amounts[m+'전체(야간)']
                for m in METHODS}
    except (AttributeError, KeyError, ValueError, TypeError) as exc:
        raise ValueError('금월 작업 물량표를 읽지 못했습니다. 중앙지사 월간진도보고서의 활성 시트를 확인하세요.') from exc
    finally:
        book.close()
