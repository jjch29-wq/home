"""Daily history filtering. Preserve source indices for edit and delete actions."""
from dataclasses import dataclass
import datetime

import pandas as pd

from ..utils.helpers import MARKER_PATTERN
from .table_search import search_rows


SEARCH_COLUMNS = ('Date', 'Site', '업체명', '장비명', '보조장비', '차량번호', '검사방법',
                  '검사품명', '검사구분', 'Note', 'DailyMemo', '차량비고', 'InspectionMethod',
                  'Method', 'User', *(f'User{n}' for n in range(2, 11)))
POWER_COLUMNS = ('성적서번호', '적용코드', '회사코드', '발주처', '보고서번호', 'ClientRequestID')


@dataclass(frozen=True)
class HistoryQuery:
    site: str = '전체'
    company: str = '전체'
    material: str = '전체'
    equipment: str = '전체'
    worker: str = '전체'
    vehicle: str = '전체'
    shift: str = '전체'
    method: str = '전체'
    exact_material: bool = False
    search: str = ''
    power_history: bool = False


def date_bounds(start_date_str, end_date_str):
    try:
        start_date = datetime.datetime.strptime(start_date_str, '%Y-%m-%d') if start_date_str else None
        end_date = datetime.datetime.strptime(end_date_str, '%Y-%m-%d') if end_date_str else None
        if end_date:
            # Include the entire end date
            end_date = end_date + datetime.timedelta(days=1) - datetime.timedelta(microseconds=1)
    except ValueError:
        # Silently handle or log if needed, avoid blocking the entire view
        start_date = datetime.datetime(2024, 1, 1)
        end_date = datetime.datetime.now()
    return start_date, end_date


def robust_date_parse(val):
    """Read spreadsheet dates, decimal serials and dotted calendar dates."""
    if val is None or pd.isna(val) or str(val).strip() == '':
        return pd.NaT
    try:
        # 1. Handle already parsed dates
        if isinstance(val, (pd.Timestamp, datetime.datetime)):
            return val.replace(tzinfo=None)
        if isinstance(val, datetime.date):
            return pd.Timestamp(val)

        # Only one decimal point is valid for Excel serial numbers.
        s_val = str(val).strip()
        if s_val.replace('.', '', 1).isdigit():
            num = float(s_val)
            if 30000 < num < 60000:
                return pd.to_datetime(num, unit='D', origin='1899-12-30').round('min').replace(tzinfo=None)

        # Standard pandas parse with dot-to-hyphen cleanup
        clean_val = s_val.replace('.', '-').replace(' ', '')
        d = pd.to_datetime(clean_val, errors='coerce')
        if pd.notna(d):
            return d.replace(tzinfo=None)

        # Final raw parse attempt
        d = pd.to_datetime(s_val, errors='coerce')
        if pd.notna(d):
            return d.replace(tzinfo=None)
    except (ValueError, TypeError, OverflowError):
        pass
    return pd.NaT


def _matches_crew(row, worker, shift):
    for slot in range(1, 11):
        suffix = '' if slot == 1 else str(slot)
        name = str(row.get('User' + suffix, '')).strip()
        if name.lower() in ('', 'nan', '0.0', 'none'):
            continue
        if worker and worker not in MARKER_PATTERN.sub('', name.replace(' ', '').lower()).strip():
            continue
        if not shift or shift in str(row.get('WorkTime' + suffix, '')):
            return True
    return False


def parse_date_series(series):
    """Fast-path datetime64 series; fall back to robust_date_parse for mixed/object values."""
    if series.empty:
        return pd.to_datetime(series, errors='coerce')
    if pd.api.types.is_datetime64_any_dtype(series):
        if getattr(series.dt, 'tz', None) is not None:
            return series.dt.tz_localize(None)
        return series
    return series.apply(robust_date_parse)


def _crew_mask(frame, worker, shift):
    matched = pd.Series(False, index=frame.index)
    for slot in range(1, 11):
        suffix = '' if slot == 1 else str(slot)
        u_col = 'User' + suffix
        if u_col not in frame.columns:
            continue
        names = frame[u_col].fillna('').astype(str).str.strip()
        valid = ~names.str.lower().isin(('', 'nan', '0.0', 'none'))
        if not valid.any():
            continue
        if worker:
            cleaned = (
                names.str.replace(' ', '', regex=False)
                .str.lower()
                .str.replace(MARKER_PATTERN, '', regex=True)
                .str.strip()
            )
            valid = valid & cleaned.str.contains(worker, regex=False, na=False)
            if not valid.any():
                continue
        if shift:
            wt_col = 'WorkTime' + suffix
            if wt_col not in frame.columns:
                continue
            valid = valid & frame[wt_col].fillna('').astype(str).str.contains(shift, regex=False, na=False)
        matched |= valid
    return matched


def filter_history(records, query, start_date, end_date, display_name):
    filtered_df = records.copy()
    filtered_df.columns = [str(c).strip().replace(' ', '') for c in filtered_df.columns]
    order = ['Date', 'EntryTime'] if 'EntryTime' in filtered_df else ['Date']
    for key in order:
        filtered_df[key] = parse_date_series(filtered_df[key])
    filtered_df = filtered_df.sort_values(order, ascending=False, na_position='last')

    if start_date is not None:
        filtered_df = filtered_df[filtered_df['Date'] >= start_date]

    if end_date is not None:
        filtered_df = filtered_df[filtered_df['Date'] <= end_date]

    if query.site != '전체' and 'Site' in filtered_df.columns:
        # Use partial match for site to avoid missing records with minor spacing/naming differences
        filtered_df = filtered_df[filtered_df['Site'].astype(str).str.contains(query.site, case=False, na=False, regex=False)]

    if query.company != '전체' and '업체명' in filtered_df.columns:
        filtered_df = filtered_df[filtered_df['업체명'].astype(str).str.contains(query.company, case=False, na=False, regex=False)]

    if query.material != '전체' and 'MaterialID' in filtered_df.columns and not filtered_df.empty:
        names = filtered_df['MaterialID'].map(display_name).fillna('').astype(str)
        # Selecting a full catalog name must not include similarly named variants.
        if query.exact_material:
            filtered_df = filtered_df[names == query.material]
        else:
            filtered_df = filtered_df[names.str.contains(query.material, case=False, regex=False)]

    if query.equipment != '전체' and not filtered_df.empty:
        # Search both main and auxiliary equipment independently of worker filter.
        equipment_text = (
            filtered_df['장비명'].fillna('').astype(str)
            if '장비명' in filtered_df.columns
            else pd.Series('', index=filtered_df.index)
        )
        if '보조장비' in filtered_df.columns:
            equipment_text = equipment_text + '; ' + filtered_df['보조장비'].fillna('').astype(str)
        filtered_df = filtered_df[equipment_text.str.contains(query.equipment, na=False, case=False, regex=False)]

    if query.vehicle != '전체' and '차량번호' in filtered_df.columns:
        # Support partial match for vehicle number
        filtered_df = filtered_df[filtered_df['차량번호'].astype(str).str.contains(query.vehicle, na=False, case=False, regex=False)]
    elif query.power_history and query.vehicle not in ('', '전체'):
        filtered_df = filtered_df.iloc[:0]

    if query.method != '전체':
        for col_cand in ['검사방법', 'InspectionMethod', 'Method']:
            if col_cand in filtered_df.columns:
                filtered_df = filtered_df[filtered_df[col_cand].astype(str).str.strip().str.upper() == query.method.upper()]
                break
    if query.search and not filtered_df.empty:
        columns = POWER_COLUMNS + SEARCH_COLUMNS if query.power_history else SEARCH_COLUMNS
        filtered_df = search_rows(filtered_df, query.search, columns, display_name)

    if not filtered_df.empty and (query.worker != '전체' or query.shift != '전체'):
        worker = query.worker.replace(' ', '').lower() if query.worker != '전체' else ''
        shift = f'({query.shift})' if query.shift != '전체' else ''
        filtered_df = filtered_df[_crew_mask(filtered_df, worker, shift)]
    return filtered_df
