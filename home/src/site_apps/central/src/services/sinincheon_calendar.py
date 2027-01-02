"""Monthly counts of daily record rows, independent of invoice and profit rules."""
import calendar
from collections import Counter
from dataclasses import dataclass, field
from datetime import date

import pandas as pd

from .daily_history_query import parse_date_series


def shift_month(day, offset):
    year, month = divmod(day.year * 12 + day.month - 1 + offset, 12)
    return date(year, month + 1, 1)


def month_range(day):
    return day.replace(day=1), day.replace(day=calendar.monthrange(day.year, day.month)[1])


@dataclass
class Totals:
    records: int = 0
    sites: set = field(default_factory=set)
    methods: Counter = field(default_factory=Counter)
    blank_reports: int = 0

    def add(self, site, method, report):
        self.records += 1
        if site:
            self.sites.add(site)
        self.methods[method.upper() or '방법 미입력'] += 1
        if not report:
            self.blank_reports += 1


@dataclass
class Month:
    totals: Totals = field(default_factory=Totals)
    days: dict = field(default_factory=dict)
    invalid_dates: int = 0


def _text(value):
    if pd.isna(value):
        return ''
    text = str(value).strip()
    return '' if text.casefold() in ('nan', 'none', '<na>') else text


def summarize(frame, month):
    result = Month()
    if frame.empty:
        return result
    start, end = month_range(month)
    columns = {str(key).strip().replace(' ', ''): key for key in frame.columns}
    if 'Date' not in columns:
        raise ValueError('일일기록에 날짜 열이 없습니다.')
    method_col = next((key for key in ('검사방법', 'InspectionMethod', 'Method') if key in columns), '검사방법')
    parsed_dates = parse_date_series(frame[columns['Date']])
    invalid_mask = parsed_dates.isna()
    result.invalid_dates = int(invalid_mask.sum())
    if result.invalid_dates == len(frame):
        return result
    start_ts = pd.Timestamp(start)
    end_ts = pd.Timestamp(end) + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
    in_month = (~invalid_mask) & (parsed_dates >= start_ts) & (parsed_dates <= end_ts)
    if not in_month.any():
        return result
    subset = frame.loc[in_month]
    days = parsed_dates.loc[in_month].dt.date
    sites = subset[columns['Site']] if 'Site' in columns else [''] * len(subset)
    methods = subset[columns[method_col]] if method_col in columns else [''] * len(subset)
    reports = subset[columns['성적서번호']] if '성적서번호' in columns else [''] * len(subset)
    for day, site, method, report in zip(days, sites, methods, reports):
        values = (_text(site), _text(method), _text(report))
        result.totals.add(*values)
        result.days.setdefault(day, Totals()).add(*values)
    return result
