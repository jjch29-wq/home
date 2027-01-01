"""Shared note contents for inquiry indicators and detail windows."""
import pandas as pd


def clean_text(value):
    return '' if pd.isna(value) else str(value).strip()


def _day(value):
    stamp = value if isinstance(value, pd.Timestamp) else pd.to_datetime(value, errors='coerce')
    return stamp.strftime('%Y-%m-%d') if not pd.isna(stamp) else ''


def memo_key(entry):
    return _day(entry.get('Date', '')), clean_text(entry.get('Site', ''))


def daily_memo_lookup(frame):
    if 'DailyMemo' not in frame or 'Date' not in frame:
        return {}
    result = {}
    days = {}
    sites = frame['Site'] if 'Site' in frame else [''] * len(frame)
    for value, site, raw in zip(frame['Date'], sites, frame['DailyMemo']):
        memo = clean_text(raw)
        if not memo:
            continue
        # Equal timestamps in different time zones can have different local days.
        if isinstance(value, str):
            if value not in days:
                days[value] = _day(value)
            day = days[value]
        else:
            day = _day(value)
        if day:
            result.setdefault((day, clean_text(site)), {})[memo] = None
    return {key: '\n\n'.join(notes) for key, notes in result.items()}


def record_notes(entry, lookup):
    return clean_text(entry.get('Note', '')), lookup.get(memo_key(entry), '') if lookup else ''
