"""Shared note contents for inquiry indicators and detail windows."""
import pandas as pd


def clean_text(value):
    return '' if pd.isna(value) else str(value).strip()


def memo_key(entry):
    date = pd.to_datetime(entry.get('Date', ''), errors='coerce')
    return (date.strftime('%Y-%m-%d') if not pd.isna(date) else '',
            clean_text(entry.get('Site', '')))


def daily_memo_lookup(frame):
    if frame is None or frame.empty or 'DailyMemo' not in frame.columns or 'Date' not in frame.columns:
        return {}
    memos = frame['DailyMemo'].fillna('').astype(str).str.strip()
    non_empty = memos != ''
    if not non_empty.any():
        return {}
    sub_dates = pd.to_datetime(frame.loc[non_empty, 'Date'], errors='coerce', format='mixed')
    date_strs = sub_dates.dt.strftime('%Y-%m-%d').fillna('')
    if 'Site' in frame.columns:
        sites = frame.loc[non_empty, 'Site'].fillna('').astype(str).str.strip()
    else:
        sites = [''] * int(non_empty.sum())
    result = {}
    for d_str, site, memo in zip(date_strs, sites, memos.loc[non_empty]):
        if not d_str:
            continue
        notes = result.setdefault((d_str, site), [])
        if memo not in notes:
            notes.append(memo)
    return {key: '\n\n'.join(notes) for key, notes in result.items()}


def record_notes(entry, lookup):
    return clean_text(entry.get('Note', '')), lookup.get(memo_key(entry), '')
