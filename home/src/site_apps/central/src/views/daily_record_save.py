"""Compare daily jobs before inserting or replacing a saved inspection."""
import tkinter as tk
from tkinter import ttk

import pandas as pd


def remember_source(app, index):
    record = app.daily_usage_df.loc[index].copy(deep=True)
    app._daily_edit_source = (index, record)
    header = getattr(app, 'daily_edit_header', None)
    if header is not None:
        parts = ['수정 중', _value(record.get('Date'))[:10], _value(record.get('Site')),
                 _value(record.get('검사방법')), _value(record.get('EntryTime'))]
        header.configure(text='  ·  '.join(filter(None, parts)))


def clear_source(app):
    app._daily_edit_source = None
    header = getattr(app, 'daily_edit_header', None)
    if header is not None:
        header.configure(text='공통 정보')


def _value(value):
    return '' if pd.isna(value) else str(value).strip()


def job_rows(frame, record):
    """Match one saved job. Legacy rows without IDs only match other untagged rows."""
    keys = ('Date', 'Site', 'EntryTime')
    if frame is None or frame.empty or any(
            key not in frame or not _value(record.get(key)) for key in keys):
        return pd.DataFrame()
    rows = frame.loc[(frame['Date'] == record['Date'])
                     & (frame['Site'] == record['Site'])
                     & (frame['EntryTime'] == record['EntryTime'])]
    # Typed inspections are edited individually, even at identical timestamps.
    if _value(record.get('검사구분')):
        return rows.iloc[:0]
    if '검사구분' in rows:
        rows = rows.loc[rows['검사구분'].map(_value) == '']
    request_id = _value(record.get('ClientRequestID'))
    if 'ClientRequestID' not in rows:
        return rows.iloc[:0] if request_id else rows
    return rows.loc[rows['ClientRequestID'].map(_value) == request_id]


def _number(value):
    raw = _value(value).replace(',', '').replace('원', '')
    try:
        return float(raw or 0)
    except ValueError:
        return raw


def matching_records(frame, records):
    if frame.empty:
        return []
    dates = pd.to_datetime(frame['Date'], errors='coerce', format='mixed').dt.date
    found = pd.Series(False, index=frame.index)
    for record in records:
        mask = dates == pd.Timestamp(record['Date']).date()
        for key in ('Site', '검사방법', '관경(Inch)', 'Usage'):
            if key in frame:
                normalize = _number if key == 'Usage' else _value
                mask &= frame[key].map(normalize) == normalize(record.get(key))
        found |= mask
    return list(frame.index[found])


def comparison_values(record):
    amounts = [_number(record.get('OT' if n == 1 else f'OT{n}')) for n in range(1, 11)]
    ot = sum(v for v in amounts if isinstance(v, float))
    usage = _number(record.get('Usage'))
    return (str(record.get('Date', ''))[:10], _value(record.get('Site')),
            _value(record.get('검사방법')), _value(record.get('관경(Inch)')),
            _value(record.get('장비명')) or '미입력',
            f'{usage:g}' if isinstance(usage, float) else usage,
            f'{ot:,.0f}', _value(record.get('EntryTime')) or '미기록',
            _value(record.get('User')), _value(record.get('회사코드')))


_OT_FIELDS = {'OT', *(f'OT{i}' for i in range(2, 11))}


def _job_totals(rows):
    totals = {}
    for row in rows:
        for key, raw in row.items():
            if key in ('Usage', '검사량', 'FilmCount'):
                label = {'Usage': '수량', '검사량': '검사량', 'FilmCount': '필름 매수'}[key]
            elif str(key).startswith('NDT_'):
                company = _value(row.get('회사코드')) or '업체 미지정'
                label = f'{company} · {key[4:]}'
            elif key in _OT_FIELDS:
                label = 'OT 합계(원)'
            else:
                continue
            amount = _number(raw)
            if isinstance(amount, float):
                totals[label] = round(totals.get(label, 0) + amount, 10)
    return totals


def comparison_details(previous, current):
    """Compare all rows replaced by one edit, including secondary companies."""
    before, after = _job_totals(previous), _job_totals(current)
    def values(rows, key):
        items = [_value(r.get(key)) for r in rows]
        return ', '.join(dict.fromkeys(v[:10] if key == 'Date' else v for v in items if v)) or '—'

    for key in ('Site', '검사방법', '관경(Inch)', '장비명', 'User', 'Unit', 'Date', '회사코드'):
        old, new = values(previous, key), values(current, key)
        if old != new:
            yield ({'Site': '현장', 'User': '작업자', 'Unit': '단위', 'Date': '날짜'}.get(key, key), old, new, '변경')
    for key in dict.fromkeys(['수량', *before, *after]):
        old, new = before.get(key, 0), after.get(key, 0)
        if old or new or key == '수량':
            diff = round(new - old, 10)
            delta = f'{diff:+,.12g}' if diff else '동일'
            if key in ('수량', '검사량') and values(previous, 'Unit') != values(current, 'Unit'):
                delta = '단위 변경'
            yield (key, f'{old:,.12g}', f'{new:,.12g}', delta)


def choose_job(root, records, candidates, action, *, repeated=(), groups=None):
    """Return the explicit action and row label. Closing the dialog cancels."""
    win = tk.Toplevel(root)
    win.withdraw()
    win.title('작업 비교 및 저장')
    win.transient(root)
    result = None
    headings = ('날짜', '현장', '검사방법', '관경', '장비명', '수량', 'OT 합계(원)', '입력 시각', '작업자', '회사코드')
    widths = (98, 90, 80, 72, 165, 82, 104, 192, 120, 95)

    def table(label, rows, height):
        ttk.Label(win, text=label).pack(anchor='w', padx=12, pady=(10, 4))
        box = ttk.Frame(win)
        box.pack(fill='both', expand=True, padx=12)
        tree = ttk.Treeview(box, columns=headings, show='headings', height=height, selectmode='browse')
        for name, width in zip(headings, widths):
            tree.heading(name, text=name)
            tree.column(name, width=width, minwidth=width, anchor='center')
        for row in rows:
            tree.insert('', 'end', values=comparison_values(row))
        for orient, side, fill in [('vertical', 'right', 'y'), ('horizontal', 'bottom', 'x')]:
            bar = ttk.Scrollbar(box, orient=orient, command=tree.yview if side == 'right' else tree.xview)
            tree.configure(**{'yscrollcommand' if side == 'right' else 'xscrollcommand': bar.set})
            bar.pack(side=side, fill=fill)
        tree.pack(fill='both', expand=True)
        return tree

    buttons = ttk.Frame(win)
    buttons.pack(side='bottom', fill='x', padx=12, pady=10)
    table('현재 입력 내용', records, min(3, len(records)))
    if action == 'add':
        label = '중복 후보가 있습니다. 추가하면 기존 기록을 유지하고 입력 내용을 별도로 저장합니다.'
        if repeated:
            label = f'목록 중 중복 의심 행 {len(repeated)}건 · 추가 시 목록 전체를 별도로 저장합니다.'
    else:
        label = f'기존 기록 {len(candidates)}건 · 수정할 행을 선택하세요.'
    existing = table(label, candidates or repeated, min(6, len(candidates or repeated)))

    def finish(mode):
        nonlocal result
        if mode == 'edit':
            if not existing.selection():
                return
            result = (mode, existing.index(existing.selection()[0]))
        else:
            result = (mode, None)
        win.destroy()

    if action != 'add':
        caption = ttk.Label(win, text='기존 기록을 선택하면 함께 교체되는 행의 수량과 업체별 소모품을 비교할 수 있습니다.')
        caption.pack(anchor='w', padx=12, pady=5)
        panel = ttk.Frame(win)
        panel.pack(fill='both', expand=True, padx=12)
        columns = ('항목 / 업체별 소모품', '기존', '입력', '변경 내용')
        details = ttk.Treeview(panel, columns=columns, show='headings', height=5, selectmode='none')
        for name, width in zip(columns, (240, 175, 175, 110)):
            details.heading(name, text=name)
            details.column(name, width=width, anchor='w' if name == columns[0] else 'center')
        details.tag_configure('changed', background='#FFF0D6', foreground='#793B00')
        scroll = ttk.Scrollbar(panel, command=details.yview)
        scroll.pack(side='right', fill='y')
        details.configure(yscrollcommand=scroll.set)
        details.pack(fill='both', expand=True)

        def refresh(event):
            selected = existing.selection()
            change.configure(state='normal' if selected else 'disabled')
            details.delete(*details.get_children())
            if not selected:
                return
            pos = existing.index(selected[0])
            previous = groups[pos].to_dict('records') if groups else [candidates[pos]]
            caption.configure(text=f'기존 {len(previous)}행 → 입력 {len(records)}행  ·  강조된 항목이 변경됩니다. 취소하면 원본과 입력값이 유지됩니다.')
            for row in comparison_details(previous, records):
                details.insert('', 'end', values=row, tags=() if row[-1] == '동일' else ('changed',))
            details.yview_moveto(0)

        change = ttk.Button(buttons, text='기존 기록 수정', state='disabled', command=lambda: finish('edit'))
        change.pack(side='left')
        existing.bind('<<TreeviewSelect>>', refresh)
    if action != 'edit':
        ttk.Button(buttons, text='새 작업 추가', command=lambda: finish('add')).pack(side='left', padx=8)
    ttk.Button(buttons, text='취소', command=win.destroy).pack(side='right')
    win.bind('<Escape>', lambda e: win.destroy())
    height = 510 if action == 'add' else 690
    win.geometry(f'{min(1160, win.winfo_screenwidth()-60)}x{min(height, win.winfo_screenheight()-100)}')
    win.deiconify()
    win.grab_set()
    win.wait_window()
    return result


def save_prepared(app, plan, action='review'):
    if action not in ('review', 'edit', 'add'):
        raise ValueError('저장 방식을 확인하세요.')
    records = plan.get('records_to_save', [])
    if not records:
        return 0
    source = getattr(app, '_daily_edit_source', None)
    frame = app.daily_usage_df
    indices = matching_records(frame, records)
    if source is not None:
        index, snapshot = source
        if index not in frame.index or not frame.loc[index].equals(snapshot):
            raise ValueError('원본 기록이 변경되었습니다. 최근 기록에서 다시 불러와주세요.')
        indices = [index] + [i for i in indices if i != index]
    if not indices and action == 'edit':
        raise ValueError('수정할 기록을 최근 기록에서 더블클릭해 불러와주세요.')
    replace = None
    if indices:
        snapshots = [frame.loc[i].copy(deep=True) for i in indices]
        def replacement(frame, index, record):
            group = job_rows(frame, record)
            return group if index in group.index else frame.loc[[index]]

        groups = [replacement(frame, i, row).copy() for i, row in zip(indices, snapshots)] if action != 'add' else None
        choice = choose_job(app.root, records, snapshots, action, groups=groups)
        if choice is None:
            return 0
        mode, pos = choice
        if mode == 'edit':
            replace, snapshot = indices[pos], snapshots[pos]
            if replace not in app.daily_usage_df.index or not app.daily_usage_df.loc[replace].equals(snapshot):
                raise ValueError('비교 중 원본이 변경되었습니다. 다시 조회해주세요.')
            selected_rows = groups[pos]
            if not replacement(app.daily_usage_df, replace, snapshot).equals(selected_rows):
                raise ValueError('비교 중 함께 저장된 기록이 변경되었습니다. 다시 조회해주세요.')
        elif mode != 'add':
            return 0
    names = ('daily_usage_df', 'transactions_df', 'materials_df', 'monthly_usage_df')
    frames = {name:getattr(app, name).copy(deep=True) for name in names}
    lists = {name:list(getattr(app, name)) for name in ('sites', 'users', 'vehicles', 'daily_units', 'equipments')}
    try:
        if replace is not None:
            # Preserve original cloud EntryTime and ClientRequestID so cloud background sync does not duplicate it
            orig_entry_time = snapshot.get('EntryTime')
            orig_client_id = _value(snapshot.get('ClientRequestID'))
            kind = _value(snapshot.get('검사구분'))
            if kind in ('ORI', 'REP') and any(_value(r.get('검사구분')) != kind for r in records):
                raise ValueError('본검사와 재검사는 각각 해당 기록을 선택해 수정하세요.')
            for pos, rec in enumerate(records):
                if _value(orig_entry_time):
                    rec['EntryTime'] = orig_entry_time
                if orig_client_id and pos == 0:
                    rec['ClientRequestID'] = orig_client_id
                    from ..sync_google_sheet import mark_pc_edit
                    mark_pc_edit(snapshot, rec)
                elif pos:
                    rec.pop('ClientRequestID', None)

            app.daily_usage_df = app.daily_usage_df.drop(selected_rows.index)
        count = app._commit_usage_plan(plan, auto_save=False)
        if not count or not app.save_data(require_primary=True):
            raise RuntimeError('원본 파일에 저장하지 못했습니다. 입력 내용은 유지됩니다.')
    except Exception:
        for name, frame in frames.items(): setattr(app, name, frame)
        for name, values in lists.items(): getattr(app, name)[:] = values
        raise
    clear_source(app)
    return count
