"""Compare daily jobs before inserting or replacing a saved inspection."""
import tkinter as tk
from tkinter import ttk

import pandas as pd


def remember_source(app, index):
    app._daily_edit_source = (index, app.daily_usage_df.loc[index].copy(deep=True))


def _value(value):
    return '' if pd.isna(value) else str(value).strip()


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


def choose_job(root, records, candidates, action, *, repeated=()):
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

    table('현재 입력 내용', records, min(3, len(records)))
    if action == 'add':
        label = '중복 후보가 있습니다. 추가하면 기존 기록을 유지하고 입력 내용을 별도로 저장합니다.'
        if repeated:
            label = f'목록 중 중복 의심 행 {len(repeated)}건 · 추가 시 목록 전체를 별도로 저장합니다.'
    else:
        label = f'기존 기록 {len(candidates)}건 · 수정할 행을 선택하세요.'
    existing = table(label, candidates or repeated, min(6, len(candidates or repeated)))
    ttk.Label(win, text='수정 시 선택한 작업과 함께 저장된 분할 행도 교체됩니다. 새 작업 추가 시 기존 기록은 유지됩니다.').pack(anchor='w', padx=12, pady=6)
    buttons = ttk.Frame(win)
    buttons.pack(fill='x', padx=12, pady=10)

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
        change = ttk.Button(buttons, text='기존 기록 수정', state='disabled', command=lambda: finish('edit'))
        change.pack(side='left')
        existing.bind('<<TreeviewSelect>>', lambda e: change.configure(state='normal' if existing.selection() else 'disabled'))
    if action != 'edit':
        ttk.Button(buttons, text='새 작업 추가', command=lambda: finish('add')).pack(side='left', padx=8)
    ttk.Button(buttons, text='취소', command=win.destroy).pack(side='right')
    win.bind('<Escape>', lambda e: win.destroy())
    win.geometry(f'{min(1160, win.winfo_screenwidth()-60)}x{min(510, win.winfo_screenheight()-100)}')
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
        choice = choose_job(app.root, records, snapshots, action)
        if choice is None:
            return 0
        mode, pos = choice
        if mode == 'edit':
            replace, snapshot = indices[pos], snapshots[pos]
            if replace not in app.daily_usage_df.index or not app.daily_usage_df.loc[replace].equals(snapshot):
                raise ValueError('비교 중 원본이 변경되었습니다. 다시 조회해주세요.')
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

            # Drop the replaced row and any sibling rows sharing the exact same EntryTime group
            replace_targets = [replace]
            if not kind and not orig_client_id and _value(orig_entry_time) and 'EntryTime' in app.daily_usage_df:
                matched_same_entry = app.daily_usage_df[
                    (app.daily_usage_df.get('Date') == snapshot.get('Date')) &
                    (app.daily_usage_df['EntryTime'] == orig_entry_time)
                    & (app.daily_usage_df['Site'] == snapshot['Site'])
                    & (app.daily_usage_df['ClientRequestID'].map(_value) == orig_client_id
                       if 'ClientRequestID' in app.daily_usage_df else True)
                ].index.tolist()
                if replace in matched_same_entry:
                    replace_targets = matched_same_entry

            app.daily_usage_df = app.daily_usage_df.drop(replace_targets)
        count = app._commit_usage_plan(plan, auto_save=False)
        if not count or not app.save_data(require_primary=True):
            raise RuntimeError('원본 파일에 저장하지 못했습니다. 입력 내용은 유지됩니다.')
        app._daily_edit_source = None
        return count
    except Exception:
        for name, frame in frames.items(): setattr(app, name, frame)
        for name, values in lists.items(): getattr(app, name)[:] = values
        raise
