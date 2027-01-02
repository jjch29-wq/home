"""Keep local edits separate from externally changed Sinincheon workbooks."""
from datetime import datetime
from pathlib import Path
from tempfile import NamedTemporaryFile
import os
import time

import pandas as pd

from .workbook_state import version
from .recovery_history import record

TABLES = {
    'materials_df': ('Materials', '자재'), 'transactions_df': ('Transactions', '입출고'),
    'daily_usage_df': ('DailyUsage', '일일기록'), 'monthly_usage_df': ('MonthlyUsage', '월별 사용'),
    'budget_df': ('Budget', '예산'), 'settings_df': ('Settings', '설정'),
}


def enabled(app):
    return (getattr(getattr(app, 'site_profile', None), 'profile_id', '') == 'sinincheon'
            and getattr(app, '_separate_operations_db', False)
            and hasattr(app, '_loaded_tables'))


def remember(app):
    app._loaded_tables = {name: value.copy(deep=True) for name in TABLES
                          if isinstance(value := getattr(app, name, None), pd.DataFrame)}
    app._refresh_notice = ''
    app._data_dirty = False
    getattr(app, '_history_tab_cache', {}).clear()


def changed_tables(app):
    for name in TABLES:
        before = app._loaded_tables.get(name)
        current = getattr(app, name, None)
        if before is None and current is None:
            continue
        if before is None or current is None or not before.equals(current):
            yield name


def has_edits(app):
    return bool(getattr(app, '_data_dirty', False) or next(changed_tables(app), None))


def pending_batch_count(app):
    plans = getattr(getattr(app, 'inspection_batch', None), 'plans', None)
    return len(plans) if isinstance(plans, (list, tuple)) else 0


def confirm_close(app):
    """Protect unsaved table edits and staged work items before closing or switching profiles."""
    from tkinter import messagebox

    parent = getattr(app, 'root', None)
    recovery = getattr(app, 'daily_recovery', None)
    has_draft_recovery = bool(recovery and getattr(recovery, 'ready', False))

    if enabled(app):
        changed = [TABLES[key][1] for key in changed_tables(app)]
        if has_edits(app):
            label = ', '.join(changed) if changed else '작업 자료'
            answer = messagebox.askyesnocancel(
                '미저장 자료 확인',
                f'저장하지 않은 변경사항({label})이 있습니다.\n\n'
                '• 예: 저장 후 종료\n'
                '• 아니오: 저장하지 않고 종료\n'
                '• 취소: 종료 취소',
                parent=parent,
                default='cancel',
            )
            if answer is None:
                return False
            if answer is True:
                save_fn = getattr(app, 'save_data', None)
                if callable(save_fn) and not save_fn():
                    return False
        pending = pending_batch_count(app)
        if pending and not has_draft_recovery:
            if not messagebox.askyesno(
                '등록 대기 작업 확인',
                f'등록할 작업 목록에 아직 저장하지 않은 작업 {pending}건이 있습니다.\n'
                '저장하지 않고 종료할까요?',
                parent=parent,
                default='no',
            ):
                return False
        return True

    if getattr(app, '_data_dirty', False):
        answer = messagebox.askyesnocancel(
            '미저장 자료 확인',
            '저장하지 않은 변경사항이 있습니다.\n\n'
            '• 예: 저장 후 종료\n'
            '• 아니오: 저장하지 않고 종료\n'
            '• 취소: 종료 취소',
            parent=parent,
            default='cancel',
        )
        if answer is None:
            return False
        if answer is True:
            save_fn = getattr(app, 'save_data', None)
            if callable(save_fn) and not save_fn():
                return False
    return True


def refresh_views_after_reload(app):
    """Safely refresh visible UI tables and filters after reloading external workbook updates."""
    for method in (
        'refresh_inquiry_filters',
        'update_daily_usage_view',
        'update_stock_view',
        'update_recent_entries_view',
    ):
        fn = getattr(app, method, None)
        if not callable(fn):
            continue
        if method == 'update_daily_usage_view' and not hasattr(app, 'daily_usage_tree'):
            continue
        if method == 'update_stock_view' and not hasattr(app, 'stock_tree'):
            continue
        if method == 'update_recent_entries_view' and not hasattr(app, 'tv_recent'):
            continue
        try:
            fn()
        except Exception:
            pass


def check_external_on_focus(app, min_interval=3.0, now=None):
    """Check for external workbook changes when the window regains focus (throttled)."""
    if not enabled(app) or not getattr(app, 'is_ready', False):
        return False
    if getattr(app, '_inventory_load_failed', False):
        return False
    current_time = time.monotonic() if now is None else now
    last_check = getattr(app, '_last_external_focus_check', None)
    if last_check is not None and (current_time - last_check) < min_interval:
        return False
    app._last_external_focus_check = current_time
    reloaded = refresh_external(app)
    if reloaded:
        refresh_views_after_reload(app)
    return reloaded


def install_focus_watch(app, min_interval=3.0):
    """Bind a throttled root <FocusIn> handler to detect external workbook edits."""
    root = getattr(app, 'root', None)
    if root is None:
        return None

    def _on_focus(event):
        if getattr(event, 'widget', None) is root:
            check_external_on_focus(app, min_interval=min_interval)

    return root.bind('<FocusIn>', _on_focus, add='+')


def compare_rows(app, limit=20):
    """Compare by index, since history edits and deletions retain original row IDs."""
    details = []
    for name in changed_tables(app):
        old, new = app._loaded_tables.get(name), getattr(app, name, None)
        title = TABLES[name][1]
        if old is None or new is None or not old.index.is_unique or not new.index.is_unique:
            details.append((title, '구조 변경', '', '', ''))
            continue
        for frame, other, action in [(new, old, '추가'), (old, new, '삭제')]:
            count = len(frame.index.difference(other.index))
            if count:
                details.append((title, action, f'{count}행', '', ''))
        if not old.columns.equals(new.columns):
            details.append((title, '열 변경', '', '', ''))
        common = old.index.intersection(new.index)
        cols = old.columns.intersection(new.columns)
        if not len(common) or not old.columns.is_unique or not new.columns.is_unique:
            continue
        left, right = old.loc[common, cols], new.loc[common, cols]
        different = ~(left.eq(right).fillna(False) | (left.isna() & right.isna()))
        for idx in different.index[different.any(axis=1)]:
            for col in cols[different.loc[idx]]:
                pos = new.index.get_loc(idx) + 2
                details.append((title, f'{pos}행', col, str(left.at[idx, col])[:100],
                                str(right.at[idx, col])[:100]))
                if len(details) >= limit:
                    return details[:limit]
    return details[:limit]


def external_changes(app):
    changes = []
    for label, (path, expected) in (('공용 재고', app._inventory_version),
                                    ('신인천 업무', app._operations_version)):
        current = version(path)
        if expected != current:
            if current is None:
                raise FileNotFoundError(f'{label} 파일이 없습니다. 연결 상태를 확인하세요.')
            changes.append(label)
    return changes


def _notice(app, message):
    if message != getattr(app, '_refresh_notice', ''):
        app._refresh_notice = message
        if message:
            record(app, '자동 갱신 보류', stage=message)
        refresh = getattr(app, 'refresh_operating_data_status', None)
        if refresh:
            refresh()


def reload_checked(app):
    # The loader initializes empty tables on failure. Keep the previous editor intact.
    keys = (*TABLES, '_loaded_tables', '_inventory_version', '_operations_version',
            '_shared_inv_snapshot', '_sinincheon_issues', '_data_dirty', '_operations_db_path',
            '_last_loaded_db_mtime', '_separate_operations_db')
    previous = {key: getattr(app, key) for key in keys if hasattr(app, key)}
    try:
        app.load_data()
        if getattr(app, '_inventory_load_failed', False) or external_changes(app):
            raise RuntimeError('갱신 중 파일 상태가 변경되었거나 읽기에 실패했습니다.')
    except Exception:
        vars(app).update(previous)
        app._inventory_load_failed = True
        _notice(app, '다시 읽기 실패 · 기존 자료 유지')
        raise


def refresh_external(app):
    """Return True only after loading a new, verified snapshot."""
    if not enabled(app) or getattr(app, '_inventory_load_failed', False):
        return False
    try:
        changes = external_changes(app)
        if not changes:
            _notice(app, '')
            return False
        if has_edits(app):
            _notice(app, '·'.join(changes) + ' 변경 · 미저장 자료 보호 중')
            return False
        reload_checked(app)
        return True
    except (OSError, RuntimeError) as error:
        _notice(app, f'파일 확인 실패 · 기존 자료 유지 ({type(error).__name__})')
        return False


def backup_edits(app):
    """Write a separate review workbook; do not touch either live workbook."""
    folder = Path(app._operations_db_path).parent / 'backups' / 'pending_edits'
    folder.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=folder, suffix='.xlsx', prefix='.review-', delete=False) as stream:
        temp = Path(stream.name)
    try:
        with pd.ExcelWriter(temp, engine='openpyxl') as writer:
            for name, (sheet, _) in TABLES.items():
                getattr(app, name).to_excel(writer, sheet_name=sheet, index=False)
                # Preserve literal text, including text beginning with an equals sign.
                for row in writer.sheets[sheet].iter_rows():
                    for cell in row:
                        if cell.data_type == 'f':
                            cell.data_type = 's'
        with pd.ExcelFile(temp, engine='openpyxl') as book:
            for name, (sheet, _) in TABLES.items():
                if book.book[sheet].max_row != len(getattr(app, name)) + 1:
                    raise ValueError(f'{sheet} 사본의 행 수가 일치하지 않습니다.')
        target = folder / f"수정본_{datetime.now():%Y%m%d_%H%M%S_%f}_{temp.stem[-8:]}.xlsx"
        os.replace(temp, target)
        record(app, '미저장 수정본 보관 완료')
        return target
    finally:
        temp.unlink(missing_ok=True)
