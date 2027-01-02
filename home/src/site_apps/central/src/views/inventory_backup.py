"""Preview and confirm a workbook replacement before editing or synchronization."""
from hashlib import sha256
import os
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import tkinter as tk

from site_apps.central.src.services import inventory_backup as store
from ..services import recovery_history as history
from site_apps.central.src.views.daily_recovery import recovery_path


def request_file(target):
    key = sha256(os.path.normcase(os.path.abspath(target)).encode()).hexdigest()[:20]
    return recovery_path().with_name(f'restore-{key}.txt')


def recovery_pending(app):
    ops = history.operations(app)
    return ops is not None and store.read_current(ops.with_name('.sinincheon_pending.json')) is not None


def add_backup_menu(parent, app):
    button = ttk.Menubutton(parent, text='자료 백업')
    menu = tk.Menu(button, tearoff=False)
    button.configure(menu=menu)

    def backup():
        try:
            raw = Path(app.db_path).read_bytes()
            store.inspect_workbook(raw)
            path = store.snapshot(app.db_path, raw)
            messagebox.showinfo('자료 백업', f'저장된 엑셀 파일의 백업을 확인했습니다.\n{path}\n'
                                '미저장 입력과 작업·감독일보는 포함되지 않습니다.', parent=app.root)
            app._inventory_backup_failed = False
            app.refresh_operating_data_status()
        except Exception as exc:
            history.record(app, '수동 백업 실패', exc)
            messagebox.showerror('자료 백업 실패', str(exc), parent=app.root)

    def choose():
        try:
            if recovery_pending(app):
                raise RuntimeError('미완료 저장이 있습니다. 먼저 앱을 다시 열어 자동 복구를 확인하세요.')
            path = select_backup(app.root, app.db_path)
            if path is None:
                return
            _, counts = store.preview(app.db_path, path)
            if not messagebox.askyesno('복원 예약', summary(path, counts) +
                    '\n\n다음 실행 시 복원 확인 창을 열까요? 지금은 원본을 변경하지 않습니다.',
                    parent=app.root, default='no'):
                return
            marker = request_file(app.db_path)
            marker.parent.mkdir(parents=True, exist_ok=True)
            store._publish(marker, path.name.encode('utf-8'))
            history.record(app, '재고 복원 예약')
            messagebox.showinfo('복원 예약', '작업을 마친 뒤 앱을 다시 열어 복원을 확인하세요.', parent=app.root)
        except Exception as exc:
            history.record(app, '재고 복원 예약 실패', exc)
            messagebox.showerror('복원 예약 실패', str(exc), parent=app.root)

    def check_backup(target, operations=False):
        try:
            path = select_backup(app.root, target)
            if path is None:
                return
            _, counts = store.preview(target, path, operations=operations)
            history.record(app, '백업 검사 통과', stage='업무' if operations else '재고')
            messagebox.showinfo('백업 무결성 검사',
                f'{path.name}\n파일 해시와 엑셀 구조 검사를 통과했습니다.\n\n{summary(path, counts)}'
                '\n\n원본 변경이나 복원 예약은 하지 않았습니다.', parent=app.root)
        except Exception as exc:
            history.record(app, '백업 검사 실패', exc, '업무' if operations else '재고')
            messagebox.showerror('백업 검사 실패', f'이 백업을 확인할 수 없습니다.\n{exc}', parent=app.root)

    menu.add_command(label='저장된 엑셀 지금 백업', command=backup)
    menu.add_command(label='재고 백업 검사', command=lambda: check_backup(app.db_path))
    if getattr(getattr(app, 'site_profile', None), 'profile_id', '') == 'sinincheon':
        def check_operations():
            target = getattr(app, '_operations_db_path', None)
            if not target or not getattr(app, '_separate_operations_db', False):
                messagebox.showerror('백업 검사 실패', '신인천 업무 파일 경로를 확인할 수 없습니다.', parent=app.root)
                return
            check_backup(target, operations=True)
        menu.add_command(label='신인천 업무 백업 검사', command=check_operations)
        def center():
            from .recovery_center import open_center
            existing = getattr(app, '_recovery_center', None)
            if existing is not None and existing.winfo_exists():
                existing.deiconify()
                existing.lift()
                existing.event_generate('<<RefreshRecovery>>')
                return
            open_center(app, lambda: request_file(app.db_path),
                        lambda: check_backup(app.db_path), check_operations, choose)
        menu.add_command(label='관리자 복구 센터', command=center)
    menu.add_command(label='백업 선택 · 다음 실행 시 복원', command=choose)
    button.pack(side='right', padx=4)
    if getattr(getattr(app, 'site_profile', None), 'profile_id', '') == 'sinincheon':
        return center


def select_backup(root, target):
    if not store.versions(target, include_rescue=True):
        messagebox.showinfo('자료 복원', '아직 자동 백업이 없습니다.', parent=root)
        return None
    name = filedialog.askopenfilename(parent=root, title='백업 선택 · before_restore는 복원 직전 파일',
                                      initialdir=str(store.directory(target)),
                                      filetypes=[('Excel', '*.xlsx')])
    return Path(name) if name else None


def summary(path, counts):
    stamp = path.name.removeprefix('before_restore_')
    lines = [f'백업 시각  {stamp[:4]}-{stamp[4:6]}-{stamp[6:8]}  {stamp[9:11]}:{stamp[11:13]}:{stamp[13:15]}']
    for key, title in store.SHEETS.items():
        lines.append(f'{title}   {counts[key]:,}건' if key in counts else f'{title}   시트 없음')
    return '\n'.join(lines)


def startup_restore(root, target, *, load_failed=False, app=None):
    target = Path(target)
    marker = request_file(target)
    try:
        if recovery_pending(app):
            if marker.is_file():
                messagebox.showinfo('재고 복원 보류', '미완료 저장을 먼저 확인합니다. 재고 복원 예약은 유지됩니다.', parent=root)
            return False
        if marker.is_file():
            name = marker.read_text(encoding='utf-8')
            marker.unlink()
            path = store.directory(target) / name
        elif (load_failed or not target.exists()) and store.versions(target, include_rescue=True):
            if not messagebox.askyesno('자료 복원', '재고 파일을 읽을 수 없거나 파일이 없습니다.\n'
                    '자동 백업에서 복원할 자료를 선택할까요?', parent=root):
                return False
            path = select_backup(root, target)
            if path is None:
                return False
        else:
            return False
        selected, counts = store.preview(target, path)
        current = store.read_current(target)
        if current == selected:
            messagebox.showinfo('자료 복원', '현재 파일과 같은 백업입니다. 변경하지 않았습니다.', parent=root)
            return False
        try:
            live = store.inspect_workbook(current) if current is not None else {}
            changes = [f'{label} {live[key]:,} → {counts.get(key, 0):,}건'
                       for key, label in store.SHEETS.items() if key in live and live[key] != counts.get(key)]
            comparison = '\n'.join(changes) or ('건수 차이 없음 · 내용은 다를 수 있습니다.' if live else '원본 파일 없음')
        except Exception:
            comparison = '현재 파일 손상 · 건수 비교 불가'
        if not messagebox.askyesno('엑셀 자료 전체 복원', f'{target}\n\n{summary(path, counts)}'
                f'\n\n현재 → 복원 후\n{comparison}\n\n현재 파일이 있으면 별도 보관합니다.'
                '\n백업 이후의 변경 내용은 교체됩니다. 전체 복원할까요?', parent=root, default='no'):
            return False
        if recovery_pending(app):
            raise RuntimeError('미완료 저장이 발견되어 복원을 중단했습니다.')
        rescue = store.restore(target, path, selected, current)
    except Exception as exc:
        history.record(app, '재고 복원 실패', exc)
        messagebox.showerror('자료 복원 실패', f'복원을 완료하지 못했습니다.\n{exc}', parent=root)
        return False
    history.record(app, '재고 복원 완료')
    messagebox.showinfo('자료 복원 완료', '백업을 복원했습니다.' +
                        (f'\n복원 직전 파일\n{rescue}' if rescue else ''), parent=root)
    return True
