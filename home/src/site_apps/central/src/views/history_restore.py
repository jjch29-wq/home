"""Work-log restore preview. Only the five backups next to this editor are selectable."""
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from site_apps.central.src.services.history_restore import (
    backup_paths, current_bytes, decode_history, describe_changes, restore_selected,
)


def open_restore(editor):
    win = tk.Toplevel(editor)
    win.title('작업일보 백업 복원')
    win.transient(editor.winfo_toplevel())
    win.geometry('740x510')
    win.grab_set()
    frame = ttk.Frame(win, padding=16)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text='작업일보 전체 이력 복원', font=('맑은 고딕', 13, 'bold')).pack(anchor='w')
    ttk.Label(frame, text='선택한 백업으로 모든 날짜를 교체합니다. 사진 연결 정보는 포함되며 사진 파일과 기성·재고 자료는 복원하지 않습니다.',
              wraplength=680).pack(anchor='w', pady=8)
    selector = ttk.Combobox(frame, state='readonly')
    selector.pack(fill='x')
    summary = tk.StringVar(win)
    ttk.Label(frame, textvariable=summary, wraplength=680).pack(anchor='w', pady=8)
    controls = ttk.Frame(frame)
    controls.pack(side='bottom', fill='x', pady=(10, 0))
    body = ScrolledText(frame, wrap='word', state='disabled', padx=8, pady=8)
    body.pack(fill='both', expand=True)
    paths = []
    selection = None

    def preview(event=None):
        nonlocal selection
        selection = None
        restore.configure(state='disabled')
        summary.set('복원할 수 있는 백업이 없습니다.')
        lines = []
        if selector.current() >= 0:
            path = paths[selector.current()]
            try:
                raw = path.read_bytes()
                history = decode_history(raw)
                original = current_bytes(editor.history_path)
                lines = describe_changes(original, history)
                summary.set(f'{min(history)} ~ {max(history)}   ·   {len(history)}일   ·   '
                            f'검사 {sum(len(d.get("ndt_results", [])) for d in history.values())}건')
                if lines:
                    selection = (path, raw, original)
                    restore.configure(state='normal')
                else:
                    lines = ['현재 이력과 동일합니다.']
            except (OSError, ValueError, TypeError, AttributeError) as exc:
                summary.set(f'복원 불가 · {exc}')
        body.configure(state='normal')
        body.delete('1.0', 'end')
        body.insert('1.0', '\n'.join(lines))
        body.configure(state='disabled')

    def refresh():
        paths.clear()
        labels = []
        for index, path in enumerate(backup_paths(editor.history_path)):
            try:
                modified = datetime.fromtimestamp(path.stat().st_mtime)
            except FileNotFoundError:
                continue
            except OSError as exc:
                messagebox.showerror('백업 조회 실패', str(exc), parent=win)
                continue
            paths.append(path)
            labels.append(f'{index + 1}번째 백업   ·   {modified:%Y-%m-%d %H:%M:%S}   ·   {path.name}')
        selector.set('')
        selector.configure(values=labels)
        if paths:
            selector.current(0)
        preview()

    def apply():
        if not selection or not messagebox.askyesno(
                '작업일보 전체 복원', f'{selector.get()}\n{summary.get()}\n\n'
                '현재 파일이 있으면 백업한 후 전체 이력을 교체합니다. 계속할까요?',
                icon='warning', default='no', parent=win):
            return
        try:
            restore_selected(editor, *selection)
        except (ValueError, RuntimeError, OSError, TypeError) as exc:
            messagebox.showerror('복원 중단', str(exc), parent=win)
            refresh()
            return
        win.destroy()
        editor.on_date_change()
        messagebox.showinfo('복원 완료', '작업일보를 복원했습니다. 기성·재고 자료와의 차이는 업무 현황에서 확인하세요.', parent=editor)

    ttk.Button(controls, text='새로고침', command=refresh).pack(side='left')
    ttk.Button(controls, text='닫기', command=win.destroy).pack(side='right')
    restore = ttk.Button(controls, text='선택한 백업으로 전체 복원', command=apply)
    restore.pack(side='right', padx=8)
    selector.bind('<<ComboboxSelected>>', preview)
    win.bind('<Escape>', lambda event: win.destroy())
    refresh()
    return win
