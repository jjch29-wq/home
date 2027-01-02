"""Compare staged table changes before saving or returning to the disk version."""
import tkinter as tk
from tkinter import ttk, messagebox

from ..services import sinincheon_refresh as sync


def open_changes(app):
    if not sync.enabled(app):
        messagebox.showwarning('변경 비교', '정상적으로 불러온 기준 자료가 없습니다.', parent=app.root)
        return
    dialog = tk.Toplevel(app.root)
    dialog.title('신인천 · 변경 비교')
    dialog.transient(app.root)
    dialog.geometry('820x440')
    dialog.minsize(650, 350)
    dialog.bind('<Escape>', lambda event: dialog.destroy())
    body = ttk.Frame(dialog, padding=14)
    body.pack(fill='both', expand=True)
    status = ttk.Label(body, style='PowerGuide.TLabel', justify='left')
    status.pack(anchor='w')
    ttk.Label(body, text='마지막 불러오기·저장 이후 표 변경 내역 (최대 100개) · 폼 입력과 작업 대기 목록은 제외됩니다.',
              style='PowerNote.TLabel').pack(anchor='w', pady=6)
    table = ttk.Treeview(body, columns=('sheet', 'row', 'column', 'before', 'after'), show='headings')
    for column, title, width in zip(table['columns'], ('자료', '행 / 구분', '항목', '기준값', '현재 값'),
                                    (90, 85, 120, 200, 200)):
        table.heading(column, text=title)
        table.column(column, width=width)
    bar = ttk.Frame(body)
    bar.pack(side='bottom', fill='x', pady=(10, 0))
    scroll = ttk.Scrollbar(body, command=table.yview)
    scroll.pack(side='right', fill='y')
    table.configure(yscrollcommand=scroll.set)
    table.pack(fill='both', expand=True)

    def refresh():
        table.delete(*table.get_children())
        reload_btn.state(['disabled'])
        try:
            changed = [sync.TABLES[key][1] for key in sync.changed_tables(app)]
            local = ', '.join(changed) or ('미저장 표시 있음' if sync.has_edits(app) else '없음')
            for row in sync.compare_rows(app, limit=100):
                table.insert('', 'end', values=row)
            external = ', '.join(sync.external_changes(app)) or '없음'
            status.configure(text=f'내 변경   {local}\n외부 파일 변경   {external}', foreground='#18568B')
            reload_btn.state(['!disabled'])
        except Exception as exc:
            status.configure(text=f'비교 실패 · {exc}', foreground='#972433', wraplength=600)

    def preserve(reload=False):
        if reload and not messagebox.askyesno('최신 자료 불러오기',
                '현재 표를 별도 엑셀로 보관한 뒤 두 원본을 다시 읽습니다.\n'
                '현재 표의 수정값은 자동 병합되지 않습니다. 계속할까요?', parent=dialog, default='no'):
            return
        path = None
        try:
            path = sync.backup_edits(app)
            if reload:
                sync.reload_checked(app)
                sync.refresh_views_after_reload(app)
                refresh()
            messagebox.showinfo('수정본 보관 완료', f'현재 표의 사본을 저장했습니다.\n{path}', parent=dialog)
        except Exception as exc:
            messagebox.showerror('보관 또는 갱신 실패', f'{exc}' + (f'\n보관 사본 · {path}' if path else ''),
                                 parent=dialog)

    ttk.Button(bar, text='새로고침', command=refresh).pack(side='left')
    reload_btn = ttk.Button(bar, text='사본 보관 후 다시 불러오기', style='Warning.TButton',
                            command=lambda: preserve(True))
    reload_btn.pack(side='right')
    ttk.Button(bar, text='수정본만 보관', style='Info.TButton', command=preserve).pack(side='right', padx=6)
    refresh()
    dialog.grab_set()
    return dialog
