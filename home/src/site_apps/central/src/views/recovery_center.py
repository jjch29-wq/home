"""Read-only status and existing confirmed recovery actions for Sinincheon."""
import tkinter as tk
from tkinter import ttk

from ..services import inventory_backup as store, recovery_history as history


STAGES = {
    'preflight': '저장 잠금·원본 확인', 'validate-rows': '누락·중복 검사',
    'serialize-ops': '업무 파일 작성', 'replace-ops': '업무 파일 교체',
    'serialize': '재고 파일 작성', 'backup': '원본 백업',
    'replace-primary': '재고 파일 교체',
}


def open_center(app, marker, check_inventory, check_operations, reserve):
    window = tk.Toplevel(app.root)
    app._recovery_center = window
    window.title('신인천 · 관리자 복구 센터')
    window.geometry('850x510')
    window.minsize(710, 400)
    body = ttk.Frame(window, padding=16)
    body.pack(fill='both', expand=True)
    ttk.Label(body, text='저장 및 복구 상태', style='PowerHeader.TLabel').pack(anchor='w', pady=(0, 6))
    status = ttk.Label(body, text='상태 확인 중', justify='left', padding=(10, 7))
    status.pack(fill='x', pady=(0, 10))
    controls = ttk.Frame(body)
    controls.pack(fill='x')
    ttk.Label(body, text='최근 장애 및 복구 이력 · 최대 100건', style='PowerGuide.TLabel').pack(anchor='w', pady=(12, 5))
    table = ttk.Frame(body)
    table.pack(fill='both', expand=True)
    rows = ttk.Treeview(table, columns=('time', 'event', 'stage', 'error'), show='headings', style='PowerTree.Treeview')
    rows.tag_configure('error', foreground='#972433', background='#FFF1F2')
    rows.tag_configure('success', foreground='#125744', background='#E0F3ED')
    rows.tag_configure('warning', foreground='#784000', background='#FFF3DD')
    for col, label, width in zip(rows['columns'], ('발생 시각', '기록', '단계·내용', '오류 유형'),
                                 (165, 190, 180, 135)):
        rows.heading(col, text=label)
        rows.column(col, width=width, minwidth=80)
    scroll = ttk.Scrollbar(table, command=rows.yview)
    rows.configure(yscrollcommand=scroll.set)
    scroll.pack(side='right', fill='y')
    rows.pack(fill='both', expand=True)
    ttk.Label(body, style='PowerNote.TLabel', text='재고 복원은 다음 실행 시 확인 후 진행됩니다. 미완료 저장은 재실행 시 복구 가능 여부를 검사합니다.').pack(anchor='w', pady=(10, 0))

    def refresh():
        restore.state(['disabled'])
        rows.delete(*rows.get_children())
        try:
            ops = history.operations(app)
            pending = store.read_current(ops.with_name('.sinincheon_pending.json')) is not None
            blocked = getattr(app, '_inventory_load_failed', False)
            counts = [len(store.versions(path, include_rescue=True)) for path in (app.db_path, ops)]
            lines = [
                f"저장 상태   {'차단됨' if blocked or pending else '차단 기록 없음'}     "
                f"재고 백업 {counts[0]}개     업무 백업 {counts[1]}개     "
                f"재고 복원 예약 {'있음' if marker().is_file() else '없음'}",
                '미완료 저장이 있습니다. 재고 복원 전에 앱을 다시 열어 자동 복구 결과를 확인하세요.'
                if pending else '미완료 저장 기록 없음 · 백업 개수에는 복원 직전 사본도 포함됩니다.',
            ]
            alert = blocked or pending
            status.configure(text='\n'.join(lines), background='#FFF1F2' if alert else '#E8F2FC',
                             foreground='#972433' if alert else '#164B75')
            if not pending and counts[0]:
                restore.state(['!disabled'])
            for stamp, event, stage, error in history.recent(ops):
                tag = 'error' if error or '실패' in event else 'warning'
                if not error and event.endswith(('완료', '통과')):
                    tag = 'success'
                rows.insert('', 'end', tags=(tag,), values=(stamp[:19].replace('T', ' '), event,
                                                            STAGES.get(stage, stage), error))
            if not rows.get_children():
                rows.insert('', 'end', values=('', '기록된 이력이 없습니다.', '', ''))
        except Exception as exc:
            status.configure(text=f'상태 확인 실패 · {exc}', wraplength=670,
                             foreground='#972433', background='#FFF1F2')

    def run(action):
        action()
        refresh()
        window.lift()

    for label, action in [('재고 백업 검사', check_inventory), ('업무 백업 검사', check_operations)]:
        ttk.Button(controls, text=label, style='Info.TButton', command=lambda fn=action: run(fn)).pack(side='left', padx=3)
    restore = ttk.Button(controls, text='재고 복원 예약', style='Warning.TButton', command=lambda: run(reserve))
    restore.pack(side='left', padx=3)
    ttk.Button(controls, text='새로고침', style='Primary.TButton', command=refresh).pack(side='right')
    window.bind('<<RefreshRecovery>>', lambda event: refresh())
    refresh()
