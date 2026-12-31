"""Review current billing records against the saved Central work logs."""
from copy import deepcopy
from datetime import datetime
from decimal import Decimal
import json
from pathlib import Path
from queue import Empty, Queue
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from site_apps.central.src.data_sync import get_history_path
from site_apps.central.src.services.claim_balance import HEADERS, reconcile, status, summary, values, write_balance
from site_apps.central.src.views.export_progress import export_with_progress


def open_balance(editor, month=None):
    win = tk.Toplevel(editor)
    win.title('기성 정산 · 회차 비교 및 미청구 물량')
    win.transient(editor.winfo_toplevel())
    win.geometry(f'{min(1380, win.winfo_screenwidth()-50)}x{min(680, win.winfo_screenheight()-100)}')
    win.minsize(760, 400)
    body = ttk.Frame(win, padding=12)
    body.pack(fill='both', expand=True)
    bar = ttk.Frame(body)
    bar.pack(fill='x')
    ttk.Label(bar, text='작업 월').pack(side='left')
    period = tk.StringVar(win, month or datetime.now().strftime('%Y-%m'))
    entry = ttk.Entry(bar, textvariable=period, width=10)
    entry.pack(side='left', padx=6)
    cumulative = tk.BooleanVar(win, month is None)
    scope = ttk.Checkbutton(bar, text='해당 월 말까지 누적', variable=cumulative)
    scope.pack(side='left')
    title = tk.StringVar(win)
    totals = tk.StringVar(win)
    ttk.Label(body, textvariable=title, font=('맑은 고딕', 11, 'bold'), foreground='#18568B').pack(anchor='w', pady=(10, 3))
    ttk.Label(body, textvariable=totals, foreground='#784000').pack(anchor='w')
    ttk.Label(body, text='잔량 = 일보 − 전회 누계 − 금회 작성   ·   금회는 미확정이며 중복·구분 확인 항목은 미청구 후보 합계에서 제외합니다.',
              font=('맑은 고딕', 9)).pack(anchor='w', pady=4)
    filters = ttk.Frame(body)
    filters.pack(fill='x', pady=5)
    mode = tk.StringVar(win, '전체')
    picker = ttk.Combobox(filters, textvariable=mode, state='readonly', width=16,
                          values=('전체', '미청구 후보', '확인 필요', '작성 중', '청구 완료'))
    picker.pack(side='left')
    ttk.Label(filters, text='업체·구간·라인·검사 검색').pack(side='left', padx=8)
    query = tk.StringVar(win)
    ttk.Entry(filters, textvariable=query, width=25).pack(side='left')
    table = ttk.Frame(body)
    table.pack(fill='both', expand=True)
    table.columnconfigure(0, weight=1)
    table.rowconfigure(0, weight=1)
    tree = ttk.Treeview(table, columns=HEADERS, show='headings')
    tree.grid(row=0, column=0, sticky='nsew')
    for idx, (col, width) in enumerate(zip(HEADERS, (123, 105, 70, 55, 92, 92, 92, 92, 92, 135, 88, 230, 125, 70, 125, 95, 350))):
        tree.heading(col, text=col)
        tree.column(col, width=width, stretch=False, anchor='e' if 4 <= idx <= 8 else 'center')
    for axis, pos in [('vertical', (0, 1)), ('horizontal', (1, 0))]:
        scroll = ttk.Scrollbar(table, orient=axis, command=tree.yview if axis == 'vertical' else tree.xview)
        scroll.grid(row=pos[0], column=pos[1], sticky='nsew')
        tree.configure(**{('yscrollcommand' if axis == 'vertical' else 'xscrollcommand'): scroll.set})
    tree.tag_configure('check', background='#FFF3DD', foreground='#784000')
    tree.tag_configure('excess', background='#FFF1F2', foreground='#972433')
    tree.tag_configure('open', background='#E8F2FC', foreground='#164B75')
    rows, missing, visible = [], [], []
    loaded = ''
    issues = {'초과', '중복·구분 확인', '이력 확인'}

    def render(*_):
        tree.delete(*tree.get_children())
        visible.clear()
        search = query.get().strip().casefold()
        for row in rows:
            kind = status(row, missing)
            if mode.get() != '전체' and kind != mode.get() and not (mode.get() == '확인 필요' and kind in issues):
                continue
            if search not in ' '.join(row.key).casefold():
                continue
            visible.append(row)
            display = [f'{v:,.4f}' if isinstance(v, Decimal) else v for v in values(row, missing)]
            tag = 'excess' if kind == '초과' else 'check' if kind in issues else 'open' if kind == '미청구 후보' else ''
            tree.insert('', 'end', values=display, tags=(tag,))
        title.set(f'{loaded}  ·  {len(visible)} / {len(rows)}건' if loaded else '')
        note = '미등록 회차 ' + ', '.join(missing[:8]) + '회  ·  ' if missing else ''
        totals.set(note + summary(visible, missing) if loaded else '')
        save.state(['!disabled' if visible else 'disabled'])

    def export():
        path = filedialog.asksaveasfilename(parent=win, defaultextension='.xlsx',
                                           initialfile='기성수량대조.xlsx', filetypes=[('Excel', '*.xlsx')])
        if path:
            selected, caption, gaps = list(visible), title.get(), list(missing)
            export_with_progress(win, '기성 수량 대조표', path,
                                 lambda output, notify: write_balance(output, caption, selected, gaps))

    def refresh(event=None):
        nonlocal loaded
        if button.instate(['disabled']):
            return
        try:
            ym = datetime.strptime(period.get().strip(), '%Y-%m').strftime('%Y-%m')
            number = editor.round_var.get()
            prior, draft = deepcopy(editor.claims), deepcopy(editor.records)
        except (ValueError, tk.TclError):
            messagebox.showwarning('조회 조건', '작업 월(예: 2026-12)과 청구 회차를 확인해 주세요.', parent=win)
            return
        through = cumulative.get()
        result = Queue()
        loaded = ''
        rows.clear()
        missing.clear()
        render()
        title.set('작업일보와 회차별 청구 내역 대조 중…')
        for control in (button, entry, scope):
            control.state(['disabled'])

        def worker():
            try:
                history = json.loads(Path(get_history_path()).read_text(encoding='utf-8-sig'))
                result.put(reconcile(history, prior, draft, number, ym, through))
            except Exception as exc:
                result.put(exc)

        def poll():
            nonlocal loaded
            if not win.winfo_exists():
                return
            try:
                answer = result.get_nowait()
            except Empty:
                win.after(60, poll)
                return
            for control in (button, entry, scope):
                if control.winfo_exists():
                    control.state(['!disabled'])
            if isinstance(answer, Exception):
                title.set('대조 실패 · 일보와 청구 이력을 확인해 주세요.')
                messagebox.showerror('기성 수량 대조 실패', str(answer), parent=win)
                return
            rows.extend(answer[0])
            missing.extend(answer[1])
            loaded = f'제{number}회  ·  {ym}' + (' 말까지 누적' if through else ' 작업분')
            render()

        Thread(target=worker, daemon=True, name='central-claim-balance').start()
        win.after(60, poll)

    button = ttk.Button(bar, text='대조하기', command=refresh, style='Primary.TButton')
    button.pack(side='left', padx=10)
    save = ttk.Button(filters, text='조회 결과 엑셀 저장', command=export, style='Action.TButton')
    save.pack(side='right')
    entry.bind('<Return>', refresh)
    mode.trace_add('write', render)
    query.trace_add('write', render)
    refresh()
    return win
