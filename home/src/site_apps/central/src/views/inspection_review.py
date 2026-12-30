"""Central inspection review. No navigation or edits to the underlying forms."""
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from site_apps.central.src.services.inspection_review import (
    METHODS, compare_month, monthly_totals, read_monthly_file,
)


def display(value):
    return '—' if value is None else f'{value:,.4f}'.rstrip('0').rstrip('.')


def open_review(tab, target_month=None):
    win = tk.Toplevel(tab)
    win.title('검사 실적 검증 · 중앙지사')
    win.geometry(f'{min(1050, win.winfo_screenwidth()-50)}x{min(750, win.winfo_screenheight()-90)}')
    win.transient(tab.winfo_toplevel())
    body = ttk.Frame(win, padding=12)
    body.pack(fill='both', expand=True)
    toolbar = ttk.Frame(body)
    toolbar.pack(fill='x')
    month = tk.StringVar(win, target_month or tab._selected_date_key()[:7])
    only_issues = tk.BooleanVar(win)
    status = tk.StringVar(win)
    file_label = tk.StringVar(win, '엑셀 미선택 · 월간 예상은 저장된 작업일보의 금월 작업 합계입니다.')
    rows = []
    actual = {}
    loaded_month = ''
    ttk.Label(toolbar, text='조회 월').pack(side='left')
    entry = ttk.Entry(toolbar, textvariable=month, width=10)
    entry.pack(side='left', padx=5)
    ttk.Label(body, textvariable=status, foreground='#174B72').pack(anchor='w', pady=6)

    def table(columns, height, expand=False):
        box = ttk.Frame(body)
        box.pack(fill='both', expand=expand)
        tree = ttk.Treeview(box, columns=list(columns), show='headings', height=height, selectmode='browse')
        for name, width in columns.items():
            tree.heading(name, text=name)
            tree.column(name, width=width, anchor='center')
        tree.tag_configure('warn', background='#FFF0DA', foreground='#803B06')
        scrollbar = ttk.Scrollbar(box, command=tree.yview)
        scrollbar.pack(side='right', fill='y')
        tree.configure(yscrollcommand=scrollbar.set)
        tree.pack(fill='both', expand=True)
        return tree

    summary = table({'검사':100, '일일 작업':125, '작업일보':125, '월간 예상':125, '엑셀 금월':125, '월 검증':200}, 4)
    ttk.Label(body, textvariable=file_label, wraplength=800).pack(anchor='w', pady=5)
    ttk.Label(body, text='날짜별 실적  ·  행을 선택하면 아래에서 원본 내역을 확인할 수 있습니다.').pack(anchor='w', pady=4)
    daily = table({'날짜':115, '검사':85, '일일 작업':110, '작업일보 상세':110, '월간 반영분':110, '확인 사항':260}, 7, True)
    detail = tk.Text(body, height=6, wrap='word', state='disabled', padx=8, pady=5, background='#F4F7FA')
    scroll = ttk.Scrollbar(body, command=detail.yview)
    detail.configure(yscrollcommand=scroll.set)
    ttk.Label(body, text='RT는 재검 포함 매수, PAUT·MT·PT는 길이(m) 기준입니다. 복합 단위는 m로 가정합니다. 미저장 입력은 제외됩니다.',
              wraplength=800).pack(side='bottom', anchor='w', pady=5)
    scroll.pack(side='right', fill='y')
    detail.pack(fill='both', pady=4)

    def show_details(event=None):
        detail.configure(state='normal')
        detail.delete('1.0', 'end')
        if daily.selection():
            row = rows[int(daily.selection()[0])]
            detail.insert('end', '\n'.join(row.details))
        detail.configure(state='disabled')

    def render():
        summary.delete(*summary.get_children())
        daily.delete(*daily.get_children())
        totals = monthly_totals(rows)
        problems = [r for r in rows if r.status != '일치']
        status.set(f'{loaded_month}  ·  전체 현장 합산  ·  날짜별 검사 {len(rows)}건 중 확인 필요 {len(problems)}건')
        for method in METHODS:
            values = totals.get(method, [None]*3)
            file_value = actual.get(method)
            flags = []
            if any(r.method == method for r in problems):
                flags.append('일별 확인')
            if actual and round(values[2] or 0, 4) != round(file_value, 4):
                flags.append('엑셀 차이')
            result = ' · '.join(flags) or ('자료 없음' if method not in totals else '일치' if actual else '입력값 일치')
            summary.insert('', 'end', values=(method, *map(display, values), display(file_value), result),
                           tags=('warn',) if flags else ())
        for i, row in enumerate(rows):
            warn = row.status != '일치'
            if warn or not only_issues.get():
                daily.insert('', 'end', iid=str(i), values=(row.day, row.method, *map(display, row.values), row.status),
                             tags=('warn',) if warn else ())
        if daily.get_children():
            daily.selection_set(daily.get_children()[0])
        show_details()

    def refresh():
        nonlocal loaded_month
        try:
            target = datetime.strptime(month.get().strip(), '%Y-%m').strftime('%Y-%m')
        except ValueError:
            messagebox.showwarning('조회 월 확인', '연도와 월을 2026-12 형식으로 입력해 주세요.', parent=win)
            return
        try:
            frame = getattr(getattr(tab, 'main_app', None), 'daily_usage_df', None)
            result = compare_month(frame, tab.load_history(), target)
        except Exception as error:
            messagebox.showerror('실적 조회 실패', str(error), parent=win)
            return
        rows[:] = result
        loaded_month = target
        month.set(target)
        actual.clear()
        file_label.set('엑셀 미선택 · 월간 예상은 저장된 작업일보의 금월 작업 합계입니다.')
        render()

    def compare_file():
        if not loaded_month or month.get().strip() != loaded_month:
            messagebox.showwarning('조회 월 확인', '먼저 해당 월을 조회해 주세요.', parent=win)
            return
        path = filedialog.askopenfilename(parent=win, title=f'{loaded_month} 해당 월만 출력한 월간보고서 선택',
                                          filetypes=[('Excel', '*.xlsx')])
        if not path:
            return
        name = Path(path).name
        if '전체누적' in name or (name.startswith('월간진도보고서_') and loaded_month.replace('-', '') not in name):
            messagebox.showwarning('보고서 확인', f'{loaded_month} 해당 월만 출력한 파일을 선택해 주세요.', parent=win)
            return
        if name != f"월간진도보고서_{loaded_month.replace('-', '')}_월간.xlsx":
            if not messagebox.askyesno('집계 범위 확인', f'{name}\n{loaded_month} 해당 월만 출력한 보고서인가요?', parent=win):
                return
        try:
            actual.update(read_monthly_file(path))
        except Exception as error:
            messagebox.showerror('엑셀 비교 실패', str(error), parent=win)
            return
        file_label.set(f'비교 파일  {name}  ·  해당 월만 출력한 파일인지 확인하세요.')
        render()

    daily.bind('<<TreeviewSelect>>', show_details)
    entry.bind('<Return>', lambda event: refresh())
    ttk.Button(toolbar, text='조회', command=refresh).pack(side='left')
    ttk.Checkbutton(toolbar, text='일별 확인 필요만', variable=only_issues, command=render).pack(side='left', padx=12)
    ttk.Button(toolbar, text='월간보고서 엑셀 비교', command=compare_file).pack(side='right')
    refresh()
    return win
