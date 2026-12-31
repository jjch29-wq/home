"""Open the Central work overview without replacing the active editor."""
from datetime import date, datetime
from queue import Empty, Queue
from threading import Thread
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.work_overview import collect_overview, snapshot
from site_apps.central.src.views.pnl_dashboard_tab import load_dashboard_sources


def open_overview(app):
    old = getattr(app, '_work_overview', None)
    if old is not None and old.winfo_exists():
        old.deiconify()
        old.lift()
        return old
    win = app._work_overview = tk.Toplevel(app.root)
    win.title('중앙지사 · 업무 현황')
    win.transient(app.root)
    win.geometry(f'{min(1050, win.winfo_screenwidth()-50)}x{min(640, win.winfo_screenheight()-90)}')
    body = ttk.Frame(win, padding=16)
    body.pack(fill='both', expand=True)
    bar = ttk.Frame(body)
    bar.pack(fill='x')
    ttk.Label(bar, text='업무 현황', font=('맑은 고딕', 14, 'bold')).pack(side='left', padx=(0, 18))
    month = tk.StringVar(win, date.today().strftime('%Y-%m'))
    ttk.Label(bar, text='조회 월').pack(side='left')
    entry = ttk.Entry(bar, textvariable=month, width=10)
    entry.pack(side='left', padx=6)
    status = tk.StringVar(win)
    ttk.Label(bar, textvariable=status, foreground='#164E74').pack(side='right')
    ttk.Label(body, text='일보·실적·손익은 조회 월 기준입니다. 재고는 현재 수량, 입출고는 전체 이력 기준입니다.').pack(anchor='w', pady=10)
    bottom = ttk.Frame(body)
    bottom.pack(side='bottom', fill='x', pady=(12, 0))
    ttk.Label(bottom, text='항목을 선택하면 오른쪽에 내역이 표시됩니다. 더블클릭하면 관련 화면이 열립니다.').pack(side='left')
    listing = ttk.Treeview(body, columns=('항목', '상태'), show='headings', selectmode='browse')
    for col, width in [('항목', 195), ('상태', 120)]:
        listing.heading(col, text=col)
        listing.column(col, width=width, anchor='center')
    listing.tag_configure('warn', background='#FFF0DA', foreground='#803B06')
    listing.pack(side='left', fill='y', padx=(0, 12))
    details = tk.Text(body, wrap='word', state='disabled', background='#F4F7FA', padx=12, pady=10,
                      relief='flat', spacing3=6, font=('맑은 고딕', 10))
    scroll = ttk.Scrollbar(body, command=details.yview)
    scroll.pack(side='right', fill='y')
    details.configure(yscrollcommand=scroll.set)
    details.pack(fill='both', expand=True)
    sections = {}
    loaded = ''
    labels = {'inspection': '검사 실적 검증', 'report': '월간보고서 생성', 'log': '작업/감독일보',
              'pnl': '손익·예산 분석', 'stock': '입출고·재고 검증', 'billing': '기성 정산'}

    def describe(event=None):
        details.configure(state='normal')
        details.delete('1.0', 'end')
        selected = listing.selection()
        if selected:
            title, value, lines, target, _ = sections[selected[0]]
            details.insert('end', f'{title}  ·  {value}\n\n')
            details.insert('end', '\n'.join(lines) or '조회된 자료에서 확인할 항목이 없습니다.')
            action.configure(text=labels[target]+' 열기', state='normal')
        else:
            action.configure(state='disabled')
        details.configure(state='disabled')

    def navigate(event=None):
        if not listing.selection():
            return
        target = sections[listing.selection()[0]][3]
        title = {'stock':'현재 재고 현황', 'pnl':'📊 손익 대시보드',
                 'billing':'기성 정산 (NDT)'}.get(target, '작업/감독일보')
        page = next((tid for tid in app.notebook.tabs() if app.notebook.tab(tid, 'text') == title), None)
        if not page:
            messagebox.showwarning('업무 현황', f'{title} 탭을 찾을 수 없습니다.', parent=win)
            return
        app.notebook.select(page)
        app.notebook.update_idletasks()
        try:
            if target == 'stock':
                from site_apps.central.src.views.stock_review import open_stock_review
                open_stock_review(app)
            elif target == 'pnl':
                from site_apps.central.src.views.pnl_review import open_pnl_review
                open_pnl_review(app.tab_pnl_dashboard, loaded)
            elif target == 'inspection':
                from site_apps.central.src.views.inspection_review import open_review
                open_review(app.tab_daily_work_log, loaded)
            elif target == 'report':
                app.tab_daily_work_log.export_monthly_report(loaded)
        except Exception as exc:
            messagebox.showerror('화면 이동 실패', str(exc), parent=win)
            return
        win.destroy()

    def refresh(event=None):
        if button.instate(['disabled']):
            return
        try:
            target = datetime.strptime(month.get().strip(), '%Y-%m').strftime('%Y-%m')
        except ValueError:
            messagebox.showwarning('조회 월', '2026-12 형식으로 입력해 주세요.', parent=win)
            return
        results = Queue()
        listing.delete(*listing.get_children())
        describe()
        status.set('저장 자료를 확인하고 있습니다…')
        month.set(target)
        button.state(['disabled'])
        entry.state(['disabled'])

        def run(data):
            try:
                results.put(collect_overview(data, target, load_dashboard_sources))
            except Exception as exc:
                results.put(exc)

        def poll():
            nonlocal loaded
            try:
                result = results.get_nowait()
            except Empty:
                win.after(80, poll)
                return
            button.state(['!disabled'])
            entry.state(['!disabled'])
            if isinstance(result, Exception):
                status.set('조회 실패')
                messagebox.showerror('업무 현황', str(result), parent=win)
                return
            loaded = target
            sections.clear()
            sections.update(result)
            attention = [key for key, item in sections.items() if item[-1]]
            for key, (title, state, _, _, warn) in sections.items():
                listing.insert('', 'end', iid=key, values=(title, state), tags=('warn',) if warn else ())
            status.set(f'{loaded}  ·  확인할 항목 {len(attention)}종  ·  {datetime.now():%H:%M} 조회')
            listing.selection_set((attention or list(sections))[0])
            describe()

        try:
            Thread(target=run, args=(snapshot(app),), daemon=True, name='central-overview').start()
        except Exception as exc:
            results.put(exc)
        win.after(80, poll)

    button = ttk.Button(bar, text='조회 / 새로고침', command=refresh)
    button.pack(side='left')
    action = ttk.Button(bottom, text='관련 화면 열기', command=navigate)
    action.pack(side='right')
    listing.bind('<<TreeviewSelect>>', describe)
    listing.bind('<Double-1>', navigate)
    listing.bind('<Return>', navigate)
    entry.bind('<Return>', refresh)
    refresh()
    return win
