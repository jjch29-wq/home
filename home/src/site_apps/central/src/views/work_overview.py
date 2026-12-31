"""Open the Central work overview without replacing the active editor."""
from datetime import date, datetime
from queue import Empty, Queue
from threading import Thread
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.work_overview import collect_overview, snapshot
from site_apps.central.src.views.pnl_dashboard_tab import load_dashboard_sources


def _priority(item):
    if item[1] == '조회 실패':
        return 0
    return 1 if item[-1] else 2


def open_overview(app):
    old = getattr(app, '_work_overview', None)
    if old is not None and old.winfo_exists():
        old.deiconify()
        old.lift()
        return old
    win = app._work_overview = tk.Toplevel(app.root)
    win.title('중앙지사 · 업무 현황 및 월 마감 점검')
    win.transient(app.root)
    win.geometry(f'{min(1050, win.winfo_screenwidth()-50)}x{min(640, win.winfo_screenheight()-90)}')
    win.minsize(760, 480)
    body = ttk.Frame(win, padding=14)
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
    close_bar = ttk.Frame(body)
    close_bar.pack(fill='x', pady=(8, 0))
    close_status = tk.StringVar(win)
    ttk.Label(close_bar, textvariable=close_status, font=('맑은 고딕', 10, 'bold'),
              foreground='#203C55').pack(side='left')
    closing_only = tk.BooleanVar(win)
    summary = ttk.Frame(body)
    summary.pack(fill='x', pady=(12, 6))
    counts = []
    for index, (label, ink, fill) in enumerate((
        ('조회 실패', '#972433', '#FFF1F2'),
        ('확인 필요', '#784000', '#FFF3DD'),
        ('이상 없음', '#125744', '#E0F3ED'),
    )):
        summary.columnconfigure(index, weight=1, uniform='summary')
        cell = tk.Frame(summary, bg=fill, padx=12, pady=6)
        cell.grid(row=0, column=index, sticky='ew', padx=(0, 6 if index < 2 else 0))
        tk.Label(cell, text=label, bg=fill, fg=ink, font=('맑은 고딕', 10, 'bold')).pack(side='left')
        count = tk.StringVar(win, '—')
        counts.append(count)
        tk.Label(cell, textvariable=count, bg=fill, fg=ink, font=('맑은 고딕', 13, 'bold')).pack(side='right')
    tools = ttk.Frame(body)
    tools.pack(fill='x', pady=(0, 8))
    only_attention = tk.BooleanVar(win)
    scope_note = tk.StringVar(win)
    ttk.Label(tools, textvariable=scope_note,
              font=('맑은 고딕', 9), foreground='#42576A').pack(side='left')
    bottom = ttk.Frame(body)
    bottom.pack(side='bottom', fill='x', pady=(12, 0))
    ttk.Label(bottom, text='항목을 더블클릭하거나 Enter를 누르면 관련 화면이 열립니다.',
              font=('맑은 고딕', 9)).pack(side='left')
    listing = ttk.Treeview(body, columns=('항목', '상태'), show='headings', selectmode='browse', height=8)
    for col, width in [('항목', 215), ('상태', 125)]:
        listing.heading(col, text=col)
        listing.column(col, width=width, anchor='w' if col == '항목' else 'center')
    listing.tag_configure('error', background='#FFF1F2', foreground='#972433')
    listing.tag_configure('warn', background='#FFF3DD', foreground='#784000')
    listing.tag_configure('ok', foreground='#125744')
    listing.pack(side='left', fill='y')
    list_scroll = ttk.Scrollbar(body, command=listing.yview)
    listing.configure(yscrollcommand=list_scroll.set)
    list_scroll.pack(side='left', fill='y', padx=(0, 10))
    details = tk.Text(body, wrap='word', state='disabled', background='#F4F7FA', padx=12, pady=10,
                      relief='flat', spacing3=6, font=('맑은 고딕', 10))
    scroll = ttk.Scrollbar(body, command=details.yview)
    scroll.pack(side='right', fill='y')
    details.configure(yscrollcommand=scroll.set)
    details.pack(fill='both', expand=True)
    details.tag_configure('title', font=('맑은 고딕', 13, 'bold'), foreground='#203C55', spacing3=10)
    details.tag_configure('note', foreground='#42576A', spacing3=10)
    details.tag_configure('item', lmargin1=2, lmargin2=18, spacing3=8)
    sections = {}
    loaded = ''
    labels = {'inspection': '검사 실적 검증', 'report': '월간보고서 생성', 'log': '작업/감독일보',
              'pnl': '손익·예산 분석', 'stock': '입출고·재고 검증', 'billing': '회차 비교·미청구 물량'}

    def describe(event=None):
        details.configure(state='normal')
        details.delete('1.0', 'end')
        selected = listing.selection()
        if selected:
            title, value, lines, target, _ = sections[selected[0]]
            details.insert('end', f'{title}  ·  {value}\n', 'title')
            scope = {'stock': '현재 재고와 향후 30일 예상', 'ledger': '전체 입출고 이력'}.get(selected[0], loaded)
            state = ('조회 실패', '확인 필요', '이상 없음')[_priority(sections[selected[0]])]
            details.insert('end', f'{scope}  ·  {state}\n', 'note')
            if selected[0] == 'photos':
                details.insert('end', '검사일·검사방법별 사진 등록 여부와 등록 파일의 위치를 확인합니다.\n', 'note')
            elif selected[0] == 'limit':
                details.insert('end', '조회 월 말까지 총누계를 규격별 계약 예상량과 비교합니다.\n', 'note')
            for line in lines:
                details.insert('end', f'•  {line}\n', 'item')
            if not lines:
                details.insert('end', '조회된 자료에서 확인할 항목이 없습니다.')
            action.configure(text=labels[target]+' 열기', state='normal')
        else:
            action.configure(text='관련 화면 열기', state='disabled')
            if sections:
                details.insert('end', '확인할 항목이 없습니다.', 'title')
        details.configure(state='disabled')

    def render():
        selected = listing.selection()
        listing.delete(*listing.get_children())
        monthly = [key for key in sections if key not in ('stock', 'ledger')]
        keys = monthly if closing_only.get() else list(sections)
        if loaded and sections:
            ranks = [_priority(sections[key]) for key in keys]
            for rank, count in enumerate(counts):
                count.set(f'{ranks.count(rank)}개')
            pending = sum(sections[key][-1] for key in monthly)
            close_status.set(f'{loaded} 월 마감 점검   ·   {len(monthly)}개 항목 중 {pending}개 확인 필요 (조회 실패 포함)')
        scope_note.set('조회 월 기준입니다. 현재 재고와 전체 입출고 이력은 제외합니다.' if closing_only.get()
                       else '일보·실적·손익은 조회 월, 재고는 현재, 입출고는 전체 이력 기준입니다.')
        for key in sorted(keys, key=lambda k: _priority(sections[k])):
            item = sections[key]
            rank = _priority(item)
            if only_attention.get() and rank == 2:
                continue
            listing.insert('', 'end', iid=key, values=item[:2], tags=(('error', 'warn', 'ok')[rank],))
        visible = listing.get_children()
        if visible:
            key = selected[0] if selected and selected[0] in visible else visible[0]
            listing.selection_set(key)
            listing.focus(key)
            listing.see(key)
        describe()

    ttk.Checkbutton(tools, text='확인 필요·실패만 보기', variable=only_attention,
                    command=render).pack(side='right')

    ttk.Checkbutton(close_bar, text='월 마감 항목만 보기', variable=closing_only,
                    command=render).pack(side='right')

    def navigate(event=None):
        if not listing.selection():
            return
        key = listing.selection()[0]
        target = sections[key][3]
        title = {'stock':'현재 재고 현황', 'pnl':'📊 손익 대시보드',
                 'billing':'기성 정산 (NDT)'}.get(target, '작업/감독일보')
        page = next((tid for tid in app.notebook.tabs() if app.notebook.tab(tid, 'text') == title), None)
        if not page:
            messagebox.showwarning('업무 현황', f'{title} 탭을 찾을 수 없습니다.', parent=win)
            return
        app.notebook.select(page)
        app.notebook.update_idletasks()
        try:
            page_widget = app.notebook.nametowidget(page)
            page_widget.event_generate('<Map>')
            app.notebook.update_idletasks()
        except tk.TclError:
            pass
        try:
            if target == 'billing' and not hasattr(app, 'ndt_calculator'):
                app.setup_ndt_billing_tab()
            elif target == 'stock' and not hasattr(app, 'stock_tree'):
                app._initialize_stock_tab()
            elif target == 'pnl' and not hasattr(app, 'tab_pnl_dashboard'):
                app._initialize_pnl_dashboard_tab(app.notebook.nametowidget(page))
            elif target not in ('billing', 'stock', 'pnl') and not hasattr(app, 'tab_daily_work_log'):
                app.setup_daily_work_log_tab(app.notebook.nametowidget(page))

            if key == 'photos' and sections[key][2] and sections[key][1] != '조회 실패':
                editor = app.tab_daily_work_log
                day = sections[key][2][0][:10]
                if editor._loaded_log_date != day:
                    editor.date_entry.set_date(date.fromisoformat(day))
                    editor.on_date_change()
                    if editor._loaded_log_date != day:
                        return
            elif target == 'billing':
                from site_apps.central.src.views.claim_balance import open_balance
                open_balance(app.ndt_calculator, loaded)
            elif target == 'stock':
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
        sections.clear()
        close_status.set('')
        for count in counts:
            count.set('—')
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
            status.set(f'{datetime.now():%H:%M} 조회')
            render()

        try:
            Thread(target=run, args=(snapshot(app),), daemon=True, name='central-overview').start()
        except Exception as exc:
            results.put(exc)
        win.after(80, poll)

    button = ttk.Button(bar, text='새로고침', style='Primary.TButton', command=refresh)
    button.pack(side='left')
    def batch():
        from site_apps.central.src.views.batch_reports import open_batch
        open_batch(app, win, month.get().strip())

    ttk.Button(bar, text='일괄 출력', style='Action.TButton', command=batch).pack(side='left', padx=5)
    action = ttk.Button(bottom, text='관련 화면 열기', style='Primary.TButton', command=navigate)
    action.pack(side='right')
    listing.bind('<<TreeviewSelect>>', describe)
    listing.bind('<Double-1>', navigate)
    listing.bind('<Return>', navigate)
    entry.bind('<Return>', refresh)
    render()
    refresh()
    return win
