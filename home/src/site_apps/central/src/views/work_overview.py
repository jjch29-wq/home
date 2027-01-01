"""Open the Central work overview without replacing the active editor."""
from datetime import date, datetime
from queue import Empty, Queue
from threading import Thread
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.work_overview import collect_overview, snapshot
from site_apps.central.src.views.pnl_dashboard_tab import load_dashboard_sources
from site_apps.central.src.views.desktop_theme import report_toolbar


_STATES = ('조회 실패', '확인 필요', '자료 없음', '이상 없음')


def _priority(item):
    if item[1] == '조회 실패':
        return 0
    if item[1] == '자료 없음':
        return 2
    return 1 if item[-1] else 3


def open_overview(app):
    old = getattr(app, '_work_overview', None)
    if old is not None and old.winfo_exists():
        old.deiconify()
        old.lift()
        return old
    win = app._work_overview = tk.Toplevel(app.root)
    win.title('중앙지사 · 업무 현황 및 월 마감 점검')
    win.transient(app.root)
    win.geometry(f'{min(1100, win.winfo_screenwidth()-50)}x{min(760, win.winfo_screenheight()-90)}')
    win.minsize(760, 480)
    body = ttk.Frame(win, padding=14)
    body.pack(fill='both', expand=True)
    status = tk.StringVar(win)
    bar = report_toolbar(body, '업무 현황', status)
    from site_apps.central.src.views.date_controls import MonthPicker
    period = MonthPicker(bar, command=lambda: refresh())
    selectors = period.controls
    figures = tk.Frame(body, bg='#163B5C', padx=6, pady=5)
    figures.pack(fill='x', pady=(9, 0))
    values = []
    for i, caption in enumerate(('예상 기성액', '원가 · 간접비 제외', '예상 손익', '이익률')):
        figures.columnconfigure(i, weight=1, uniform='amount')
        tk.Label(figures, text=caption, bg='#163B5C', fg='#D3E6F7',
                 font=('맑은 고딕', 10)).grid(row=0, column=i)
        value = tk.Label(figures, text='—', bg='#163B5C', fg='white', width=1,
                         font=('맑은 고딕', 12, 'bold'))
        value.grid(row=1, column=i, sticky='ew')
        values.append(value)
    basis = tk.StringVar(win)
    ttk.Label(body, textvariable=basis, font=('맑은 고딕', 9), foreground='#42576A').pack(anchor='w', pady=(3, 0))

    def show_metrics(data):
        for value in values:
            value.configure(text='—', fg='white')
        if not data:
            basis.set('손익 조회 실패 · 아래 조회 실패 항목을 확인하세요.')
            return
        if not data['work_days']:
            basis.set(f'{loaded}  ·  손익을 집계할 작업 기록이 없습니다.')
            return
        pending = data['work_days'] - data['settled_days']
        note = f"{loaded}  ·  작업 {data['work_days']}일 중 확정 {data['settled_days']}일 · 잠정 {pending}일"
        if data['displayed_unlogged_days']:
            note += f"  ·  감독일보 미작성 {data['displayed_unlogged_days']}일은 기성 0원, 원가 포함"
        basis.set(note)
        for label, key in zip(values, ('revenue', 'total_cost', 'profit', 'margin_pct')):
            amount = data[key]
            if amount is None:
                continue
            text = f'{amount:,.1f}%' if key == 'margin_pct' else f'{amount:,.0f}원'
            color = 'white' if key in ('revenue', 'total_cost') else ('#FFB9B9' if amount < 0 else '#91E9CD')
            label.configure(text=text, fg=color, font=('맑은 고딕', 10 if len(text) > 13 else 12, 'bold'))

    close_bar = ttk.Frame(body)
    close_bar.pack(fill='x', pady=(8, 0))
    close_status = tk.StringVar(win)
    ttk.Label(close_bar, textvariable=close_status, font=('맑은 고딕', 10, 'bold'),
              foreground='#203C55').pack(side='left')
    closing_only = tk.BooleanVar(win)
    progress = ttk.Progressbar(body, maximum=100)
    progress.pack(fill='x', pady=(4, 0))
    summary = ttk.Frame(body)
    summary.pack(fill='x', pady=(6, 6))
    counts = []
    cards = []
    active_rank = None

    def filter_status(rank):
        nonlocal active_rank
        active_rank = None if active_rank == rank else rank
        only_attention.set(False)
        render()

    def toggle_attention():
        nonlocal active_rank
        active_rank = None
        render()

    for index, (ink, fill) in enumerate((
        ('#972433', '#FFF1F2'),
        ('#784000', '#FFF3DD'),
        ('#475569', '#EEF2F6'),
        ('#125744', '#E0F3ED'),
    )):
        summary.columnconfigure(index, weight=1, uniform='summary')
        count = tk.StringVar(win)
        counts.append(count)
        cell = tk.Button(summary, textvariable=count, bg=fill, fg=ink, activebackground=fill,
                         activeforeground=ink, relief='flat', bd=2, pady=5, cursor='hand2',
                         font=('맑은 고딕', 11, 'bold'), command=lambda i=index: filter_status(i))
        cell.grid(row=0, column=index, sticky='ew', padx=(0, 6 if index < 3 else 0))
        cards.append(cell)
    tools = ttk.Frame(body)
    tools.pack(fill='x', pady=(0, 8))
    only_attention = tk.BooleanVar(win)
    scope_note = tk.StringVar(win)
    ttk.Label(tools, textvariable=scope_note,
              font=('맑은 고딕', 9), foreground='#42576A').pack(side='left')
    bottom = ttk.Frame(body)
    bottom.pack(side='bottom', fill='x', pady=(12, 0))
    hint = ttk.Label(bottom, text='상태 재선택 시 필터 해제  ·  더블클릭 또는 Enter로 열기',
                     font=('맑은 고딕', 10), foreground='#42576A')
    listing = ttk.Treeview(body, columns=('항목', '상태'), show='headings', selectmode='browse', height=8)
    for col, width in [('항목', 215), ('상태', 125)]:
        listing.heading(col, text=col)
        listing.column(col, width=width, anchor='w' if col == '항목' else 'center')
    listing.tag_configure('error', background='#FFF1F2', foreground='#972433')
    listing.tag_configure('warn', background='#FFF3DD', foreground='#784000')
    listing.tag_configure('missing', background='#EEF2F6', foreground='#475569')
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
            state = _STATES[_priority(sections[selected[0]])]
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
                details.insert('end', '선택한 조건에 해당하는 항목이 없습니다.', 'title')
        details.configure(state='disabled')

    def render():
        selected = listing.selection()
        listing.delete(*listing.get_children())
        monthly = [key for key in sections if key not in ('stock', 'ledger')]
        keys = monthly if closing_only.get() else list(sections)
        if loaded and sections:
            ranks = [_priority(sections[key]) for key in keys]
            for rank, count in enumerate(counts):
                count.set(f'{_STATES[rank]}   {ranks.count(rank)}개')
            normal = sum(_priority(sections[k]) == 3 for k in monthly)
            ratio = 100 * normal / len(monthly) if monthly else 0
            progress.configure(value=ratio)
            close_status.set(f'월 마감 점검   ·   이상 없음 {normal}/{len(monthly)}개  ({ratio:.0f}%)'
                             if monthly else '월 마감 점검   ·   조회 항목 없음')
        for rank, card in enumerate(cards):
            card.configure(relief='sunken' if rank == active_rank else 'flat')
        for key in sorted(keys, key=lambda k: _priority(sections[k])):
            item = sections[key]
            rank = _priority(item)
            if active_rank is not None and active_rank != rank:
                continue
            if only_attention.get() and rank == 3:
                continue
            listing.insert('', 'end', iid=key, values=item[:2], tags=(('error', 'warn', 'missing', 'ok')[rank],))
        visible = listing.get_children()
        scope = '월 마감 항목' if closing_only.get() else '전체 업무 · 재고는 현재, 입출고는 전체 이력'
        selected_state = _STATES[active_rank] if active_rank is not None else '목록'
        scope_note.set(f'{scope}   ·   {selected_state} {len(visible)}/{len(keys)}개 표시' if sections else '')
        if visible:
            key = selected[0] if selected and selected[0] in visible else visible[0]
            listing.selection_set(key)
            listing.focus(key)
            listing.see(key)
        describe()

    ttk.Checkbutton(tools, text='이상 없음 숨기기', variable=only_attention,
                    command=toggle_attention).pack(side='right')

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
        target = period.get()
        results = Queue()
        sections.clear()
        close_status.set('')
        progress.configure(value=0)
        scope_note.set('')
        basis.set(f'{target}  ·  저장 자료 집계 중…')
        for value in values:
            value.configure(text='—')
        for i, count in enumerate(counts):
            count.set(f'{_STATES[i]}   —')
        listing.delete(*listing.get_children())
        describe()
        status.set('조회 중…')
        for widget in (*selectors, button):
            widget.state(['disabled'])

        def run(data):
            try:
                metrics = {}
                items = collect_overview(data, target, load_dashboard_sources, metrics=metrics)
                results.put((items, metrics))
            except Exception as exc:
                results.put(exc)

        def poll():
            nonlocal loaded
            try:
                result = results.get_nowait()
            except Empty:
                win.after(80, poll)
                return
            for widget in (*selectors, button):
                widget.state(['!disabled'])
            if isinstance(result, Exception):
                status.set('조회 실패')
                basis.set(f'{target}  ·  조회 실패')
                messagebox.showerror('업무 현황', str(result), parent=win)
                return
            loaded = target
            sections.clear()
            items, metrics = result
            sections.update(items)
            show_metrics(metrics)
            status.set(f'{datetime.now():%H:%M} 조회')
            render()

        try:
            Thread(target=run, args=(snapshot(app),), daemon=True, name='central-overview').start()
        except Exception as exc:
            results.put(exc)
        win.after(80, poll)

    button = ttk.Button(bar, text='새로고침', width=10, style='Info.TButton', command=refresh)
    def batch():
        from site_apps.central.src.views.batch_reports import open_batch
        open_batch(app, win, period.get())

    ttk.Button(bar, text='일괄 출력', width=10, style='Action.TButton', command=batch).pack(side='right')
    button.pack(side='right', padx=6)
    action = ttk.Button(bottom, text='관련 화면 열기', width=18, style='Primary.TButton', command=navigate)
    action.pack(side='right')
    hint.pack(side='left')
    listing.bind('<<TreeviewSelect>>', describe)
    listing.bind('<Double-1>', navigate)
    listing.bind('<Return>', navigate)
    render()
    refresh()
    return win
