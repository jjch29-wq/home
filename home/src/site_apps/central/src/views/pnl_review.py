"""Central P&L review, using the same inputs and cost rules as the dashboard."""
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.pnl_dashboard_service import build_pnl_report
from site_apps.central.src.services.pnl_review import budget_comparison, monthly_changes, review_issues


def money(amount, signed=False):
    if amount is None:
        return '—'
    return f'{amount:+,}' if signed else f'{amount:,}'


def open_pnl_review(dashboard, target_month=None):
    win = tk.Toplevel(dashboard)
    win.title('중앙지사 · 손익 및 실행예산 분석')
    win.transient(dashboard.winfo_toplevel())
    win.geometry(f'{min(1100, win.winfo_screenwidth()-50)}x{min(700, win.winfo_screenheight()-90)}')
    body = ttk.Frame(win, padding=12)
    body.pack(fill='both', expand=True)
    bar = ttk.Frame(body)
    bar.pack(fill='x', pady=(0, 8))
    ttk.Label(bar, text='단위 원   ·   월별 손익은 중앙지사 전체, 실행예산은 선택한 현장의 저장 내역입니다.').pack(side='left')
    tabs = ttk.Notebook(body)
    tabs.pack(fill='both', expand=True)
    checks, budget, trend = [ttk.Frame(tabs, padding=10) for _ in range(3)]
    for page, title in zip((checks, budget, trend), ('단가·원가 확인', '실행예산 대비 실적', '월별 손익 변동')):
        tabs.add(page, text=title)

    def table(parent, columns, height=10):
        frame = ttk.Frame(parent)
        frame.pack(fill='both', expand=True, pady=5)
        tree = ttk.Treeview(frame, show='headings', columns=list(columns), height=height, selectmode='browse')
        for key, width in columns.items():
            tree.heading(key, text=key)
            tree.column(key, width=width, minwidth=width, anchor='center')
        for side, axis, orient in [('right', 'y', 'vertical'), ('bottom', 'x', 'horizontal')]:
            scroll = ttk.Scrollbar(frame, command=getattr(tree, axis+'view'), orient=orient)
            tree.configure(**{axis+'scrollcommand': scroll.set})
            scroll.pack(side=side, fill=axis)
        tree.pack(fill='both', expand=True)
        tree.tag_configure('warn', background='#FFF0DA', foreground='#813B00')
        tree.tag_configure('good', foreground='#076648')
        return tree

    def jump(target):
        notebook = dashboard.main_app.notebook
        for tab in notebook.tabs():
            if notebook.tab(tab, 'text') == target:
                notebook.select(tab)
                win.destroy()
                return
        messagebox.showwarning('화면 이동', f'{target} 탭을 찾지 못했습니다.', parent=win)

    filters = ttk.Frame(checks)
    filters.pack(fill='x')
    ttk.Label(filters, text='조회 월').pack(side='left')
    month = ttk.Combobox(filters, width=10, state='readonly')
    month.pack(side='left', padx=6)
    category = ttk.Combobox(filters, width=12, state='readonly')
    category.pack(side='left')
    count = tk.StringVar(win)
    ttk.Label(filters, textvariable=count).pack(side='left', padx=10)
    ttk.Label(checks, text='미작성일도 확인합니다. 행을 더블클릭하면 해당 화면으로 이동하며 입력 중인 날짜와 현장은 바꾸지 않습니다.').pack(anchor='w', pady=5)
    issues = table(checks, {'날짜':110, '분류':100, '확인할 내용':405, '연결 화면':195})
    def visit(event=None):
        selected = issues.selection()
        if selected:
            jump(issues.item(selected[0], 'values')[-1])
    issues.bind('<Double-1>', visit)
    issues.bind('<Return>', visit)
    ttk.Button(filters, text='선택 화면 열기', command=visit).pack(side='right')

    site_bar = ttk.Frame(budget)
    site_bar.pack(fill='x')
    ttk.Label(site_bar, text='저장 현장').pack(side='left')
    site = ttk.Combobox(site_bar, width=30, state='readonly')
    site.pack(side='left', padx=6)
    ttk.Button(site_bar, text='실행예산서 열기', command=lambda: jump('공사실행예산서')).pack(side='right')
    period = tk.StringVar(win)
    ttk.Label(budget, textvariable=period, wraplength=850).pack(anchor='w', pady=6)
    costs = table(budget, {'항목':120, '사전예산':145, '저장 사후원가·실적':165, '실적 − 계획':145, '계획 대비':100, '상태':100})
    ttk.Label(budget, text='실적이 계획보다 크면 차액이 양수입니다. 계획이 0 이하이거나 금액이 없으면 비율을 표시하지 않습니다.').pack(anchor='w')
    scope = tk.StringVar(win)
    ttk.Label(trend, textvariable=scope).pack(anchor='w')
    months = table(trend, {'연월':90, '기성':125, '총원가':125, '손익':125, '전월 대비':120, '잠정 일수':85, '최대 변동 항목':145}, 6)
    explanation = tk.StringVar(win)
    ttk.Label(trend, textvariable=explanation, foreground='#174B72').pack(anchor='w', pady=4)
    factors = table(trend, {'항목':165, '전월':135, '선택 월':135, '손익 기여액':145}, 7)
    changes, saved, checks_data = [], [], []

    def show_issues(event=None):
        issues.delete(*issues.get_children())
        for row in checks_data:
            if month.get() in ('전체', row[0][:7]) and category.get() in ('전체', row[1]):
                issues.insert('', 'end', values=row)
        count.set(f'확인 대상 {len(issues.get_children())}건')

    def show_budget(event=None):
        costs.delete(*costs.get_children())
        if site.current() < 0:
            period.set('저장된 실행예산이 없습니다. 실행예산서에서 계획과 사후원가를 저장해 주세요.')
            return
        record = saved[site.current()]
        data = budget_comparison(record)
        warning = '  ·  사후원가 입력 여부 확인' if all(not r[2] for r in data[:4]) else ''
        period.set(f"공사기간(일)  계획 {record.get('Period', '')} / 실적 {record.get('Actual_Period', '')}  ·  월 필터 미적용{warning}")
        for label, plan, actual, delta, rate, status in data:
            values = (label, money(plan), money(actual), money(delta, True), '—' if rate is None else f'{rate:.1f}%', status)
            costs.insert('', 'end', values=values, tags=('warn',) if status in ('금액 확인', '예산 초과', '계획 미달') else ())

    def show_factors(event=None):
        factors.delete(*factors.get_children())
        if not months.selection():
            explanation.set('표시할 월별 손익 자료가 없습니다.')
            return
        ym, _, _, _, _, impacts = changes[int(months.selection()[0])]
        explanation.set(f'{ym}  ·  직전 달 대비 손익 기여액입니다. 비용이 증가하면 음수로 표시합니다.'
                        if impacts else f'{ym}  ·  직전 달 자료가 없어 증감을 계산하지 않았습니다.')
        for label, before, current, impact in impacts:
            factors.insert('', 'end', values=(label, money(before), money(current), money(impact, True)),
                           tags=('warn',) if impact < 0 else ('good',) if impact else ())

    def refresh():
        indirect = dashboard.include_indirect_var.get()
        unlogged = dashboard.include_unlogged_var.get()
        try:
            history, daily, materials, budgets, settings, vehicles, config, salaries, expected = dashboard._load_sources()
            report = build_pnl_report(history=history, daily_usage_df=daily, materials_df=materials,
                                      billing_config=config, base_salaries=salaries, expected_quantities=expected,
                                      budget_df=budgets, settings_df=settings, vehicles=vehicles,
                                      include_indirect=indirect, include_unlogged_days=True)
            checks_data[:] = review_issues(report, '전체')
            changes[:] = monthly_changes(report['daily_rows'], unlogged)
            saved[:] = budgets.to_dict('records') if budgets is not None else []
        except Exception as error:
            messagebox.showerror('분석 자료 확인', str(error), parent=win)
            return
        options = ['전체', *report['available_months']]
        selected = month.get() or target_month or dashboard.month_var.get()
        month.configure(values=options)
        month.set(selected if selected in options else '전체')
        category.configure(values=['전체', *sorted({r[1] for r in checks_data})])
        category.current(0)
        show_issues()
        sites = [str(r.get('Site', '')) for r in saved]
        previous = site.get()
        site.set('')
        site.configure(values=sites)
        if sites:
            site.current(sites.index(previous) if previous in sites else 0)
        show_budget()
        scope.set(f"본사 간접비 {'포함' if indirect else '제외'}  ·  감독일보 미작성일 {'포함' if unlogged else '제외'}  ·  월을 선택하면 변동 원인을 확인할 수 있습니다.")
        months.delete(*months.get_children())
        for i, (ym, revenue, cost, profit, pending, impacts) in enumerate(changes):
            delta = sum(r[-1] for r in impacts) if impacts else None
            main = impacts[0][0] if impacts and impacts[0][-1] else '—'
            months.insert('', 'end', iid=str(i), values=(ym, money(revenue), money(cost), money(profit),
                          money(delta, True), pending, main), tags=('warn',) if profit < 0 else ())
        if changes:
            months.selection_set(str(next((i for i, row in enumerate(changes) if row[0] == selected), 0)))
        show_factors()

    month.bind('<<ComboboxSelected>>', show_issues)
    category.bind('<<ComboboxSelected>>', show_issues)
    site.bind('<<ComboboxSelected>>', show_budget)
    months.bind('<<TreeviewSelect>>', show_factors)
    ttk.Button(bar, text='다시 조회', command=refresh).pack(side='right')
    refresh()
    return win
