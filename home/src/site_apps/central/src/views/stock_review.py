"""Inventory review window with material and daily transaction views."""
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.models.stock_review import review_stock


def open_stock_review(app):
    win = tk.Toplevel(app.root)
    win.title('중앙지사 · 입출고 및 재고 검증')
    win.transient(app.root)
    win.geometry(f'{min(1250, win.winfo_screenwidth()-50)}x{min(750, win.winfo_screenheight()-80)}')
    body = ttk.Frame(win, padding=12)
    body.pack(fill='both', expand=True)
    toolbar = ttk.Frame(body)
    toolbar.pack(fill='x')
    query = tk.StringVar(win)
    issues = tk.BooleanVar(win)
    status = tk.StringVar(win)
    rows, events = [], []
    ttk.Label(toolbar, text='품목·업체·창고·ID').pack(side='left')
    ttk.Entry(toolbar, textvariable=query, width=24).pack(side='left', padx=6)
    ttk.Label(body, textvariable=status, foreground='#164E74').pack(anchor='w', pady=6)
    tabs = ttk.Notebook(body)
    tabs.pack(fill='both', expand=True)

    def table(title, columns):
        page = ttk.Frame(tabs)
        tabs.add(page, text=title)
        tree = ttk.Treeview(page, columns=list(columns), show='headings', selectmode='browse')
        for name, width in columns.items():
            tree.heading(name, text=name)
            tree.column(name, width=width, minwidth=width, anchor='center')
        tree.tag_configure('warn', background='#FFF0D6', foreground='#793B00')
        for orient, side, axis in [('vertical', 'right', 'y'), ('horizontal', 'bottom', 'x')]:
            bar = ttk.Scrollbar(page, orient=orient, command=getattr(tree, axis+'view'))
            tree.configure(**{axis+'scrollcommand': bar.set})
            bar.pack(side=side, fill=axis)
        tree.pack(fill='both', expand=True)
        return tree

    stock = table('품목별 재고', {'품목 / 모델':190, '업체':85, '창고':80, '현재고':75, '하한':60,
                  '최근 30일 사용':110, '최근 입고일':105, '확인 사항':185, '단위':60, 'ID':85})
    history = table('날짜별 입출고·사용', {'날짜':104, '현장':120, '품목 / 모델':165, '수동 입고':82,
                    '수동 출고':82, '일일 사용':82, '자동 대상':82, '자동 기록':82, '확인 사항':140, 'ID':80})
    ttk.Label(body, text='품목을 더블클릭하면 해당 이력만 조회합니다. 자동 기록은 대조용이며 재고에서 다시 빼지 않습니다.').pack(anchor='w', pady=4)
    ttk.Label(body, text='30일 예상은 최근 30일 사용량이 반복되고 추가 입출고가 없다고 가정합니다. 하한 미설정 시 기존 재주문 기준 10을 적용합니다.').pack(anchor='w')
    footer = ttk.Frame(body)
    footer.pack(side='bottom', fill='x', pady=5)
    details = tk.Text(footer, height=5, wrap='word', state='disabled', background='#F4F7FA', padx=8, pady=4)
    scrollbar = ttk.Scrollbar(footer, command=details.yview)
    scrollbar.pack(side='right', fill='y')
    details.configure(yscrollcommand=scrollbar.set)
    details.pack(fill='x', expand=True)
    selected_id = None

    def show(text):
        details.configure(state='normal')
        details.delete('1.0', 'end')
        details.insert('end', text)
        details.configure(state='disabled')

    def name(r):
        return ' / '.join(filter(None, (r.get('name'), r.get('model'))))

    def render(*args):
        stock.delete(*stock.get_children())
        history.delete(*history.get_children())
        show('')
        term = query.get().strip().casefold()
        by_id = {r['mid']: r for r in rows}
        def matches(row):
            return term in ' '.join(str(row.get(k, '')) for k in ('mid', 'name', 'model', 'company', 'warehouse')).casefold()
        def insert(tree, i, row, values):
            flags = row['flags']
            tree.insert('', 'end', iid=str(i), values=values, tags=('warn',) if flags else ())
        for i, r in enumerate(rows):
            if not matches(r) or (issues.get() and not r['flags']):
                continue
            insert(stock, i, r, (name(r), r['company'], r['warehouse'], f"{r['current_stock']:g}",
                                 f"{r['limit']:g}", f"{r['recent']:g}", r['last_in'] or '—',
                                 ' · '.join(r['flags']) or '—', r['unit'], r['mid']))
        for i, e in enumerate(events):
            if selected_id is not None and e['mid'] != selected_id:
                continue
            mat = by_id.get(e['mid'], {})
            if issues.get() and not e['flags']:
                continue
            if not matches(mat) and term not in (str(e['mid']) + e['orphan'] + e['site'] + ' '.join(e['notes'])).casefold():
                continue
            insert(history, i, e, (e['day'] or '—', e['site'], name(mat) or e['orphan'],
                                   *(f"{e[k]:g}" for k in ('incoming', 'manual', 'used', 'expected', 'auto')),
                                   ' · '.join(e['flags']) or '—', e['mid'] or '—'))
        scope = f'품목 ID {selected_id}' if selected_id is not None else '전체 품목'
        status.set(f"표시 품목 {len(stock.get_children())}개  ·  이력 {len(history.get_children())}건 ({scope})"
                   f"  ·  전체 미연결 {sum('품목 미연결' in e['flags'] for e in events)}건"
                   f"  ·  자동 차감 차이 {sum('자동 차감 차이' in e['flags'] for e in events)}건")

    def describe(event=None):
        tree = stock if tabs.index('current') == 0 else history
        if not tree.selection():
            show('')
            return
        i = int(tree.selection()[0])
        if tree is stock:
            r = rows[i]
            show(f"{name(r)}  ·  {r['company']}  ·  {r['warehouse']}\n"
                 f"기초 {r['stored_qty']:g} + 입고 {r['in_qty']:g} − 수동 출고 {r['out_qty']:g} "
                 f"− 일일 사용 {r['daily_qty']:g} − 약품 사용 {r['ndt_usage']:g} = 현재고 {r['current_stock']:g} {r['unit']}")
        else:
            e = events[i]
            show('\n'.join([f"{e['day']}  {e['site']}  ·  자동 기록 − 대상 {e['auto']-e['expected']:+g}", *e['notes']]))

    def drill(event):
        nonlocal selected_id
        iid = stock.identify_row(event.y)
        if iid:
            selected_id = rows[int(iid)]['mid']
            issues.set(False)
            render()
            tabs.select(1)

    def reset():
        nonlocal selected_id
        selected_id = None
        issues.set(False)
        query.set('')

    def refresh():
        try:
            rows[:], events[:] = review_stock(app)
        except Exception as exc:
            messagebox.showerror('재고 검증 실패', str(exc), parent=win)
            return
        reset()

    stock.bind('<Double-1>', drill)
    for tree in (stock, history):
        tree.bind('<<TreeviewSelect>>', describe)
    tabs.bind('<<NotebookTabChanged>>', describe)
    query.trace_add('write', render)
    ttk.Checkbutton(toolbar, text='확인 필요만', variable=issues, command=render).pack(side='left')
    ttk.Button(toolbar, text='전체 보기', command=reset).pack(side='left', padx=6)
    ttk.Button(toolbar, text='다시 계산', command=refresh).pack(side='right')
    refresh()
    return win
