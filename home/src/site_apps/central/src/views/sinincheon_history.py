"""Query-only controls for Sinincheon daily records."""
from datetime import date, timedelta
import tkinter as tk
from tkinter import ttk


FILTERS = (
    ('company', '업체'), ('site', '현장'), ('material', '자재'), ('equipment', '장비'),
    ('worker', '작업자'), ('vehicle', '차량'), ('shift', '분류'), ('method', '검사방법'),
)


def apply_period(app, days, today=None):
    end = today or date.today()
    app.ent_daily_start_date.set_date(end - timedelta(days=days - 1))
    app.ent_daily_end_date.set_date(end)
    app.update_daily_usage_view()


def conditions(app):
    found = []
    for key, title in FILTERS:
        widget = getattr(app, 'cb_daily_filter_' + key, None)
        value = widget.get().strip() if widget is not None else ''
        if value and value != '전체':
            found.append((key, title, value))
    search = app.daily_search.get().strip()
    if search:
        found.append(('search', '검색', search))
    return found


def clear(app, key=None):
    for name, _ in FILTERS:
        widget = getattr(app, 'cb_daily_filter_' + name, None)
        if widget is not None and key in (None, name):
            widget.set('전체')
    if key in (None, 'search'):
        app.daily_search.delete(0, 'end')
    if key in (None, 'company'):
        sites = set(getattr(app, 'sites', []))
        if 'Site' in app.daily_usage_df:
            sites.update(app.daily_usage_df['Site'].dropna().astype(str).str.strip())
        app.cb_daily_filter_site['values'] = ['전체'] + sorted(sites - {'', '전체'})
    app.update_daily_usage_view()


def show_result(app, count, invalid=False):
    active = conditions(app)
    app.daily_condition_menu.configure(text=f'조건 해제 ({len(active)})',
                                       state='normal' if active else 'disabled')
    if invalid:
        text = '시작일이 종료일보다 늦습니다. 조회 기간을 확인하세요.'
    elif not count:
        text = '조회 결과가 없습니다. 기간을 늘리거나 조건을 해제하세요.'
    else:
        text = f'{count:,}건  ·  ' + ('  /  '.join(f'{label} {value}' for _, label, value in active)
                                     or '기간 내 전체 기록')
    app.daily_condition_status.configure(text=text, foreground='#18568B' if count else '#972433')


def add_controls(app, parent):
    row = ttk.Frame(parent)
    row.pack(fill='x', pady=2)
    for label, days in [('오늘', 1), ('최근 7일', 7), ('최근 30일', 30)]:
        ttk.Button(row, text=label, width=8, command=lambda n=days: apply_period(app, n)).pack(side='left', padx=2)
    ttk.Label(row, text='차량').pack(side='left', padx=(10, 3))
    def vehicles():
        values = set(getattr(app, 'vehicles', []))
        if '차량번호' in app.daily_usage_df:
            values.update(app.daily_usage_df['차량번호'].dropna().astype(str).str.strip())
        vehicle['values'] = ['전체'] + sorted(values - {'', '전체'})

    vehicle = app.cb_daily_filter_vehicle = ttk.Combobox(row, width=12, values=['전체'], postcommand=vehicles)
    vehicle.set('전체')
    vehicle.pack(side='left')
    for event in ('<Return>', '<<ComboboxSelected>>'):
        vehicle.bind(event, lambda e: app.update_daily_usage_view())
    button = app.daily_condition_menu = ttk.Menubutton(row, text='조건 해제 (0)', state='disabled')
    menu = tk.Menu(button, tearoff=False)

    def populate():
        menu.delete(0, 'end')
        for key, title, value in conditions(app):
            menu.add_command(label=f'{title} · {value[:50]} 해제', command=lambda k=key: clear(app, k))
        menu.add_separator()
        menu.add_command(label='기간 유지하고 조건 모두 해제', command=lambda: clear(app))

    menu.configure(postcommand=populate)
    button.configure(menu=menu)
    button.pack(side='left', padx=8)
    app.daily_condition_status = ttk.Label(row, text='Ctrl+F 검색  ·  Esc 검색어 지우기', width=1)
    app.daily_condition_status.pack(side='left', fill='x', expand=True)

    def submit(event):
        # The exporter treats an automatically selected row as an explicit selection.
        app.update_daily_usage_view()
        return 'break'

    app.daily_search.bind('<Return>', submit)
