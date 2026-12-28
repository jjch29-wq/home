import tkinter as tk
from tkinter import ttk
import webbrowser

from .supplier_products import ENTRIES

METHODS = ('RT', 'UT', 'PAUT', 'MT', 'PT', 'PMI', 'ET', 'VT', '공명', '온도', '기타', '공통')
NAWOO = '나우'
KDC = '경도양행'
# Supplier, inspection method, kind, name, model, specification, manufacturer, source
PRODUCTS = [
    (NAWOO, 'PAUT', '장비', 'PAUT 장비', 'OmniScan X3', '', 'Olympus', 'pro03'),
    (NAWOO, 'PAUT', '장비', 'PAUT 장비', 'OmniScan MX2', '', 'Olympus', 'pro03'),
    (NAWOO, 'UT', '장비', 'UT 장비', 'EPOCH 650', '', 'Olympus', 'pro03'),
    (NAWOO, 'UT', '장비', 'UT 장비', 'EPOCH 6LT', '', 'Olympus', 'pro03'),
    (NAWOO, 'UT', '장비', 'UT 장비', 'EPOCH 1000 Series', '', 'Olympus', 'pro03'),
    *((NAWOO, 'MT', '장비', '자분탐상기', model, '', '', 'pro05')
      for model in ('MY-1', 'MY-2', 'MY-100')),
    (NAWOO, 'MT', '자재', 'MT약품', '백색페인트', 'NMP-1', '', 'pro05'),
    (NAWOO, 'MT', '자재', 'MT약품', '흑색자분', 'NMP-B', '', 'pro05'),
    (NAWOO, 'MT', '자재', 'MT약품', '형광자분', 'NMP-F', '', 'pro05'),
    *((KDC, 'MT/PT', '장비', '자외선 조사등', model, '', KDC, '학회')
      for model in ('BD-70L', 'BD-80B', 'BD-90B')),
]


PRODUCTS.extend(ENTRIES)


def setup_catalog(app, parent):
    app.registration_methods = {}
    bar = ttk.Frame(parent)
    bar.pack(fill='x', padx=10, pady=4)
    ttk.Button(bar, text='제품 목록에서 선택', command=lambda: choose(app)).pack(side='left')
    ttk.Label(bar, text='검사 방법 (복수 선택)').pack(side='left', padx=10)
    extra = ttk.Frame(parent)
    extra.pack(fill='x', padx=10)
    for method in METHODS:
        flag = tk.BooleanVar(master=bar)
        app.registration_methods[method] = flag
        ttk.Checkbutton(bar if method in METHODS[:6] else extra, text=method, variable=flag).pack(side='left', padx=3)


def choose(app):
    win = tk.Toplevel(app.registration_window)
    win.title('신규 등록 · 공급사 제품 목록')
    win.transient(app.registration_window)
    bar = ttk.Frame(win)
    bar.pack(fill='x', padx=12, pady=10)
    supplier = ttk.Combobox(bar, values=['전체', NAWOO, KDC], state='readonly', width=12)
    method = ttk.Combobox(bar, values=['전체', *METHODS], state='readonly', width=10)
    query = ttk.Entry(bar, width=30)
    for box in (supplier, method):
        box.current(0)
        box.pack(side='left', padx=4)
    ttk.Label(bar, text='검색').pack(side='left', padx=5)
    query.pack(side='left', fill='x', expand=True)
    table = ttk.Treeview(win, columns=('공급사', '검사', '구분', '품목명', '모델명', '규격', '출처'),
                         show='headings', selectmode='browse', height=14)
    for key, width in zip(table['columns'], (85, 70, 55, 140, 165, 95, 100)):
        table.heading(key, text=key)
        table.column(key, width=width, anchor='center')
    table.pack(fill='both', expand=True, padx=12)
    scroll = ttk.Scrollbar(table, orient='vertical', command=table.yview)
    scroll.pack(side='right', fill='y')
    table.configure(yscrollcommand=scroll.set)

    def refresh(event=None):
        table.delete(*table.get_children())
        table.yview_moveto(0)
        for i, product in enumerate(PRODUCTS):
            vendor, methods, kind, name, model, spec, maker, source = product
            if supplier.get() not in ('전체', vendor):
                continue
            if method.get() != '전체' and method.get() not in methods.split('/'):
                continue
            if query.get().strip().casefold() not in ' '.join(product).casefold():
                continue
            table.insert('', 'end', iid=str(i), values=(vendor, methods, kind, name, model, spec,
                                                        '학회 전시자료' if source == '학회' else '공식 홈페이지'))
        win.title(f'공급사 제품 목록 · {supplier.get()} / {method.get()} · {len(table.get_children())}건')

    def apply(event=None):
        if not table.selection():
            return
        vendor, methods, kind, name, model, spec, maker, _ = PRODUCTS[int(table.selection()[0])]
        app.registration_kind.set(kind)
        app._registration_mode()
        for key, flag in app.registration_methods.items():
            flag.set(key in methods.split('/'))
        app.cb_item_name.set(name if kind == '자재' else '')
        app.cb_eq_name.set(name if kind == '장비' else '')
        app.cb_model.set(model)
        app.cb_spec.set(spec)
        app.cb_supplier.set(vendor)
        app.cb_mfr.set(maker)
        app._filter_registration()
        win.destroy()

    def source_page():
        if table.selection():
            source = PRODUCTS[int(table.selection()[0])][-1]
            url = ('https://ksnt.or.kr/Proceedings/2026a/data/2026%20%EC%B6%98%EA%B3%84%20%ED%94%84%EB%A1%9C%EA%B7%B8%EB%9E%A8.pdf#page=21'
                   if source == '학회' else 'https://www.nawoo.com/?wpccategories=' + source)
            if source.startswith('products'):
                url = 'http://www.kdndt.com/products/' + source
            elif source == 'LIBS':
                url = 'https://www.nawoo.com/wp-content/uploads/2021/01/LIBS_Apollo_Single.pdf'
            webbrowser.open(url)

    for box in (supplier, method):
        box.bind('<<ComboboxSelected>>', refresh)
    query.bind('<KeyRelease>', refresh)
    table.bind('<Double-1>', apply)
    ttk.Button(win, text='출처 열기', command=source_page).pack(side='left', padx=12, pady=10)
    ttk.Button(win, text='선택한 제품 적용', command=apply).pack(side='right', padx=12, pady=10)
    selected = [key for key, flag in app.registration_methods.items() if flag.get()]
    if len(selected) == 1:
        method.set(selected[0])
    refresh()
    win.grab_set()
