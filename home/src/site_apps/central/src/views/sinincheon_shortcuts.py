"""Keyboard navigation and non-mutating data checks for the Sinincheon desktop."""
import re
import tkinter as tk
from tkinter import ttk, messagebox


ALIASES = {
    '현재 재고 현황': '자재 재고조회 재고관리',
    '데이터 가져오기/내보내기': '엑셀 불러오기 내보내기',
    '입출고 관리': '입고 출고 거래',
    '현장별 일일 사용량 기입': '일일입력 일일기록입력 작업입력 사용량입력',
    '현장 일일기록 조회 및 관리': '일일조회 기록조회 이력 수정 삭제',
    '작업/감독일보': '작업일보 감독일보 보고서',
    '월별 집계': '월간 월집계 월마감',
    '기성 정산 (NDT)': '청구 기성금 정산',
    '공사실행예산서': '예산 원가',
}


def matches(notebook, query):
    def clean(text):
        return re.sub(r'[\W_]+', '', text.casefold())
    words = [clean(word) for word in query.split()]
    found = []
    for tab in notebook.tabs():
        if notebook.tab(tab, 'state') != 'normal':
            continue
        name = notebook.tab(tab, 'text')
        terms = [clean(name)] + [clean(a) for a in ALIASES.get(name, '').split()]
        if all(any(word in term for term in terms) for word in words):
            found.append((tab, name))
    return found


def open_search(app):
    active = getattr(app, '_screen_search', None)
    if active is not None and active.winfo_exists():
        active.lift()
        active.focus_set()
        return 'break'
    book = app.notebook
    dialog = tk.Toplevel(app.root)
    app._screen_search = dialog
    dialog.title('신인천 · 화면 찾기')
    dialog.transient(app.root)
    dialog.resizable(False, False)
    frame = ttk.Frame(dialog, padding=16)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text='어떤 화면으로 이동할까요?', font=('Malgun Gothic', 12, 'bold')).pack(anchor='w')
    ttk.Label(frame, text='화면 이름이나 업무를 입력하세요. 예) 일일입력, 작업일보, 청구').pack(anchor='w', pady=(4, 10))
    query = tk.StringVar(dialog)
    entry = ttk.Entry(frame, textvariable=query, width=48, font=('Malgun Gothic', 11))
    entry.pack(fill='x')
    results = tk.Listbox(frame, height=10, exportselection=False, activestyle='none',
                         font=('Malgun Gothic', 11), selectbackground='#18568B',
                         selectforeground='white', relief='solid', bd=1)
    results.pack(fill='x', pady=10)
    footer = ttk.Frame(frame)
    footer.pack(fill='x')
    hint = ttk.Label(footer)
    hint.pack(side='left')
    options = []

    def update(*_):
        options[:] = matches(book, query.get())
        results.delete(0, 'end')
        for tab, name in options:
            results.insert('end', '  ' + name + ('    · 현재 화면' if tab == book.select() else ''))
        if options:
            results.selection_set(0)
            results.activate(0)
        go.configure(state='normal' if options else 'disabled')
        hint.configure(text=f'{len(options)}개  ·  ↑ ↓ 선택   Enter 이동   Esc 닫기'
                       if options else '일치하는 화면이 없습니다. 검색어를 줄여 보세요.')

    def move(step):
        if options:
            pos = (results.curselection() or (0,))[0]
            pos = (pos + step) % len(options)
            results.selection_clear(0, 'end')
            results.selection_set(pos)
            results.activate(pos)
            results.see(pos)
        return 'break'

    def select(event=None):
        if results.curselection():
            tab = options[results.curselection()[0]][0]
            if tab not in book.tabs() or book.tab(tab, 'state') != 'normal':
                update()
            else:
                dialog.destroy()
                book.select(tab)
                book.focus_set()
        return 'break'

    go = ttk.Button(footer, text='이동', command=select, style='Primary.TButton')
    go.pack(side='right')
    entry.bind('<Down>', lambda e: move(1))
    entry.bind('<Up>', lambda e: move(-1))
    results.bind('<Double-1>', select)
    dialog.bind('<Return>', select)
    dialog.bind('<Escape>', lambda e: dialog.destroy())
    query.trace_add('write', update)
    update()
    dialog.update_idletasks()
    x = app.root.winfo_rootx() + (app.root.winfo_width() - dialog.winfo_reqwidth()) // 2
    y = app.root.winfo_rooty() + max(0, (app.root.winfo_height() - dialog.winfo_reqheight()) // 3)
    dialog.geometry(f'+{x}+{y}')
    entry.focus_set()
    return 'break'


def check_input(app):
    from ..services.sinincheon_validation import inspect_rows, summary
    try:
        issues = inspect_rows(app.materials_df, app.transactions_df, app.daily_usage_df)
    except Exception as exc:
        messagebox.showerror('자료 검사 실패', str(exc), parent=app.root)
        return
    note = '목록에 반영된 자재·입출고·일일기록을 검사했습니다. 입력 중인 폼은 제외됩니다.'
    if issues:
        messagebox.showwarning('자료 검사 결과', f'{note}\n\n{summary(issues)}', parent=app.root)
    else:
        messagebox.showinfo('자료 검사 결과', f'{note}\n\n검사 항목에서 누락이나 중복이 발견되지 않았습니다.', parent=app.root)


def add_shortcuts(app, banner, status, open_recovery):
    ttk.Button(banner, text='화면 찾기   Ctrl+K', command=lambda: open_search(app)).pack(
        side='right', padx=8, pady=2)
    app.root.bind('<Control-k>', lambda event: open_search(app), add='+')
    ttk.Button(status, text='복구 센터', command=open_recovery).pack(side='right')
    from .sinincheon_changes import open_changes
    ttk.Button(status, text='변경 비교', command=lambda: open_changes(app)).pack(side='right', padx=3)
    ttk.Button(status, text='자료 검사', command=lambda: check_input(app)).pack(side='right', padx=5)
    app._save_summary = ttk.Label(status, font=('Malgun Gothic', 9, 'bold'))
    app._save_summary.pack(side='left', fill='x', expand=True)


def update_status(app, sync, save):
    if getattr(app, '_inventory_load_failed', False):
        text, color = '저장 차단 · 복구 센터에서 이력을 확인하세요', '#972433'
    elif getattr(app, '_refresh_notice', ''):
        text, color = app._refresh_notice + ' · 변경 비교', '#972433'
    elif save.startswith('실패'):
        text, color = '저장 실패 · 입력 내용을 보존하고 복구 센터를 확인하세요', '#972433'
    elif getattr(app, '_inventory_backup_failed', False):
        text, color = '최신 백업 실패 · 자료 백업에서 다시 시도하세요', '#925000'
    else:
        text = '마지막 저장  ' + (save.removeprefix('완료 ') if save.startswith('완료') else save)
        color = '#176446' if save.startswith('완료') else '#43546A'
    app._save_summary.configure(text=f'{text}     |     마지막 동기화  {sync}', foreground=color)
