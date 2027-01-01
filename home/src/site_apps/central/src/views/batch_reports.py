"""Central batch reporting. Tk owns the dialogs and the worker owns file I/O."""
from site_apps.central.src.views.date_controls import MonthPicker, report_date
from site_apps.central.src.views.desktop_theme import report_toolbar
from functools import partial
import json
import os
from pathlib import Path
from queue import Empty, Queue
from threading import Thread, Event
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

from site_apps.central.src.data_sync import get_history_path
from site_apps.central.src.services.batch_reports import DAILY_SCOPES, REPORTS, build, new_folder, plan, run_batch
from site_apps.central.src.services.monthly_template import last_template, remember_monthly_output
from site_apps.central.src.services.work_overview import collect_overview, report_cross_checks, snapshot
from site_apps.central.src.views.pnl_dashboard_tab import load_dashboard_sources


def open_batch(app, parent, month):
    existing = getattr(app, 'batch_window', None)
    if existing is not None and existing.winfo_exists():
        existing.lift()
        return existing
    win = app.batch_window = tk.Toplevel(parent)
    win.title('중앙지사 · 보고서 일괄 출력')
    win.transient(parent)
    win.geometry(f'{min(940, win.winfo_screenwidth()-50)}x{min(740, win.winfo_screenheight()-90)}')
    win.minsize(760, 550)
    win.grab_set()
    form = ttk.Frame(win, padding=(14, 8))
    form.pack(fill='both', expand=True)
    footer = ttk.Frame(form)
    footer.pack(side='bottom', fill='x', pady=(8, 0))
    note = tk.StringVar(win, '저장 자료 기준  ·  재출력 시 새 폴더 생성')
    head = report_toolbar(form, '보고서 일괄 출력', note)
    fields = {}
    controls = []

    def entry(parent, key, width):
        widget = ttk.Entry(parent, textvariable=fields[key], width=width)
        controls.append(widget)
        return widget

    period = MonthPicker(head, month)
    controls.extend(period.controls)
    grid = ttk.Frame(form)
    grid.pack(fill='x', pady=5)
    grid.columnconfigure(1, weight=1)
    for i, label in enumerate(('보고서', '출력 범위', 'Excel', 'PDF')):
        tk.Label(grid, text=label, font=('맑은 고딕', 10, 'bold'), fg='#17456A', bg='#E6EFF8',
                 anchor='w' if i < 2 else 'center', padx=8, pady=4).grid(row=0, column=i, sticky='ew')
    notes = ('조회 월 실적', '첫 기록부터 조회 월 말까지', DAILY_SCOPES['month'],
             '첫 기록부터 조회 월 말까지', '작업이 있는 주별 · 월 경계에서 분할',
             '조회 월의 회차와 라인을 미리보기에서 선택')
    daily_scope_by_label = {label: key for key, label in DAILY_SCOPES.items()}
    fields['daily_scope'] = tk.StringVar(win, DAILY_SCOPES['month'])
    choices = {}
    daily_scope_box = None
    for n, (key, title) in enumerate(REPORTS.items(), 1):
        ttk.Label(grid, text=f'{n:02}  {title}').grid(row=n, column=0, sticky='w', padx=8, pady=1)
        if key == 'daily':
            daily_scope_box = ttk.Combobox(
                grid,
                textvariable=fields['daily_scope'],
                values=tuple(DAILY_SCOPES.values()),
                state='readonly',
                width=40,
                font=('맑은 고딕', 10),
            )
            daily_scope_box.grid(row=n, column=1, sticky='w', padx=8, pady=1)
            controls.append(daily_scope_box)
        else:
            ttk.Label(grid, text=notes[n-1], font=('맑은 고딕', 10)).grid(row=n, column=1, sticky='w', padx=8)
        choices[key] = {}
        for col, ext in enumerate(('xlsx', 'pdf'), 2):
            if key == 'weekly' and ext == 'pdf':
                ttk.Label(grid, text='—').grid(row=n, column=col)
                continue
            var = choices[key][ext] = tk.BooleanVar(win, n <= 4 and ext == 'xlsx')
            check = ttk.Checkbutton(grid, variable=var)
            check.grid(row=n, column=col, padx=14)
            controls.append(check)

    if daily_scope_box is not None:
        def _on_daily_scope_selected(_event=None):
            if fields['daily_scope'].get() == DAILY_SCOPES['cumulative']:
                choices['daily']['pdf'].set(True)
        daily_scope_box.bind('<<ComboboxSelected>>', _on_daily_scope_selected, add='+')

    selection = tk.StringVar(win)

    def summarize(*_):
        excel = sum(row['xlsx'].get() for row in choices.values())
        pdf = sum(row['pdf'].get() for row in choices.values() if 'pdf' in row)
        selected = sum(any(flag.get() for flag in row.values()) for row in choices.values())
        selection.set(f'선택한 보고서 {selected}종  ·  Excel {excel}종  ·  PDF {pdf}종'
                      if selected else '출력할 보고서의 Excel 또는 PDF를 선택하세요.')

    for row in choices.values():
        for flag in row.values():
            flag.trace_add('write', summarize)
    summarize()
    tk.Label(form, textvariable=selection, anchor='w', padx=8, pady=4, bg='#E6EFF8',
             fg='#17456A', font=('맑은 고딕', 10, 'bold')).pack(fill='x', pady=(0, 6))
    paths = ttk.Frame(form)
    paths.pack(fill='x')
    paths.columnconfigure(1, weight=1)

    def browse(key):
        if key == 'base':
            path = filedialog.askdirectory(parent=win, title='보고서 저장 상위 폴더')
        else:
            path = filedialog.askopenfilename(parent=win, filetypes=[
                ('Excel', '*.xlsx' if key == 'template' else '*.xlsx *.xls')])
        if path:
            fields[key].set(path)

    for row, (key, caption, initial) in enumerate((
            ('base', '저장 폴더', ''), ('template', '월간 양식', last_template()),
            ('owner', '발주자 자료 (선택)', ''))):
        fields[key] = tk.StringVar(win, initial)
        ttk.Label(paths, text=caption).grid(row=row, column=0, sticky='w')
        entry(paths, key, 40).grid(row=row, column=1, sticky='ew', padx=6, pady=2)
        select = ttk.Button(paths, text='선택', width=7, style='Info.TButton', command=partial(browse, key))
        select.grid(row=row, column=2)
        controls.append(select)
    meta = ttk.Frame(form)
    meta.pack(fill='x', pady=6)
    fields['doc'] = tk.StringVar(win, '01')
    ttk.Label(meta, text='문서번호').pack(side='left')
    entry(meta, 'doc', 6).pack(side='left', padx=(5, 12))
    ttk.Label(meta, text='작성일').pack(side='left')
    date_controls = report_date(meta, period)
    created = date_controls[0]
    controls.extend(date_controls)
    fields['project'] = tk.StringVar(win)
    ttk.Label(meta, text='주간보고 공사명').pack(side='left', padx=(10, 5))
    entry(meta, 'project', 16).pack(side='left', expand=True, fill='x')

    status = tk.StringVar(win, '출력 전에 선택 월의 마감 항목을 확인합니다.')
    ttk.Label(form, textvariable=status, foreground='#18568B').pack(anchor='w')
    bar = ttk.Progressbar(head)
    bar.pack(side='right', fill='x', expand=True, padx=(20, 0))
    log = ScrolledText(form, height=5, width=60, font=('맑은 고딕', 10), wrap='word', state='disabled',
                       relief='flat', background='#F4F7FA', padx=10, pady=6, spacing3=3)
    log.pack(fill='both', expand=True)
    log.tag_configure('error', foreground='#972433')
    log.tag_configure('ok', foreground='#125744')

    def append(text, tag=''):
        log.configure(state='normal')
        log.insert('end', text + '\n', tag)
        log.see('end')
        log.configure(state='disabled')

    def open_folder():
        try:
            os.startfile(folder)
        except OSError as exc:
            messagebox.showerror('폴더 열기', str(exc), parent=win)

    folder = None
    closed = Event()
    def destroyed(event):
        if event.widget is win:
            closed.set()
            try:
                win.grab_release()
            except tk.TclError:
                pass
            app.batch_export_active = False
            app.batch_window = None
    win.bind('<Destroy>', destroyed, add='+')
    win.protocol('WM_DELETE_WINDOW', lambda: win.destroy() if not app.batch_export_active else
                 messagebox.showinfo('일괄 출력', '출력이 끝난 후 닫아 주세요.', parent=win))

    def busy(active):
        app.batch_export_active = active
        for widget in controls:
            widget.state(['disabled' if active else '!disabled'])

    def start():
        nonlocal folder
        opts = {key: value.get().strip() for key, value in fields.items()}
        ym = opts['month'] = period.get()
        opts['created'] = created.get_date().strftime('%Y. %m. %d.')
        daily_scope = daily_scope_by_label.get(opts.get('daily_scope'), 'month')
        formats = {key: tuple(ext for ext, var in values.items() if var.get())
                   for key, values in choices.items()}
        try:
            if not any(formats.values()):
                raise ValueError('출력할 보고서와 파일 형식을 선택해 주세요.')
            if not opts['base'] or not Path(opts['base']).is_dir():
                raise ValueError('저장할 상위 폴더를 선택해 주세요.')
            if formats['weekly'] and not opts['project']:
                raise ValueError('주간보고서에 표시할 공사명을 입력해 주세요.')
            if formats['month'] or formats['cumulative']:
                if not Path(opts['template']).is_file():
                    raise ValueError('월간진도보고서 엑셀 양식을 선택해 주세요.')
                if opts['owner'] and not Path(opts['owner']).is_file():
                    raise ValueError('발주자 보고 파일을 확인해 주세요.')
            data = snapshot(app)
        except Exception as exc:
            messagebox.showwarning('출력 설정 확인', str(exc), parent=win)
            return
        busy(True)
        folder = None
        show.state(['disabled'])
        log.configure(state='normal')
        log.delete('1.0', 'end')
        log.configure(state='disabled')
        status.set('월 마감 자료 확인 중…')
        bar.configure(value=0, maximum=1)
        messages = Queue()
        totals = [0, 0]

        def ask(kind, payload):
            response = Queue()
            messages.put((kind, (payload, response)))
            while not closed.is_set():
                try:
                    return response.get(timeout=.2)
                except Empty:
                    continue
            return None

        def worker():
            def notify(text):
                messages.put(('stage', text))

            def finished(job, path, issue):
                messages.put(('file', (path, issue)))
                if job.key == 'month' and path.suffix == '.xlsx' and not issue:
                    try:
                        remember_monthly_output(ym, path)
                    except Exception as exc:
                        messages.put(('note', f'월간보고서 경로 기록 실패 · {exc}'))

            try:
                source = Path(get_history_path())
                opts['history_path'] = str(source)
                raw = source.read_bytes()
                history = json.loads(raw)
                jobs = list(plan(ym, history, formats, daily_scope=daily_scope))
                if not jobs:
                    raise ValueError('선택한 기간에 저장된 작업일보가 없어 출력할 보고서가 없습니다.')
                total = sum(len(job.formats) for job in jobs)
                checks = collect_overview(data, ym, load_dashboard_sources)
                warnings = [f'{title} · {state}' for key, (title, state, _, _, warn) in checks.items()
                            if warn and key not in ('stock', 'ledger', 'report')]
                if not ask('review', (warnings, total)):
                    return
                if formats['claim']:
                    opts['claim'] = ask('claim', history)
                    if not opts['claim']:
                        return
                opts['cross_checks'] = partial(report_cross_checks, data)
                if source.read_bytes() != raw:
                    raise ValueError('마감 점검 중 작업일보가 변경되었습니다. 다시 시작해 주세요.')
                root = new_folder(opts['base'], ym)
                messages.put(('folder', root))

                def write(job, output, progress):
                    if job.key in ('month', 'cumulative') and source.read_bytes() != raw:
                        raise ValueError('작업일보가 변경되어 월간보고서를 건너뜁니다. 다시 출력해 주세요.')
                    def confirm(issues, latest):
                        return ask('checks', (job.key, issues, latest))
                    build(job, output, opts, history, progress, confirm)

                run_batch(root, jobs, write, notify, finished)
            except Exception as exc:
                messages.put(('failure', str(exc)))
            finally:
                messages.put(('done', None))

        def poll():
            nonlocal folder
            while True:
                try:
                    kind, payload = messages.get_nowait()
                except Empty:
                    win.after(60, poll)
                    return
                if kind in ('review', 'claim', 'checks'):
                    values, response = payload
                    answer = None
                    try:
                        if kind == 'review':
                            warnings, total = values
                            bar.configure(maximum=total)
                            text = '\n'.join(warnings) or '추가 확인 항목이 없습니다.'
                            append(text)
                            answer = messagebox.askyesno('월 마감 점검', f'{ym} · 출력 예정 {total}개\n\n{text}\n\n출력을 진행할까요?', parent=win)
                        elif kind == 'claim':
                            from site_apps.central.src.section_line_billing_dialog import SectionLineBillingDialog
                            dialog = SectionLineBillingDialog(win, history=values, batch_month=ym)
                            win.wait_window(dialog)
                            answer = dialog.batch_result
                        else:
                            from site_apps.central.src.daily_work_log_tab import DailyWorkLogTab
                            answer = DailyWorkLogTab._confirm_monthly_checks(win, ym, *values)
                    except Exception as exc:
                        append(str(exc), 'error')
                    finally:
                        response.put(answer)
                        if win.winfo_exists():
                            win.grab_set()
                elif kind == 'folder':
                    folder = payload
                    append(str(folder))
                    show.state(['!disabled'])
                elif kind == 'stage':
                    status.set(f'{sum(totals)}/{int(bar["maximum"])}  ·  {payload}')
                elif kind == 'file':
                    path, issue = payload
                    totals[bool(issue)] += 1
                    bar.configure(value=sum(totals))
                    append(f'실패  {path.name}\n{issue}' if issue else f'완료  {path.name}', 'error' if issue else 'ok')
                elif kind == 'note':
                    append(payload, 'error')
                elif kind == 'failure':
                    append('출력 중단 · ' + payload, 'error')
                    status.set('출력 중단 · 아래 내용을 확인해 주세요.')
                elif kind == 'done':
                    busy(False)
                    if folder:
                        status.set(f'일괄 출력 완료   ·   성공 {totals[0]}개   ·   실패 {totals[1]}개')
                    elif status.get().startswith('월 마감'):
                        status.set('출력을 취소했습니다.')
                    return

        try:
            Thread(target=worker, name='central-batch', daemon=False).start()
        except RuntimeError as exc:
            busy(False)
            status.set(str(exc))
            return
        win.after(60, poll)

    app.batch_export_active = False
    show = ttk.Button(footer, text='저장 폴더 열기', width=18, style='Action.TButton', command=open_folder, state='disabled')
    show.pack(side='left')
    run = ttk.Button(footer, text='마감 점검 후 출력', width=18, style='Primary.TButton', command=start)
    run.pack(side='right')
    controls.append(run)
    return win
