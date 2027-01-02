"""Read-only monthly overview opened from the Sinincheon history tab."""
from calendar import Calendar
from datetime import date
import tkinter as tk
from tkinter import ttk, messagebox

from ..services.sinincheon_calendar import summarize, shift_month, month_range
from .sinincheon_history import clear
from .sinincheon_layout import fit_window


def open_calendar(app):
    existing = getattr(app, '_work_calendar', None)
    if existing is not None and existing.winfo_exists():
        existing.deiconify()
        existing.lift()
        existing.refresh()
        return existing
    app._work_calendar = WorkCalendar(app)
    return app._work_calendar


class WorkCalendar(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.tab_daily_usage_query.winfo_toplevel())
        self.app = app
        self.month = app.ent_daily_end_date.get_date().replace(day=1)
        self.selected = None
        self.title('신인천 · 월간 작업 현황')
        fit_window(self, 870, 640)
        self.minsize(680, 480)
        self.transient(self.master)
        self.bind('<Escape>', lambda event: self.destroy())
        body = ttk.Frame(self, padding=12)
        body.pack(fill='both', expand=True)
        nav = ttk.Frame(body)
        nav.pack(fill='x')
        ttk.Button(nav, text='이전 달', width=8, command=lambda: self.navigate(-1)).pack(side='left')
        self.heading = ttk.Label(nav, style='PowerHeader.TLabel', anchor='center', width=14)
        self.heading.pack(side='left')
        ttk.Button(nav, text='다음 달', width=8, command=lambda: self.navigate(1)).pack(side='left')
        ttk.Button(nav, text='이번 달', width=8, command=lambda: self.navigate(0)).pack(side='left', padx=5)
        ttk.Button(nav, text='새로고침', command=self.refresh).pack(side='right')
        self.summary = ttk.Label(body, style='PowerGuide.TLabel', anchor='center')
        self.summary.pack(fill='x', pady=(8, 2))
        self.notice = ttk.Label(body, style='PowerNote.TLabel', anchor='center')
        self.notice.pack(fill='x', pady=(0, 5))
        footer = ttk.Frame(body)
        footer.pack(side='bottom', fill='x', pady=(6, 0))
        self.day_button = ttk.Button(footer, text='선택일 조회', style='Primary.TButton',
                                     command=lambda: self.show_records(True))
        self.day_button.pack(side='right')
        self.month_button = ttk.Button(footer, text='월 전체 조회', command=lambda: self.show_records(False))
        self.month_button.pack(side='right', padx=5)
        ttk.Label(footer, style='PowerNote.TLabel',
                  text='조회 시 기존 검색 조건을 해제하고 기간을 바꿉니다.').pack(side='left')
        self.details = ttk.Label(body, anchor='w', justify='left', padding=(6, 5))
        self.details.pack(side='bottom', fill='x')
        self.details.bind('<Configure>', lambda e: self.details.configure(wraplength=max(300, e.width - 20)))
        self.grid_body = ttk.Frame(body)
        self.grid_body.pack(fill='both', expand=True)
        for i, weekday in enumerate('월화수목금토일'):
            self.grid_body.columnconfigure(i, weight=1, uniform='weekday')
            color = ('#18568B' if i == 5 else '#972433' if i == 6 else '#33485C')
            ttk.Label(self.grid_body, text=weekday, foreground=color, anchor='center').grid(
                row=0, column=i, sticky='ew', pady=2)
        self.cells = {}
        self.refresh()

    def navigate(self, delta):
        self.month = shift_month(self.month, delta) if delta else date.today().replace(day=1)
        self.selected = None
        self.refresh()

    def refresh(self):
        for button in self.cells.values():
            button.destroy()
        self.cells.clear()
        self.heading.configure(text=self.month.strftime('%Y년 %m월'))
        self.day_button.state(['disabled'])
        self.month_button.state(['disabled'])
        self.details.configure(text='')
        self.notice.configure(text='')
        try:
            from ..services.sinincheon_refresh import enabled, refresh_external
            if enabled(self.app):
                refresh_external(self.app)
            if getattr(self.app, '_inventory_load_failed', False):
                raise ValueError('자료를 불러오지 못했습니다. 복구 센터에서 상태를 확인하세요.')
            self.data = summarize(self.app.daily_usage_df, self.month)
        except Exception as exc:
            self.summary.configure(text=f'집계 실패 · {exc}', foreground='#972433')
            return
        totals = self.data.totals
        self.summary.configure(text=f'작업일 {len(self.data.days)}일    일일기록 {totals.records:,}건    '
                               f'현장 {len(totals.sites)}곳    성적서번호 빈칸 {totals.blank_reports:,}건',
                               foreground='#18568B')
        note = '현재 불러온 일일기록 전체 기준 · 숫자는 기록 행 수입니다.'
        if self.data.invalid_dates:
            note += f'  날짜 오류 {self.data.invalid_dates}건 제외'
        notice = getattr(self.app, '_refresh_notice', '')
        self.notice.configure(text=notice or note, foreground='#972433' if notice else '#43546A')
        weeks = Calendar().monthdatescalendar(self.month.year, self.month.month)
        for row in range(1, 7):
            self.grid_body.rowconfigure(row, weight=int(row <= len(weeks)), uniform='week' if row <= len(weeks) else '')
        for row, week in enumerate(weeks, 1):
            for column, day in enumerate(week):
                if day.month != self.month.month:
                    continue
                stats = self.data.days.get(day)
                label = f'{day.day}일' + (' · 오늘' if day == date.today() else '')
                label += f'\n{stats.records:,}건' if stats else '\n—'
                button = ttk.Button(self.grid_body, text=label, width=1,
                                    command=lambda d=day: self.select_day(d))
                button.grid(row=row, column=column, sticky='nsew', padx=2, pady=2)
                self.cells[day] = button
        self.month_button.state(['!disabled'])
        self.select_day(self.selected if self.selected in self.cells else max(self.data.days, default=None))

    def select_day(self, day):
        self.selected = day
        for key, cell in self.cells.items():
            role = 'Primary' if day == key else 'Info' if key in self.data.days else 'Secondary'
            cell.configure(style=role + '.TButton')
        stats = self.data.days.get(day)
        self.day_button.state(['!disabled'] if stats else ['disabled'])
        if not stats:
            self.details.configure(text='선택한 날짜에 기록이 없습니다.' if day else '이번 달에 기록이 없습니다.')
            return
        methods = '  ·  '.join(f'{name} {count}건' for name, count in stats.methods.most_common())
        self.details.configure(text=f'{day:%m월 %d일}    현장 {len(stats.sites)}곳    '
                               f'성적서번호 빈칸 {stats.blank_reports}건\n{methods}')

    def show_records(self, single):
        if single and self.selected not in self.data.days:
            return
        start, end = (self.selected, self.selected) if single else month_range(self.month)
        try:
            self.app.notebook.select(self.app.tab_daily_usage_query)
            self.app.ent_daily_start_date.set_date(start)
            self.app.ent_daily_end_date.set_date(end)
            clear(self.app)
        except Exception as exc:
            messagebox.showerror('일일기록 조회 실패', str(exc), parent=self)
            return
        self.destroy()
