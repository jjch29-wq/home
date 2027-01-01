"""Date controls shared by Central dialogs."""
from calendar import monthrange
from datetime import date, datetime
from tkinter import simpledialog, ttk

from tkcalendar import Calendar, DateEntry


class MonthPicker:
    def __init__(self, parent, initial=None, command=None):
        self.command = command
        self.year = ttk.Combobox(parent, width=7, state='readonly')
        self.month = ttk.Combobox(parent, width=5, height=12, state='readonly',
                                  values=[f'{m:02d}월' for m in range(1, 13)])
        self.controls = (
            ttk.Button(parent, text='◀', width=3, command=lambda: self.move(-1)),
            self.year, self.month,
            ttk.Button(parent, text='▶', width=3, command=lambda: self.move(1)),
            ttk.Button(parent, text='이번 달', width=7, command=self.this_month),
        )
        for widget in self.controls:
            widget.pack(side='left', padx=3)
        self.set(initial or date.today().strftime('%Y-%m'))
        for box in (self.year, self.month):
            box.bind('<<ComboboxSelected>>', self._changed)

    def get(self):
        return f'{self.year.get()[:-1]}-{self.month.get()[:-1]}'

    def set(self, value):
        day = datetime.strptime(value, '%Y-%m')
        y = day.year
        self.year.configure(values=[f'{n}년' for n in range(max(1000, y-10), min(10000, y+11))])
        self.year.set(f'{y}년')
        self.month.current(day.month-1)
        self.current = self.get()

    def _changed(self, event=None):
        value = self.get()
        if value != self.current:
            self.set(value)
            if self.command:
                self.command()

    def this_month(self):
        today = date.today()
        self.move((today.year - int(self.year.get()[:-1])) * 12
                  + today.month - 1 - self.month.current())

    def move(self, step):
        y, i = divmod(int(self.year.get()[:-1])*12 + self.month.current() + step, 12)
        if 1000 <= y <= 9999:
            self.year.set(f'{y}년')
            self.month.current(i)
            self._changed()

    def last_day(self):
        y, m = map(int, self.get().split('-'))
        return date(y, m, monthrange(y, m)[1])


def day_navigation(parent, move):
    row = ttk.Frame(parent)
    for label, offset in (('◀ 전날', -1), ('오늘', 0), ('다음 날 ▶', 1)):
        ttk.Button(row, text=label, width=8, style='Info.TButton' if not offset else 'Secondary.TButton',
                   command=lambda days=offset: move(days)).pack(side='left', padx=(0, 4))
    return row


def report_date(parent, period):
    created = DateEntry(parent, width=12, state='readonly', locale='ko_KR', date_pattern='yyyy-mm-dd')
    controls = (created,
                ttk.Button(parent, text='오늘', width=5, command=lambda: created.set_date(date.today())),
                ttk.Button(parent, text='월말', width=5, command=lambda: created.set_date(period.last_day())))
    for widget in controls:
        widget.pack(side='left', padx=3)
    return controls


class DayDialog(simpledialog.Dialog):
    def __init__(self, parent, title, initial):
        try:
            self.day = date.fromisoformat(str(initial)[:10])
        except ValueError:
            self.day = date.today()
        super().__init__(parent, title)

    def body(self, master):
        self.calendar = Calendar(master, locale='ko_KR', year=self.day.year,
                                 month=self.day.month, day=self.day.day)
        self.calendar.pack(padx=6, pady=6)
        return self.calendar

    def buttonbox(self):
        ttk.Button(self, text='오늘', command=lambda: self.calendar.selection_set(date.today())).pack(side='left', padx=6)
        ttk.Button(self, text='취소', command=self.cancel).pack(side='right', padx=6, pady=6)
        ttk.Button(self, text='선택', command=self.ok, style='Primary.TButton').pack(side='right')
        self.bind('<Escape>', self.cancel)
        self.bind('<Return>', self.ok)

    def apply(self):
        self.result = self.calendar.selection_get().isoformat()


class OptionalDate(ttk.Frame):
    """Keep blank and imported values intact until a day is explicitly selected."""
    def __init__(self, parent, title, variable):
        super().__init__(parent)
        self.variable = variable
        self.title = title
        ttk.Button(self, text='지우기', width=5, command=lambda: variable.set('')).pack(side='right')
        ttk.Button(self, text='달력', width=4, command=self.choose).pack(side='right')
        ttk.Entry(self, textvariable=variable, width=11, state='readonly').pack(side='left', fill='x', expand=True)

    def get(self):
        return self.variable.get()

    def choose(self):
        value = DayDialog(self, self.title, self.variable.get()).result
        if value:
            self.variable.set(value)
