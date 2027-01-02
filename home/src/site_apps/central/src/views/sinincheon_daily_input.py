"""Daily editor shortcuts scoped to the Sinincheon entry form."""
from datetime import date, timedelta
from tkinter import ttk

from ..services.daily_input import FIELDS, first_issue as validate_input
from .daily_date_context import change_daily_date


def move_date(app, offset):
    entry = app.ent_daily_date
    previous = entry.get_date()
    target = previous + timedelta(days=offset) if offset else date.today()
    if target == previous:
        return
    app._last_daily_date = previous
    entry.set_date(target)
    if change_daily_date(app) and hasattr(app, '_daily_check_hint'):
        app._daily_check_hint.configure(text='')


def add_date_buttons(app, parent):
    bar = ttk.Frame(parent)
    bar.grid(row=0, column=8, sticky='w')
    for label, offset in [('전날', -1), ('오늘', 0), ('다음날', 1)]:
        ttk.Button(bar, text=label, width=5, command=lambda step=offset: move_date(app, step)).pack(side='left')
    ttk.Label(bar, text='● 기록 있음', foreground='#2E7D32').pack(side='left', padx=4)


def first_issue(app):
    values = {name: getattr(app, name).get() for name, _ in FIELDS}
    name, message = validate_input(values)
    return (getattr(app, name) if name else None), message


def reveal(app, field):
    canvas = app.entry_canvas
    if str(field).startswith(str(canvas) + '.'):
        canvas.update_idletasks()
        left = field.winfo_rootx() - canvas.winfo_rootx()
        width = canvas.winfo_width()
        if left < 0 or left + field.winfo_width() > width:
            canvas.xview_moveto(max(0, canvas.canvasx(0) + left - width / 4)
                                / max(1, app.entry_inner_frame.winfo_width()))
        top = field.winfo_rooty() - canvas.winfo_rooty()
        height = canvas.winfo_height()
        if top < 0 or top + field.winfo_height() > height:
            canvas.yview_moveto(max(0, canvas.canvasy(0) + top - height / 3)
                                / max(1, app.entry_inner_frame.winfo_height()))
    field.focus_set()
    field.selection_range(0, 'end')


def install(app):
    bar = app.daily_input_actions
    hint = ttk.Label(bar)
    app._daily_check_hint = hint

    def check():
        field, message = first_issue(app)
        if field is not None:
            hint.configure(text=message, foreground='#972433')
            reveal(app, field)
        else:
            hint.configure(text='기본 6항목 확인 완료', foreground='#176446')
        return field is None

    def stage():
        if not check():
            return
        hint.configure(text='')
        app.inspection_batch.add()

    def shortcut(event):
        app.btn_daily_add.invoke()
        return 'break'

    app.btn_daily_add.configure(command=stage)
    ttk.Button(bar, text='필수 항목 확인', command=check).pack(side='left', padx=3)
    hint.pack(side='left', padx=4)
    for name, _ in FIELDS:
        field = getattr(app, name)
        field.bind('<F8>', shortcut, add='+')
        field.bind('<KeyRelease-F8>', lambda event: 'break', add='+')
        for sequence in ('<KeyRelease>', '<<ComboboxSelected>>', '<<Paste>>'):
            field.bind(sequence, lambda event: hint.configure(text=''), add='+')
