"""Commands that apply only to the active Central input form."""
from tkinter import messagebox


def bind_save(form, command):
    """Ignore other tabs, popups and repeated key events during a save."""
    root = form.winfo_toplevel()
    busy = False

    def save(event):
        nonlocal busy
        if busy or not form.winfo_viewable() or root.grab_current() is not None:
            return
        widget = event.widget
        while widget is not form:
            if widget is root or widget is None:
                return
            widget = getattr(widget, 'master', None)
        busy = True
        try:
            command()
        finally:
            busy = False
        return 'break'

    binding = root.bind('<Control-s>', save, add='+')

    def cleanup(event):
        if event.widget is form:
            root.unbind('<Control-s>', binding)

    form.bind('<Destroy>', cleanup, add='+')


def confirm_reset(parent, title, description, reset):
    if messagebox.askyesno(title, description + '\n저장된 기록은 삭제되지 않습니다.',
                           parent=parent, default='no'):
        reset()
