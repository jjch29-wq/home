"""Layout rules based on actual Tk widget measurements, including display scaling."""
from tkinter import ttk


def fit_window(window, width, height):
    # Allow room for the taskbar, title bar and window borders when unmaximized.
    w = min(width, int(window.winfo_screenwidth() * .95))
    h = min(height, int(window.winfo_screenheight() * .87))
    window.geometry(f'{w}x{h}')


def wrap_controls(parent, *, fields=False):
    """Wrap packed controls, keeping a field's label and settings button together."""
    groups = []
    for widget in parent.pack_slaves():
        if not groups or not fields or isinstance(widget, ttk.Label):
            groups.append([])
        opts = widget.pack_info()
        opts.pop('in')
        groups[-1].append((widget, opts))
    rows = []
    layout = None

    def arrange(event=None):
        nonlocal layout
        available = parent.winfo_width()
        if available <= 1:
            return
        used = row = 0
        positions = []
        for group in groups:
            width = 0
            for widget, opts in group:
                pad = opts['padx']
                if not isinstance(pad, tuple):
                    pad = str(pad).split()
                width += widget.winfo_reqwidth() + int(pad[0]) + int(pad[-1])
            if used and used + width > available:
                row += 1
                used = 0
            positions.append(row)
            used += width
        if positions == layout:
            return
        layout = positions
        while len(rows) <= row:
            frame = ttk.Frame(parent)
            frame.lower()
            rows.append(frame)
        for frame in rows:
            frame.pack_forget()
        for frame in rows[:row + 1]:
            frame.pack(fill='x', pady=1)
        for group, line in zip(groups, positions):
            for widget, opts in group:
                widget.pack_forget()
                widget.pack(in_=rows[line], **opts)

    parent.bind('<Configure>', arrange, add='+')
    parent.bind('<Map>', arrange, add='+')
    for group in groups:
        for widget, _ in group:
            widget.bind('<Configure>', arrange, add='+')


def adapt_common_fields(parent):
    controls = sorted(parent.grid_slaves(), key=lambda w: int(w.grid_info()['column']))
    compact = False

    def arrange(event):
        nonlocal compact
        required = sum(w.winfo_reqwidth() for w in controls) + 85
        narrow = event.width < required
        if compact == narrow:
            return
        compact = narrow
        for column, widget in enumerate(controls):
            second = narrow and column >= 4
            widget.grid_configure(row=int(second), column=column - 4 if second else column,
                                  columnspan=5 if narrow and column == 8 else 1)

    parent.bind('<Configure>', arrange, add='+')


def adapt_split(pane, editor, history):
    previous = None

    def arrange(event):
        nonlocal previous
        height = max(0, event.height - 10)
        limits = (min(220, int(height * .45)), min(240, int(height * .39)))
        if limits != previous:
            previous = limits
            pane.paneconfigure(editor, minsize=limits[0])
            pane.paneconfigure(history, minsize=limits[1])

    pane.bind('<Configure>', arrange, add='+')
