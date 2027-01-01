from tkinter import ttk

from site_apps.central.src.tk_startup import create_root
from site_apps.central.src.views.desktop_theme import configure_theme, toolbar_groups


def test_toolbar_resize_preserves_input_and_command():
    root = create_root()
    try:
        configure_theme(root)
        bar = ttk.Frame(root)
        bar.pack(fill='x')
        left, right = toolbar_groups(bar)
        site = ttk.Combobox(left, width=22, values=['현장 A', '현장 B'])
        site.pack(side='left')
        site.current(1)
        calls = []
        query = ttk.Button(right, text='조회', command=lambda: calls.append(site.get()))
        query.pack(side='right')
        root.update_idletasks()
        wide = left.winfo_reqwidth() + right.winfo_reqwidth() + 50
        narrow = max(left.winfo_reqwidth(), right.winfo_reqwidth()) + 10
        for width in (wide, narrow, wide):
            root.geometry(f'{width}x200')
            root.update()
            assert (left.winfo_y() < right.winfo_y()) == (width == narrow)
            for widget in (site, query):
                assert widget.winfo_ismapped()
                assert widget.winfo_width() >= widget.winfo_reqwidth()
                assert widget.winfo_rootx() + widget.winfo_width() <= bar.winfo_rootx() + bar.winfo_width()
            query.invoke()
        assert calls == ['현장 B'] * 3
    finally:
        root.destroy()
