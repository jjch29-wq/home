"""Search controls for Central inventory and history tables."""
from tkinter import ttk


from ..services.table_search import matches, search_rows, terms


def bind_search(entry, tree, refresh):
    """Scope shortcuts to the table and its search field, leaving other editors alone."""
    def focus(event):
        entry.focus_set()
        entry.selection_range(0, 'end')
        return 'break'

    def clear(event):
        if entry.get():
            entry.delete(0, 'end')
            refresh()
        return 'break'

    def submit(event):
        refresh()
        items = tree.get_children()
        if items and 'total' not in tree.item(items[0], 'tags'):
            tree.selection_set(items[0])
            tree.focus(items[0])
            tree.see(items[0])
            tree.focus_set()
        return 'break'

    for widget in (entry, tree):
        widget.bind('<Control-f>', focus)
        widget.bind('<Escape>', clear)
    entry.bind('<Return>', submit)


def add_search(parent, tree, refresh):
    entry = ttk.Entry(parent, width=19)
    ttk.Button(parent, text='검색', width=6, command=refresh, style='Primary.TButton').pack(side='right', padx=3)
    entry.pack(side='right', padx=3)
    ttk.Label(parent, text='통합 검색').pack(side='right', padx=(6, 0))
    bind_search(entry, tree, refresh)
    return entry
