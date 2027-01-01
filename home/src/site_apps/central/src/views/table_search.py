"""Search controls for Central inventory and history tables."""
from tkinter import ttk


def terms(query):
    return tuple(dict.fromkeys(query.casefold().split()))


def matches(words, values):
    text = ' '.join(map(str, values)).casefold()
    return all(word in text for word in words)


def search_rows(frame, query, columns, display_name):
    words = terms(query)
    if not words or frame.empty:
        return frame
    data = frame.loc[:, [key for key in columns if key in frame]].copy()
    if 'MaterialID' in frame:
        names = {mid: display_name(mid) for mid in frame['MaterialID'].dropna().unique()}
        data['품목 표시명'] = frame['MaterialID'].map(names)
    if not len(data.columns):
        return frame.iloc[:0]
    rows = data.astype(object).where(data.notna(), '').itertuples(index=False, name=None)
    return frame.loc[[matches(words, row) for row in rows]]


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
