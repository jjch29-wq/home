"""Shared Central desktop styles and navigation."""
import tkinter as tk
from tkinter import ttk

SURFACE = '#F3F6FA'
INK = '#20384E'
BLUE = '#18568B'


def configure_theme(root):
    style = ttk.Style(root)
    if 'clam' in style.theme_names():
        style.theme_use('clam')
    root.configure(background=SURFACE)
    style.configure('.', font=('Malgun Gothic', 11), background=SURFACE, foreground=INK)
    style.configure('TNotebook', background=SURFACE, bordercolor='#CBD7E3', tabmargins=(1, 2, 1, 0))
    style.configure('TNotebook.Tab', font=('Malgun Gothic', 10, 'bold'), padding=(8, 6),
                    background='#E5ECF3', foreground='#38516A', borderwidth=1)
    style.map('TNotebook.Tab', background=[('selected', BLUE), ('active', '#D3E6F7')],
              foreground=[('disabled', '#687A8A'), ('selected', 'white'), ('active', '#103B60')])
    style.configure('TLabelframe', background=SURFACE, bordercolor='#CAD6E2')
    style.configure('TLabelframe.Label', font=('Malgun Gothic', 10, 'bold'), foreground=BLUE)
    style.configure('Treeview.Heading', font=('Malgun Gothic', 10, 'bold'), background='#E2EDF7',
                    foreground=INK, relief='flat', padding=(6, 5))
    style.map('Treeview.Heading', background=[('pressed', '#BCD5EB'), ('active', '#D1E4F5')])
    style.configure('Treeview', font=('Malgun Gothic', 10), rowheight=32,
                    background='white', fieldbackground='white', bordercolor='#CBD7E3')
    style.map('Treeview', background=[('selected', BLUE)], foreground=[('selected', 'white')])
    for name in ('TEntry', 'TCombobox', 'TSpinbox'):
        style.configure(name, padding=(4, 3), fieldbackground='white', bordercolor='#AABCCD')
        style.map(name, bordercolor=[('invalid', '#AC2439'), ('focus', BLUE), ('active', '#6395BF')],
                  fieldbackground=[('disabled', '#E5EBF1'), ('readonly', '#F8FBFE')])
    style.configure('TButton', font=('Malgun Gothic', 10), padding=(8, 4),
                    background='#FFFFFF', foreground=INK, bordercolor='#B6C6D6')
    style.map('TButton', background=[('disabled', '#E9EEF3'), ('pressed', '#CDDFEF'), ('active', '#E4EFF9')])
    palettes = {
        # foreground, background, border, hover, pressed
        "Primary":   ("#FFFFFF", "#18568B", "#154A77", "#134976", "#103B60"),
        "Action":    ("#125744", "#E0F3ED", "#97C9BA", "#C9E9DF", "#B3DED1"),
        "Info":      ("#164B75", "#E8F2FC", "#A6C6E3", "#D6E8F8", "#C4DDF4"),
        "Warning":   ("#784000", "#FFF3DD", "#E4BD80", "#FFE8BE", "#F9D698"),
        "Danger":    ("#972433", "#FFF1F2", "#E7B4BC", "#FFDFE3", "#FAC7CD"),
        "Secondary": ("#33485C", "#F5F8FB", "#C3D0DC", "#E7EFF6", "#D6E3EF"),
    }
    for role, (ink, fill, border, hover, pressed) in palettes.items():
        name = role + ".TButton"
        weight = "normal" if role in ("Secondary", "Danger") else "bold"
        style.configure(name, font=('Malgun Gothic', 10, weight),
                             background=fill, foreground=ink, bordercolor=border)
        style.map(name, background=[("disabled", "#E9EEF3"), ("pressed", pressed),
                                         ("active", hover)],
                       foreground=[("disabled", "#647484"), ("!disabled", ink)])
    return style


def toolbar_groups(parent):
    """Keep related controls together, stacking the two groups on narrow windows."""
    start = ttk.Frame(parent)
    end = ttk.Frame(parent)
    parent.columnconfigure(0, weight=1)
    start.grid(row=0, column=0, sticky='w')
    end.grid(row=0, column=1, sticky='e')
    stacked = False

    def arrange(event=None):
        nonlocal stacked
        narrow = parent.winfo_width() < start.winfo_reqwidth() + end.winfo_reqwidth() + 12
        if stacked == narrow:
            return
        stacked = narrow
        end.grid_configure(row=int(narrow), column=int(not narrow), pady=(4 if narrow else 0, 0))

    parent.bind('<Configure>', arrange, add='+')
    parent.bind('<Map>', arrange, add='+')
    for group in (start, end):
        group.bind('<Configure>', arrange, add='+')
    return start, end


def report_toolbar(parent, title, note):
    heading = ttk.Frame(parent)
    heading.pack(fill='x', pady=(0, 5))
    ttk.Label(heading, text=title, foreground=INK,
              font=('Malgun Gothic', 14, 'bold')).pack(side='left')
    ttk.Label(heading, textvariable=note, foreground='#42576A',
              font=('Malgun Gothic', 10)).pack(side='right')
    toolbar = ttk.Frame(parent)
    toolbar.pack(fill='x')
    ttk.Label(toolbar, text='조회 월', foreground=BLUE,
              font=('Malgun Gothic', 10, 'bold')).pack(side='left', padx=(0, 6))
    return toolbar


def add_navigation(parent, app):
    """Build from current tabs on opening, including tabs restored after detaching."""
    button = ttk.Menubutton(parent, text='화면 이동', direction='above')
    menu = tk.Menu(button, tearoff=False, font=('Malgun Gothic', 10))
    current = tk.StringVar(button)

    def populate():
        menu.delete(0, 'end')
        notebook = app.notebook
        current.set(notebook.select())
        for tab in notebook.tabs():
            state = notebook.tab(tab, 'state')
            if state != 'hidden':
                menu.add_radiobutton(label=notebook.tab(tab, 'text'), variable=current,
                                     value=tab, state=state, command=lambda key=tab: notebook.select(key))

    menu.configure(postcommand=populate)
    button.configure(menu=menu)
    button.pack(side='right', padx=(8, 0))
    return button
