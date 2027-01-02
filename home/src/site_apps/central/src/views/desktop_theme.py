"""Shared Central desktop styles and navigation."""
import tkinter as tk
from tkinter import ttk

SURFACE = '#F3F6FA'
INK = '#20384E'
BLUE = '#18568B'


def configure_application(root, profile_id):
    """Return the active ttk style and matching background for classic Tk widgets."""
    style = ttk.Style(root)
    try:
        style.theme_use('clam') # Use 'clam' theme for better grid line visibility
    except tk.TclError:
        pass

    style.configure(".", font=('Malgun Gothic', 11))
    style.configure("Treeview.Heading",
                         font=('Malgun Gothic', 10, 'bold'),
                         background='#eef2f6',
                         foreground='#263238',
                         relief='raised',
                         padding=[6, 4])
    style.map("Treeview.Heading",
                   background=[('active', '#dbe3eb'), ('pressed', '#cfd8dc')])
    style.configure("Treeview", font=('Malgun Gothic', 10), rowheight=32)

    # Detect system background color for tk widgets (Canvas, Text)
    background = root.cget('bg')
    if not background or background == 'SystemButtonFace':
         # Fallback/Modern check for Windows
         try:
             background = style.lookup('TFrame', 'background')
         except tk.TclError:
             background = '#f0f0f0' # Standard Windows gray

    # --- 앱 탭별/위젯별 모던 파스텔 아기자기 공통 스타일 정의 ---
    try:
        # 1. 메인 및 서브 탭 디자인 (도톰하고 세련된 라운드 탭 스타일)
        style.configure("TNotebook", background=background, tabmargins=[3, 3, 3, 0])
        style.configure("TNotebook.Tab",
                             font=('Malgun Gothic', 10, 'bold'),
                             padding=[12, 5],
                             background='#e2e5e8',
                             foreground='#555555',
                             borderwidth=1)
        style.map("TNotebook.Tab",
                       background=[("selected", "#ffffff"), ("active", "#f0f4f8")],
                       foreground=[("selected", "#1565c0"), ("active", "#0d47a1")])

        # 2. 그룹 상자 (LabelFrame) 제목 및 테두리 정돈
        style.configure("TLabelframe", background=background, bordercolor='#cfd8dc')
        style.configure("TLabelframe.Label",
                             font=('Malgun Gothic', 10, 'bold'),
                             foreground='#37474f',
                             background=background)

        # 3. 기본 버튼 공통 패딩
        style.configure("TButton", font=('Malgun Gothic', 10), padding=[8, 3])

        # 4. Primary 버튼 (산뜻한 소프트 스카이블루 - 작업 추가 등)
        style.configure("Primary.TButton",
                             font=('Malgun Gothic', 10, 'bold'),
                             background='#e3f2fd',
                             foreground='#1565c0',
                             bordercolor='#90caf9',
                             padding=[12, 4])
        style.map("Primary.TButton",
                       background=[('active', '#bbdefb'), ('pressed', '#90caf9')],
                       foreground=[('active', '#0d47a1')])

        # 5. Action / Success 버튼 (산뜻한 에메랄드/그린 - 최종 저장용)
        style.configure("Action.TButton",
                             font=('Malgun Gothic', 10, 'bold'),
                             background='#e8f5e9',
                             foreground='#2e7d32',
                             bordercolor='#a5d6a7',
                             padding=[14, 5])
        style.map("Action.TButton",
                       background=[('active', '#c8e6c9'), ('pressed', '#a5d6a7')],
                       foreground=[('active', '#1b5e20')])

        # 6. Warning 버튼 (따뜻한 피치/오렌지 - 자동산출, 비우기 등)
        style.configure("Warning.TButton",
                             font=('Malgun Gothic', 10, 'bold'),
                             background='#fff3e0',
                             foreground='#e65100',
                             bordercolor='#ffcc80',
                             padding=[10, 4])
        style.map("Warning.TButton",
                       background=[('active', '#ffe0b2'), ('pressed', '#ffcc80')])

        # 7. Info 버튼 (부드러운 라벤더/퍼플 - 수정, 조회 등)
        style.configure("Info.TButton",
                             font=('Malgun Gothic', 10, 'bold'),
                             background='#ede7f6',
                             foreground='#4527a0',
                             bordercolor='#b39ddb',
                             padding=[10, 4])
        style.map("Info.TButton",
                       background=[('active', '#d1c4e9'), ('pressed', '#b39ddb')])

        # 8. Danger 버튼 (부드러운 로즈/소프트레드 - 삭제용)
        style.configure("Danger.TButton",
                             font=('Malgun Gothic', 10),
                             background='#ffebee',
                             foreground='#c62828',
                             bordercolor='#ef9a9a',
                             padding=[8, 3])
        style.map("Danger.TButton",
                       background=[('active', '#ffcdd2'), ('pressed', '#ef9a9a')])

        # 9. Secondary 버튼 (단정한 슬레이트펄 - 보조 도구/안내용)
        style.configure("Secondary.TButton",
                             font=('Malgun Gothic', 10),
                             background='#f5f7f8',
                             foreground='#37474f',
                             bordercolor='#cfd8dc',
                             padding=[8, 3])
        style.map("Secondary.TButton",
                       background=[('active', '#e4e7eb'), ('pressed', '#cfd8dc')])
    except Exception:
        pass
    if profile_id == 'sinincheon':
        style = configure_sinincheon(root)
        background = root.cget('background')
    return style, background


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


def configure_sinincheon(root):
    """Apply the desktop palette to the Sinincheon Tk interpreter only."""
    style = configure_theme(root)
    # The legacy application sets role-specific padding before creating its tabs.
    for name in ('TButton', 'Primary.TButton', 'Info.TButton', 'Action.TButton',
                 'Warning.TButton', 'Danger.TButton', 'Secondary.TButton'):
        style.configure(name, padding=(8, 4), anchor='center', relief='flat', borderwidth=1)
        style.map(name, bordercolor=[('disabled', '#CED8E2'), ('focus', '#132E47')])
    style.configure('TMenubutton', font=('Malgun Gothic', 10), padding=(7, 4),
                    background='white', foreground=INK, bordercolor='#B6C6D6')
    style.map('TMenubutton', background=[('disabled', '#E9EEF3'), ('pressed', '#CDDFEF'),
                                          ('active', '#E4EFF9')],
              foreground=[('disabled', '#647484'), ('!disabled', INK)])
    style.configure('PowerGuide.TLabel', font=('Malgun Gothic', 10, 'bold'),
                    background=SURFACE, foreground=BLUE, padding=(4, 3))
    style.configure('PowerHeader.TLabel', font=('Malgun Gothic', 12, 'bold'), foreground=INK)
    style.configure('PowerNote.TLabel', font=('Malgun Gothic', 9), foreground='#43546A')
    style.configure('PowerTree.Treeview', rowheight=31)
    style.map('PowerTree.Treeview', background=[('selected', BLUE)], foreground=[('selected', 'white')])
    return style


def format_power_toolbar(parent):
    """Prefer Korean action names over symbols that depend on installed emoji fonts."""
    for control in parent.winfo_children():
        if not isinstance(control, (ttk.Button, ttk.Menubutton)):
            continue
        label = control.cget('text')
        if label.startswith(('🔍', '♻', '⚙', '📥', '✏', '🗑', '💾', '📊', '📦', '🧹', 'ℹ', '📱', '⏮')):
            label = label.partition(' ')[2].removesuffix(' ▾')
            control.configure(text={'컬럼 관리': '표시 열 설정', '입력폼에 불러오기': '입력 화면으로',
                                    '초기화': '입력 초기화', '도구 / 설정': '도구 및 설정'}.get(label, label))
        if isinstance(control, ttk.Menubutton):
            control.configure(style='TMenubutton')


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
