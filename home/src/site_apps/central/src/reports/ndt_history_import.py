"""Read-only site history selection for the NDT report application."""
import json
from pathlib import Path
import re
import hashlib

SITES = {
    '한국지역난방 중앙지사': ('central', 'daily_work_history.json'),
    '가스공사 가산~가평': ('kogas', 'kogas_daily_work_history.json'),
    '롯데건설 바이오로직스': ('lotte', 'daily_work_history.json'),
}


def find_src_root(start_path=None):
    current = Path(start_path or __file__).resolve()
    if current.is_file():
        current = current.parent
    for path in (current, *current.parents):
        if (path / 'site_apps').is_dir():
            return path
    return Path(__file__).resolve().parent


def history_path(site, source_dir=None):
    folder, filename = SITES[site]
    base = Path(source_dir) if source_dir is not None else find_src_root()
    site_dir = base / 'site_apps' / folder / 'src'
    # Central work logs can live in the site's configured cloud data directory.
    # Read the configuration directly so importing reports never starts the site app.
    config_path = site_dir / 'sync_config.json'
    if folder == 'central' and config_path.is_file():
        with config_path.open('r', encoding='utf-8-sig') as stream:
            config = json.load(stream)
        if not isinstance(config, dict):
            raise ValueError('중앙지사 동기화 설정은 객체여야 합니다.')
        data_dir = config.get('data_dir')
        if data_dir:
            if not isinstance(data_dir, str):
                raise ValueError('중앙지사 data_dir는 경로 문자열이어야 합니다.')
            root = Path(data_dir)
            if not root.is_absolute():
                root = site_dir / root
            target = root / filename
            # Google Drive Desktop can mount the same My Drive folder under a
            # different drive letter on each PC. Keep the configured relative
            # path, but discover an available drive when that mount is absent.
            root_text = str(root)
            if not target.is_file() and re.match(r'^[A-Za-z]:[\\/]', root_text):
                relative_drive_path = root_text[2:]
                for drive_letter in 'CDEFGHIJKLMNOPQRSTUVWXYZ':
                    alternate = Path(f'{drive_letter}:{relative_drive_path}') / filename
                    if alternate.is_file():
                        return alternate
            # An unavailable configured source must not silently show stale data.
            return target
    return site_dir / filename


def read_results(site, mode, source_dir=None):
    """Validate before returning any rows; never fall back to shared history."""
    method = 'RT' if mode == 'KOGAS' else mode
    if method not in {'RT', 'PT', 'MT', 'PAUT', 'PMI'}:
        raise ValueError(f'지원하지 않는 검사방법: {mode}')
    with history_path(site, source_dir).open('r', encoding='utf-8-sig') as stream:
        history = json.load(stream)
    if not isinstance(history, dict):
        raise ValueError('일보 파일의 최상위 데이터는 날짜별 객체여야 합니다.')
    rows = []
    for date, day in history.items():
        if not isinstance(day, dict) or not isinstance(day.get('ndt_results', []), list):
            raise ValueError(f'{date}: 일보 또는 ndt_results 형식이 올바르지 않습니다.')
        for record_index, record in enumerate(day.get('ndt_results', [])):
            if not isinstance(record, dict) or any(
                isinstance(v, (dict, list)) and not (k == '재촬영구간' and isinstance(v, list))
                for k, v in record.items()
            ):
                raise ValueError(f'{date}: NDT 항목 형식이 올바르지 않습니다.')
            clean = {k: str(v).strip() for k, v in record.items()
                     if not isinstance(v, (dict, list)) and v is not None and str(v).strip()}
            if not clean:
                continue
            methods = re.findall(r'[A-Z]+', clean.get('검사방법', '').upper())
            # 중앙지사 기존 일보는 검사방법을 한 열에 저장하지 않고
            # RT_OR/RT_RE/PAUT/MT/PT 열에 각각 검사량을 저장한다.
            legacy_columns = {
                'RT': ('RT_OR', 'RT_RE'),
                'PAUT': ('PAUT',),
                'MT': ('MT',),
                'PT': ('PT',),
                'PMI': ('PMI',),
            }
            for legacy_method, columns in legacy_columns.items():
                if any(clean.get(column, '') for column in columns):
                    methods.append(legacy_method)
            if method not in methods:
                continue
            if not clean.get('검사방법'):
                clean['검사방법'] = method
            if not clean.get('검사길이') and method in {'PAUT', 'MT', 'PT'}:
                clean['검사길이'] = clean.get(method, '')
            clean['Date'] = date
            identity = json.dumps([site, date, record_index, record], sort_keys=True, ensure_ascii=False)
            clean['_source_id'] = hashlib.sha256(identity.encode('utf-8')).hexdigest()
            clean['_source_site'] = site
            clean['_source_path'] = str(history_path(site, source_dir))
            clean['_source_location'] = clean.get('현장명') or day.get('현장명') or day.get('site') or ''
            rows.append(clean)
    return rows


def read_unissued_results(site, mode, source_dir=None, issue_path=None):
    """Return daily-log rows that have no active report issue number."""
    from site_apps.central.src.reports.report_issue_history import restore_report_numbers

    rows = read_results(site, mode, source_dir)
    restore_report_numbers(mode, rows, path=issue_path)
    pending = [row for row in rows if not str(row.get('Report No') or '').strip()]
    return pending, len(rows) - len(pending)


def rt_report_quantities(items):
    """Sum source daily-log quantities across the selected report, not a page."""
    original = repair = fallback_rows = 0
    for item in items:
        parts = re.split(r'[,;\n]', str(item.get('Loc', '')))
        populated = [p.strip() for p in parts if p.strip()]
        source_values = []
        for key in ('RT_OR', 'RT_RE'):
            text = str(item.get(key, '')).strip()
            if re.fullmatch(r'\d+(?:\.0+)?', text):
                source_values.append(int(float(text)))
            else:
                source_values.append(None)
        if None in source_values:
            fallback_rows += 1
        original += source_values[0] if source_values[0] is not None else len(populated)
        rejected = str(item.get('Rej', '')).strip() not in ('', '0', 'False')
        repair += source_values[1] if source_values[1] is not None else (
            sum(bool(re.search(r'/\s*[34]\s*$', p)) for p in populated) if rejected else 0
        )
    return original, repair, fallback_rows


def rt_film_findings(location):
    """Translate daily-log film findings (e.g. P/2,N/1) into RT preview fields."""
    defect_keys = {
        'C': 'D1', 'IP': 'D2', 'LF': 'D3', 'S': 'D4', 'P': 'D5',
        'UC': 'D6', 'RUC': 'D7', 'BT': 'D8', 'TI': 'D9', 'CP': 'D10',
        'RC': 'D11', 'MIS': 'D12', 'EP': 'D13', 'SD': 'D14', 'OTH': 'D15',
    }
    result = {}
    grades = []
    for code, grade in re.findall(
        r'(?<![A-Z0-9])([A-Z]+)\s*/\s*([1-4])(?![\d.])', str(location).upper()
    ):
        if code == 'N' or code in defect_keys:
            grades.append(int(grade))
            if code in defect_keys:
                result[defect_keys[code]] = '√'
    if grades:
        result['Deg'] = str(max(grades))
    return result


def sort_photo_paths(paths):
    """Group file names by line and sort Joint numbers numerically."""
    def key(path):
        name = str(path).replace('\\', '/').rsplit('/', 1)[-1].casefold()
        return tuple((1, int(part)) if part.isdigit() else (0, part)
                     for part in re.split(r'(\d+)', name))
    return sorted(paths, key=key)


def paut_flaw_findings(section, thickness=''):
    """Map explicitly labelled daily-log PAUT measurements to report columns."""
    text = str(section or '').strip()
    if not text:
        return {}
    result = {'Remarks': text, '_source_paut_section': text}
    from site_apps.central.src.reports.paut_fields import tcg_from_text, TCG_MAX
    tcg = tcg_from_text(text)
    if tcg != '':
        result[TCG_MAX] = tcg
    # Keep the measurements in their own columns and show the source location
    # classification in the report's Remarks column.
    if re.search(r'\bSubsurface\b|내부결함', text, re.I):
        result['Remarks'] = 'Subsurface'
    elif re.search(r'\bSurface\b|외부결함', text, re.I):
        result['Remarks'] = 'Surface'
    number = r'\d+(?:\.\d+)?'
    for label, columns in [('X', ('Start', 'End')), ('D', ('Upper', 'Lower')),
                           ('L', ('Length(mm)',)), ('H', ('Height(mm)',))]:
        match = re.search(r'(?<![A-Za-z])' + label + r'\s*:\s*(' + number +
                          r')(?:\s*[-~–]\s*(' + number + r'))?', text, re.I)
        if match:
            result[columns[0]] = match[1]
            if len(columns) == 2 and match[2] is not None:
                result[columns[1]] = match[2]
    nature = re.search(r'(?:Type of Flaw|Nature|결함종류)\s*:\s*([^,;\n]+)', text, re.I)
    if nature:
        result['Type of Flaw'] = nature[1].strip()
    try:
        height = float(result.get('Height(mm)', 0))
        length = float(result.get('Length(mm)', 0))
        wall = float(thickness or 0)
        if height > 0 and length > 0:
            result['a/l'] = f'{height / length:.3f}'
        if height > 0 and wall > 0:
            result['a/t'] = f'{height / wall:.3f}'
    except (ValueError, TypeError):
        pass
    return result


def select_history_rows(parent, mode):
    """Modal preview. Cancel and source changes cannot modify the report."""
    import tkinter as tk
    from tkinter import ttk, messagebox

    try:
        top_win = parent.winfo_toplevel()
    except tk.TclError:
        top_win = parent
    try:
        prev_focus = top_win.focus_get()
    except (tk.TclError, KeyError):
        prev_focus = None

    dialog = tk.Toplevel(top_win)
    dialog.title(f'일보 NDT 불러오기 — {mode}')
    dialog.geometry('1080x540')
    dialog.transient(top_win)
    result = []
    rows = []
    site_var = tk.StringVar(value=next(iter(SITES)))
    path_var = tk.StringVar()
    status_var = tk.StringVar()
    top = ttk.Frame(dialog, padding=10)
    top.pack(fill='x')
    ttk.Label(top, text='사업장').pack(side='left')
    combo = ttk.Combobox(top, textvariable=site_var, values=list(SITES), state='readonly', width=30)
    combo.pack(side='left', padx=10)
    ttk.Label(dialog, textvariable=path_var, wraplength=1030).pack(fill='x', padx=10)
    ttk.Label(
        dialog,
        text='미발행 행만 표시합니다. Ctrl/Shift로 여러 행을 선택할 수 있습니다.',
    ).pack(anchor='w', padx=10, pady=6)
    frame = ttk.Frame(dialog)
    frame.pack(fill='both', expand=True, padx=10)
    columns = ('사업장', '작업일', '현장명', '검사방법', '작업구분', '라인번호', 'Joint No.', '구간', '결과')
    tree = ttk.Treeview(frame, columns=columns, show='headings', selectmode='extended')
    for column in columns:
        tree.heading(column, text=column)
        tree.column(column, width=115, minwidth=65)
    scroll = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    scroll.pack(side='right', fill='y')
    tree.pack(fill='both', expand=True)
    ttk.Label(dialog, textvariable=status_var).pack(anchor='w', padx=10, pady=6)
    buttons = ttk.Frame(dialog, padding=10)
    buttons.pack(fill='x')

    def close_dialog():
        try:
            if dialog.grab_current() == dialog:
                dialog.grab_release()
        except tk.TclError:
            pass
        try:
            dialog.destroy()
        except tk.TclError:
            pass

    def selection_changed(_event=None):
        count = len(tree.selection())
        import_button.configure(state='normal' if count else 'disabled')

    def reload_rows(_event=None):
        # Clear both the data snapshot and selection before attempting a new read.
        rows.clear()
        tree.delete(*tree.get_children())
        import_button.configure(state='disabled')
        site = site_var.get()
        status_var.set('불러오는 중…')
        try:
            path_var.set(str(history_path(site)))
            pending, issued_count = read_unissued_results(site, mode)
            rows.extend(pending)
        except (OSError, ValueError) as exc:
            status_var.set('불러오기 실패 — 파일과 데이터 형식을 확인하세요.')
            messagebox.showerror('일보 불러오기 실패', f'{site}\n{path_var.get()}\n\n{exc}', parent=dialog)
            return
        for index, row in enumerate(rows):
            tree.insert('', 'end', iid=str(index), values=(site, row['Date'], row['_source_location'] or '(미기록)',
                row.get('검사방법', ''), row.get('작업구분', ''), row.get('라인번호', ''), row.get('Joint No.', ''), row.get('구간', ''), row.get('결과', '')))
        status_var.set(
            f'{site} · {mode} 미발행 {len(rows)}건 · 발행 완료 제외 {issued_count}건 '
            '(원본 읽기 전용)'
        )

    def accept():
        selected = tree.selection()
        if not selected:
            return
        if not messagebox.askyesno('선택 항목 가져오기',
            f'{site_var.get()}의 {len(selected)}건을 현재 {mode} 보고서에 추가할까요?\n기존 보고서 행은 유지됩니다.', parent=dialog):
            return
        result.extend(dict(rows[int(index)]) for index in selected)
        close_dialog()

    ttk.Button(buttons, text='전체 선택', command=lambda: tree.selection_set(tree.get_children())).pack(side='left')
    ttk.Button(buttons, text='새로고침', command=reload_rows).pack(side='left', padx=5)
    ttk.Button(buttons, text='취소', command=close_dialog).pack(side='right')
    import_button = ttk.Button(buttons, text='선택 항목 가져오기', command=accept, state='disabled')
    import_button.pack(side='right', padx=5)
    combo.bind('<<ComboboxSelected>>', reload_rows)
    tree.bind('<<TreeviewSelect>>', selection_changed)
    dialog.bind('<Escape>', lambda _event: close_dialog())
    dialog.protocol('WM_DELETE_WINDOW', close_dialog)
    dialog.grab_set()
    reload_rows()
    try:
        top_win.wait_window(dialog)
    finally:
        try:
            if top_win.winfo_exists():
                top_win.focus_force()
                if prev_focus is not None and prev_focus.winfo_exists():
                    prev_focus.focus_set()
                else:
                    parent.focus_set()
        except (tk.TclError, KeyError):
            pass
    return result
