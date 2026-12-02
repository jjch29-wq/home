"""Review planned and inspector-confirmed longitudinal film RT coverage."""

import json
import tempfile
import tkinter as tk
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from site_apps.central.src.site_profile import get_profile_data_dir


def coordinate(raw):
    try:
        value = Decimal(raw)
    except InvalidOperation:
        raise ValueError('위치와 길이는 숫자로 입력하세요.') from None
    if not value.is_finite() or value < 0:
        raise ValueError('위치와 길이는 0 이상의 유한한 값이어야 합니다.')
    return value


def uncovered(length, intervals):
    end = Decimal(0)
    gaps = []
    for start, stop in sorted(intervals):
        if start > end:
            gaps.append((end, start))
        end = max(end, stop)
    if end < length:
        gaps.append((end, length))
    return gaps


def save_record(path, payload):
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent,
                                         suffix='.tmp', delete=False) as stream:
            temporary = Path(stream.name)
            json.dump(payload, stream, ensure_ascii=False, indent=2)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def review_segments(length_text, changes_text, rows):
    length = coordinate(length_text)
    if not length:
        raise ValueError('검사 길이는 0보다 커야 합니다.')
    changes = [coordinate(value.strip()) for value in changes_text.split(',') if value.strip()]
    if any(not 0 < point < length for point in changes):
        raise ValueError('두께 변경 위치는 검사 범위 내부에 입력하세요.')
    planned, confirmed = [], []
    lines = []
    for row in rows.splitlines():
        if not row.strip():
            continue
        cells = [cell.strip() for cell in row.split(',')]
        if len(cells) not in (3, 5) or not cells[0]:
            raise ValueError('각 행에 회차, 계획 시작, 계획 끝과 선택 항목인 유효 시작, 유효 끝을 입력하세요.')
        name = cells[0]
        start, stop = map(coordinate, cells[1:3])
        if not start < stop <= length:
            raise ValueError(f'{name}: 계획 시작 < 끝 ≤ 검사 길이여야 합니다.')
        planned.append((start, stop, name))
        if len(cells) == 5 and any(cells[3:]):
            first, last = map(coordinate, cells[3:])
            if not first < last <= length:
                raise ValueError(f'{name}: 유효 시작 < 끝 ≤ 검사 길이여야 합니다.')
            confirmed.append((first, last))
        lines.append(f'{name} · 계획 {start}–{stop} mm')
    if not planned:
        raise ValueError('촬영 회차를 한 개 이상 입력하세요.')
    ordered = sorted(planned)
    for left, right in zip(ordered, ordered[1:]):
        lower, upper = sorted((left[1], right[0]))
        if any(lower <= point <= upper for point in changes):
            lines.append(f'{left[2]} / {right[2]} · 두께 변경 위치가 있는 연결부 확인 필요')
    for start, stop in uncovered(length, [(start, stop) for start, stop, _ in planned]):
        lines.append(f'계획 공백 · {start}–{stop} mm')
    gaps = uncovered(length, confirmed)
    if not gaps:
        lines.append('유효구간 연속 확인')
    else:
        status = '미확인 범위' if len(confirmed) < len(planned) else '유효구간 공백'
        lines.extend(f'{status} · {start}–{stop} mm' for start, stop in gaps)
    return lines


def open_longitudinal_review(parent, straight_length, profile, *, initial_rows=''):
    window = tk.Toplevel(parent)
    window.title('길이용접부 분할 구간 검토')
    window.transient(parent)
    body = ttk.Frame(window, padding=12)
    body.pack(fill='both', expand=True)
    fields = {}
    for key, label, default in (
        ('weld', '용접부 번호', ''),
        ('length', '검사 길이 (mm)', straight_length),
        ('changes', '두께 변경 위치 (mm, 쉼표 구분)', ''),
    ):
        ttk.Label(body, text=label).pack(anchor='w')
        fields[key] = ttk.Entry(body)
        fields[key].insert(0, default)
        fields[key].pack(fill='x')
    ttk.Label(body, text='용접선 기점 0 mm 기준 · 한 줄에 회차, 계획 시작, 계획 끝, 유효 시작, 유효 끝').pack(anchor='w', pady=(8, 0))
    ttk.Label(body, text='예: 1, 0, 160, 0, 145 · 마커와 영상 품질 확인 후 유효구간 입력').pack(anchor='w')
    rows = tk.Text(body, width=68, height=8)
    rows.pack(fill='both', expand=True)
    rows.insert('1.0', initial_rows)
    result = tk.Text(body, width=68, height=8, state='disabled', wrap='word')
    result.pack(fill='both', expand=True, pady=6)

    def current():
        return {**{key: field.get() for key, field in fields.items()}, 'rows': rows.get('1.0', 'end-1c')}

    def show(lines):
        result.configure(state='normal')
        result.delete('1.0', 'end')
        result.insert('1.0', '\n'.join(lines))
        result.configure(state='disabled')

    def review():
        data = current()
        try:
            show(review_segments(data['length'], data['changes'], data['rows']))
        except ValueError as error:
            show([str(error)])

    def transfer(*, save):
        try:
            folder = get_profile_data_dir(profile)
            if not folder:
                raise ValueError('프로필 업무 데이터 폴더를 확인하세요.')
            options = dict(parent=window, initialdir=folder, filetypes=[('RT 구간 기록', '*.json')])
            if save:
                data = current()
                if not data['weld'].strip():
                    raise ValueError('저장할 용접부 번호를 입력하세요.')
                lines = review_segments(data['length'], data['changes'], data['rows'])
                filename = filedialog.asksaveasfilename(**options, defaultextension='.json')
                if filename:
                    payload = {'profile': profile.profile_id, **data}
                    save_record(Path(filename), payload)
                    show([*lines, '저장 완료'])
            else:
                filename = filedialog.askopenfilename(**options)
                if not filename:
                    return
                data = json.loads(Path(filename).read_text(encoding='utf-8'))
                if not isinstance(data, dict) or data.get('profile') != profile.profile_id:
                    raise ValueError('현재 프로필의 RT 구간 기록을 선택하세요.')
                if not all(isinstance(data.get(key), str) for key in (*fields, 'rows')):
                    raise ValueError('RT 구간 기록 형식이 올바르지 않습니다.')
                review_segments(data['length'], data['changes'], data['rows'])
                if any(current().values()) and not messagebox.askyesno(
                    '기록 불러오기', '현재 입력을 불러온 기록으로 교체할까요?', parent=window
                ):
                    return
                for key, field in fields.items():
                    field.delete(0, 'end')
                    field.insert(0, data[key])
                rows.delete('1.0', 'end')
                rows.insert('1.0', data['rows'])
                review()
        except (ValueError, OSError) as error:
            messagebox.showerror('RT 구간 기록', str(error), parent=window)

    buttons = ttk.Frame(body)
    buttons.pack(fill='x')
    ttk.Button(buttons, text='구간 검토', command=review).pack(side='left')
    ttk.Button(buttons, text='저장', command=lambda: transfer(save=True)).pack(side='left', padx=4)
    ttk.Button(buttons, text='불러오기', command=lambda: transfer(save=False)).pack(side='left')
    ttk.Button(buttons, text='닫기', command=window.destroy).pack(side='right')
