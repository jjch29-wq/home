"""Advisory film RT checks for the SMB daily entry form."""

import math
import tkinter as tk
from tkinter import ttk


def asme_ug_review(thickness, source, object_to_film, source_to_film):
    """ASME BPVC.V (2025), Article 2, T-274, using the metric table."""
    if not all(math.isfinite(value) and value > 0 for value in (thickness, source, object_to_film)):
        raise ValueError('두께·유효 선원 크기·검사체 선원측–필름 거리는 양수여야 합니다.')
    limit = 0.51 if thickness < 50 else 0.76 if thickness <= 75 else 1.02 if thickness <= 100 else 1.78
    minimum = object_to_film * (1 + source / limit)
    ug = None
    if source_to_film is not None:
        if not math.isfinite(source_to_film) or source_to_film <= object_to_film:
            raise ValueError('선원–필름 거리는 검사체 선원측–필름 거리보다 커야 합니다.')
        ug = source * object_to_film / (source_to_film - object_to_film)
    return limit, minimum, ug


def open_rt_plan_review(parent, l3, straight_length, arrangement, *, profile=None):
    window = tk.Toplevel(parent)
    window.title('RT 촬영계획 검토')
    window.transient(parent)
    body = ttk.Frame(window, padding=12)
    body.pack(fill='both', expand=True)
    ttk.Label(body, text='필름 RT 계획 검토 · 실제 투과사진의 상질은 촬영 후 확인').pack(anchor='w')
    tabs = ttk.Notebook(body)
    tabs.pack(fill='x', pady=6)

    def fields(frame, definitions):
        variables = {}
        for row, (key, label, default) in enumerate(definitions):
            variables[key] = tk.StringVar(window, value=default)
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky='w', padx=4, pady=2)
            ttk.Entry(frame, textvariable=variables[key], width=14).grid(row=row, column=1, sticky='w', padx=4)
        return variables

    asme_tab, ks_tab = ttk.Frame(tabs, padding=6), ttk.Frame(tabs, padding=6)
    tabs.add(asme_tab, text='ASME V (2025)')
    tabs.add(ks_tab, text='KS B 0845 · 승인 절차서')
    asme = fields(asme_tab, [
        ('thickness', 'IQI 기준 두께 (mm)', ''),
        ('source', '유효 선원 크기 F (mm)', f'{math.hypot(3.5, 3.5):.2f}'),
        ('d', '검사체 선원측–필름 거리 d (mm)', ''), ('sfd', '실제 선원–필름 거리 (mm)', ''),
    ])
    contact = tk.BooleanVar(window, value=False)
    ttk.Checkbutton(asme_tab, text='단벽 밀착 가정 · IQI 기준 두께를 d로 사용',
                    variable=contact).grid(columnspan=2, sticky='w', padx=4)
    ttk.Label(asme_tab, text='F 기본값 4.95 mm · 3.5 × 3.5 mm 직사각 투영 기준').grid(columnspan=2, sticky='w', padx=4)
    ks = fields(ks_tab, [
        ('source', '유효 선원 크기 f (mm)', '3.5'), ('d', '검사체 선원측–필름 거리 L2 (mm)', ''),
        ('sfd', '실제 선원–필름 거리 (mm)', ''),
        ('distance_wire', '거리식에 사용하는 승인 선지름 (mm)', ''),
        ('required_wire', '필름 판독용 요구 IQI 선지름 (mm)', ''),
        ('measured_wire', '필수 IQI 위치 중 가장 큰 식별 선지름 (mm)', ''),
        ('ratio', '승인 계조계 기준값 (비율)', ''),
        ('base_density', '인접 모재 농도', ''), ('step_density', '계조계 중앙 농도', ''),
    ])
    ttk.Label(ks_tab, text='거리식 예외 배치는 승인 절차서 확인 · 필수 IQI 위치가 모두 확인된 경우만 입력').grid(columnspan=2, sticky='w', padx=4)

    coverage_frame = ttk.LabelFrame(body, text='L3 커버리지', padding=6)
    coverage_frame.pack(fill='x', pady=6)
    coverage = fields(coverage_frame, [
        ('od', '실제 외경 (mm) · 전 원주 검사 시', ''), ('length', '검사 범위 길이 (mm) · 외경 대신 입력 가능', straight_length),
        ('l3', '한 장의 유효 판독 길이 L3 (mm)', l3), ('count', '계획 필름 매수', ''),
        ('overlap', '필름 사이 겹침 (mm)', '0'),
    ])
    closed = tk.BooleanVar(window, value=not bool(straight_length))
    ttk.Checkbutton(coverage_frame, text='전 원주 · 마지막 장과 첫 장도 겹침', variable=closed).grid(columnspan=2, sticky='w')
    transverse = tk.BooleanVar(window, value=False)
    ttk.Checkbutton(coverage_frame, text='KS 횡균열 검출 요구 · DWSI 원주 ÷ 6 확인', variable=transverse).grid(columnspan=2, sticky='w')
    ttk.Label(coverage_frame, text=f"입력 화면 촬영 배치: {arrangement or '미선택'}").grid(columnspan=2, sticky='w')

    def number(values, key):
        raw = values[key].get().strip()
        if not raw:
            return None
        try:
            value = float(raw)
            if math.isfinite(value) and value >= 0:
                return value
        except ValueError:
            pass
        raise ValueError('숫자 입력란에 0 이상의 유한한 값을 입력하세요.')

    def compare(actual, criterion, *, upper):
        passed = actual <= criterion if upper else actual >= criterion
        return '충족' if passed or math.isclose(actual, criterion, rel_tol=1e-12) else '미충족'

    result = tk.StringVar(window, value='값을 입력하고 검토를 누르세요.')
    ttk.Label(body, textvariable=result, justify='left', wraplength=590, padding=(0, 4)).pack(fill='x')

    def review():
        is_ks = tabs.index('current') == 1
        lines = []
        try:
            if is_ks:
                source, d, sfd, wire = (number(ks, key) for key in ('source', 'd', 'sfd', 'distance_wire'))
                required, measured = (number(ks, key) for key in ('required_wire', 'measured_wire'))
                ratio, base, step = (number(ks, key) for key in ('ratio', 'base_density', 'step_density'))
                if source and d and wire:
                    minimum = d * source / wire
                    state = compare(sfd, minimum, upper=False) if sfd is not None and sfd > d else '판정 보류'
                    lines.append(f'KS 거리식 · 최소 SFD {minimum:.2f} mm · {state}')
                else:
                    lines.append('KS 거리식 · 승인 선지름과 촬영 조건 입력 필요')
                if required:
                    state = compare(measured, required, upper=True) if measured else '측정값 입력 필요'
                    lines.append(f'필름 IQI · 요구 {required:g} mm 이하 · {state}')
                if ratio is not None and base and step is not None:
                    measured_ratio = (base - step) / base
                    lines.append(f'계조계 · 측정 {measured_ratio:.3f} / 기준 {ratio:g} 이상 · '
                                 f'{compare(measured_ratio, ratio, upper=False)}')
            else:
                thickness, source, d, sfd = (number(asme, key) for key in ('thickness', 'source', 'd', 'sfd'))
                if thickness and source and d:
                    limit, minimum, _ = asme_ug_review(thickness, source, d, None)
                    lines.append(f'Ug 권고 최대 {limit:.2f} mm · Ug 기준 최소 선원–필름 거리 {minimum:.2f} mm')
                    if sfd is not None:
                        _, _, ug = asme_ug_review(thickness, source, d, sfd)
                        lines.append(f'계산 Ug {ug:.3f} mm · {compare(ug, limit, upper=True)}')
                else:
                    lines.append('ASME Ug · IQI 기준 두께, F, d 입력 필요')

            od, length, effective, count, overlap = (number(coverage, key) for key in ('od', 'length', 'l3', 'count', 'overlap'))
            if closed.get():
                length = math.pi * od if od else None
            if count and not count.is_integer():
                raise ValueError('계획 필름 매수는 정수로 입력하세요.')
            if length and effective and count and overlap is not None:
                joins = count if closed.get() and count > 1 else count - 1
                if joins and overlap >= effective:
                    raise ValueError('겹침 길이는 한 장의 유효 판독 길이보다 작아야 합니다.')
                required = (length + joins * overlap) / count
                lines.append(f'L3 · 장당 필요 {required:.2f} mm / 확보 {effective:g} mm · '
                             f'{compare(effective, required, upper=False)}')
            else:
                lines.append('L3 · 검사 범위, 유효 길이, 계획 매수 및 겹침 입력 필요')
            if is_ks and transverse.get():
                if arrangement == 'DWSI' and od and effective:
                    cap = math.pi * od / 6
                    lines.append(f'KS 횡균열 · L3 상한 {cap:.2f} mm · {compare(effective, cap, upper=True)}')
                else:
                    lines.append('KS 횡균열 · DWSI 배치와 실제 외경·L3 입력 필요')
        except ValueError as error:
            lines.append(str(error))
        result.set('\n'.join(lines))

    ttk.Button(body, text='검토', command=review).pack(side='left')
    if profile is not None:
        from site_apps.central.src.views.rt_longitudinal_review import open_longitudinal_review

        ttk.Button(body, text='길이용접부 분할 구간',
                   command=lambda: open_longitudinal_review(window, coverage['length'].get(), profile)).pack(side='left', padx=6)
    ttk.Button(body, text='닫기', command=window.destroy).pack(side='right')

    def refresh(*_):
        if contact.get():
            thickness = asme['thickness'].get()
            if asme['d'].get() != thickness:
                asme['d'].set(thickness)
        review()

    for variable in (*asme.values(), *ks.values(), *coverage.values(), contact, closed, transverse):
        variable.trace_add('write', refresh)
    tabs.bind('<<NotebookTabChanged>>', refresh, add='+')
    refresh()
