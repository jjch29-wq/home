"""Advisory film RT checks for the SMB daily entry form."""

import math
import tkinter as tk
from tkinter import ttk

from site_apps.central.src.views.rt_other_plans import (
    contact_film_window, curved_swsi_length, dwdi_cap_shadows, dwdi_exposures,
    internal_contact_image, panoramic_plan, planar_swsi_length,
)
from site_apps.central.src.views.rt_dwsi_coverage import DWSI_PLACEMENT, add_dwsi_coverage, exposure_layout
from site_apps.central.src.views.rt_ks_iqi import (
    KS_IQI_MODES, ks_distance_wire, ks_gradation_requirement, ks_iqi_requirement, ks_minimum_sfd,
)


# ASME BPVC.V-2025, Article 2, T-276, metric upper bounds and essential wires.
ASME_WIRE_SELECTION = (
    (6.4, 5, 4), (9.5, 6, 5), (12.7, 7, 6), (19.0, 8, 7),
    (25.4, 9, 8), (38.1, 10, 9), (50.8, 11, 10), (63.5, 12, 11),
    (101.6, 13, 12), (152.4, 14, 13), (203.2, 16, 14),
    (254.0, 17, 16), (304.8, 18, 17), (406.4, 20, 18), (508.0, 21, 20),
)
# T-233.2, nominal diameters in mm, wire No. 1 through No. 21.
ASME_WIRE_DIAMETERS = (
    0.08, 0.10, 0.13, 0.16, 0.20, 0.25, 0.33, 0.41, 0.51, 0.64, 0.81,
    1.02, 1.27, 1.60, 2.03, 2.54, 3.20, 4.06, 5.08, 6.35, 8.13,
)
FIELD_SOURCES = {
    'Ir-192 · N261844': (2.70, 1.65),
    'Se-75 · E054': (3.00, 3.00),
}
MAXIMUM_SOURCE_VIEW = '방향 미확인 · 최대 투영값'


def projected_source_size(diameter, length, *, side_on):
    """Maximum projected dimension of a cylindrical active source."""
    return math.hypot(diameter, length) if side_on else diameter


def asme_wire_iqi(thickness):
    """Return source-side and film-side (sets, wire identity, diameter)."""
    if not math.isfinite(thickness) or not 0 < thickness <= ASME_WIRE_SELECTION[-1][0]:
        raise ValueError('ASME 선형 IQI 표 범위는 0 초과 508.0 mm 이하입니다.')
    source, film = next((source, film) for upper, source, film in ASME_WIRE_SELECTION
                        if thickness <= upper)
    result = []
    for wire in (source, film):
        sets = tuple(letter for letter, first in zip('ABCD', (1, 6, 11, 16))
                     if first <= wire <= first + 5)
        result.append((sets, wire, ASME_WIRE_DIAMETERS[wire - 1]))
    return tuple(result)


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


def open_rt_plan_review(parent, l3, straight_length, arrangement, *, profile=None, straight=False):
    window = tk.Toplevel(parent)
    window.title('RT 검사방법 검토')
    window.transient(parent)
    body = ttk.Frame(window, padding=12)
    body.pack(fill='both', expand=True)
    ttk.Label(body, text='필름 RT 계획 검토 · 실제 투과사진의 상질은 촬영 후 확인').pack(anchor='w')
    source_row = ttk.Frame(body)
    source_row.pack(fill='x', pady=(5, 0))
    source_choice = tk.StringVar(window, value='직접 입력')
    source_info = tk.StringVar(window)
    ttk.Label(source_row, text='공통 선원').pack(side='left', padx=(0, 5))
    ttk.Combobox(source_row, textvariable=source_choice, values=('직접 입력', *FIELD_SOURCES),
                 state='readonly', width=22).pack(side='left')
    ttk.Label(source_row, textvariable=source_info).pack(side='left', padx=6)
    tabs = ttk.Notebook(body)
    tabs.pack(fill='both', expand=True, pady=6)

    def fields(frame, definitions, shared=None):
        variables = {}
        for row, (key, label, default) in enumerate(definitions):
            variables[key] = shared[key] if shared and key in shared else tk.StringVar(window, value=default)
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky='w', padx=4, pady=2)
            ttk.Entry(frame, textvariable=variables[key], width=14).grid(row=row, column=1, sticky='w', padx=4)
        return variables

    asme_tab, ks_tab = ttk.Frame(tabs, padding=6), ttk.Frame(tabs, padding=6)
    tabs.add(asme_tab, text='ASME V (2025)')
    tabs.add(ks_tab, text='KS B 0845 · 승인 절차서')
    asme = fields(asme_tab, [
        ('thickness', 'IQI 선정용 단벽 기준 두께 (mm)', ''),
        ('source', '유효 선원 크기 F (mm)', ''),
        ('d', '검사체 선원측–필름 거리 d (mm)', ''), ('sfd', '실제 선원–필름 거리 (mm)', ''),
    ])
    contact = tk.BooleanVar(window, value=False)
    ttk.Checkbutton(asme_tab, text='단벽 밀착 가정 · IQI 기준 두께를 d로 사용',
                    variable=contact).grid(columnspan=2, sticky='w', padx=4)
    source_view = tk.StringVar(window, value='직접 입력')
    ttk.Label(asme_tab, text='방출부를 보는 방향').grid(row=5, column=0, sticky='w', padx=4)
    source_view_picker = ttk.Combobox(
        asme_tab, textvariable=source_view,
        values=(MAXIMUM_SOURCE_VIEW, '축 방향', '축에 직각', '직접 입력'),
        state='disabled', width=24,
    )
    source_view_picker.grid(row=5, column=1, sticky='w', padx=4)
    asme_source_entry = asme_tab.grid_slaves(row=1, column=1)[0]
    ttk.Label(asme_tab, text='등록 선원 선택 시 최대 투영값으로 검토합니다. 촬영 방향을 확인한 경우 변경하세요.',
              wraplength=490).grid(columnspan=2, sticky='w', padx=4)
    ttk.Label(asme_tab, text='IQI 두께는 T-276에 따라 용접 보강을 반영한 단벽 기준값을 입력하세요.',
              wraplength=490).grid(columnspan=2, sticky='w', padx=4, pady=4)
    ks = fields(ks_tab, [
        ('source', '유효 선원 크기 f (mm)', ''), ('d', '검사체 선원측–필름 거리 L2 (mm)', ''),
        ('sfd', '실제 선원–필름 거리 (mm)', ''),
        ('distance_wire', '거리식에 사용하는 승인 선지름 (mm)', ''),
        ('required_wire', '필름 판독용 요구 IQI 선지름 (mm)', ''),
        ('measured_wire', '필수 IQI 위치 중 가장 큰 식별 선지름 (mm)', ''),
        ('ratio', '승인 계조계 기준값 (비율)', ''),
        ('base_density', '인접 모재 농도', ''), ('step_density', '계조계 중앙 농도', ''),
    ])
    ks_source_mode = tk.StringVar(window, value='공통 선원 자동')
    ks_source_entry = ks_tab.grid_slaves(row=0, column=1)[0]
    ks_linked_source = tk.StringVar(window)
    ttk.Label(ks_tab, text='선원 크기 입력 방식').grid(row=9, column=0, sticky='w', padx=4)
    ttk.Combobox(ks_tab, textvariable=ks_source_mode, values=('공통 선원 자동', 'KS 직접 입력'),
                 state='readonly', width=17).grid(row=9, column=1, sticky='w', padx=4)
    ttk.Label(ks_tab, text='승인 절차서에 별도 f가 지정되어 있으면 KS 직접 입력을 선택하세요.',
              wraplength=490).grid(columnspan=2, sticky='w', padx=4)

    def ks_uses_common_source():
        return ks_source_mode.get() == '공통 선원 자동' and source_choice.get() in FIELD_SOURCES
    ttk.Label(ks_tab, text='거리식 예외 배치는 승인 절차서 확인 · 필수 IQI 위치가 모두 확인된 경우만 입력').grid(columnspan=2, sticky='w', padx=4)
    ks_iqi_box = ttk.LabelFrame(ks_tab, text='SIS H 101 Rev.5 · 투과도계 자동 조회', padding=4)
    ks_iqi_box.grid(columnspan=2, sticky='ew', padx=4, pady=4)
    ks_iqi = fields(ks_iqi_box, [('thickness', '모재 두께; T 용접은 T1+T2 (mm)', '')])
    ks_iqi_mode = tk.StringVar(window, value={
        'DWSI': '강관 원주 · 이중벽 편면', '중심 파노라마': '강관 원주 · 내부 선원',
    }.get(arrangement, ''))
    ks_mode_is_manual = False
    ks_imported_dimensions = {}

    def mark_ks_mode_manual(_event):
        nonlocal ks_mode_is_manual
        ks_mode_is_manual = True

    ks_iqi_grade = tk.StringVar(window)
    ks_iqi_material = tk.StringVar(window, value='강재')
    for row, (label, variable, choices) in enumerate((
        ('용접부·촬영방법', ks_iqi_mode, tuple(KS_IQI_MODES)),
        ('요구 상질', ks_iqi_grade, ()),
        ('투과도계 재질 형식', ks_iqi_material, ('강재', '스테인리스')),
    ), start=1):
        ttk.Label(ks_iqi_box, text=label).grid(row=row, column=0, sticky='w', padx=4, pady=2)
        entry = ttk.Combobox(ks_iqi_box, textvariable=variable, values=choices, state='readonly', width=20)
        entry.grid(row=row, column=1, sticky='w', padx=4)
        if variable is ks_iqi_grade:
            ks_grade_picker = entry
        elif variable is ks_iqi_mode:
            entry.bind('<<ComboboxSelected>>', mark_ks_mode_manual, add='+')
    pipe_distance_grade = tk.StringVar(window)
    ttk.Label(ks_iqi_box, text='원주 거리식의 표 9 상질 (P1/P2 선택 시)').grid(row=4, column=0, sticky='w', padx=4)
    ttk.Combobox(ks_iqi_box, textvariable=pipe_distance_grade, values=('', 'A', 'B'),
                 state='readonly', width=6).grid(row=4, column=1, sticky='w', padx=4)
    ks_plate_contact = tk.BooleanVar(window)
    ks_auto_gradation = tk.BooleanVar(window)
    ttk.Checkbutton(ks_iqi_box, text='강판 맞대기 단벽 밀착 확인 · L2에 모재 두께 적용',
                    variable=ks_plate_contact).grid(columnspan=2, sticky='w', padx=4)
    ttk.Checkbutton(ks_iqi_box, text='계조계 적용 대상 확인 · 표 14 기준 자동 조회',
                    variable=ks_auto_gradation).grid(columnspan=2, sticky='w', padx=4)
    ttk.Button(ks_iqi_box, text='같은 배치의 촬영계획 값 가져오기',
               command=lambda: import_ks_plan()).grid(columnspan=2, sticky='w', padx=4, pady=2)
    ks_import_status = tk.StringVar(window)
    ttk.Label(ks_iqi_box, textvariable=ks_import_status, wraplength=490).grid(columnspan=2, sticky='w', padx=4)
    ks_required_entry = ks_tab.grid_slaves(row=4, column=1)[0]
    ks_auto_required = tk.StringVar(window)
    ks_auto_fields = {key: tk.StringVar(window) for key in ('d', 'distance_wire', 'ratio')}
    ks_auto_entries = {key: ks_tab.grid_slaves(row=row, column=1)[0]
                       for key, row in (('d', 1), ('distance_wire', 3), ('ratio', 6))}

    def update_ks_iqi_grades(*_):
        _, choices = KS_IQI_MODES.get(ks_iqi_mode.get(), (None, ()))
        ks_grade_picker.configure(values=choices)
        if ks_iqi_grade.get() not in choices:
            ks_iqi_grade.set('')
        refresh()

    plan_tab = ttk.Frame(tabs, padding=6)
    tabs.add(plan_tab, text='촬영계획')
    tabs.select(plan_tab)
    selectors = ttk.Frame(plan_tab)
    selectors.pack(fill='x')
    direction = tk.StringVar(window, value='길이' if straight else '원주')
    method = tk.StringVar(window, value='DWSI' if straight or arrangement == 'DWSI' else
                          'SWSI' if arrangement == '중심 파노라마' else '')
    for label, variable, choices in (
        ('용접부', direction, ('길이', '원주')),
        ('투과방법', method, ('DWSI', 'SWSI', 'DWDI')),
    ):
        ttk.Label(selectors, text=label).pack(side='left', padx=(0, 4))
        ttk.Combobox(selectors, textvariable=variable, values=choices, state='readonly',
                     width=8).pack(side='left', padx=(0, 10))
    placement_row = ttk.Frame(plan_tab)
    placement_row.pack(fill='x', pady=(4, 0))
    ttk.Label(placement_row, text='촬영 배치').pack(side='left', padx=(0, 4))
    placement = ttk.Combobox(placement_row, state='readonly', width=37)
    placement.pack(side='left')
    standard_row = ttk.Frame(plan_tab)
    standard_row.pack(fill='x', pady=(4, 0))
    standard = tk.StringVar(window, value='ISO')
    ttk.Label(standard_row, text='적용 기준').pack(side='left', padx=(0, 4))
    ttk.Combobox(standard_row, textvariable=standard, values=('기하만', 'KS', 'ASME', 'ISO'),
                 state='readonly', width=8).pack(side='left')
    standard_hint = tk.StringVar(window)
    ttk.Label(standard_row, textvariable=standard_hint).pack(side='left', padx=6)
    standard_link = ttk.Button(standard_row)
    dwsi_placement = tk.StringVar(window, value=DWSI_PLACEMENT)
    empty_placement = tk.StringVar(window)
    straight_swsi_placement = tk.StringVar(window, value='일반 단벽')
    swsi_placement = tk.StringVar(window, value='중심 파노라마' if arrangement == '중심 파노라마' else '일반 단벽')
    dwdi_placement = tk.StringVar(window, value='타원상')
    coverage_frame = ttk.LabelFrame(plan_tab, text='수동 L3 커버리지', padding=6)
    coverage = fields(coverage_frame, [
        ('od', '실제 외경 (mm) · 전 원주 검사 시', ''), ('length', '검사 범위 길이 (mm) · 외경 대신 입력 가능', straight_length),
        ('l3', '한 장의 유효 판독 길이 L3 (mm)', l3), ('count', '계획 필름 매수', ''),
        ('overlap', '필름 사이 겹침 (mm)', '0'),
    ])
    closed = tk.BooleanVar(window, value=not straight)
    closed_check = ttk.Checkbutton(coverage_frame, text='전 원주 · 마지막 장과 첫 장도 겹침', variable=closed)
    closed_check.grid(columnspan=2, sticky='w')
    ttk.Label(coverage_frame, text='필름 매수 기준 검토 · 선원 노출 횟수는 별도').grid(columnspan=2, sticky='w')
    dwsi_fields = {key: coverage[key] for key in ('od', 'length', 'overlap')}
    dwsi_fields.update({key: tk.StringVar(window, value=default) for key, default in (
        ('axial_sfd', ''), ('arc_sfd', ''), ('wall', '6, 30'), ('arc_gap', '0'),
    )})
    dwsi_panel = add_dwsi_coverage(plan_tab, direction, standard, dwsi_fields, profile)
    panorama_panel = ttk.LabelFrame(plan_tab, text='중심 파노라마 · 전 원주 1회 동시 노출 배치', padding=6)
    fields(panorama_panel, [
        ('od', '실제 외경 (mm)', ''),
        ('l3', '한 장의 유효 판독 길이 (용접선 기준 mm)', l3),
        ('overlap', '필요한 유효 겹침 (mm)', '0'),
    ], coverage)
    panorama_rows = tk.Text(panorama_panel, width=63, height=10, state='disabled', wrap='word')
    panorama_scroll = ttk.Scrollbar(panorama_panel, command=panorama_rows.yview)
    panorama_rows.configure(yscrollcommand=panorama_scroll.set)
    panorama_rows.grid(row=3, columnspan=2, sticky='nsew', pady=4)
    panorama_scroll.grid(row=3, column=2, sticky='ns')
    panorama_panel.rowconfigure(3, weight=1)
    panorama_panel.columnconfigure(0, weight=1)

    planar_panel = ttk.LabelFrame(plan_tab, text='평판 단벽 · 정렬된 선원과 평행 필름', padding=6)
    planar = fields(planar_panel, [
        ('wall', '판 두께 (mm)', ''),
        ('sfd', '선원–필름 거리 (mm)', ''),
        ('gap', '검사체–필름 간격 (mm)', '0'),
        ('window', '필름 중앙의 판독 가능 길이 (mm)', ''),
        ('length', '검사 길이 (mm)', straight_length),
        ('overlap', '필요한 유효 겹침 (mm)', '0'),
    ], coverage)
    planar_grade = tk.StringVar(window, value='B')
    planar_grade_label = ttk.Label(planar_panel, text='ISO 촬영 등급')
    planar_grade_picker = ttk.Combobox(planar_panel, values=('A', 'B'), textvariable=planar_grade,
                                       state='readonly', width=12)
    curved_panel = ttk.LabelFrame(plan_tab, text='일반 단벽 · 관 내부 편심 선원 / 외면 밀착 필름', padding=6)
    curved = fields(curved_panel, [
        ('od', '실제 배관 외경 (mm)', ''),
        ('wall', '관벽 두께 (mm)', ''),
        ('sfd', '선원–필름 중앙 거리 SFD (mm)', ''),
        ('film', '필름 전체 길이 (mm)', '300'),
        ('margin', '필름 끝 제외량 (한쪽 mm)', '25'),
        ('reinforcement', '안쪽 비드 돌출 높이 (mm, 선택)', ''),
        ('overlap', '필요한 유효 겹침 (mm)', '0'),
        ('target', '영상 위치를 확인할 목표 구간 (mm, 선택)', ''),
    ], coverage)
    curved_grade = tk.StringVar(window, value='B')
    curved_grade_label = ttk.Label(curved_panel, text='ISO 촬영 등급')
    curved_grade_picker = ttk.Combobox(curved_panel, values=('A', 'B'), textvariable=curved_grade,
                                       state='readonly', width=12)
    ttk.Label(curved_panel, text='입력값 변경 시 자동 계산 · 전 원주 균등 배치(1회 1매) · 중심 선원은 중심 파노라마 선택',
              wraplength=505).grid(row=9, columnspan=2, sticky='w', padx=4, pady=4)
    dwdi_panel = ttk.LabelFrame(plan_tab, text='DWDI · 지름 단면의 비드 영상', padding=6)
    dwdi = fields(dwdi_panel, [
        ('od', '실제 외경 (mm)', ''),
        ('wall', '관벽 두께 (mm)', ''),
        ('width', '용접 폭 (mm)', ''),
        ('sfd', '선원–필름 반경 방향 거리 (mm, 투영 시)', ''),
        ('gap', '외면–평면 필름 간격 (mm)', '0'),
        ('offset', '선원 축 방향 오프셋 (mm, 타원상)', ''),
        ('window', '필름 중앙의 축 방향 판독 폭 (mm, 선택)', ''),
    ], coverage)
    ttk.Label(dwdi_panel, text='영상 검토는 지름 단면의 외면 비드 폭 기준입니다. 전체 영상과 상질은 촬영 후 확인합니다.',
              wraplength=505).grid(columnspan=2, sticky='w', padx=4, pady=4)

    def plan_panel():
        if method.get() == 'DWSI':
            return dwsi_panel
        if method.get() == 'DWDI':
            return dwdi_panel
        if method.get() == 'SWSI' and placement.get() == '중심 파노라마':
            return panorama_panel
        if method.get() == 'SWSI' and placement.get() == '평판 단벽':
            return planar_panel
        if method.get() == 'SWSI' and direction.get() == '원주' and placement.get() == '일반 단벽':
            return curved_panel
        return coverage_frame

    def import_ks_plan():
        active = plan_panel()
        mode = None
        dimensions = {}

        def read(values, key):
            try:
                return number(values, key)
            except ValueError:
                return None

        if active is planar_panel:
            mode = '강판 맞대기'
            wall, gap = (read(planar, key) for key in ('wall', 'gap'))
            dimensions = {'모재 두께': wall, 'SFD': read(planar, 'sfd'),
                          'L2': wall + gap if wall and gap is not None else None}
        elif active is curved_panel:
            mode = '강관 원주 · 내부 선원'
            wall = read(curved, 'wall')
            dimensions = {'모재 두께': wall, 'SFD': read(curved, 'sfd'), 'L2': wall}
        elif active is panorama_panel:
            mode = '강관 원주 · 내부 선원'
        elif active is dwsi_panel and direction.get() == '원주':
            mode = '강관 원주 · 이중벽 편면'
            od, gap = (read(dwsi_fields, key) for key in ('od', 'arc_gap'))
            wall = read(dwsi_fields, 'wall') if ',' not in dwsi_fields['wall'].get() else None
            dimensions = {'모재 두께': wall, 'SFD': read(dwsi_fields, 'arc_sfd'),
                          'L2': od + gap if od and gap is not None else None}
        elif active is dwdi_panel and direction.get() == '원주':
            mode = '강관 원주 · 이중벽 양면'
            dimensions = {'모재 두께': read(dwdi, 'wall')}
        if mode is None:
            ks_import_status.set('이 촬영 배치의 입력값은 KS 탭에서 직접 확인하세요.')
            return
        previous_mode = ks_iqi_mode.get()
        if previous_mode and previous_mode != mode and ks_mode_is_manual:
            ks_import_status.set(f'배치가 다릅니다. 계획: {mode} / KS: {previous_mode}. KS 입력을 유지했습니다.')
            return
        added, differences = [], []
        destinations = {'모재 두께': ks_iqi['thickness'], 'SFD': ks['sfd'], 'L2': ks['d']}
        if previous_mode != mode:
            ks_iqi_mode.set(mode)
            added.append('촬영방법')
            for label, imported in ks_imported_dimensions.items():
                destination = destinations[label]
                if destination.get().strip() == imported:
                    destination.set('')
            ks_imported_dimensions.clear()
        for label, value in dimensions.items():
            if not value:
                continue
            destination = destinations[label]
            existing = destination.get().strip()
            if not existing:
                imported = f'{value:g}'
                destination.set(imported)
                ks_imported_dimensions[label] = imported
                added.append(label)
            else:
                try:
                    same = math.isclose(float(existing), value, rel_tol=1e-9)
                except ValueError:
                    same = False
                if not same:
                    differences.append(f'{label} 계획 {value:g} / KS {existing} mm')
                    if label == '모재 두께':
                        break
        messages = []
        if added:
            messages.append(f'촬영계획에서 가져옴 · {", ".join(added)}')
        if differences:
            messages.append('기존 KS 입력 유지 · ' + ' · '.join(differences))
        ks_import_status.set('\n'.join(messages) or '가져올 새 값이 없습니다. KS 입력을 확인하세요.')

    def open_ks_plan():
        import_ks_plan()
        tabs.select(ks_tab)

    def update_plan(*_):
        selected = method.get()
        if selected == 'DWSI':
            placement.configure(textvariable=dwsi_placement, values=(DWSI_PLACEMENT,))
        elif selected == 'SWSI':
            if direction.get() == '길이':
                placement.configure(textvariable=straight_swsi_placement, values=('일반 단벽', '평판 단벽'))
            else:
                placement.configure(textvariable=swsi_placement, values=('일반 단벽', '중심 파노라마', '기타 배치 · 수동'))
        elif selected == 'DWDI':
            placement.configure(textvariable=dwdi_placement, values=('타원상', '중첩상'))
        else:
            placement.configure(textvariable=empty_placement, values=())
        active = plan_panel()
        for panel in (dwsi_panel, coverage_frame, panorama_panel, planar_panel, curved_panel, dwdi_panel):
            if panel is not active:
                panel.pack_forget()
        active.pack(fill='both' if active in (dwsi_panel, panorama_panel) else 'x',
                    expand=active in (dwsi_panel, panorama_panel), pady=6)
        closed_check.configure(state='disabled' if direction.get() == '길이' else 'normal')
        closed.set(direction.get() == '원주')
        review()

    def update_standard(*_):
        selected = standard.get()
        for row, label, picker in ((6, planar_grade_label, planar_grade_picker),
                                   (8, curved_grade_label, curved_grade_picker)):
            if selected == 'ISO':
                label.grid(row=row, column=0, sticky='w', padx=4)
                picker.grid(row=row, column=1, sticky='w')
            else:
                label.grid_remove()
                picker.grid_remove()
        standard_link.pack_forget()
        if selected in ('KS', 'ASME'):
            standard_link.configure(text=f'{selected} 검토 열기',
                                    command=open_ks_plan if selected == 'KS' else lambda: tabs.select(asme_tab))
            standard_link.pack(side='left')
        standard_hint.set('ISO 17636-1 규정 반영' if selected == 'ISO' else '기하학적 계획값')
        review()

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

    result = tk.StringVar(window)
    result_label = ttk.Label(body, textvariable=result, justify='left', wraplength=590, padding=(0, 4))

    def review():
        is_plan = tabs.select() == str(plan_tab)
        if is_plan and method.get() == 'DWSI':
            result_label.pack_forget()
            return
        result_label.pack(fill='x', before=buttons)
        is_ks = tabs.index('current') == 1
        lines = []
        try:
            if is_ks:
                linked = ks_uses_common_source()
                source = number(asme if linked else ks, 'source')
                mode, grade = ks_iqi_mode.get(), ks_iqi_grade.get()
                thickness = number(ks_iqi, 'thickness')
                sfd = number(ks, 'sfd')
                d, wire, ratio = (number(ks, key) if str(ks_auto_entries[key].cget('state')) == 'normal'
                                  else None for key in ('d', 'distance_wire', 'ratio'))
                for value in ks_auto_fields.values():
                    value.set('')
                if ks_plate_contact.get() and mode == '강판 맞대기' and thickness:
                    d = thickness
                    ks_auto_fields['d'].set(f'{d:g}')
                distance_grade = pipe_distance_grade.get() if grade in ('P1', 'P2') else ''
                if thickness and mode and grade and wire is None:
                    try:
                        wire = ks_distance_wire(mode, grade, thickness, distance_grade)
                    except ValueError as error:
                        lines.append(f'거리식용 선경 · {error}')
                    else:
                        ks_auto_fields['distance_wire'].set(f'{wire:.3f}'.removesuffix('0'))
                if ks_auto_gradation.get() and thickness:
                    try:
                        ratio, kind = ks_gradation_requirement(thickness, grade)
                    except ValueError as error:
                        lines.append(str(error))
                    else:
                        ks_auto_fields['ratio'].set(f'{ratio:g}')
                        lines.append(f'표 14 계조계 · {kind}형 · 기준 {ratio:g} 이상')
                if linked:
                    lines.append(f'KS f · 공통 선원 {source:g} mm · {source_view.get()}' if source else
                                 'KS f · ASME 탭에서 투영 방향이나 직접 입력값을 확인하세요.')
                required = None
                ks_auto_required.set('')
                if ks_iqi['thickness'].get().strip():
                    try:
                        if not mode or not grade:
                            raise ValueError('KS 투과도계 자동 조회 · 촬영방법과 요구 상질을 선택하세요.')
                        table, required, packs = ks_iqi_requirement(mode, grade, thickness, ks_iqi_material.get())
                        ks_auto_required.set(f'{required:.3f}'.removesuffix('0'))
                        lines.append(f'표 {table} · {grade}급 · 요구 선경 Ø{required:g} mm'
                                     f' · 표 3 호칭 {", ".join(packs)}')
                    except ValueError as error:
                        lines.append(str(error))
                else:
                    required = number(ks, 'required_wire')
                measured = number(ks, 'measured_wire')
                base, step = (number(ks, key) for key in ('base_density', 'step_density'))
                if mode and grade and source and d and wire:
                    try:
                        minimum = ks_minimum_sfd(mode, grade, source, d, wire)
                    except ValueError as error:
                        lines.append(str(error))
                    else:
                        state = compare(sfd, minimum, upper=False) if sfd is not None and sfd > d else '판정 보류'
                        lines.append(f'KS 거리식 · L2 기준 최소 SFD {minimum:.2f} mm · {state}')
                        if mode in ('강판 맞대기', '강판 T 용접'):
                            lines.append('L1–L3 조건 별도 확인')
                        elif mode in ('강관 원주 · 내부 선원', '강관 원주 · 이중벽 양면'):
                            lines.append('전 원주 동시 촬영·양면 관찰 예외는 승인 절차서 확인')
                else:
                    lines.append('KS 거리식 · 승인 선지름과 촬영 조건 입력 필요')
                if required:
                    state = compare(measured, required, upper=True) if measured else '측정값 입력 필요'
                    lines.append(f'필름 IQI · 요구 {required:g} mm 이하 · {state}')
                if ratio is not None and base and step is not None:
                    measured_ratio = (base - step) / base
                    lines.append(f'계조계 · 측정 {measured_ratio:.3f} / 기준 {ratio:g} 이상 · '
                                 f'{compare(measured_ratio, ratio, upper=False)}')
            elif not is_plan:
                thickness = number(asme, 'thickness')
                if thickness is None:
                    lines.append('ASME 선형 IQI · 선정용 단벽 기준 두께 입력 필요')
                else:
                    try:
                        source_iqi, film_iqi = asme_wire_iqi(thickness)
                    except ValueError as error:
                        lines.append(str(error))
                    else:
                        for side, (sets, wire, diameter) in (('선원측', source_iqi), ('필름측', film_iqi)):
                            lines.append(f'선형 IQI {side} · {"/".join(sets)} 세트 · 필수 {wire}번 · Ø{diameter:.2f} mm')
                source, d, sfd = (number(asme, key) for key in ('source', 'd', 'sfd'))
                if thickness and source and d:
                    limit, minimum, _ = asme_ug_review(thickness, source, d, None)
                    lines.append(f'Ug 권고 최대 {limit:.2f} mm · Ug 기준 최소 선원–필름 거리 {minimum:.2f} mm')
                    if sfd is not None:
                        _, _, ug = asme_ug_review(thickness, source, d, sfd)
                        lines.append(f'계산 Ug {ug:.3f} mm · {compare(ug, limit, upper=True)}')
                else:
                    lines.append('ASME Ug · IQI 기준 두께, F, d 입력 필요')

            if not is_plan:
                result.set('\n'.join(lines))
                return
            active = plan_panel()
            if active is panorama_panel:
                panorama_rows.configure(state='normal')
                panorama_rows.delete('1.0', 'end')
                panorama_rows.configure(state='disabled')
                od, effective, overlap = (number(coverage, key) for key in ('od', 'l3', 'overlap'))
                if not od or not effective or overlap is None:
                    raise ValueError('실제 외경, 한 장의 유효 판독 길이, 필요한 겹침을 입력하세요.')
                span, spacing, ranges = panoramic_plan(od, effective, overlap)
                lines.append(f'전 원주 {span:.2f} mm · 동시 노출 1회 조건 · 필름 {len(ranges)}매')
                lines.append(f'중심 간격 {spacing:.2f} mm · 이음부 유효 겹침 {effective - spacing:.2f} mm')
                detail = []
                for index, (start, stop) in enumerate(ranges, 1):
                    if stop - start >= span:
                        detail.append(f'{index}번 필름 · 전 원주 포함')
                    else:
                        centre = (index - 1) * spacing
                        detail.append(f'{index}번 필름 · 중심 {centre / span * 360:.2f}°'
                                      f' · {start % span:.2f}~{stop % span:.2f} mm'
                                      + (' (기점 통과)' if start < 0 or stop >= span else ''))
                panorama_rows.configure(state='normal')
                panorama_rows.insert('1.0', '\n'.join(detail))
                panorama_rows.configure(state='disabled')
                result.set('\n'.join(lines))
                return
            if active is curved_panel:
                od, film_length, margin = (number(curved, key) for key in ('od', 'film', 'margin'))
                if any(value is None for value in (od, film_length, margin)):
                    raise ValueError('외경, 필름 전체 길이, 한쪽 끝 제외량을 입력하세요.')
                film_window = contact_film_window(od, film_length, margin)
                lines.append(f'필름 판독 가능 호 길이(계획) {film_window:.2f} mm'
                             f' · 전체 {film_length:g} mm − 양끝 각 {margin:g} mm · 원주 이내')
                wall, sfd, overlap = (
                    number(curved, key) for key in ('wall', 'sfd', 'overlap')
                )
                if any(value is None for value in (wall, sfd, overlap)):
                    raise ValueError('회당 길이와 매수를 보려면 두께, SFD, 겹침을 입력하세요.')
                if not 0 < wall < sfd < od / 2:
                    raise ValueError(f'이 배치의 SFD는 관벽 두께({wall:g} mm)보다 크고 '
                                     f'외경의 절반({od / 2:g} mm)보다 작아야 합니다.')
                reinforcement = number(curved, 'reinforcement') or 0
                thickness_limit, image_limit = curved_swsi_length(
                    od, wall, sfd, film_window, curved_grade.get() if standard.get() == 'ISO' else None,
                    reinforcement=reinforcement,
                )
                effective = min(thickness_limit, image_limit)
                target = number(curved, 'target')
                if target is not None:
                    if not 0 < target <= math.pi * od:
                        raise ValueError('목표 구간은 0보다 크고 전 원주 길이 이하여야 합니다.')
                    effective = min(effective, target)
                spacing, ranges = exposure_layout(math.pi * od, effective, overlap, closed=True)
                limit_note = f'ISO 투과두께 상한 {thickness_limit:.2f} mm · ' if standard.get() == 'ISO' else ''
                lines.append(f'{limit_note}영상 위치 상한 {image_limit:.2f} mm')
                lines.append(f'회당 계획 유효길이 {effective:.2f} mm · 필름 {len(ranges)}매 · 촬영 {len(ranges)}회')
                radius = od / 2
                end = effective / 2
                root = internal_contact_image(radius, radius - sfd, radius - wall, end)
                edge = internal_contact_image(radius, radius - sfd, radius - wall - reinforcement, end)
                lines.append(f'구간 양끝 영상(필름 중앙 기준) · 외면 ±{end:.2f} mm · 루트 ±{root:.2f} mm')
                if reinforcement:
                    lines.append(f'안쪽 비드 끝 영상 ±{edge:.2f} mm · 돌출 높이 {reinforcement:g} mm')
                lines.append(f'판독 경계 ±{film_window / 2:.2f} mm · 최소 여유 '
                             f'{max(0, film_window / 2 - max(end, root, edge)):.2f} mm')
                if target is not None and target > effective:
                    target_root = internal_contact_image(radius, radius - sfd, radius - wall, target / 2)
                    target_edge = internal_contact_image(radius, radius - sfd, radius - wall - reinforcement, target / 2)
                    margin = film_window / 2 - max(target / 2, target_root, target_edge)
                    lines.append(f'목표 구간 양끝 · 외면 ±{target / 2:.2f} / 루트 ±{target_root:.2f} mm'
                                 + (f' / 비드 끝 ±{target_edge:.2f} mm' if reinforcement else ''))
                    lines.append(f'목표 구간 판독 경계 · {"여유" if margin >= 0 else "초과"} {abs(margin):.2f} mm')
                overlap_start = spacing - effective / 2
                common_root = internal_contact_image(radius, radius - sfd, radius - wall, overlap_start)
                if len(ranges) > 1:
                    lines.append(f'겹침구간 루트 영상 · 앞 장 {common_root:+.2f}~{root:+.2f} mm'
                                 f' / 뒤 장 {-root:+.2f}~{-common_root:+.2f} mm')
                lines.append(f'중심 간격 {spacing:.2f} mm ({360 / len(ranges):.2f}°)'
                             f' · 유효 겹침 {max(0, effective - spacing):.2f} mm')
                lines.append('기하학적 계획값 · 승인 절차서의 최소 회차와 실제 상질은 별도 확인')
                result.set('\n'.join(lines))
                return
            if active is planar_panel:
                wall, sfd, gap, film_window, length, overlap = (
                    number(planar, key) for key in ('wall', 'sfd', 'gap', 'window', 'length', 'overlap')
                )
                if any(value is None for value in (wall, sfd, gap, film_window, overlap)):
                    raise ValueError('두께, SFD, 간격, 필름 판독 길이와 겹침을 입력하세요.')
                iso = standard.get() == 'ISO'
                thickness_limit, image_limit = planar_swsi_length(
                    wall, sfd, gap, film_window, planar_grade.get() if iso else None,
                )
                effective = min(thickness_limit, image_limit)
                limit_note = f'ISO 투과두께 상한 {thickness_limit:.2f} mm · ' if iso else ''
                lines.append(f'{limit_note}영상 위치 상한 {image_limit:.2f} mm')
                lines.append(f'회당 계획 유효길이 {effective:.2f} mm')
                if length is not None:
                    spacing, ranges = exposure_layout(length, effective, overlap, closed=False)
                    lines.append(f'촬영 {len(ranges)}회 · 중심 간격 {spacing:.2f} mm' if len(ranges) > 1 else '촬영 1회')
                result.set('\n'.join(lines))
                return
            if active is dwdi_panel:
                if direction.get() != '원주':
                    raise ValueError('현재 DWDI 자동 검토는 원주 맞대기 용접을 지원합니다.')
                od, wall, width = (number(dwdi, key) for key in ('od', 'wall', 'width'))
                if not od or not wall or not width:
                    raise ValueError('실제 외경, 관벽 두께와 용접 폭을 입력하세요.')
                elliptical = dwdi_placement.get() == '타원상'
                if not 0 < wall < od / 2:
                    raise ValueError('관벽 두께는 0보다 크고 외경의 절반보다 작아야 합니다.')
                if standard.get() == 'ISO':
                    count = dwdi_exposures(od, wall, width, elliptical=elliptical)
                    angles = ('90° 간격' if count == 2 else '배치 각도는 절차서 확인') if elliptical else '접근 조건에 따라 60° 또는 120° 간격'
                    lines.append(f'ISO 규격상 촬영 {count}회 · {angles}')
                else:
                    lines.append('DWDI 영상 위치 검토 · 촬영 회차는 적용 절차서 확인')
                sfd, gap, offset, film_window = (number(dwdi, key) for key in ('sfd', 'gap', 'offset', 'window'))
                if sfd is not None and gap is not None and (not elliptical or offset is not None):
                    near, far = dwdi_cap_shadows(od, width, sfd, gap, offset if elliptical else 0)
                    lines.append(f'비드 영상의 축 방향 위치 · 선원 쪽 {near[0]:+.2f}~{near[1]:+.2f} mm'
                                 f' · 필름 쪽 {far[0]:+.2f}~{far[1]:+.2f} mm')
                    separation = max(near[0], far[0]) - min(near[1], far[1])
                    lines.append(f'영상 사이 빈 간격 {separation:.2f} mm' if separation >= 0 else
                                 f'영상 겹침 {-separation:.2f} mm')
                    if film_window:
                        reserve = film_window / 2 - max(abs(value) for band in (near, far) for value in band)
                        lines.append(f'축 방향 판독 경계 여유 {reserve:.2f} mm' if reserve >= 0 else
                                     f'축 방향 판독 경계 {abs(reserve):.2f} mm 초과')
                else:
                    lines.append('영상 위치를 보려면 반경 방향 거리·필름 간격과 타원상 오프셋을 입력하세요.')
                result.set('\n'.join(lines))
                return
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
        except ValueError as error:
            lines.append(str(error))
        result.set('\n'.join(lines))

    buttons = ttk.Frame(body)
    buttons.pack(fill='x')
    close_button = ttk.Button(buttons, text='닫기', command=window.destroy)
    close_button.pack(side='right')

    def refresh(*_):
        linked = ks_uses_common_source()
        if linked:
            raw = asme['source'].get().strip()
            try:
                display = f'{float(raw):.5f}'.rstrip('0').rstrip('.') if raw else ''
            except ValueError:
                display = raw
            ks_linked_source.set(display)
        ks_source_entry.configure(textvariable=ks_linked_source if linked else ks['source'],
                                  state='readonly' if linked else 'normal')
        auto_iqi = bool(ks_iqi['thickness'].get().strip())
        ks_required_entry.configure(textvariable=ks_auto_required if auto_iqi else ks['required_wire'],
                                    state='readonly' if auto_iqi else 'normal')
        mode, grade = ks_iqi_mode.get(), ks_iqi_grade.get()
        auto_fields = {
            'd': auto_iqi and ks_plate_contact.get() and mode == '강판 맞대기',
            'distance_wire': auto_iqi and bool(mode and grade)
            and (grade not in ('P1', 'P2') or bool(pipe_distance_grade.get())),
            'ratio': auto_iqi and ks_auto_gradation.get(),
        }
        for key, enabled in auto_fields.items():
            ks_auto_entries[key].configure(textvariable=ks_auto_fields[key] if enabled else ks[key],
                                           state='readonly' if enabled else 'normal')
        if contact.get():
            thickness = asme['thickness'].get()
            if asme['d'].get() != thickness:
                asme['d'].set(thickness)
        review()

    def update_source(*_):
        dimensions = FIELD_SOURCES.get(source_choice.get())
        source_info.set(f'방출부 Ø{dimensions[0]:.2f} × {dimensions[1]:.2f} mm' if dimensions else
                        '장비 사양서 또는 선원 성적서 기준')
        selected_view = source_view.get()
        use_projection = dimensions is not None and selected_view != '직접 입력'
        asme_source_entry.configure(state='readonly' if use_projection else 'normal')
        if use_projection:
            size = projected_source_size(*dimensions, side_on=selected_view != '축 방향')
            asme['source'].set(f'{size:.12g}')
        else:
            asme['source'].set('')

    def select_source(*_):
        registered = source_choice.get() in FIELD_SOURCES
        source_view_picker.configure(state='readonly' if registered else 'disabled')
        source_view.set(MAXIMUM_SOURCE_VIEW if registered else '직접 입력')

    review_vars = (*asme.values(), *ks.values(), *ks_iqi.values(), *coverage.values(),
                   *planar.values(), *curved.values(), *dwdi.values(), planar_grade, curved_grade,
                   contact, closed, ks_source_mode, ks_iqi_grade, ks_iqi_material,
                   pipe_distance_grade, ks_plate_contact, ks_auto_gradation)
    for variable in {str(variable): variable for variable in review_vars}.values():
        variable.trace_add('write', refresh)
    for variable in (direction, method):
        variable.trace_add('write', update_plan)
    standard.trace_add('write', update_standard)
    source_choice.trace_add('write', select_source)
    source_view.trace_add('write', update_source)
    ks_iqi_mode.trace_add('write', update_ks_iqi_grades)
    tabs.bind('<<NotebookTabChanged>>', refresh, add='+')
    placement.bind('<<ComboboxSelected>>', update_plan, add='+')
    select_source()
    update_ks_iqi_grades()
    update_plan()
    update_standard()
