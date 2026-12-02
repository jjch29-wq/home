"""Single-exposure DWSI coverage limited by penetrated base-metal thickness."""

import math
import tkinter as tk
from tkinter import ttk


ISO_LIMITS = {'A': 1.2, 'B': 1.1}
DWSI_PLACEMENT = '외부 선원 · 반대편 필름(지름선 정렬)'


def dwsi_coverage(od, wall, sfd, gap, grade, *, circumferential):
    """Return (half length on OD, half angle in degrees, edge path, path limit).

    The point source is on the diameter through the exposure centre.
    SFD is measured on that diameter; gap is measured from OD to film.
    """
    if not all(math.isfinite(value) for value in (od, wall, sfd, gap)):
        raise ValueError('모든 치수는 유한한 숫자여야 합니다.')
    radius = od / 2
    if not 0 < wall < radius or gap < 0 or sfd < od + gap:
        raise ValueError('0 < 관벽 두께 < 외경/2, 간격 ≥ 0, SFD ≥ 외경 + 간격이어야 합니다.')
    ratio = ISO_LIMITS[grade] if grade else math.inf
    limit = 2 * wall * ratio
    source_radius = sfd - gap - radius
    centre_distance = sfd - gap
    if not circumferential:
        half_length = centre_distance * math.sqrt(ratio**2 - 1)
        return half_length, None, limit, limit

    inner = radius - wall

    def path(angle):
        # Perpendicular distance from the pipe axis to the transverse ray.
        impact = source_radius * radius * math.sin(angle) / math.hypot(
            source_radius + radius * math.cos(angle), radius * math.sin(angle)
        )
        if impact >= inner:
            return math.inf  # The ray no longer crosses both walls separately.
        outer_chord = math.sqrt((radius - impact) * (radius + impact))
        inner_chord = math.sqrt((inner - impact) * (inner + impact))
        return 2 * wall * od_minus_wall / (outer_chord + inner_chord)

    od_minus_wall = od - wall
    lower, upper = 0.0, math.pi / 2
    def fits(angle):
        value = path(angle)
        return math.isfinite(value) and value <= limit

    if fits(upper):
        lower = upper
    else:
        for _ in range(56):
            midpoint = (lower + upper) / 2
            if fits(midpoint):
                lower = midpoint
            else:
                upper = midpoint
    return radius * lower, math.degrees(lower), path(lower), limit


def contact_film_position(radius, source_radius, point_radius, arc_position):
    """Project an evaluated-wall point onto the far side of a cylindrical film."""
    angle = arc_position / radius
    dx = source_radius + point_radius * math.cos(angle)
    dy = point_radius * math.sin(angle)
    ray_length = math.hypot(dx, dy)
    ux, uy = dx / ray_length, dy / ray_length
    impact = source_radius * uy
    distance = source_radius * ux + math.sqrt(max(0.0, radius**2 - impact**2))
    return radius * math.atan2(distance * uy, distance * ux - source_radius)


def contact_film_images(od, wall, sfd, arc_position):
    radius = od / 2
    return tuple(contact_film_position(radius, sfd - radius, depth, arc_position)
                 for depth in (radius, radius - wall))


def contact_image_half_range(od, wall, sfd, half_range, readable_half):
    """Clip the thickness-qualified arc to the centered usable film window."""
    def fits(position):
        return max(map(abs, contact_film_images(od, wall, sfd, position))) <= readable_half

    if fits(half_range):
        return half_range
    lower, upper = 0.0, half_range
    for _ in range(56):
        middle = (lower + upper) / 2
        if fits(middle):
            lower = middle
        else:
            upper = middle
    return lower


def exposure_layout(length, effective, overlap, *, closed, minimum=1):
    step = effective - overlap
    if not math.isfinite(length) or length <= 0 or step <= 0:
        raise ValueError('검사 길이는 양수, 유효 겹침은 회당 계획 유효길이 미만이어야 합니다.')
    count = math.ceil(length / step) if closed else 1 + math.ceil(max(0, length - effective) / step)
    count = max(count, minimum)
    if count > 10000:
        raise ValueError('촬영 회차가 10,000회를 초과합니다. 길이와 겹침을 확인하세요.')
    width = effective if closed else min(length, effective)
    spacing = length / count if closed else (length - width) / (count - 1) if count > 1 else 0
    offset = -width / 2 if closed else 0
    ranges = [(offset + index * spacing, offset + index * spacing + width) for index in range(count)]
    return spacing, ranges


def add_dwsi_coverage(parent, direction, standard, shared_fields, profile=None):
    window = parent.winfo_toplevel()
    body = ttk.Frame(parent, padding=6)
    body.pack(fill='both', expand=True)
    ttk.Label(body, text='DWSI 영상 위치 · 균일 관벽').grid(
        columnspan=2, sticky='w'
    )
    fields = {}
    definitions = (
        ('od', '실제 배관 외경 (mm)', ''),
        ('wall', '비교할 관벽 두께 (mm, 쉼표 구분)', '6, 30'),
        ('axial_sfd', '종방향 선원–필름 거리 SFD (mm)', ''),
        ('axial_gap', '종방향 외면–필름 간격 (mm)', '0'),
        ('arc_sfd', '원주 방향 선원–필름 거리 SFD (mm)', ''),
        ('arc_gap', '원주 방향 외면–필름 간격 (mm)', '0'),
        ('film', '필름 전체 길이 (mm) · 12인치 기준', '300'),
        ('margin', '원주 밀착 필름 양끝 제외량 (한쪽 mm)', '0'),
        ('target', '목표 유효길이 (용접선 기준 mm)', '250'),
        ('overlap', '필요한 유효 겹침 (mm)', '0'),
        ('length', '종방향 검사 길이 (mm, 선택)', ''),
        ('minimum', '전 원주 규격 최소 회차 (확인값, 선택)', ''),
    )
    widgets = {}
    for key, label, default in definitions:
        fields[key] = shared_fields[key] if key in shared_fields else tk.StringVar(window, value=default)
        widgets[key] = (ttk.Label(body, text=label), ttk.Entry(body, textvariable=fields[key], width=16))
    grade = tk.StringVar(window, value='B')
    transverse = tk.BooleanVar(window, value=False)
    row = 11
    grade_label = ttk.Label(body, text='ISO 촬영 등급')
    grade_picker = ttk.Combobox(body, textvariable=grade, values=tuple(ISO_LIMITS),
                                state='readonly', width=14)
    output = tk.Text(body, width=78, height=12, wrap='word')
    scrollbar = ttk.Scrollbar(body, orient='vertical', command=output.yview)
    output.configure(yscrollcommand=scrollbar.set)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(row + 2, weight=1)
    plans = {}
    selection = tk.StringVar(window)
    picker = ttk.Combobox(body, state='readonly', textvariable=selection, width=12)

    def show(text):
        output.configure(state='normal')
        output.delete('1.0', 'end')
        output.insert('1.0', text)
        output.configure(state='disabled')

    def clear_plan():
        plans.clear()
        picker.configure(values=())
        selection.set('')
        transfer_button.configure(text='길이용접부 수동 구간 검토 열기')

    def invalidate_plan(*_):
        clear_plan()
        show('입력 조건이 바뀌었습니다. 계산을 눌러 결과를 갱신하세요.')

    def transfer():
        from site_apps.central.src.views.rt_longitudinal_review import open_longitudinal_review

        plan = plans.get(selection.get())
        if plan is None:
            open_longitudinal_review(window, fields['length'].get(), profile)
            return
        length, ranges = plan
        rows = '\n'.join(f'{index}, {start:.12f}, {stop:.12f}'
                         for index, (start, stop) in enumerate(ranges, 1))
        open_longitudinal_review(window, f'{length:.12f}', profile, initial_rows=rows)

    def calculate():
        straight = direction.get() == '길이'
        iso_grade = grade.get() if standard.get() == 'ISO' else None
        clear_plan()
        try:
            od = float(fields['od'].get())
            walls = [float(item) for item in fields['wall'].get().split(',')]
            film, target, overlap = (float(fields[key].get()) for key in ('film', 'target', 'overlap'))
            if not all(map(math.isfinite, (film, target, overlap))) or not (film > 0 and 0 <= overlap < target):
                raise ValueError('필름 길이는 양수, 유효 겹침은 0 이상이고 목표 유효길이 미만이어야 합니다.')
            margin = 0.0 if straight else float(fields['margin'].get())
            if not math.isfinite(margin) or not 0 <= margin < film / 2:
                raise ValueError('필름 한쪽 제외량은 0 이상, 필름 길이의 절반 미만이어야 합니다.')
            readable_half = film / 2 - margin
            length_text = fields['length'].get().strip() if straight else ''
            length = float(length_text) if length_text else None
            minimum_text = '' if straight else fields['minimum'].get().strip()
            minimum = int(minimum_text) if minimum_text else 1
            if minimum < 1:
                raise ValueError('원주 최소 회차는 1 이상의 정수여야 합니다.')
            lines = []
            axial_plans = {}
            directions = (('axial', '종방향'),) if straight else (('arc', '원주 방향'),)
            for prefix, label in directions:
                sfd_text = fields[f'{prefix}_sfd'].get().strip()
                if not sfd_text:
                    continue
                try:
                    sfd = float(sfd_text)
                    gap = float(fields[f'{prefix}_gap'].get())
                except ValueError:
                    lines.append(f'{label} · SFD와 외면–필름 간격에 각각 숫자 하나를 입력하세요. 필름 밀착은 간격 0입니다.')
                    continue
                if not math.isfinite(sfd) or not math.isfinite(gap) or gap < 0 or sfd < od + gap:
                    lines.append(f'{label} · 간격은 0 이상, SFD는 외경 + 간격 이상이어야 합니다.')
                    continue
                closed = prefix == 'arc'
                if sfd == od + gap:
                    lines.append(f'{label} · 선원 중심–배관 외면 0 mm인 이론값')
                for wall in walls:
                    half, angle, edge, limit = dwsi_coverage(
                        od, wall, sfd, gap, iso_grade, circumferential=closed
                    )
                    angular = '' if angle is None else f' ({2 * angle:.2f}°)'
                    lines.append(f'{label} {wall:g}T')
                    if iso_grade:
                        lines.append(f'  ISO 투과두께 상한 {2 * half:.2f} mm{angular}\n'
                                     f'  상한 위치 투과두께 {edge:.2f} mm / 허용 {limit:.2f} mm')
                    projection = closed and gap == 0
                    qualified_half = half
                    if projection:
                        qualified_half = contact_image_half_range(od, wall, sfd, half, readable_half)
                        lines.append(f'  판독 경계 ±{readable_half:.2f} mm · 계획 상한 '
                                     f'{2 * qualified_half:.2f} mm')
                        if target / 2 <= math.pi * od / 4:
                            cap, root = contact_film_images(od, wall, sfd, target / 2)
                            remainder = readable_half - max(abs(cap), abs(root))
                            lines.append(f'  목표 {target:g} mm 양끝 영상 · 외면 ±{cap:.2f} / 루트 ±{root:.2f} mm'
                                         + (f' · 여유 {remainder:.2f} mm' if remainder >= 0 else
                                            f' · 판독 경계 {abs(remainder):.2f} mm 초과'))
                        else:
                            lines.append('  목표 구간이 필름 쪽 반원 범위를 넘어 양끝 영상 위치 계산을 생략합니다.')
                    elif not closed:
                        cap_scale = sfd / (sfd - gap)
                        root_scale = sfd / (sfd - gap - wall)
                        qualified_half = min(half, readable_half / root_scale)
                        cap, root = target / 2 * cap_scale, target / 2 * root_scale
                        remainder = readable_half - root
                        lines.append(f'  목표 {target:g} mm 양끝 영상 · 외면 ±{cap:.2f} / 루트 ±{root:.2f} mm'
                                     + (f' · 여유 {remainder:.2f} mm' if remainder >= 0 else
                                        f' · 판독 경계 {abs(remainder):.2f} mm 초과'))
                    elif closed:
                        qualified_half = min(half, readable_half)
                        lines.append('  영상 위치 계산은 원주 밀착 필름 배치에서 지원합니다.')
                    effective = min(target, 2 * qualified_half)
                    shortage = f' · 목표보다 {target - effective:.2f} mm 짧음' if effective < target else ''
                    lines.append(f'  계획 유효길이 {effective:.2f} mm{shortage}')
                    count_notes = []
                    if closed and not projection:
                        count_notes.append('영상 위치 미검증 · 참고')
                    if closed and standard.get() == 'KS' and transverse.get():
                        cap_length = math.pi * od / 6
                        status = '충족' if effective <= cap_length else '미충족'
                        lines.append(f'  KS 횡균열 검토 · L3 상한 {cap_length:.2f} mm · {status}')
                        if status == '미충족':
                            count_notes.append('KS 횡균열 L3 미충족 · 기하학적 회차')
                    if projection:
                        cap, root = contact_film_images(od, wall, sfd, effective / 2)
                        reserve = max(0.0, readable_half - max(abs(cap), abs(root)))
                        lines.append(f'  계획 구간 양끝 영상 · 외면 ±{cap:.2f} / 루트 ±{root:.2f} mm'
                                     f' · 판독 경계 여유 {reserve:.2f} mm')
                    if effective <= overlap:
                        lines.append('  요청한 유효 겹침을 확보할 수 없습니다.')
                        continue
                    lines.append(f'  최대 촬영 중심 간격 {effective - overlap:.2f} mm')
                    if not closed and length is None:
                        continue
                    span = math.pi * od if closed else length
                    spacing, ranges = exposure_layout(
                        span, effective, overlap, closed=closed, minimum=minimum if closed else 1
                    )
                    angle_step = f' ({360 / len(ranges):.2f}°)' if closed else ''
                    count_status = ''.join(f' · {message}' for message in count_notes)
                    lines.append(f'  {len(ranges)}회{count_status} · 중심 간격 {spacing:.2f} mm{angle_step}')
                    if len(ranges) > 1:
                        lines.append(f'  계획 유효 겹침 {effective - spacing:.2f} mm'
                                     + (' · 마지막–첫 장 포함' if closed else ''))
                        if projection:
                            first, last = spacing - effective / 2, effective / 2
                            near_cap, near_root = contact_film_images(od, wall, sfd, first)
                            far_cap, far_root = contact_film_images(od, wall, sfd, last)
                            lines.append(
                                f'  공통 구간 양끝 영상 (필름 중앙 기준, mm)\n'
                                f'    앞 장 · 외면 {near_cap:+.2f}~{far_cap:+.2f} / 루트 {near_root:+.2f}~{far_root:+.2f}\n'
                                f'    뒤 장 · 외면 {-far_cap:+.2f}~{-near_cap:+.2f} / 루트 {-far_root:+.2f}~{-near_root:+.2f}'
                            )
                        if not closed and gap == 0:
                            lines.append(f'  밀착 필름 자체 겹침 {film - spacing:.2f} mm')
                    if closed and iso_grade and not minimum_text:
                        lines.append('  Annex A 최소 회차 확인값 미입력 · 커버리지 기준 회차')
                    if not closed:
                        axial_plans[f'{wall:g}T'] = (length, ranges)
                    for index, (start, stop) in enumerate(ranges, 1):
                        if closed:
                            lines.append(f'    {index}회 · 중심 {(start + stop) / od % (2 * math.pi) * 180 / math.pi:.2f}°'
                                         f' · {start % span:.2f}~{stop % span:.2f} mm'
                                         + (' (기점 통과)' if start < 0 or stop >= span else ''))
                        else:
                            lines.append(f'    {index}회 · {start:.2f}~{stop:.2f} mm')
            plans.update(axial_plans)
            picker.configure(values=tuple(plans))
            if plans:
                picker.current(0)
                transfer_button.configure(text='선택 두께의 계산 구간 검토 열기')
            show('\n'.join(lines) or '계산할 방향의 SFD를 입력하세요.')
        except ValueError as error:
            show('치수는 숫자로, 최소 회차는 정수로 입력하세요.' if str(error).startswith(
                ('could not convert', 'invalid literal')
            ) else str(error))

    ttk.Button(body, text='계산', command=calculate).grid(row=row + 1, columnspan=2, sticky='w', pady=6)
    transverse_check = ttk.Checkbutton(body, text='KS 횡균열 검출 요구 · 원주 ÷ 6 확인',
                                       variable=transverse)
    output.grid(row=row + 2, columnspan=2, sticky='nsew')
    scrollbar.grid(row=row + 2, column=2, sticky='ns')
    note = ttk.Label(body, wraplength=530)
    note.grid(row=row + 3, columnspan=2, sticky='w', pady=(8, 0))
    transfer_button = ttk.Button(body, text='길이용접부 구간 검토 열기', command=transfer)

    def update_direction(*_):
        straight = direction.get() == '길이'
        hidden = {'arc_sfd', 'arc_gap', 'margin', 'minimum'} if straight else {'axial_sfd', 'axial_gap', 'length'}
        index = 1
        for key, (label, entry) in widgets.items():
            if key in hidden:
                label.grid_remove()
                entry.grid_remove()
                continue
            label.grid(row=index, column=0, sticky='w', pady=2)
            entry.grid(row=index, column=1, sticky='w', padx=6)
            index += 1
        transverse_check.grid_remove()
        grade_label.grid_remove()
        grade_picker.grid_remove()
        picker.grid_remove()
        transfer_button.grid_remove()
        if standard.get() == 'ISO':
            grade_label.grid(row=row, column=0, sticky='w')
            grade_picker.grid(row=row, column=1, sticky='w', padx=6)
        if not straight and standard.get() == 'KS':
            transverse_check.grid(row=row + 1, column=0, sticky='e')
        if straight and profile is not None:
            picker.grid(row=row + 4, column=1, sticky='w')
            transfer_button.grid(row=row + 4, column=0, sticky='w')
        clear_plan()
        note.configure(text='종방향 계획값 · 실제 유효구간은 마커와 영상 품질로 확인' if straight else
                       '원주 방향 외면·루트 투영 · 비드 높이·폭 및 반대 관벽 영상 중첩은 별도 확인')
        show('외경과 선택한 방향의 촬영거리를 입력한 뒤 계산하세요.')

    direction.trace_add('write', update_direction)
    standard.trace_add('write', update_direction)
    for variable in (*fields.values(), grade, transverse):
        variable.trace_add('write', invalidate_plan)
    update_direction()
    return body
