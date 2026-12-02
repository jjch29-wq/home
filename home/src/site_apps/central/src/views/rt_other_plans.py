"""Planning geometry for selected film SWSI and DWDI arrangements."""

import math

from site_apps.central.src.views.rt_dwsi_coverage import ISO_LIMITS, exposure_layout


def panoramic_plan(od, effective, overlap):
    if not all(map(math.isfinite, (od, effective, overlap))) or not (od > 0 and 0 <= overlap < effective):
        raise ValueError('외경과 유효길이는 양수, 겹침은 유효길이 미만이어야 합니다.')
    circumference = math.pi * od
    spacing, ranges = exposure_layout(circumference, effective, overlap, closed=True)
    return circumference, spacing, ranges


def planar_swsi_length(wall, sfd, gap, film_window, grade):
    if not 0 < wall or not 0 <= gap < sfd - wall or not film_window > 0:
        raise ValueError('두께·필름 판독 폭은 양수, SFD는 두께 + 필름 간격보다 커야 합니다.')
    source_to_wall = sfd - gap - wall
    thickness_half = source_to_wall * math.sqrt(ISO_LIMITS[grade] ** 2 - 1) if grade else math.inf
    image_half = film_window / 2 * source_to_wall / sfd
    return 2 * thickness_half, 2 * image_half


def contact_film_window(od, film_length, edge_margin):
    if not all(map(math.isfinite, (od, film_length, edge_margin))) or not (
        od > 0 and 0 <= edge_margin < film_length / 2
    ):
        raise ValueError('외경은 양수, 한쪽 제외량은 0 이상이고 필름 길이의 절반 미만이어야 합니다.')
    return min(film_length - 2 * edge_margin, math.pi * od)


def internal_contact_image(radius, source, point_radius, arc_position):
    """Signed film arc position of a point projected from an internal source."""
    angle = arc_position / radius
    dx = point_radius * math.cos(angle) - source
    dy = point_radius * math.sin(angle)
    length = math.hypot(dx, dy)
    ux, uy = dx / length, dy / length
    distance = -source * ux + math.sqrt(radius**2 - (source * uy)**2)
    return radius * math.atan2(distance * uy, source + distance * ux)


def curved_swsi_length(od, wall, sfd, film_window, grade, *, reinforcement=0.0):
    """Single-wall arc for an internal eccentric point source and contact film."""
    radius = od / 2
    inner = radius - wall
    if not all(map(math.isfinite, (od, wall, sfd, film_window))) or not (
        0 < wall < sfd < radius and 0 < film_window <= math.pi * od
    ):
        raise ValueError('0 < 두께 < SFD < 외경/2, 필름 판독 길이는 0보다 크고 원주 이하여야 합니다.')
    source = radius - sfd
    if not 0 <= reinforcement < sfd - wall:
        raise ValueError('안쪽 비드 돌출 높이는 0 이상, SFD에서 관벽 두께를 뺀 거리보다 작아야 합니다.')
    limit = wall * ISO_LIMITS[grade] if grade else math.inf

    def path(angle):
        rise = radius * math.sin(angle)
        impact = source * rise / math.hypot(radius * math.cos(angle) - source, rise)
        return wall * (radius + inner) / (
            math.sqrt(radius**2 - impact**2) + math.sqrt(inner**2 - impact**2)
        )

    def boundary(upper, fits):
        if fits(upper):
            return upper
        lower = 0.0
        for _ in range(56):
            middle = (lower + upper) / 2
            if fits(middle):
                lower = middle
            else:
                upper = middle
        return lower

    # The impact grows until the ray is perpendicular to the source radius.
    peak = math.acos(source / radius)
    thickness_angle = math.pi if path(peak) <= limit else boundary(peak, lambda angle: path(angle) <= limit)
    film_angle = film_window / od
    image_angle = boundary(
        film_angle,
        lambda angle: internal_contact_image(radius, source, inner - reinforcement, radius * angle)
        <= film_window / 2,
    )
    return od * thickness_angle, od * image_angle


def dwdi_exposures(od, wall, weld_width, *, elliptical):
    if not 0 < wall < od / 2 or not weld_width > 0:
        raise ValueError('0 < 두께 < 외경/2이고 용접 폭은 양수여야 합니다.')
    if od > 100:
        raise ValueError('ISO 17636-1:2022 DWDI 검토 범위는 실제 외경 100 mm 이하입니다.')
    if not elliptical:
        return 3
    if wall > 8 or weld_width > od / 4:
        raise ValueError('ISO 타원상 조건 · 두께 8 mm 이하, 용접 폭은 실제 외경의 ¼ 이하입니다.')
    return 2 if wall / od < 0.12 else 3


def dwdi_cap_shadows(od, weld_width, sfd, gap, offset):
    """Axial cap envelopes in the central diameter section on a tangent film."""
    source_to_near = sfd - od - gap
    if source_to_near <= 0 or gap < 0:
        raise ValueError('평면 필름 투영에는 SFD(반경 방향 거리) > 외경 + 필름 간격이 필요합니다.')
    return tuple(
        tuple(offset + (edge - offset) * sfd / distance for edge in (-weld_width / 2, weld_width / 2))
        for distance in (source_to_near, sfd - gap)
    )
