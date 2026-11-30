"""Per-joint quantities used by the central branch's daily entry form."""

from math import ceil, isfinite, pi

RT_STANDARD_FILM = '12인치'
RT_LONG_FILM = '17인치'


def extend_smb_rt_size_lengths(size_lengths):
    # Continue the existing large-bore table convention: 100A per 4 inches of OD.
    extended = dict(size_lengths)
    for size in range(1200, 3001, 100):
        outer_diameter_m = (size // 25) * 0.0254
        extended.setdefault(f'{size}A', round(pi * outer_diameter_m, 4))
    return extended


def supports_long_rt_film(pipe):
    size = str(pipe).strip().upper().removesuffix('A')
    return size.isascii() and size.isdigit() and int(size) >= 450


def rt_effective_length_mm(pipe, film, *, straight_weld=False, procedure_length=''):
    film_limit = 381.8 if film == RT_LONG_FILM and (straight_weld or supports_long_rt_film(pipe)) else 250.0
    if not str(procedure_length).strip():
        return film_limit
    limit = straight_weld_length_mm(procedure_length)
    return min(film_limit, limit) if limit is not None else None


def straight_weld_length_mm(value):
    try:
        length = float(str(value).strip().replace(',', ''))
    except ValueError:
        return None
    return length if isfinite(length) and length > 0 else None


def quantity_per_joint(method, pipe, size_lengths, *, smb_rt=False,
                       rt_film=RT_STANDARD_FILM, rt_weld_length=None, rt_procedure_length=''):
    if method == 'RT' and smb_rt and rt_weld_length is not None:
        length = straight_weld_length_mm(rt_weld_length)
        effective = rt_effective_length_mm(pipe, rt_film, straight_weld=True,
                                           procedure_length=rt_procedure_length)
        return ceil(length / effective) if length and effective else None
    pipe = str(pipe).strip().upper()
    if pipe.isdigit():
        pipe += 'A'
    if pipe not in size_lengths:
        return None
    if method == 'RT':
        size = int(pipe.removesuffix('A'))
        if smb_rt:
            if str(rt_procedure_length).strip():
                effective = rt_effective_length_mm(pipe, rt_film, procedure_length=rt_procedure_length)
                baseline = quantity_per_joint(method, pipe, size_lengths, smb_rt=True, rt_film=rt_film)
                return max(baseline or 0, ceil(size_lengths[pipe] * 1000 / effective)) if effective else None
            if size == 200:
                return 3
            if 250 <= size <= 300:
                return 4
            if size in (350, 400):
                return 5
            if size > 400:
                # The diameter table stores the weld circumference in metres.
                return ceil(size_lengths[pipe] * 1000 / rt_effective_length_mm(pipe, rt_film))
        return 3 if size <= 150 else None
    return size_lengths[pipe]
