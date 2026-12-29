"""Per-joint quantities used by the central branch's daily entry form."""


def quantity_per_joint(method, pipe, size_lengths):
    pipe = str(pipe).strip().upper()
    if pipe.isdigit():
        pipe += 'A'
    if pipe not in size_lengths:
        return None
    if method == 'RT':
        # Same rule as daily_work_log_tab: RT up to 150A uses three films.
        size = int(pipe.removesuffix('A'))
        return 3 if size <= 150 else None
    return size_lengths[pipe]


def paut_total(form, length):
    """Keep measured REP metres separate from the automatic ORI length."""
    ori = float(form.ndt_ori_joint_var.get().replace(',', '') or 0)
    rep = float(form.ndt_rep_joint_var.get().replace(',', '') or 0)
    form.ndt_ori_qty_var.set(f'{ori * length:.4f}' if ori else '')
    field = form.ndt_rep_qty_var
    value = field.get().strip()
    if not rep or not value or value == getattr(form, '_paut_auto_rep', None):
        value = f'{rep * length:.4f}' if rep else ''
        form._paut_auto_rep = value
        field.set(value)
    return round(ori * length, 4) + float(value or 0)
