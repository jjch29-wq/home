from site_apps.central.src.views.daily_usage_view import get_contract_labor_location


def test_pad_actual_length_survives_joint_and_diameter_changes():
    import tkinter as tk
    from types import SimpleNamespace
    from site_apps.central.src.app import MaterialManager

    root = tk.Tcl()
    for method in ('MT', 'PT'):
        app = SimpleNamespace(SIZE_LENGTH={'250A': 0.8401})
        for key in ('ndt_report_pipe_var', 'ndt_ori_joint_var', 'ndt_rep_joint_var',
                    'ndt_ori_qty_var', 'ndt_rep_qty_var', 'ndt_rej_joint_var',
                    'ndt_inspection_type_var', 'ndt_loc_type_var', 'hot_tap_stage_var',
                    'hot_tap_size_var', 'cb_daily_test_method'):
            setattr(app, key, tk.StringVar(master=root))
        app.cb_daily_test_method.set(method)
        app.ndt_loc_type_var.set('PAD(C심)')
        app.ndt_ori_qty_var.set('3.2500')
        MaterialManager._init_ndt_vars_and_traces(app)
        app.ndt_report_pipe_var.set('250A')
        app.ndt_ori_joint_var.set('2')
        assert app.ndt_ori_qty_var.get() == '3.2500'


def test_all_pad_variants_use_heat_pipe_contract_labor_rate():
    for location in ('PAD', 'PAD(니스)', 'PAD(C심)', 'PAD(L심)', 'PAD(CAP)'):
        for method in ('MT', 'PT'):
            assert get_contract_labor_location(location, method) == '열배관'
        assert get_contract_labor_location(location, 'PAUT') == location


def test_non_pad_location_is_preserved():
    assert get_contract_labor_location('기타 작업', 'MT') == '기타 작업'
