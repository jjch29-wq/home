from site_apps.central.src.views.inout_view import transaction_chemical_quantities


def test_shared_mt_white_paint_transaction_uses_white_column():
    key, values = transaction_chemical_quantities(
        'MT약품', {'모델명': '백색페인트'}, 2
    )

    assert key == '백색페인트'
    assert values['NDT_백색페인트'] == 2
    assert values['NDT_흑색자분'] == 0


def test_shared_mt_black_powder_transaction_uses_black_column():
    key, values = transaction_chemical_quantities(
        'MT약품', {'모델명': '흑색자분'}, -3
    )

    assert key == '흑색자분'
    assert values['NDT_흑색자분'] == -3
    assert values['NDT_백색페인트'] == 0


def test_generic_mt_material_without_specific_model_stays_generic():
    key, values = transaction_chemical_quantities('MT약품', {}, 4)

    assert key is None
    assert values == {}
