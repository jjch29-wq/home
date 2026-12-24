import pandas as pd

from site_apps.central.src.services.data_loader import normalize_and_coalesce_columns


def test_duplicate_columns_are_coalesced_without_losing_fallback_values():
    frame = pd.DataFrame([[None, '보존값', 1], ['우선값', '다른값', 2]])
    frame.columns = ['조건1', '조건1', '검사량']

    result = normalize_and_coalesce_columns(frame)

    assert result.columns.tolist() == ['조건1', '검사량']
    assert result['조건1'].tolist() == ['보존값', '우선값']
    assert result['검사량'].tolist() == [1, 2]
