from site_apps.central.src.services.billing_claim_history import claim_snapshot, split_claims


def test_mixed_period_and_corrected_quantity():
    row = dict(date="2026-11-25", company="A", line="L1", section="S1",
               ndt_type="MT", qty=2, unit_price=100, history_rows=[1])
    claims = {"1": claim_snapshot([row])}
    second = dict(row, date="2026-12-01")
    claims["2"] = claim_snapshot([second])
    fresh = dict(row, line="L2")
    rows, warnings = split_claims([dict(row, history_rows=[3], unit_price=105),
                                   dict(second, qty=3), fresh], claims)
    assert rows == [fresh]
    assert "제1회 청구 완료" in warnings[0]
    assert "제2회 수량 변경 확인" in warnings[1]
    assert split_claims([row], {}) == ([row], [])
