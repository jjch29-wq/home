import json
from datetime import date
from types import SimpleNamespace

import pytest

from site_apps.central.src import inspection_batch as batch, power_billing_view, power_inspection_log as log
from site_apps.central.src.services import client_contract_store, power_closure_report
from site_apps.central.src.services.ot_calculator import ot_breakdown, sinincheon_basic_hours


DAY = date(2026, 12, 2)
PROFILE = SimpleNamespace(profile_id="sinincheon", work_site_name="신인천")


@pytest.fixture
def case(tmp_path, monkeypatch):
    monkeypatch.setenv("PMI_SININCHEON_REPORT_DATA_DIR", str(tmp_path))
    design = tmp_path / "design.json"
    item = dict(code="MT1", method="MT", group="MT")
    design.write_text(json.dumps({"sections": {"1CC": {"items": [item]}}}), encoding="utf-8")
    monkeypatch.setattr(power_billing_view, "design_path", lambda p: design)
    monkeypatch.setattr(power_closure_report, "load_closures", lambda p: {})
    rate = dict(code="MT1", spec="1CC", method="MT", unit="m", contract_qty="30", unit_price="76444")
    contract = dict(contract_id="c", client_id="1", contract_type="annual_unit", rate_items=[rate])
    store = dict(clients=[dict(client_id="1", name="회사")], contracts=[contract])
    monkeypatch.setattr(client_contract_store, "load_client_contract_store", lambda p, strict=False: store)
    rows = [dict(id=key, scope="1CC", item="배관", method="MT", quantity="1", unit="개소",
                 design_ref=dict(scope="1CC", code="MT1"), status="검사완료",
                 correction="실측", settled="4.6", settled_unit="m") for key in ("a", "b")]
    crew = [dict(name=name, worktime="09:00~23:00", hours="9", ot_hours="5") for name in ("김", "이")]
    usage = [dict(scope="1CC", method="MT", personnel_items=crew,
                  equipment_items={"요크": dict(role="main", count=1), "램프": dict(role="aux", count=1)},
                  chemical_items={"형광자분": dict(quantity="2", unit="CAN")})]
    source = tmp_path / f"power_inspection_{DAY}.json"
    resources = tmp_path / f"power_resource_usage_{DAY}.json"
    log.save_rows(source, rows)
    log.save_rows(resources, usage)
    prices = batch.power_import_prices(rows, PROFILE, DAY, "회사")
    plans = batch.power_inspection_plans(rows, PROFILE, DAY, set(), prices)
    batch.link_supervisor_resources(plans, rows, usage, "sinincheon", DAY, set(), [])
    return SimpleNamespace(plans=plans, rows=rows, usage=usage, crew=crew, rate=rate,
                           source=source, resources=resources)


def test_regular_hours_cap_preserves_elapsed_time():
    interval = batch.work_interval("09:00~23:00")
    basic, excess = sinincheon_basic_hours(interval, 5, 0)
    assert (basic, excess) == (8, 1)
    assert basic + excess + 5 == 14
    assert sinincheon_basic_hours(batch.work_interval("15:00~19:00"), 1, 7) == (1, 2)


def test_resources_and_price(case):
    plans = batch.json_copy(case.plans)
    batch.verify_power_import(plans, PROFILE, DAY, "회사")
    combined = batch.combine_plans(plans, dict(Date=DAY, Site="신인천", 업체명="", 출장비=0))
    a, b = [plan["records_to_save"][0] for plan in combined]
    assert a["검사량"] == 1 and a["환산물량"] == 4.6
    assert a["검사비"] == b["검사비"] == 351642
    assert a["장비명"] == "요크" and a["보조장비"] == "램프"
    assert json.loads(a["감독일보 약품"])["형광자분"]["quantity"] == "2"
    assert not b.get("감독일보 약품") and not b.get("User") and not b.get("장비명")
    assert float(a["OT"]) + float(a["OT2"]) == 42000
    assert "OT 10인시 포함" in log.resource_value(case.usage[0], "personnel")


@pytest.mark.parametrize("change", ["price", "inspection", "equipment", "personnel", "chemical"])
def test_stale_import(case, change):
    if change == "price":
        case.rate["unit_price"] = "90000"
    elif change == "inspection":
        case.rows[0]["quantity"] = "2"
        log.save_rows(case.source, case.rows)
    else:
        case.usage[0][change + "_items"] = [] if change == "personnel" else {}
        log.save_rows(case.resources, case.usage)
    with pytest.raises(ValueError, match="다시 가져와"):
        batch.verify_power_import(case.plans, PROFILE, DAY, "회사")


def test_manual_ot_difference(case):
    case.crew[0]["ot_hours"] = "4"
    with pytest.raises(ValueError, match="OT 4시간"):
        batch.link_supervisor_resources(case.plans, case.rows, case.usage, "sinincheon", DAY, set(), [])


@pytest.mark.parametrize("day,work,hours,cost", [
    (DAY, "09:00~23:00", 5, 21000),
    (DAY, "22:00~익일 02:00", 4, 20000),
    (date(2026, 12, 5), "09:00~13:00", 4, 30000),
])
def test_ot(day, work, hours, cost):
    result = ot_breakdown(work, day)
    assert (result["hours"], result["amount"]) == (hours, cost)
