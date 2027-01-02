"""Exercise Sinincheon with separate local, report and inventory folders."""
import ast
from datetime import date
from decimal import Decimal
import json
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pandas as pd
import pytest
from openpyxl import load_workbook

from site_apps.central.src import inspection_batch as batch, power_billing_view as billing
from site_apps.central.src import power_inspection_log as log, site_profile
from site_apps.central.src.models.material_model import _sync_dataframe_schema_impl
from site_apps.central.src.reports import power_results_report as results
from site_apps.central.src.services import client_contract_store as store, data_loader
from site_apps.central.src.services import power_billing_claims as claims, power_closure_report as closure
from site_apps.central.src.services import power_daily_profit as pnl, power_record_guard as guard
from site_apps.central.src.views.budget_view import _collect_budget_pair, fill_budget_from_actuals_impl


DAY = date(2026, 12, 2)


def editor(profile, inventory):
    # Use the real commit method without booting the desktop launcher.
    path = Path(batch.__file__).with_name("app.py")
    method = next(node for node in ast.walk(ast.parse(path.read_text(encoding="utf-8-sig")))
                  if isinstance(node, ast.FunctionDef) and node.name == "_commit_usage_plan")
    namespace = {"pd": pd}
    exec(compile(ast.Module(body=[method], type_ignores=[]), str(path), "exec"), namespace)
    host = SimpleNamespace(site_profile=profile, db_path=str(inventory), sites=[], users=[], vehicles=[],
                           daily_units=[], equipments=[], refresh_ui_for_list_change=Mock(),
                           refresh_inquiry_filters=Mock(), extract_sn_from_model=lambda m, s: (m, s),
                           show_error_dialog=Mock())
    host._sync_dataframe_schema = _sync_dataframe_schema_impl.__get__(host)
    host._commit_usage_plan = namespace["_commit_usage_plan"].__get__(host)
    host.save_data = data_loader.save_data_impl.__get__(host)
    data_loader.load_data_impl(host)
    host.show_error_dialog.assert_not_called()
    return host


@pytest.fixture
def project(tmp_path, monkeypatch):
    local = tmp_path / "sinincheon"
    folder = local / "data"
    folder.mkdir(parents=True)
    shared = tmp_path / "reports"
    shared.mkdir()
    for module in (log, site_profile, closure):
        monkeypatch.setattr(module, "get_profiles_root", lambda: str(tmp_path))
    monkeypatch.setenv("PMI_SININCHEON_REPORT_DATA_DIR", str(shared))
    profile = site_profile.SiteProfile("sinincheon", "발전설비", site_type="annual_contract",
                                        work_site="신인천", data_dir=str(folder))
    item = dict(code="MT1", name="용접부", method="MT", group="MT", part="설비", qty="10")
    design = {"sections": {"1CC": dict(items=[item], qty=dict(MT=10, PT=0, UT=0, ECT=0))}}
    (local / "inspection_design.json").write_text(json.dumps(design), encoding="utf-8")
    (local / "inspection_conversion.json").write_text("{}", encoding="utf-8")
    client = dict(client_id="c", name="시험발주처")
    rate = dict(spec="1CC", method="MT", code="1CC-MT", name="자분", unit="m",
                unit_price=76444, contract_qty=10)
    contract = dict(client_id="c", contract_id="k", contract_type="annual_unit",
                    start_date="2026-12-02", end_date="2026-12-03",
                    contract_name="시험계약", rate_items=[rate])
    store.save_client_contract_store(dict(clients=[client], contracts=[contract]), profile)
    inventory = tmp_path / "Material_Inventory.xlsx"
    with pd.ExcelWriter(inventory, engine="openpyxl") as writer:
        pd.DataFrame([dict(MaterialID=1, 품목명="필름", 모델명="MX125", 수량=100, Active=1)]).to_excel(
            writer, sheet_name="Materials", index=False)
        pd.DataFrame(columns=["Date", "MaterialID", "Type", "Quantity", "Site"]).to_excel(
            writer, sheet_name="Transactions", index=False)
        pd.DataFrame([dict(Site="중앙지사", Usage=55)]).to_excel(writer, sheet_name="DailyUsage", index=False)
    with pd.ExcelWriter(shared / "Operations_Data.xlsx", engine="openpyxl") as writer:
        pd.DataFrame(columns=["Date", "Site", "MaterialID", "Usage", "EntryTime"]).to_excel(
            writer, sheet_name="DailyUsage", index=False)
        pd.DataFrame([dict(Site="신인천", Actual_LaborCost=200000, Actual_MaterialCost=10000,
                           Actual_Expense=10000, Actual_OutsourceCost=10000)]).to_excel(
            writer, sheet_name="Budget", index=False)
    inspection = dict(id="job1", scope="1CC", item="용접부", method="MT", quantity="1", unit="개소",
                      status="검사완료", design_ref=dict(scope="1CC", code="MT1"),
                      correction="실측", settled="4.6", settled_unit="m")
    log.save_rows(shared / f"power_inspection_{DAY}.json", [inspection])
    crew = [dict(name=name, worktime="09:00~23:00", hours="9", ot_hours="5") for name in ("김", "이")]
    usage = [dict(scope="1CC", method="MT", personnel_items=crew,
                  equipment_items={"요크": dict(count=1, role="main")},
                  chemical_items={"형광자분": dict(quantity="2", unit="CAN")})]
    log.save_rows(shared / f"power_resource_usage_{DAY}.json", usage)
    return SimpleNamespace(profile=profile, inventory=inventory, folder=folder, shared=shared,
                           design=design, contract=contract, client=client)


def test_work_to_final_claim(project, tmp_path):
    p = project
    inv_before = p.inventory.read_bytes()
    host = editor(p.profile, p.inventory)
    dated = billing.load_dated_rows(p.shared, "sinincheon", DAY)
    rows = [row for _, row in dated]
    usage = log.read_rows(p.shared / f"power_resource_usage_{DAY}.json")
    prices = batch.power_import_prices(rows, p.profile, DAY, p.client["name"])
    plans = batch.power_inspection_plans(rows, p.profile, DAY, set(), prices)
    batch.link_supervisor_resources(plans, rows, usage, "sinincheon", DAY, set(), [])
    plans = batch.json_copy(plans)
    batch.verify_power_import(plans, p.profile, DAY, p.client["name"])
    shared = dict(Date=DAY, Site="신인천", 업체명="", 발주처=p.client["name"], 출장비=0, 일식=0)
    assert batch.commit_plans(host, batch.combine_plans(plans, shared)) == 1
    assert p.inventory.read_bytes() == inv_before
    assert not (p.folder / "Operations_Data.xlsx").exists()

    fresh = editor(p.profile, p.inventory)
    daily = fresh.daily_usage_df
    assert len(daily) == 1
    assert not batch.power_inspection_plans(rows, p.profile, DAY, set(daily.ClientRequestID), prices)
    assert daily.iloc[0]["장비명"] == "요크"
    assert batch.saved_supervisor_chemicals(daily.iloc[0]) == usage[0]["chemical_items"]
    assert float(daily.iloc[0]["환산물량"]) == 4.6
    _, linked, pending = billing.compare_daily_inspections(p.design, dated)
    assert not pending
    claim_path = billing.PowerBillingView.claim_path(p, p.contract)
    for index, quantity in enumerate(("2", "2.6"), 1):
        history = claims.read_claim_history(claim_path)
        claim = claims.build_claim(p.contract, p.client, p.design["sections"], history, linked,
                                   {("1CC", "MT"): quantity}, DAY.isoformat())
        claims.append_claim(claim_path, history, claim)
        claims.export_claim(claim, tmp_path / f"claim{index}.xlsx")
        with pytest.raises(ValueError, match="기성 청구"):
            guard.check_daily_delete(p.profile, daily)
    history = claims.read_claim_history(claim_path)
    assert claims.history_totals(history)[2] == {"job1": Decimal("4.6")}
    with pytest.raises(ValueError, match="미청구"):
        claims.build_claim(p.contract, p.client, p.design["sections"], history, linked,
                           {("1CC", "MT"): "0.1"}, DAY.isoformat())
    saved = fresh.budget_df.iloc[0]
    fields = SimpleNamespace(**{"ent_budget_actual_" + name: saved["Actual_" + col]
                                for name, col in (("labor", "LaborCost"), ("material", "MaterialCost"),
                                                  ("expense", "Expense"), ("outsource", "OutsourceCost"))})
    _, budget = _collect_budget_pair(fields)
    daily_totals = pnl.daily_statement(p.profile, daily, DAY, DAY, budget["cost"])[DAY]
    assert daily_totals["fees"] == daily_totals["approved"] == 351642
    assert daily_totals["missing"] == 0 and daily_totals["overtime"] == 42000
    assert daily_totals["cost"] == 267400 and daily_totals["profit"] == 84242
    draft = closure.closure_draft(p.profile, "1CC", DAY, p.contract)[0]
    assert Decimal(draft["MT"]["quantity"]) == Decimal("4.6")
    report = results.collect_results(p.profile, "1CC", DAY)
    target = tmp_path / "report.xlsx"
    results.write_results(target, "신인천", "1CC", DAY, report)
    book = load_workbook(target, data_only=True)
    try:
        assert float(book["MT 실검사"]["M3"].value) == 4.6
        assert book["검사물량 요약"]["G5"].value == 4.6
    finally:
        book.close()


def test_contract_window_and_late_approval(project):
    p = project
    original = log.read_rows(p.shared / f"power_inspection_{DAY}.json")[0]
    for day in ("2026-12-01", "2026-12-03", "2026-12-04"):
        log.save_rows(p.shared / f"power_inspection_{day}.json", [dict(original, id=day)])
    late = date(2026, 12, 5)
    dated = billing.load_dated_rows(p.shared, "sinincheon", late)
    _, linked, _ = billing.compare_daily_inspections(p.design, dated)
    for day, row in dated:
        price = batch.power_import_prices([row], p.profile, date.fromisoformat(day), "시험발주처")
        assert ("price" in price[row["id"]]) == ("2026-12-02" <= day <= "2026-12-03")
    claim = claims.build_claim(p.contract, p.client, p.design["sections"], [], linked,
                               {("1CC", "MT"): "9.2"}, late.isoformat())
    assert [src["day"] for src in claim["sources"]] == ["2026-12-02", "2026-12-03"]
    with pytest.raises(ValueError, match="미청구"):
        claims.build_claim(p.contract, p.client, p.design["sections"], [], linked,
                           {("1CC", "MT"): "9.2"}, DAY.isoformat())
    draft, count, *_ = closure.closure_draft(p.profile, "1CC", late, p.contract)
    assert count == 2 and draft["MT"]["quantity"] == "9.2"


def test_bad_contract_file_cannot_zero_prices_or_overwrite(project):
    p = project
    path = p.folder / "clients_contracts.json"
    path.write_bytes(b'{"clients":')
    with pytest.raises(ValueError, match="거래처 자료"):
        batch.power_import_prices([], p.profile, DAY, "시험발주처")
    with pytest.raises(ValueError, match="거래처 자료"):
        store.upsert_client({"name": "다른 업체"}, profile=p.profile)
    assert path.read_bytes() == b'{"clients":'


def test_contract_conflict_preserves_original_and_newer_version(project):
    p = project
    path = p.folder / "clients_contracts.json"
    original = path.read_bytes()
    older = store.load_client_contract_store(p.profile, strict=True)
    store.upsert_client({"name": "두 번째 업체"}, profile=p.profile)
    current = path.read_bytes()
    assert current != original
    assert next((p.folder / "backups").glob("clients_contracts_*.json")).read_bytes() == original
    with pytest.raises(ValueError, match="변경"):
        store.save_client_contract_store(older, p.profile)
    assert path.read_bytes() == current


def test_linked_materials_match_budget_by_name_and_unit(project):
    p = project
    host = editor(p.profile, p.inventory)
    chemicals = {"흑색자분": {"quantity": "3", "unit": "CAN"},
                 "백색페인트": {"quantity": "2", "unit": "CAN"}}
    materials = [dict(id="434", quantity=3, label="MT약품 흑색자분", unit="EA"),
                 dict(id="433", quantity=2, label="MT약품 백색페인트", unit="EA")]
    host.materials_df = pd.DataFrame([dict(MaterialID=434, 품목명="흑색자분", 원가=1800),
                                      dict(MaterialID=433, 품목명="백색페인트", 원가=2350)])
    row = dict(Site="신인천", Date=DAY, ClientRequestID=pnl.PREFIX + "job1", 검사방법="MT",
               검사량=1, 검사비=351642, Usage=1, **{"감독일보 약품": json.dumps(chemicals),
                                            "소모성자재 사용": json.dumps(materials)})
    host.daily_usage_df = pd.DataFrame([row])
    defaults = [("MT", "백색페인트", "CAN", 2350), ("MT", "흑색자분", "CAN", 1800)]
    quantities, notes = pnl.budget_chemicals(row, defaults)
    assert quantities == {0: 2, 1: 3} and len(notes) == 2
    assert pnl.linked_stock_cost(row, {434: 1800, 433: 2350}) == 10100
    host.actual_material_detail_widget = Mock(default_items=defaults)
    host.actual_material_detail_widget.get_data.return_value = [{}, {}]
    host.cb_budget_view_site = Mock()
    host.cb_budget_view_site.get.return_value = "신인천"
    host.budget_view_start = host.budget_view_end = Mock()
    host.budget_view_start.get_date.return_value = DAY
    host.root, host.cb_budget_site, host._update_budget_kpis = Mock(), Mock(), Mock()
    host.ent_budget_actual_revenue = Mock()
    fill_budget_from_actuals_impl(host, silent=True)
    host.ent_budget_actual_revenue.insert.assert_called_with(0, "351,642")
    assert host.actual_material_detail_widget.set_data.call_args.args[0] == [{"qty": "2"}, {"qty": "3"}]


def test_sinincheon_budget_does_not_prefill_central_outsource():
    import tkinter as tk
    from site_apps.central.src.views.budget_view import _is_central_profile
    from site_apps.central.src.views.components import ExpenseProfitDetailWidget

    sinincheon_host = SimpleNamespace(
        site_profile=site_profile.SiteProfile("sinincheon", "발전설비", site_type="annual_contract", work_site="신인천")
    )
    central_host = SimpleNamespace(
        site_profile=site_profile.SiteProfile("central", "한국지역난방 중앙지사", site_type="kdhc", work_site="중앙지사")
    )
    assert not _is_central_profile(sinincheon_host)
    assert _is_central_profile(central_host)

    root = tk.Tk()
    root.withdraw()
    try:
        captured = {}
        widget = ExpenseProfitDetailWidget(
            root,
            on_change_callback=lambda exp, out, prof: captured.update(exp=exp, out=out, prof=prof),
            budget_mode="actual",
            prefill_outsource=_is_central_profile(sinincheon_host),
            prefill_quantities=_is_central_profile(sinincheon_host),
        )
        widget.calculate_all()
        assert captured["out"] == 0
        assert captured["exp"] == 0
    finally:
        root.destroy()


def test_sinincheon_cc_unit_contract_supply_and_scoped_budget_and_profit(tmp_path, monkeypatch):
    # 1) 실제 신인천 설계 파일 기준 1-A(공급가액=검사비+공제료) 검증
    real_prof = site_profile.load_site_profile("sinincheon")
    assert pnl.power_budget_targets(real_prof)[:5] == ["1~4CC 전체", "1CC", "2CC", "3CC", "4CC"]
    all_supply = pnl.power_contract_supply(real_prof, "1~4CC 전체")
    cc1_supply = pnl.power_contract_supply(real_prof, "1CC")
    assert all_supply is not None and all_supply["supply"] == 959_552_182
    assert cc1_supply is not None and cc1_supply["supply"] == 214_590_265

    # 2) 같은 날 1CC와 2CC 동시 작업 시 호기별 분리 및 전체 합산(2-A) + 기성·일일 손익 호기 필터 검증
    local = tmp_path / "sinincheon"
    data_dir = local / "data"
    data_dir.mkdir(parents=True)
    for mod in (log, site_profile):
        monkeypatch.setattr(mod, "get_profiles_root", lambda: str(tmp_path))
    monkeypatch.setenv("PMI_SININCHEON_REPORT_DATA_DIR", str(data_dir))
    prof = site_profile.SiteProfile("sinincheon", "발전설비", site_type="annual_contract",
                                    work_site="신인천", data_dir=str(data_dir))
    design = {
        "rates": {"MT": 76444},
        "design_fees": {"MT": 764440},
        "insurance": 10000,
        "sections": {
            "1CC": {"qty": {"MT": 6}, "insurance": 6000, "items": [{"code": "MT1", "method": "MT", "group": "MT", "qty": 6}]},
            "2CC": {"qty": {"MT": 4}, "insurance": 4000, "items": [{"code": "MT2", "method": "MT", "group": "MT", "qty": 4}]},
        },
    }
    (local / "inspection_design.json").write_text(json.dumps(design), encoding="utf-8")
    assert pnl.power_contract_supply(prof, "1CC")["supply"] == 6 * 76444 + 6000
    assert pnl.power_contract_supply(prof, "2CC")["supply"] == 4 * 76444 + 4000
    assert pnl.power_contract_supply(prof, "1~4CC 전체")["supply"] == 764440 + 10000

    log.save_rows(data_dir / f"power_inspection_{DAY}.json", [
        {"id": "j1", "scope": "1CC", "method": "MT", "status": "검사완료", "settled": "2", "settled_unit": "m"},
        {"id": "j2", "scope": "2CC", "method": "MT", "status": "검사완료", "settled": "3", "settled_unit": "m"},
    ])
    daily = pd.DataFrame([
        {"Date": DAY, "Site": "신인천", "ClientRequestID": pnl.PREFIX + "j1", "검사방법": "MT",
         "검사량": 1, "단가": 76444, "검사비": 152888, "User": "부장 홍길동", "Note": "1CC / GT"},
        {"Date": DAY, "Site": "신인천", "ClientRequestID": pnl.PREFIX + "j2", "검사방법": "MT",
         "검사량": 1, "단가": 76444, "검사비": 229332, "User": "부장 홍길동", "Note": "2CC / ST"},
    ])
    cc1_rows = pnl.filter_power_daily_rows(prof, daily, DAY, DAY, "1CC")
    cc2_rows = pnl.filter_power_daily_rows(prof, daily, DAY, DAY, "2CC")
    all_rows = pnl.filter_power_daily_rows(prof, daily, DAY, DAY, "1~4CC 전체")
    assert len(cc1_rows) == 1 and cc1_rows.iloc[0]["검사비"] == 152888
    assert len(cc2_rows) == 1 and cc2_rows.iloc[0]["검사비"] == 229332
    assert len(all_rows) == 2

    scope_summary = {item["scope"]: item for item in pnl.summarize_power_scopes(prof, daily, DAY, DAY)}
    assert scope_summary["1~4CC 전체"] == {"scope": "1~4CC 전체", "count": 2, "fees": 382220}
    assert scope_summary["1CC"] == {"scope": "1CC", "count": 1, "fees": 152888}
    assert scope_summary["2CC"] == {"scope": "2CC", "count": 1, "fees": 229332}

    # 기성·일일 손익 호기별 분리 검증 (1CC/2CC 각각과 전체 합계 일치)
    claim = {
        "round_no": 1, "cutoff": DAY.isoformat(), "insurance": 0, "expense": 0, "supply": 382220,
        "lines": [
            {"scope": "1CC", "method": "MT", "quantity": "2", "amount": 152888},
            {"scope": "2CC", "method": "MT", "quantity": "3", "amount": 229332},
        ],
        "sources": [
            {"day": DAY.isoformat(), "scope": "1CC", "method": "MT", "id": "j1", "quantity": "2"},
            {"day": DAY.isoformat(), "scope": "2CC", "method": "MT", "id": "j2", "quantity": "3"},
        ],
    }
    (data_dir / "power_claims_k.json").write_text(json.dumps([claim]), encoding="utf-8")
    st_1cc = pnl.daily_statement(prof, daily, DAY, DAY, allocated_cost=100000, scope="1CC")[DAY]
    st_2cc = pnl.daily_statement(prof, daily, DAY, DAY, allocated_cost=100000, scope="2CC")[DAY]
    st_all = pnl.daily_statement(prof, daily, DAY, DAY, allocated_cost=200000, scope=None)[DAY]
    assert st_1cc["fees"] == st_1cc["approved"] == 152888 and st_1cc["profit"] == 52888
    assert st_2cc["fees"] == st_2cc["approved"] == 229332 and st_2cc["profit"] == 129332
    assert st_all["fees"] == st_all["approved"] == 382220 and st_all["profit"] == 182220
