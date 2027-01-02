import json
from datetime import date
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace

import pytest
from openpyxl import load_workbook

from site_apps.central.src import inspection_batch, power_inspection_log as log
from site_apps.central.src.power_billing_view import compare_daily_inspections
from site_apps.central.src.reports import power_results_report as results
from site_apps.central.src.services import power_billing_claims as billing, ut_report_service as ut
from site_apps.central.src.services import power_closure_report as closure


DAY = date(2026, 12, 2)
PROFILE = SimpleNamespace(profile_id="sinincheon", work_site_name="신인천",
                          is_tab_enabled=lambda name: True)
ITEM = dict(code="MT1", part="설비", name="용접부", method="MT", group="MT", qty=10)
DESIGN = {"sections": {"1CC": {"items": [ITEM], "qty": dict(ECT=0, MT=10, UT=0, PT=0)}}}


def inspection(key, status):
    return dict(id=key, scope="1CC", item="용접부", quantity="1", unit="개소",
                method="MT", status=status, design_ref=dict(code="MT1", scope="1CC"),
                settled="4.6", settled_unit="m", correction="실측 환산 근거 " * 8)


def check_book(target, count, portrait=()):
    book = load_workbook(target)
    try:
        assert len(book.worksheets) == count
        for sheet in book:
            assert str(sheet.page_setup.paperSize) == "9"
            assert sheet.print_area and sheet.sheet_properties.pageSetUpPr.fitToPage
            assert sheet.page_setup.fitToWidth == 1
            assert sheet.print_options.horizontalCentered
            if sheet.title in portrait:
                assert sheet.page_setup.orientation == "portrait"
            else:
                assert sheet.page_setup.orientation == "landscape"
                assert sheet.print_title_rows and sheet.page_setup.fitToHeight == 0
    finally:
        book.close()


def publish(target, action):
    action()
    original = target.read_bytes()
    with pytest.raises(FileExistsError):
        action()
    assert target.read_bytes() == original


def test_pending_work_and_results(tmp_path, monkeypatch):
    rows = [inspection(str(i), status) for i, status in
            enumerate(("검사완료", "재검", "판독 중", "일부 시행", "미시행", "제외"))]
    dated = [(DAY.isoformat(), row) for row in rows]
    totals, linked, pending = compare_daily_inspections(DESIGN, dated)
    assert totals == {("1CC", "MT"): Decimal("4.6")}
    assert len(linked) == 1 and len(pending) == 3 and "재검" in pending[0]["reason"]
    plans = inspection_batch.power_inspection_plans(rows, PROFILE, DAY, set(),
        {row["id"]: dict(price=76444, amount=351642) for row in rows})
    assert [p["common_data"]["검사비"] for p in plans] == [351642, 0, 0, 0]
    assert plans[1]["common_data"]["검사구분"] == "REP"
    summary, omitted = log.contract_progress(DESIGN, tmp_path, DAY.isoformat(), rows)
    assert omitted == 3 and next(r[6] for r in summary if r[1] == "MT") == Decimal("4.6")
    diary = tmp_path / "daily.xlsx"
    publish(diary, lambda: log.export_rows(diary, "신인천", DAY.isoformat(), rows, design=DESIGN,
                                           data_dir=tmp_path, supervision={}, resource_usage=[]))
    check_book(diary, 2)
    book = load_workbook(diary)
    assert "재검" in book["정산 근거"]["M4"].value
    book.close()
    design = tmp_path / "design.json"
    design.write_text(json.dumps(DESIGN), encoding="utf-8")
    (tmp_path / "inspection_conversion.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(results, "design_path", lambda profile: design)
    monkeypatch.setenv("PMI_SININCHEON_REPORT_DATA_DIR", str(tmp_path))
    log.save_rows(tmp_path / f"power_inspection_{DAY}.json", rows)
    report = results.collect_results(PROFILE, "1CC", DAY)
    assert len(report["results"]) == 6 and len(report["pending"]) == 3
    assert len(report["methods"]["MT"]) == 1
    target = tmp_path / "results.xlsx"
    publish(target, lambda: results.write_results(target, "신인천", "1CC", DAY, report))
    check_book(target, 7)


@pytest.mark.parametrize("code", ["KS", "ASME"])
def test_ut_pages(tmp_path, code):
    template = tmp_path / "template.xlsx"
    target = tmp_path / "ut.xlsx"
    ut.make_ut_template(template, code)
    report = dict(cover={"보고서 번호": "UT-1"}, rows=[{} for _ in range(55)])
    publish(target, lambda: ut.write_ut_report(template, target, report, power_mode=True))
    check_book(target, 2, ("UT 갑지",))


def test_claim_pages(tmp_path):
    row = inspection("a", "검사완료")
    _, linked, _ = compare_daily_inspections(DESIGN, [(DAY.isoformat(), row)])
    rate = dict(code="MT", name="자분", spec="1CC", method="MT", unit="m",
                contract_qty="10", unit_price="76444")
    claim = billing.build_claim(dict(contract_name="계약", rate_items=[rate]), dict(name="발주처"),
                                DESIGN["sections"], [], linked, {("1CC", "MT"): "4.6"}, DAY.isoformat())
    assert claim["supply"] == 351642
    target = tmp_path / "claim.xlsx"
    publish(target, lambda: billing.export_claim(claim, target))
    check_book(target, 3, ("청구서(요약)",))
    book = load_workbook(target)
    try:
        detail = book["기성·거래내역"]
        assert detail["I2"].number_format == "#,##0.000###"
        assert detail["P2"].value == 351642 and detail["P3"].value == claim["supply"]
        assert not detail.column_dimensions["P"].hidden
    finally:
        book.close()


def test_completion_template(tmp_path):
    folder = Path(log.get_profiles_root()) / "sinincheon"
    source = folder / "templates/default/CLOSURE_Completion.xlsx"
    original = source.read_bytes()
    record = json.loads((folder / "inspection_closures.json").read_text(encoding="utf-8"))["2CC"]
    cells = json.loads((folder / "closure_report_inputs.json").read_text(encoding="utf-8"))["2CC"]
    target = tmp_path / "completion.xlsx"
    publish(target, lambda: closure.write_report(source, target, record, cells))
    assert source.read_bytes() == original
    template, output = load_workbook(source), load_workbook(target)
    try:
        before, after = template[closure.SHEET], output[closure.SHEET]
        assert before.print_area == after.print_area
        assert before.page_setup.orientation == after.page_setup.orientation
        assert before["F15"].value == after["F15"].value
        assert after["D28"].value == float(record["quantities"]["UT"])
    finally:
        template.close()
        output.close()
