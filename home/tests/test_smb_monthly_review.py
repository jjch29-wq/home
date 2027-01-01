import pandas as pd
import pytest

from site_apps.central.src.services.smb_monthly_review import review_month


def job(**changes):
    return dict({"Date": "2026-12-01", "업체명": "가", "검사방법": "MT",
                 "검사량": 10, "단가": "8,000", "검사비": 80000}, **changes)


def test_period_and_company_no_mutation():
    frame = pd.DataFrame([job(), job(Date="2025-12-01"), job(업체명="나"),
                          job(Date="2026-11-01"), job(Date="오류")], index=[9, 11, 12, 13, 19])
    before = frame.copy(deep=True)
    result = review_month(frame, "2026", "12", "가")
    assert (result["checked"], result["undated"]) == (1, 1)
    assert [r["index"] for r in result["issues"]] == [19]
    pd.testing.assert_frame_equal(frame, before)


def test_trip_lump_and_secondary_rows():
    frame = pd.DataFrame([job(출장비=20000, 검사비=100000),
                          job(검사량=0, 단가=0, 검사비=0, 일식=250000),
                          job(검사량=0, 단가=0, 검사비=0, 출장비=30000),
                          job(검사량=0, 단가=0, 검사비=0, NDT_세척제=1),
                          job(검사량=0, 검사비=0, 검사방법="RT", 검사구분="REP")])
    assert review_month(frame) == {"checked": 3, "undated": 0, "issues": []}


def test_duplicates_keep_both_ids_and_separate_report_numbers():
    frame = pd.DataFrame([job(), job(), job(성적서번호="B"), job(Site="현장2")], index=[2, 5, 7, 8])
    issues = review_month(frame)["issues"]
    assert [row["index"] for row in issues] == [2, 5]
    assert all(row["problems"] == ["중복 의심 2건"] for row in issues)


@pytest.mark.parametrize("changes,reason", [
    (dict(단가=None, 검사비=0), "단가 누락"),
    (dict(검사비=0), "검사비 미입력"),
    (dict(출장비=10000), "산출액 차이"),
    (dict(일식=-500), "일식 음수"),
    (dict(업체명=None), "시공사 누락"),
    (dict(검사방법=""), "검사방법 누락"),
    (dict(단가="문자"), "단가 형식 오류"),
    (dict(검사량=0, 검사비=0), "검사량 누락"),
])
def test_review_reasons(changes, reason):
    row = review_month(pd.DataFrame([job(**changes)]))["issues"][0]
    assert reason in " ".join(row["problems"])
    if reason == "단가 형식 오류":
        assert row["rate"] == "문자"


def test_empty_and_invalid_filters():
    assert review_month(None)["checked"] == 0
    with pytest.raises(ValueError):
        review_month(None, month="13")
    with pytest.raises(ValueError):
        review_month(None, year="작년")
