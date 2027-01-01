"""Read-only checks on SMB daily records before issuing a statement."""
from collections import defaultdict
from math import isfinite

import pandas as pd

from site_apps.central.src.services.smb_statement_exporter import _clean_str


def review_month(frame, year="전체", month="전체", company="전체"):
    for value, limit, label in ((year, 9999, "연도"), (month, 12, "월")):
        if value not in ("전체", "", None) and not (
                str(value).isdecimal() and 1 <= int(value) <= limit):
            raise ValueError(f"{label} 선택값을 확인하세요.")
    result = {"checked": 0, "undated": 0, "issues": []}
    if frame is None or frame.empty:
        return result
    dates = (pd.to_datetime(frame["Date"], errors="coerce") if "Date" in frame
             else [pd.NaT] * len(frame))
    groups = defaultdict(list)
    rows = []
    for (index, rec), date in zip(frame.iterrows(), dates):
        def field(key):
            return _clean_str(rec.get(key))

        name = field("업체명" if "업체명" in frame else "Company")
        if company not in ("전체", "", None) and name != company:
            continue
        valid_date = pd.notna(date)
        if valid_date:
            if year not in ("전체", "", None) and date.year != int(year):
                continue
            if month not in ("전체", "", None) and date.month != int(month):
                continue
        problems = []
        invalid = {}

        def number(key):
            raw = field(key)
            if not raw:
                return 0
            try:
                value = float(raw.replace(",", ""))
            except ValueError:
                value = float("nan")
            if not isfinite(value):
                problems.append(key + " 형식 오류")
                invalid[key] = raw
                return 0
            if value < 0:
                problems.append(key + " 음수")
            return value

        qty, rate, fee, trip, lump = map(number, ("검사량", "단가", "검사비", "출장비", "일식"))
        method = field("검사방법").upper()
        item = field("검사품명") or field("적용코드")
        report = field("성적서번호")
        # Ignore stock-only rows, including additional consumables for a single job.
        if not (problems or qty or rate or fee or trip or lump or item or report or method):
            continue
        if not (problems or qty or trip or fee or lump):
            if method == "RT" and field("검사구분").upper() == "REP":
                continue
            if not rate and any(field(key) not in ("", "0", "0.0")
                                for key in frame.columns if str(key).startswith("NDT_")):
                continue
        if not valid_date:
            result["undated"] += 1
            problems.append("날짜 누락·오류 (기간 미상)")
        else:
            result["checked"] += 1
        if not name:
            problems.append("시공사 누락")
        if not method and (qty or rate or item or report):
            problems.append("검사방법 누락")
        if qty > 0 and not rate and not lump:
            problems.append("단가 확인" if fee > 0 else "단가 누락")
        if method and not qty and not lump and not trip and not fee:
            problems.append("검사량 누락")
        if fee <= 0 and qty * rate + trip + lump <= 0:
            problems.append("청구금액 없음")
        elif not fee and qty > 0 and rate > 0:
            problems.append("검사비 미입력 (명세서 자동 산출)")
        if fee > 0:
            if qty > 0 and rate > 0 and abs(fee - (qty * rate + trip + lump)) >= 1:
                problems.append("검사비와 산출액 차이")
            elif fee < trip + lump:
                problems.append("출장비·일식 포함 여부 확인")
        day = date.strftime("%Y-%m-%d") if valid_date else field("Date")
        row = dict(index=index, day=day, company=name, method=method, item=item,
                   report=report, qty=invalid.get("검사량", qty), rate=invalid.get("단가", rate),
                   fee=invalid.get("검사비", fee), trip=invalid.get("출장비", trip), lump=invalid.get("일식", lump),
                   problems=problems)
        rows.append(row)
        if valid_date and name and not invalid and (qty or fee or trip or lump):
            key = (day, name, field("Site"), method, item, report, field("Unit"),
                   field("검사구분"), field("적용코드"), qty, rate, fee, trip, lump)
            groups[key].append(row)
    for matches in groups.values():
        if len(matches) > 1:
            for row in matches:
                row["problems"].append(f"중복 의심 {len(matches)}건")
    result["issues"] = [row for row in rows if row["problems"]]
    return result
