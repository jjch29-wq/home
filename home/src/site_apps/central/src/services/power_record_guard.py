"""Protect links between Sinincheon inspections, daily usage and billing."""
from contextlib import contextmanager
from datetime import date
from pathlib import Path

from ..power_inspection_log import inspection_scope, read_inspections, save_rows
from ..site_profile import get_profile_data_dir, get_power_report_data_dir
from .power_billing_claims import claim_lock, read_claim_history
from .power_closure_report import load_closures


def claimed_ids(folder):
    result = set()
    for path in folder.iterdir():
        if not path.match("power_claims_*.json"):
            continue
        for claim in read_claim_history(path):
            sources = claim.get("sources")
            if not isinstance(sources, list):
                raise ValueError(f"기성 근거 목록을 확인하세요. {path.name}")
            for source in sources:
                if not isinstance(source, dict) or not source.get("id"):
                    raise ValueError(f"기성 근거 번호를 확인하세요. {path.name}")
                result.add(source["id"])
    return result


def check_open(row, day, billed, closures):
    if row["id"] in billed:
        raise ValueError("이미 기성 청구에 반영된 검사입니다. 기성 회차를 먼저 확인하세요.")
    scope = inspection_scope(row)
    if scope in closures:
        end = closures[scope]["inspection_date"]
        if date.fromisoformat(day) <= date.fromisoformat(end):
            raise ValueError(f"{scope} 준공검사일({end})까지의 마감 기록은 변경할 수 없습니다.")


def save_inspections(profile, path, original, updated):
    folder = Path(get_profile_data_dir(profile))
    with claim_lock(folder / "power_claims.json"):
        if read_inspections(path, profile.profile_id) != original:
            raise ValueError("다른 창에서 일보가 변경됐습니다. 창을 닫고 다시 열어 주세요.")
        day = path.stem.removeprefix("power_inspection_")
        billed = claimed_ids(folder)
        closures = load_closures(profile)
        def facts(rows):
            records = {row["id"]: {k: v for k, v in row.items() if k not in ("photos", "evidence")}
                       for row in rows}
            if len(records) != len(rows):
                raise ValueError("검사 고유번호가 중복되었습니다.")
            return records
        before, after = facts(original), facts(updated)
        for key in before.keys() | after.keys():
            if before.get(key) != after.get(key):
                for records in (before, after):
                    if key in records:
                        check_open(records[key], day, billed, closures)
        save_rows(path, updated)


def linked_rows(profile, records):
    if getattr(profile, "profile_id", "") != "sinincheon" or "ClientRequestID" not in records:
        return []
    from ..inspection_batch import POWER_SOURCE_PREFIX
    prefix = f"{POWER_SOURCE_PREFIX}{profile.profile_id}:"
    return [(index, str(value)[len(prefix):]) for index, value in records["ClientRequestID"].items()
            if str(value).startswith(prefix)]


@contextmanager
def locked_daily_delete(profile, records):
    with claim_lock(Path(get_profile_data_dir(profile)) / "power_claims.json"):
        check_daily_delete(profile, records)
        yield


def check_daily_delete(profile, records):
    links = linked_rows(profile, records)
    if not links:
        return False
    billed = claimed_ids(Path(get_profile_data_dir(profile)))
    closures = load_closures(profile)
    folder = get_power_report_data_dir(profile)
    by_day = {}
    for index, key in links:
        day = str(records.at[index, "Date"])[:10]
        date.fromisoformat(day)
        if day not in by_day:
            by_day[day] = read_inspections(folder / f"power_inspection_{day}.json", profile.profile_id)
        matches = [row for row in by_day[day] if row["id"] == key]
        if len(matches) != 1:
            raise ValueError(f"{day} 검사일보 원본을 확인할 수 없습니다. 연결 상태를 확인하세요.")
        check_open(matches[0], day, billed, closures)
    return True
