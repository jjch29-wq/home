"""Sinincheon recovery events. Never persist workbook rows or exception messages."""
from datetime import datetime
import json
import logging
from pathlib import Path


def operations(app):
    profile = getattr(app, "site_profile", None)
    if getattr(profile, "profile_id", None) != "sinincheon":
        return None
    from ..site_profile import get_power_report_data_dir
    return get_power_report_data_dir(profile) / "Operations_Data.xlsx"


def record(app, event, error=None, stage=""):
    try:
        target = operations(app)
        if target is None:
            return
        now = datetime.now().astimezone()
        folder = target.parent / "recovery_history"
        folder.mkdir(parents=True, exist_ok=True)
        entry = [now.isoformat(timespec="seconds"), event, stage,
                 type(error).__name__ if error is not None else ""]
        with (folder / f"{now:%Y-%m-%d}.jsonl").open("ab") as stream:
            stream.write((json.dumps(entry, ensure_ascii=False) + "\n").encode())
    except Exception:
        logging.warning("신인천 장애 이력 기록 실패", exc_info=True)


def recent(target, limit=100):
    entries = []
    for path in sorted((target.parent / "recovery_history").glob("????-??-??.jsonl"), reverse=True):
        with path.open("rb") as stream:
            stream.seek(max(0, path.stat().st_size - 131072))
            for line in reversed(stream.readlines()):
                try:
                    row = json.loads(line)
                    if isinstance(row, list) and len(row) == 4 and all(isinstance(v, str) for v in row):
                        entries.append(row)
                except (ValueError, UnicodeError):
                    continue
                if len(entries) >= limit:
                    return entries
    return entries
