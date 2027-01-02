"""Check new Sinincheon data issues without deleting or merging existing rows."""
from collections import Counter

import pandas as pd


def _blank(values):
    return values.astype(str).str.strip().str.lower().isin(("", "nan", "nat", "none", "<na>")) | values.isna()


def inspect_rows(materials, transactions, daily):
    issues = {}

    def record(sheet, problem, mask, keys=None):
        for pos in mask.to_numpy().nonzero()[0]:
            key = (sheet, problem, str(keys.iloc[pos]) if keys is not None else "")
            issues.setdefault(key, []).append(int(pos) + 2)

    for title, frame, required in (
        ("자재", materials, ("MaterialID",)),
        ("입출고", transactions, ("Date", "MaterialID", "Type", "Quantity")),
        ("일일기록", daily, ("Date", "Site")),
    ):
        if frame is None:
            raise ValueError(f"{title} 자료가 없습니다.")
        missing = [name for name in required if name not in frame]
        if missing or not frame.columns.is_unique:
            raise ValueError(f"{title} 필수 열 누락 또는 중복 열을 확인하세요. {', '.join(missing)}")
        if frame.empty:
            continue
        if title != "일일기록":
            ids = pd.to_numeric(frame["MaterialID"], errors="coerce")
            record(title, "자재 ID 누락 또는 형식 오류", ids.isna())
            if title == "자재":
                record(title, "자재 ID 중복", ids.notna() & ids.duplicated(), ids.astype(float))
                continue
            record(title, "입출고 구분 누락", _blank(frame["Type"]))
            quantities = pd.to_numeric(frame["Quantity"], errors="coerce")
            record(title, "수량 누락 또는 형식 오류",
                   quantities.isna() | quantities.isin([float("inf"), float("-inf")]))
        else:
            record(title, "현장 누락", _blank(frame["Site"]), frame.get("EntryTime"))
            if "EntryTime" in frame:
                times = frame["EntryTime"]
                repeated = times.duplicated(keep=False) & ~_blank(times)
                if repeated.any():
                    record(title, "입력 시각과 내용이 동일한 중복 기록",
                           repeated & frame.duplicated(), times)
        dates = pd.to_datetime(frame["Date"].astype(str), errors="coerce", format="mixed")
        record(title, "날짜 누락 또는 형식 오류", dates.isna(), frame.get("EntryTime"))
    return issues


def counts(issues):
    return Counter({key: len(rows) for key, rows in issues.items()})


def summary(issues, previous=None):
    previous = previous or {}
    lines = []
    for key, rows in issues.items():
        affected = rows[previous.get(key, 0):]
        if affected:
            sheet, problem, _ = key
            lines.append(f"{sheet} {', '.join(map(str, affected[:5]))}행 · {problem} ({len(affected)}건)")
    return "\n".join(lines[:6] + ([f"외 {len(lines) - 6}개 항목"] if len(lines) > 6 else []))
