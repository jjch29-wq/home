"""Verified Seoul Inspection procedure defaults from the 2026-10-01 revision table."""
from datetime import date
import re


# Each tuple contains the revision, revision date, and documented code edition.
# UT KS rows 4–7 in the register have no application or revision date.
_PROCEDURES = {
    ("RT", "101"): ("5", "2021-08-19", "2021"),
    ("UT", "201"): ("3", "2021-04-02", "2020"),
    ("MT", "301"): ("4", "2024-05-31", "2023"),
    ("PT", "401"): ("2", "2009-07-13", "2005"),
    ("RT", "141"): ("14", "2026-01-01", "2025"),
    ("UT", "241"): ("13", "2026-01-01", "2025"),
    ("MT", "341"): ("13", "2026-01-01", "2025"),
    ("PT", "441"): ("13", "2026-01-01", "2025"),
    ("VT", "541"): ("13", "2026-01-01", "2025"),
}


def latest_procedure_revision(code, method, exam_date=""):
    text = str(code or "").strip()
    ids = set(re.findall(r"\bSIS\s*[- ]?H\s*[- ]?(\d{3})\b", text, re.I))
    if len(ids) != 1:
        return ""
    entry = _PROCEDURES.get((str(method or "").strip().upper(), next(iter(ids))))
    if entry is None:
        return ""
    revision, effective, edition = entry
    years = set(re.findall(r"\b(19\d{2}|20\d{2})\b", text))
    short_editions = re.findall(r"(?<!\d)(\d{2})\s*Ed\b", text, re.I)
    years.update("20" + value for value in short_editions)
    if years and years != {edition}:
        return ""
    if exam_date:
        try:
            day = date.fromisoformat(str(exam_date).strip())
        except ValueError:
            return ""
        if day < date.fromisoformat(effective):
            return ""
    return revision


def with_latest_procedure_revision(code, method, exam_date=""):
    text = str(code or "").strip()
    if re.search(r"\bRev\.?\s*[:：]?\s*\d", text, re.I):
        return text
    revision = latest_procedure_revision(text, method, exam_date)
    return f"{text} (Rev. {revision})" if revision else text


def asme_rt_procedure(rows, exam_date=""):
    details = {
        " ".join(str(row.get("Code") or row.get("규격") or row.get("_source_code") or "").split())
        for row in rows
    } - {""}
    asme = {text for text in details if re.search(r"\bASME\b|\bSIS\s*[- ]?H\s*[- ]?141\b", text, re.I)}
    if not asme:
        return ""
    if len(details) != 1:
        raise ValueError("ASME RT 적용규격이 서로 다른 행은 성적서를 나누어 생성하세요.")
    code = next(iter(asme))
    if re.search(r"\b2025\b|(?<!\d)25\s*Ed\b", code, re.I):
        code = with_latest_procedure_revision(code, "RT", exam_date)
    return code
