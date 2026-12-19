"""Durable worker roster storage for the central-site application.

The roster is intentionally stored separately from the large UI configuration.
This prevents an incomplete or older layout config from silently replacing the
business roster.
"""

from __future__ import annotations

import json
import logging
import os
import shutil
import tempfile
from pathlib import Path
from typing import Iterable

from .runtime_config import replace_runtime_file


logger = logging.getLogger(__name__)

SCHEMA_VERSION = 1
ROSTER_FILENAME = "worker_roster.json"
SHARED_MIGRATION_MARKER = ".worker_roster_shared_v1"

DEFAULT_WORKERS = (
    "계장 박상태", "계장 박재욱", "계장 손주연", "계장 이경재",
    "계장 이은수", "계장 이준우", "계장 장승대", "계장 한지원",
    "과장 유상훈", "과장 주영광",
    "대리 김성현", "대리 박만영", "대리 우명광", "대리 윤석현",
    "부장 곽상돈", "부장 김규년", "부장 노현태", "부장 박광복",
    "부장 이병국", "부장 이봉주", "부장 주동기", "부장 주진철",
    "부장 형윤철", "이사 곽재운", "이사 박홍규",
    "주임 김성렬", "주임 김진환", "주임 김태현", "주임 황조현",
    "차장 권인경", "차장 김춘호", "차장 박원준",
)


def normalize_workers(workers: Iterable[object] | None) -> list[str]:
    """Return non-empty, exact-deduplicated names while preserving order."""
    normalized: list[str] = []
    seen: set[str] = set()
    for value in workers or ():
        name = str(value).strip()
        if not name or name in seen:
            continue
        seen.add(name)
        normalized.append(name)
    return normalized


def local_roster_path(config_path: os.PathLike[str] | str) -> Path:
    return Path(config_path).resolve().parent / ROSTER_FILENAME


def roster_path(
    config_path: os.PathLike[str] | str,
    shared_root: os.PathLike[str] | str | None = None,
) -> Path:
    if shared_root is not None:
        return Path(shared_root).resolve() / ROSTER_FILENAME
    return local_roster_path(config_path)


def _migration_marker(config_path: os.PathLike[str] | str) -> Path:
    return Path(config_path).resolve().parent / SHARED_MIGRATION_MARKER


def _backup_path(path: Path) -> Path:
    return path.with_name(f"{path.name}.bak")


def _read_roster(path: Path) -> list[str] | None:
    try:
        with path.open("r", encoding="utf-8") as stream:
            payload = json.load(stream)
    except (OSError, json.JSONDecodeError, UnicodeError):
        return None
    if not isinstance(payload, dict) or not isinstance(payload.get("workers"), list):
        return None
    workers = normalize_workers(payload["workers"])
    return workers or None


def save_worker_roster(
    config_path: os.PathLike[str] | str,
    workers: Iterable[object],
    *,
    shared_root: os.PathLike[str] | str | None = None,
) -> list[str]:
    """Atomically save the roster, retaining the last valid version as .bak."""
    target = roster_path(config_path, shared_root)
    clean_workers = normalize_workers(workers)
    if not clean_workers:
        raise ValueError("worker roster must contain at least one name")

    if _read_roster(target) == clean_workers:
        return clean_workers

    target.parent.mkdir(parents=True, exist_ok=True)
    if _read_roster(target):
        backup = _backup_path(target)
        backup_temp = backup.with_name(f".{backup.name}.tmp")
        shutil.copy2(target, backup_temp)
        replace_runtime_file(backup_temp, backup)

    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            "w",
            encoding="utf-8",
            dir=target.parent,
            prefix=f".{target.name}.",
            suffix=".tmp",
            delete=False,
        ) as stream:
            temp_path = Path(stream.name)
            json.dump(
                {"schema_version": SCHEMA_VERSION, "workers": clean_workers},
                stream,
                ensure_ascii=False,
                indent=2,
            )
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        replace_runtime_file(temp_path, target)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return clean_workers


def load_worker_roster(
    config_path: os.PathLike[str] | str,
    legacy_workers: Iterable[object] | None = None,
    *,
    shared_root: os.PathLike[str] | str | None = None,
) -> list[str]:
    """Load the independent roster, recovering from backup when necessary."""
    target = roster_path(config_path, shared_root)
    workers = _read_roster(target)

    # Each PC contributes its old local roster exactly once.  The marker stores
    # the selected shared target so a later storage move triggers migration
    # again without repeatedly resurrecting names intentionally removed later.
    if shared_root is not None:
        marker = _migration_marker(config_path)
        target_key = str(target)
        try:
            migrated = marker.read_text(encoding="utf-8").strip() == target_key
        except (OSError, UnicodeError):
            migrated = False
        if not migrated:
            local_workers = _read_roster(local_roster_path(config_path)) or []
            if workers:
                merged = normalize_workers((*workers, *local_workers, *(legacy_workers or ())))
            else:
                merged = normalize_workers(
                    (*DEFAULT_WORKERS, *local_workers, *(legacy_workers or ()))
                )
            save_worker_roster(config_path, merged, shared_root=shared_root)
            marker.parent.mkdir(parents=True, exist_ok=True)
            marker.write_text(f"{target_key}\n", encoding="utf-8")
            return merged

    if workers:
        return workers

    backup_workers = _read_roster(_backup_path(target))
    if backup_workers:
        logger.warning("Worker roster was unreadable; recovered its backup")
        save_worker_roster(config_path, backup_workers, shared_root=shared_root)
        return backup_workers

    # First migration retains every shipped default and any additional legacy
    # names. An old, incomplete UI config can therefore no longer erase staff.
    migrated = normalize_workers((*DEFAULT_WORKERS, *(legacy_workers or ())))
    save_worker_roster(config_path, migrated, shared_root=shared_root)
    return migrated
