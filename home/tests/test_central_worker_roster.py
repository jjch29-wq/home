import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.worker_roster import (
    DEFAULT_WORKERS,
    load_worker_roster,
    normalize_workers,
    roster_path,
    save_worker_roster,
)


def test_normalize_workers_removes_only_exact_duplicates():
    assert normalize_workers([" 부장 주진철 ", "부장 주진철", "부장 주진", ""]) == [
        "부장 주진철",
        "부장 주진",
    ]


def test_first_load_keeps_defaults_and_additional_legacy_names(tmp_path):
    config_path = tmp_path / "Material_Manager_Config.json"

    workers = load_worker_roster(config_path, [DEFAULT_WORKERS[0], "외부 작업자"])

    assert workers[: len(DEFAULT_WORKERS)] == list(DEFAULT_WORKERS)
    assert workers.count(DEFAULT_WORKERS[0]) == 1
    assert workers[-1] == "외부 작업자"
    assert roster_path(config_path).is_file()


def test_save_keeps_previous_valid_roster_as_backup(tmp_path):
    config_path = tmp_path / "Material_Manager_Config.json"
    save_worker_roster(config_path, ["작업자 A", "작업자 B"])
    save_worker_roster(config_path, ["작업자 B", "작업자 C"])

    backup = Path(f"{roster_path(config_path)}.bak")
    payload = json.loads(backup.read_text(encoding="utf-8"))
    assert payload["workers"] == ["작업자 A", "작업자 B"]


def test_corrupt_roster_recovers_from_backup(tmp_path):
    config_path = tmp_path / "Material_Manager_Config.json"
    save_worker_roster(config_path, ["작업자 A"])
    save_worker_roster(config_path, ["작업자 B"])
    roster_path(config_path).write_text("{broken", encoding="utf-8")

    assert load_worker_roster(config_path) == ["작업자 A"]
    restored = json.loads(roster_path(config_path).read_text(encoding="utf-8"))
    assert restored["workers"] == ["작업자 A"]


def test_shared_roster_merges_each_pcs_local_roster_once(tmp_path):
    config_path = tmp_path / "pc" / "Material_Manager_Config.json"
    shared_root = tmp_path / "shared"

    save_worker_roster(config_path, ["집 작업자"])
    save_worker_roster(config_path, ["공용 작업자"], shared_root=shared_root)

    workers = load_worker_roster(config_path, shared_root=shared_root)

    assert workers == ["공용 작업자", "집 작업자"]
    assert json.loads((shared_root / "worker_roster.json").read_text(encoding="utf-8"))["workers"] == workers

    # A later shared deletion must not be undone by the stale local file.
    save_worker_roster(config_path, ["공용 작업자"], shared_root=shared_root)
    assert load_worker_roster(config_path, shared_root=shared_root) == ["공용 작업자"]


def test_shared_roster_keeps_screen_config_local(tmp_path):
    config_path = tmp_path / "pc" / "Material_Manager_Config.json"
    shared_root = tmp_path / "shared"

    save_worker_roster(config_path, ["공용 작업자"], shared_root=shared_root)

    assert roster_path(config_path, shared_root) == shared_root / "worker_roster.json"
    assert config_path.parent != shared_root
