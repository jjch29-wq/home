import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from site_apps.central.src.operation_lock import OperationLease, OperationLockedError


def test_second_live_lease_is_rejected(tmp_path):
    first = OperationLease(tmp_path, clock=lambda: 100).acquire()
    with pytest.raises(OperationLockedError):
        OperationLease(tmp_path, clock=lambda: 101).acquire()
    first.release()


def test_stale_lease_is_replaced_and_token_protects_release(tmp_path):
    first = OperationLease(tmp_path, stale_seconds=10, clock=lambda: 100).acquire()
    second = OperationLease(tmp_path, stale_seconds=10, clock=lambda: 111).acquire()

    first.release()
    payload = json.loads(second.path.read_text(encoding="utf-8"))
    assert payload["token"] == second.token
    second.release()
    assert not second.path.exists()


def test_refresh_extends_live_lease(tmp_path):
    now = [100]
    lease = OperationLease(tmp_path, stale_seconds=10, clock=lambda: now[0]).acquire()
    now[0] = 105
    assert lease.refresh()
    now[0] = 112
    with pytest.raises(OperationLockedError):
        OperationLease(tmp_path, stale_seconds=10, clock=lambda: now[0]).acquire()
    lease.release()


def test_dead_same_host_pid_lease_is_replaced(tmp_path):
    first = OperationLease(tmp_path, stale_seconds=600, clock=lambda: 100).acquire()
    payload = json.loads(first.path.read_text(encoding="utf-8"))
    payload["pid"] = 99999999  # Non-existent PID on same host
    first.path.write_text(json.dumps(payload), encoding="utf-8")

    second = OperationLease(tmp_path, stale_seconds=600, clock=lambda: 101).acquire()
    assert second.acquired
    second.release()
    assert not second.path.exists()
