"""Best-effort cross-PC lease for Central production storage."""
from __future__ import annotations

import ctypes
import json
import os
import socket
import tempfile
import time
import uuid
from pathlib import Path

from .runtime_config import replace_runtime_file


LOCK_FILENAME = ".central_operation.lock"
DEFAULT_STALE_SECONDS = 10 * 60
_PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
_STILL_ACTIVE = 259


def _is_process_alive(pid) -> bool:
    try:
        pid_int = int(pid)
    except (TypeError, ValueError):
        return False
    if pid_int <= 0:
        return False
    if os.name == "nt":
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, pid_int)
        if not handle:
            # ERROR_ACCESS_DENIED (5) means process exists under another privilege level
            return ctypes.get_last_error() == 5 or kernel32.GetLastError() == 5
        try:
            exit_code = ctypes.c_ulong()
            if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                return exit_code.value == _STILL_ACTIVE
            return True
        finally:
            kernel32.CloseHandle(handle)
    try:
        os.kill(pid_int, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False


class OperationLockedError(RuntimeError):
    pass


class OperationLease:
    def __init__(self, data_root, *, stale_seconds=DEFAULT_STALE_SECONDS, clock=time.time):
        self.path = Path(data_root) / LOCK_FILENAME
        self.stale_seconds = stale_seconds
        self.clock = clock
        self.token = uuid.uuid4().hex
        self.hostname = socket.gethostname()
        self.pid = os.getpid()
        self.acquired = False

    def _payload(self):
        now = self.clock()
        return {
            "schema_version": 1,
            "token": self.token,
            "hostname": self.hostname,
            "pid": self.pid,
            "updated_at": now,
        }

    def _read(self):
        try:
            with self.path.open("r", encoding="utf-8") as stream:
                payload = json.load(stream)
            return payload if isinstance(payload, dict) else None
        except (OSError, UnicodeError, json.JSONDecodeError):
            return None

    def _ensure_parent_dir(self):
        if self.path.parent.is_dir():
            return
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
        except FileExistsError:
            # Google Drive for Desktop (virtual G:\) can transiently raise
            # WinError 183 while syncing an already-existing folder.
            pass

    def _write_replacement(self):
        self._ensure_parent_dir()
        temporary = None
        try:
            with tempfile.NamedTemporaryFile(
                "w", encoding="utf-8", dir=self.path.parent,
                prefix=f".{LOCK_FILENAME}.", suffix=".tmp", delete=False,
            ) as stream:
                temporary = Path(stream.name)
                json.dump(self._payload(), stream, ensure_ascii=False, indent=2)
                stream.write("\n")
                stream.flush()
                os.fsync(stream.fileno())
            replace_runtime_file(temporary, self.path)
            temporary = None
        finally:
            if temporary is not None:
                temporary.unlink(missing_ok=True)

    def acquire(self):
        self._ensure_parent_dir()
        payload = self._payload()
        try:
            with self.path.open("x", encoding="utf-8") as stream:
                json.dump(payload, stream, ensure_ascii=False, indent=2)
                stream.write("\n")
                stream.flush()
                os.fsync(stream.fileno())
        except FileExistsError:
            existing = self._read() or {}
            updated_at = existing.get("updated_at")
            try:
                age = self.clock() - float(updated_at)
            except (TypeError, ValueError):
                age = self.stale_seconds + 1
            same_host_dead = (
                existing.get("hostname") == self.hostname
                and existing.get("pid") is not None
                and not _is_process_alive(existing.get("pid"))
            )
            if age <= self.stale_seconds and not same_host_dead:
                owner = existing.get("hostname") or "다른 PC"
                raise OperationLockedError(
                    f"{owner}에서 중앙지사 앱을 사용 중입니다. "
                    "다른 PC의 앱을 종료하고 Google Drive 동기화 후 다시 실행하세요."
                )
            self._write_replacement()
        self.acquired = True
        return self

    def refresh(self):
        if not self.acquired:
            return False
        existing = self._read() or {}
        if existing.get("token") != self.token:
            self.acquired = False
            return False
        last_error = None
        for attempt in range(3):
            try:
                self._write_replacement()
                return True
            except OSError as exc:
                last_error = exc
                if attempt < 2:
                    time.sleep(0.3)
        raise last_error

    def release(self):
        if not self.acquired:
            return
        existing = self._read() or {}
        if existing.get("token") == self.token:
            self.path.unlink(missing_ok=True)
        self.acquired = False
