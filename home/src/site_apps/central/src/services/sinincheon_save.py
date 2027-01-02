"""Coordinate the two workbook replacements for the Sinincheon profile."""
import logging
import os
from hashlib import sha256
from pathlib import Path

from ..operation_lock import OperationLease, OperationLockedError
from .inventory_backup import read_current, snapshot, _publish


class OperationsSave:
    def __init__(self, path, baseline):
        self.path = Path(path)
        self.baseline = baseline
        self.pending = None
        self.lease = OperationLease(self.path.parent)
        self.lease.path = self.path.with_name(".sinincheon_operations.lock")

    def prepare(self, pending, digest):
        self.pending = Path(pending)
        self.digest = digest
        try:
            self.lease.acquire()
        except OperationLockedError as exc:
            raise RuntimeError("신인천 업무 파일을 다른 창에서 저장 중입니다.") from exc
        self.original = read_current(self.path)
        self.check(self.baseline)
        if self.original is not None:
            snapshot(self.path, self.original)

    def check(self, expected):
        raw = read_current(self.path)
        if not self.lease.refresh() or (sha256(raw).hexdigest() if raw is not None else None) != expected:
            raise RuntimeError("신인천 업무 파일 또는 잠금이 변경되었습니다. 최신 자료를 다시 불러와 주세요.")

    def commit(self, host, replace_inventory=None):
        self.check(self.baseline)
        os.replace(self.pending, self.path)
        self.pending = None
        if replace_inventory:
            try:
                replace_inventory()
            except Exception:
                try:
                    if self.original is None:
                        self.check(self.digest)
                        self.path.unlink()
                    else:
                        _publish(self.path, self.original, lambda: self.check(self.digest))
                except Exception as exc:
                    host._inventory_load_failed = True
                    raise RuntimeError(
                        f"공용재고 저장과 업무 파일 복구에 실패했습니다. 추가 저장을 중단했습니다. "
                        f"{self.path} 및 backups/Operations_Data를 확인하세요. {exc}"
                    ) from exc
                raise
        host._operations_version = (str(self.path), self.digest)

    def close(self):
        try:
            self.lease.release()
        except OSError:
            logging.exception("신인천 저장 잠금 해제 실패")
        if self.pending:
            try:
                self.pending.unlink(missing_ok=True)
            except OSError:
                logging.exception("신인천 임시 파일 정리 실패")
