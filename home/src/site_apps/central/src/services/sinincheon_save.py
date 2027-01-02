"""Coordinate the two workbook replacements for the Sinincheon profile."""
import logging
import json
import os
from hashlib import sha256
from pathlib import Path

from ..operation_lock import OperationLease, OperationLockedError
from .inventory_backup import read_current, snapshot, versions, preview, rescue_copy, _publish


from .workbook_state import version


class OperationsSave:
    def __init__(self, path, baseline):
        self.path = Path(path)
        self.baseline = baseline
        self.pending = None
        self.lease = OperationLease(self.path.parent)
        self.lease.path = self.path.with_name(".sinincheon_operations.lock")
        self.journal = self.path.with_name(".sinincheon_pending.json")

    def recover(self, inventory):
        if read_current(self.journal) is None:
            return False
        from .workbook_lock import workbook_writer
        with workbook_writer(inventory), workbook_writer(self.path):
            return self._recover_locked(inventory)

    def _recover_locked(self, inventory):
        self.lease.acquire()
        try:
            raw = read_current(self.journal)
            if raw is None:
                return False
            record = json.loads(raw)
            if record["inventory"] != str(Path(inventory)) or record["operations"] != str(self.path):
                raise RuntimeError("저장 중단 당시의 파일 경로와 다릅니다.")
            before, after = record["before"], record["after"]
            current = [version(self.path), version(inventory)]
            restored = False
            if current != before and current != after:
                if current != [after[0], before[1]] or not before[0] or not before[1]:
                    raise RuntimeError("파일 상태가 달라 자동 복구를 중단했습니다.")
                # Only an exact pre-save copy is eligible, never an older revision.
                for candidate in versions(self.path, include_rescue=True):
                    if not candidate.stem.endswith("_" + before[0]):
                        continue
                    try:
                        original, _ = preview(self.path, candidate, operations=True)
                    except Exception:
                        logging.warning("업무 백업 검증 실패: %s", candidate, exc_info=True)
                        continue
                    if sha256(original).hexdigest() == before[0]:
                        break
                else:
                    raise RuntimeError("저장 전 상태와 일치하는 정상 업무 백업이 없습니다. 원본을 유지합니다.")

                def verify():
                    self.check(after[0])
                    if version(inventory) != before[1] or read_current(self.journal) != raw:
                        raise RuntimeError("복구 중 재고 또는 저장 기록이 변경되었습니다.")

                verify()
                rescue_copy(self.path, read_current(self.path))
                _publish(self.path, original, verify)
                restored = True
            if not self.lease.refresh() or read_current(self.journal) != raw:
                raise RuntimeError("복구 잠금 또는 기록이 변경되었습니다.")
            self.journal.unlink()
            return restored
        finally:
            self.lease.release()

    def prepare(self, pending, digest):
        self.pending = Path(pending)
        self.digest = digest
        try:
            self.lease.acquire()
        except OperationLockedError as exc:
            raise RuntimeError("신인천 업무 파일을 다른 창에서 저장 중입니다.") from exc
        if read_current(self.journal) is not None:
            raise RuntimeError("미완료 저장 기록이 있습니다. 자료를 다시 불러와 주세요.")
        self.original = read_current(self.path)
        self.check(self.baseline)
        if self.original is not None:
            snapshot(self.path, self.original)

    def check(self, expected):
        if not self.lease.refresh() or version(self.path) != expected:
            raise RuntimeError("신인천 업무 파일 또는 잠금이 변경되었습니다. 최신 자료를 다시 불러와 주세요.")

    def commit(self, host, replace_inventory=None, *, inventory=None, old=None, new=None):
        if version(self.pending) != self.digest:
            raise RuntimeError("임시 업무 파일이 변경되어 저장을 중단했습니다.")
        if replace_inventory:
            record = dict(operations=str(self.path), inventory=str(Path(inventory)),
                          before=[self.baseline, old], after=[self.digest, new])
            _publish(self.journal, json.dumps(record).encode())
        self.check(self.baseline)
        os.replace(self.pending, self.path)
        self.pending = None
        if replace_inventory:
            try:
                replace_inventory()
            except Exception:
                # A network share may report failure after accepting a rename.
                # Leave both files and the journal intact if the outcome is uncertain.
                host._inventory_load_failed = True
                if version(inventory) != old:
                    raise RuntimeError("재고 교체 결과가 불확실합니다. 자료를 다시 불러와 주세요.")
                try:
                    if self.original is None:
                        self.check(self.digest)
                        self.path.unlink()
                    else:
                        _publish(self.path, self.original, lambda: self.check(self.digest))
                    self.journal.unlink()
                    host._inventory_load_failed = False
                except Exception as exc:
                    host._inventory_load_failed = True
                    raise RuntimeError(
                        f"공용재고 저장과 업무 파일 복구에 실패했습니다. 추가 저장을 중단했습니다. "
                        f"{self.path} 및 backups/Operations_Data를 확인하세요. {exc}"
                    ) from exc
                raise
            try:
                self.journal.unlink()
            except OSError:
                logging.exception("저장 완료 기록 정리 실패, 다음 로드에서 확인")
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
