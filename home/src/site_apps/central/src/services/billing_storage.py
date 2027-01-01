"""기성 공유 설정의 읽기-비교-교체를 같은 잠금 안에서 처리한다."""
import json
import os
from pathlib import Path
import tempfile
from uuid import uuid4

from site_apps.central.src.operation_lock import OperationLease
from site_apps.central.src.runtime_config import replace_runtime_file


class BillingConflict(OSError):
    pass


def update_config(filename, changes, *, expected=None, initialize=False):
    path = Path(filename)
    if expected is None and not initialize and set(changes) - {'TREE_WIDTHS', 'SASH_POS', 'MATERIAL_COST', 'LABOR_COST'}:
        raise BillingConflict("기성 이력 저장에는 최초 조회 시점의 자료가 필요합니다.")
    if not path.parent.is_dir():
        raise BillingConflict("기성 공유 폴더에 연결할 수 없습니다.")
    lease = OperationLease(path.with_name(path.name + '.billing-lock'))
    lease.acquire()
    temporary = None
    try:
        try:
            original = path.read_bytes()
        except FileNotFoundError:
            if not initialize:
                raise BillingConflict("공유 설정 파일을 찾을 수 없습니다. 동기화 상태를 확인하세요.")
            original = None
        if initialize and original is not None:
            return
        current = json.loads(original.decode('utf-8-sig')) if original is not None else {}
        if not isinstance(current, dict):
            raise BillingConflict("기성 설정 파일 형식을 확인하세요.")
        if expected is not None:
            if current.get('BILLING_REVISION') != expected.get('BILLING_REVISION') or any(
                    current.get(key, default) != expected.get(key, default)
                    for key, default in (('BILLING_RECORDS', []), ('BILLING_STATE', {}))):
                raise BillingConflict("다른 창 또는 PC에서 기성 기록을 먼저 변경했습니다.")
        current.update(changes)
        if expected is not None:
            current['BILLING_REVISION'] = uuid4().hex
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent,
                                         prefix='.billing-', delete=False) as stream:
            temporary = Path(stream.name)
            json.dump(current, stream, ensure_ascii=False, indent=4, allow_nan=False)
            stream.flush()
            os.fsync(stream.fileno())
        if original is not None and path.read_bytes() != original:
            raise BillingConflict("저장 도중 공유 설정이 변경됐습니다.")
        replace_runtime_file(str(temporary), str(path))
        return current
    finally:
        try:
            if temporary is not None:
                temporary.unlink(missing_ok=True)
        finally:
            lease.release()
