"""Versioned Central inventory workbooks. Restore only before loading the editor."""
from datetime import datetime
from hashlib import sha256
from io import BytesIO
import logging
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from zipfile import ZipFile

from openpyxl import load_workbook


_NAME = re.compile(r'\d{8}_\d{6}_\d{6}_([0-9a-f]{64})\.xlsx')
SHEETS = {'Materials': '자재', 'Transactions': '입출고', 'MonthlyUsage': '월별 사용',
          'DailyUsage': '일일기록', 'Budget': '실행예산', 'Settings': '설정'}


def directory(target):
    target = Path(target)
    return target.parent / 'backups' / target.stem


def versions(target, *, include_rescue=False):
    folder = directory(target)
    if not folder.is_dir():
        return []
    return sorted((p for p in folder.iterdir()
                   if _NAME.fullmatch(p.name.removeprefix('before_restore_') if include_rescue else p.name)
                   and not p.is_symlink() and p.is_file()), reverse=True)


def read_current(target):
    try:
        return Path(target).read_bytes()
    except FileNotFoundError:
        return None


def _publish(path, raw, check=None):
    temp = None
    try:
        with NamedTemporaryFile(dir=path.parent, prefix='.central-', delete=False) as stream:
            temp = Path(stream.name)
            stream.write(raw)
            stream.flush()
            os.fsync(stream.fileno())
        if temp.read_bytes() != raw:
            raise OSError('저장된 사본이 원본과 다릅니다.')
        if check:
            check()
        os.replace(temp, path)
    finally:
        if temp is not None:
            temp.unlink(missing_ok=True)


def snapshot(target, raw):
    digest = sha256(raw).hexdigest()
    folder = directory(target)
    folder.mkdir(parents=True, exist_ok=True)
    prior = versions(target)
    if prior and prior[0].stem.endswith(digest) and prior[0].read_bytes() == raw:
        return prior[0]
    path = folder / f'{datetime.now():%Y%m%d_%H%M%S_%f}_{digest}.xlsx'
    _publish(path, raw)
    for old in prior[29:]:
        try:
            old.unlink(missing_ok=True)
        except OSError:
            logging.warning('자동 백업 정리 실패: %s', old)
    return path


def inspect_workbook(raw, *, operations=False):
    with ZipFile(BytesIO(raw)) as archive:
        if archive.testzip() is not None:
            raise ValueError('엑셀 파일의 일부가 손상되었습니다.')
    book = load_workbook(BytesIO(raw), read_only=True, data_only=True)
    try:
        if operations and 'DailyUsage' not in book.sheetnames:
            raise ValueError('신인천 업무 백업에 DailyUsage 시트가 없습니다.')
        if not operations and not {'Materials', 'Transactions'} <= set(book.sheetnames):
            raise ValueError('자재 또는 입출고 시트가 없습니다.')
        counts = {}
        for sheet in SHEETS:
            if sheet not in book:
                continue
            rows = book[sheet].iter_rows(values_only=True)
            header = next(rows, ())
            if operations and sheet == 'DailyUsage':
                if not set(header).intersection(('Date', '날짜')) or not set(header).intersection(('Site', '현장')):
                    raise ValueError('일일기록에 날짜 또는 현장 열이 없습니다.')
            if sheet in ('Materials', 'Transactions') and 'MaterialID' not in header:
                raise ValueError(f'{sheet} 시트에 MaterialID가 없습니다.')
            counts[sheet] = sum(1 for row in rows if any(v is not None for v in row))
        return counts
    finally:
        book.close()


def preview(target, path, *, operations=False):
    if path not in versions(target, include_rescue=True):
        raise ValueError('이 재고 파일의 백업 목록에서 선택해 주세요.')
    raw = path.read_bytes()
    if sha256(raw).hexdigest() != _NAME.fullmatch(path.name.removeprefix('before_restore_'))[1]:
        raise ValueError('백업 파일이 변경되었거나 손상되었습니다.')
    return raw, inspect_workbook(raw, operations=operations)


def rescue_copy(target, original):
    folder = directory(target)
    folder.mkdir(parents=True, exist_ok=True)
    rescue = folder / f'before_restore_{datetime.now():%Y%m%d_%H%M%S_%f}_{sha256(original).hexdigest()}.xlsx'
    _publish(rescue, original)
    if rescue.is_symlink() or rescue.read_bytes() != original:
        raise ValueError('복원 직전 사본을 검증하지 못했습니다. 원본을 유지합니다.')
    return rescue


def restore(target, path, selected, original):
    from .workbook_lock import workbook_writer
    with workbook_writer(target):
        return _restore_locked(target, path, selected, original)


def _restore_locked(target, path, selected, original):
    target = Path(target)
    def verify():
        if read_current(target) != original:
            raise ValueError('미리보기 이후 원본이 변경되었습니다. 다시 확인해 주세요.')
        if path not in versions(target, include_rescue=True) or path.read_bytes() != selected:
            raise ValueError('미리보기 이후 백업이 변경되었습니다.')

    verify()
    if preview(target, path)[0] != selected:
        raise ValueError('선택한 백업과 미리보기가 다릅니다.')
    rescue = None
    if original is not None:
        rescue = rescue_copy(target, original)
    _publish(target, selected, verify)
    from site_apps.central.src.services.work_handoff import save_origin
    save_origin(target, sha256(selected).hexdigest())
    return rescue
