"""Save an editor snapshot while holding the inventory and operations writer locks."""
from contextlib import ExitStack
from datetime import datetime
import hashlib
import logging
import os
import tempfile
import time

import pandas as pd

from . import inventory_backup
from .recovery_history import record as record_recovery
from .workbook_lock import workbook_writer
from .workbook_state import inventory_signature, resolve_workbooks, version

logger = logging.getLogger(__name__)


def normalize_material_id(value):
    if pd.isna(value) or not str(value).strip():
        return value
    try:
        number = float(str(value).replace(',', ''))
        return int(number) if number.is_integer() else number
    except (ValueError, TypeError):
        return str(value).strip()


def prepare_frames(app):
    """Normalize independent copies so a failed write never changes the editor."""
    frames = {}
    for sheet, attr in (('Materials', 'materials_df'), ('Transactions', 'transactions_df'),
                        ('MonthlyUsage', 'monthly_usage_df'), ('DailyUsage', 'daily_usage_df'),
                        ('Budget', 'budget_df'), ('Settings', 'settings_df')):
        if not hasattr(app, attr):
            continue
        frame = getattr(app, attr).copy(deep=True)
        if 'MaterialID' in frame:
            frame['MaterialID'] = frame['MaterialID'].map(normalize_material_id)
        if 'Active' in frame:
            frame['Active'] = pd.to_numeric(frame['Active'], errors='coerce').fillna(1).astype(int)
        frames[sheet] = frame
    return frames


def _write_sheets(path, frames):
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        for sheet, frame in frames.items():
            frame.to_excel(writer, sheet_name=sheet, index=False)


def _discard_temp(path):
    if not path:
        return
    try:
        os.remove(path)
    except FileNotFoundError:
        return
    except OSError as error:
        logger.warning('임시 엑셀 파일 정리 실패 (%s)', type(error).__name__)


def save_workbooks(self):
    stage = 'preflight'
    temp_path = None
    power_save = None
    checked_issues = None
    writers = ExitStack()
    try:
        if getattr(self, '_inventory_load_failed', False):
            raise RuntimeError('불러오기에 실패한 자료는 저장할 수 없습니다. 원본을 다시 불러와 주세요.')
        target = os.path.abspath(self.db_path)
        writers.enter_context(workbook_writer(target))
        baseline = self._inventory_version if hasattr(self, '_inventory_version') else (target, version(target))
        inv_path, ops_path, separate_ops = resolve_workbooks(self)
        locked_paths = (inv_path, ops_path)
        if separate_ops:
            writers.enter_context(workbook_writer(ops_path))
        self._operations_db_path = ops_path
        self._separate_operations_db = separate_ops
        if not separate_ops and baseline != (target, version(target)):
            raise RuntimeError('파일이 다른 앱 또는 동기화에서 변경되었습니다. 입력을 보존한 뒤 최신 자료를 다시 불러와 주세요.')
        frames = prepare_frames(self)
        target = os.path.abspath(self.db_path)
        inv_path, ops_path, separate_ops = resolve_workbooks(self)
        if (inv_path, ops_path) != locked_paths:
            raise RuntimeError('저장 도중 파일 경로가 변경되었습니다. 최신 자료를 다시 불러와 주세요.')
        self._operations_db_path = ops_path
        self._separate_operations_db = separate_ops

        if separate_ops:
            power = getattr(getattr(self, 'site_profile', None), 'profile_id', '') == 'sinincheon'
            if power and baseline != (target, version(target)):
                raise RuntimeError('공용 재고가 변경되었습니다. 변경 비교에서 수정본을 보관하고 다시 불러오세요.')
            if power and (not hasattr(self, '_operations_version') or
                          not {'DailyUsage', 'MonthlyUsage', 'Budget', 'Settings'} <= frames.keys()):
                raise RuntimeError('신인천 업무 자료를 모두 불러온 뒤 저장해 주세요.')
            if power:
                from .sinincheon_validation import counts, inspect_rows, summary
                stage = 'validate-rows'
                issues = inspect_rows(frames.get('Materials'), frames.get('Transactions'), frames['DailyUsage'])
                problems = summary(issues, getattr(self, '_sinincheon_issues', {}))
                if problems:
                    raise ValueError('저장할 엑셀 행을 확인하세요.\n' + problems)
                checked_issues = counts(issues)
            # 1) Save profile-scoped operational sheets atomically to Operations_Data.xlsx
            current_ops = (ops_path, version(ops_path))
            ops_baseline = getattr(self, '_operations_version', current_ops)
            if ops_baseline != current_ops:
                raise RuntimeError('업무 파일이 변경되었습니다. ' + ('변경 비교에서 수정본을 보관하고 다시 불러오세요.'
                                   if power else '최신 자료를 다시 불러와 주세요.'))
            os.makedirs(os.path.dirname(ops_path), exist_ok=True)
            ops_frames = {
                sheet: frames[sheet]
                for sheet in ('MonthlyUsage', 'DailyUsage', 'Budget', 'Settings')
                if sheet in frames
            }
            with tempfile.NamedTemporaryFile(prefix='.ops-save-', suffix='.xlsx',
                                             dir=os.path.dirname(ops_path), delete=False) as ops_temp:
                ops_temp_path = ops_temp.name
            try:
                stage = 'serialize-ops'
                _write_sheets(ops_temp_path, ops_frames)
                stage = 'replace-ops'
                ops_saved_version = version(ops_temp_path)
                if power:
                    from .sinincheon_save import OperationsSave
                    power_save = OperationsSave(ops_path, ops_baseline[1])
                    writers.callback(power_save.close)
                    power_save.prepare(ops_temp_path, ops_saved_version)
                else:
                    os.replace(ops_temp_path, ops_path)
                    self._operations_version = (ops_path, ops_saved_version)
                ops_temp_path = None
            finally:
                _discard_temp(ops_temp_path)

            # 2) Only touch shared Material_Inventory.xlsx if Materials/Transactions actually changed,
            #    and always preserve all non-inventory sheets (e.g. central DailyUsage/MonthlyUsage/Budget).
            current_inv_snapshot = inventory_signature(self)
            if current_inv_snapshot == getattr(self, '_shared_inv_snapshot', None) and os.path.exists(target):
                if power_save:
                    power_save.commit(self)
                    self._sinincheon_issues = checked_issues
                self._monthly_view_dirty = True
                return True

            if baseline != (target, version(target)):
                raise RuntimeError('공용 재고 파일이 다른 앱 또는 동기화에서 변경되었습니다. 최신 자료를 다시 불러와 주세요.')

            preserved_sheets = {}
            if os.path.exists(target):
                with pd.ExcelFile(target, engine='openpyxl') as xls:
                    for existing_sheet in xls.sheet_names:
                        if existing_sheet not in ('Materials', 'Transactions'):
                            preserved_sheets[existing_sheet] = pd.read_excel(xls, sheet_name=existing_sheet)
            write_frames = {}
            for sheet in ('Materials', 'Transactions'):
                if sheet in frames:
                    write_frames[sheet] = frames[sheet]
            write_frames.update(preserved_sheets)
        else:
            write_frames = frames

        with tempfile.NamedTemporaryFile(prefix='.material-save-', suffix='.xlsx',
                                         dir=os.path.dirname(target), delete=False) as temp:
            temp_path = temp.name
        stage = 'serialize'
        _write_sheets(temp_path, write_frames)
        stage = 'backup'
        previous = inventory_backup.read_current(target)
        if previous is not None:
            if hashlib.sha256(previous).hexdigest() != baseline[1]:
                raise RuntimeError('저장 준비 중 원본이 변경되었습니다. 최신 자료를 다시 불러와 주세요.')
            try:
                inventory_backup.snapshot(target, previous)
            except OSError as exc:
                raise RuntimeError(f'이전 자료를 백업하지 못했습니다. 백업 폴더 권한과 디스크 용량을 확인하세요.\n{exc}') from exc
        with open(temp_path, 'rb') as stream:
            saved_bytes = stream.read()
        saved_version = hashlib.sha256(saved_bytes).hexdigest()
        stage = 'replace-primary'
        for attempt in range(3):
            try:
                if baseline != (target, version(target)):
                    raise RuntimeError('저장 준비 중 원본이 변경되어 덮어쓰기를 중단했습니다. 최신 자료를 다시 불러와 주세요.')
                if power_save:
                    def replace_inventory():
                        if baseline != (target, version(target)):
                            raise RuntimeError('신인천 저장 중 공용 재고가 변경되었습니다.')
                        os.replace(temp_path, target)
                    power_save.commit(self, replace_inventory, inventory=target,
                                      old=baseline[1], new=saved_version)
                    self._sinincheon_issues = checked_issues
                else:
                    os.replace(temp_path, target)
                temp_path = None
                self._inventory_version = (target, saved_version)
                self._shared_inv_snapshot = inventory_signature(self)
                try:
                    self._last_loaded_db_mtime = os.path.getmtime(target)
                except OSError as error:
                    logger.warning('Inventory saved; mtime refresh failed (%s)', type(error).__name__)
                self._monthly_view_dirty = True
                self._inventory_backup_failed = False
                try:
                    inventory_backup.snapshot(target, saved_bytes)
                except Exception as backup_error:
                    self._inventory_backup_failed = True
                    record_recovery(self, '저장 후 백업 실패', backup_error)
                    logger.warning('Inventory saved; latest snapshot failed', exc_info=True)
                return True
            except PermissionError:
                if power_save:
                    raise
                if attempt < 2:
                    time.sleep(0.5)
                    continue
                stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
                conflict = os.path.splitext(target)[0] + f'_Conflict_{stamp}.xlsx'
                stage = 'preserve-conflict-copy'
                os.replace(temp_path, conflict)
                temp_path = None
                logger.warning('Inventory primary replacement denied; conflict copy preserved')
                writers.close()
                self.show_error_dialog('데이터 저장 지연/충돌',
                    f'원본 파일을 교체하지 못했습니다. 임시 백업: {conflict}\n'
                    '원본 파일을 닫은 뒤 다시 저장해주세요.')
                return False # A conflict copy is not a successful save of the primary workbook.
    except Exception as error:
        record_recovery(self, '자료 저장 실패', error, stage)
        logger.error('Inventory save failed at %s (%s)', stage, type(error).__name__)
        notice = '신인천 저장 미완료' if power_save else '원본 파일은 교체하지 않았습니다.'
        writers.close()
        self.show_error_dialog('데이터 저장 실패',
            f'{notice}\n{error}\n파일 상태를 확인하고 다시 저장해주세요.')
        return False
    finally:
        writers.close()
        _discard_temp(temp_path)
