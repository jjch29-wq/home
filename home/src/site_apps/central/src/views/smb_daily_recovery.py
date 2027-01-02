"""Local checkpoints of the SMB and Sinincheon daily editors."""
from datetime import datetime
import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile
from tkinter import messagebox

from site_apps.central.src.inspection_batch import json_copy
from site_apps.central.src.runtime_profile import is_development


def supports_daily_draft(app):
    profile = getattr(app, 'site_profile', None)
    return (getattr(profile, 'site_type', '') == 'smb_general'
            or getattr(profile, 'profile_id', '') == 'sinincheon')


def recovery_path(app):
    profile = 'development' if is_development() else 'production'
    root = Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData' / 'Local')
    group = 'Power' if app.site_profile.profile_id == 'sinincheon' else 'SMB'
    return root / 'NDT-Pro' / group / profile / app.site_profile.profile_id / 'daily-draft.json'


def write_draft(path, data):
    temp = None
    try:
        with NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent, delete=False) as out:
            temp = Path(out.name)
            json.dump(data, out, ensure_ascii=False, allow_nan=False)
            out.flush()
            os.fsync(out.fileno())
        temp.replace(path)
    finally:
        if temp is not None:
            temp.unlink(missing_ok=True)


class DailyRecovery:
    def __init__(self, app, path):
        self.app = app
        self.path = path
        self.timer = self.lock = None

        self.ready = False
        self.last = self.baseline = None
        self.detached_edit = False

    def capture(self):
        batch = self.app.inspection_batch
        data = batch.snapshot()
        data['inspection_batch'] = batch.serialize()
        data['editing'] = batch.editing
        data['client'] = self.app.cb_daily_client.get()
        data['from_record'] = self.detached_edit or getattr(self.app, '_daily_edit_source', None) is not None
        return json_copy(data)

    def status(self, text, error=False):
        self.app.daily_draft_status.configure(text=text, foreground='#972433' if error else '#125744')

    def start(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        # A second window must not replace the first window's draft.
        if os.name == 'nt':
            import msvcrt
            self.lock = self.path.with_suffix('.lock').open('a+b')
            msvcrt.locking(self.lock.fileno(), msvcrt.LK_NBLCK, 1)
        self.baseline = self.last = self.capture()
        if self.path.exists():
            record = json.loads(self.path.read_text(encoding='utf-8'))
            data = record['editor']
            if (record['version'] != 1 or record.get('profile') != self.app.site_profile.profile_id or not isinstance(data, dict)
                    or not self.baseline.keys() <= data.keys()
                    or data['ndt_vars'].keys() != self.baseline['ndt_vars'].keys()
                    or data['ndt_costs'].keys() != self.baseline['ndt_costs'].keys()):
                raise ValueError('지원하지 않는 일일기록 임시저장 형식입니다.')
            index = data['editing']
            plans = data['inspection_batch']
            if not isinstance(plans, list) or (index is not None and
                    (type(index) is not int or not 0 <= index < len(plans))):
                raise ValueError('작업 목록의 수정 위치를 확인할 수 없습니다.')
            if any(not isinstance(p, dict) or not isinstance(p.get('common_data'), dict)
                   or not p.get('records_to_save') for p in plans):
                raise ValueError('등록 대기 목록 오류')
            note = ('\n기존 기록 수정본입니다. 원본 연결 없이 복구되므로 저장하면 새 기록이 됩니다.'
                    if data['from_record'] else '')
            if messagebox.askyesno('일일기록 복구',
                    f"{record['saved']} 임시저장\n{data['date']} · {data['site'] or '현장 미입력'}"
                    f" · 목록 {len(plans)}건{note}\n\n이미 저장한 작업인지 확인하세요. 입력 화면에 복구할까요?"
                    "\n‘아니요’를 선택하면 이 임시본을 삭제합니다.",
                    parent=self.app.root, default='yes'):
                self.app.notebook.select(self.app.tab_daily_usage)
                self.app.cb_daily_client.set(data['client'])
                try:
                    self.app.inspection_batch.restore_editor(data, index)
                except Exception:
                    self.app.cb_daily_client.set(self.baseline['client'])
                    self.app.inspection_batch.restore_editor(self.baseline, None)
                    raise
                self.app._daily_recent_date_filter = self.app.ent_daily_date.get_date()
                self.app.update_recent_entries_view()
                self.detached_edit = data['from_record']
                self.last = self.capture()
                self.status('수정본 복구 · 신규 저장 주의' if self.detached_edit else '임시본 복구 · 미저장')
            else:
                self.path.unlink()
        if self.last == self.baseline:
            self.status('자동 임시저장 대기')
        self.ready = True
        self.timer = self.app.root.after(5000, self.tick)

    def tick(self):
        if self.ready:
            self.flush()
            self.timer = self.app.root.after(5000, self.tick)

    def flush(self):
        if not self.ready:
            return False
        try:
            data = self.capture()
            if data == self.last:
                return True
            if data == self.baseline:
                self.path.unlink(missing_ok=True)
                self.status('')
            else:
                now = datetime.now()
                write_draft(self.path, dict(version=1, profile=self.app.site_profile.profile_id, saved=f'{now:%Y-%m-%d %H:%M:%S}', editor=data))
                self.status(f'{now:%H:%M:%S} 임시저장' + (' · 신규 저장 주의' if self.detached_edit else ''))
            self.last = data
            return True
        except Exception as exc:
            print(f'Daily draft failed: {exc}')
            self.status('임시저장 실패 · 세션 저장 권장', True)
            return False

    def reset(self):
        """Forget a committed job, retaining the current defaults as the clean state."""
        if not self.ready:
            return
        try:
            self.path.unlink(missing_ok=True)
            self.detached_edit = False
            self.baseline = self.last = self.capture()
            self.status('')
        except Exception as exc:
            print(f'Daily draft reset failed: {exc}')
            self.status('임시본 정리 실패', True)

    def stop(self):
        self.ready = False
        if self.timer is not None:
            self.app.root.after_cancel(self.timer)
            self.timer = None
        if self.lock is not None:
            self.lock.close()
            self.lock = None


def start_recovery(app):
    if not supports_daily_draft(app):
        return
    if getattr(app, 'daily_recovery', None) is not None:
        return
    recovery = app.daily_recovery = DailyRecovery(app, recovery_path(app))
    try:
        recovery.start()
    except Exception as exc:
        recovery.stop()
        recovery.status('자동 임시저장 사용 불가', True)
        messagebox.showwarning('일일기록 임시저장',
            f'자동 임시저장을 시작하지 못했습니다. 도구에서 세션 저장을 이용하세요.\n'
            f'{recovery.path}\n{exc}', parent=app.root)
