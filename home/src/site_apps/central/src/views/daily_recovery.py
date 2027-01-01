"""Local checkpoints of the Central daily editor. Never commit business records."""
from datetime import datetime
import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile
from tkinter import messagebox

from site_apps.central.src.inspection_batch import json_copy
from site_apps.central.src.runtime_profile import is_development, is_personal_build


def recovery_path():
    profile = 'personal' if is_personal_build() else 'development' if is_development() else 'production'
    root = Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData' / 'Local')
    return root / 'PMI' / 'Central' / profile / 'daily-draft.json'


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
        self.forms = []
        self.ready = False
        self.last = self.baseline = None

    def capture(self):
        batch = self.app.inspection_batch
        data = batch.snapshot(include_batch=True)
        data['editing'] = batch.editing
        data['client'] = self.app.cb_daily_client.get()
        data['from_record'] = getattr(self.app, '_daily_edit_source', None) is not None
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
            if (record['version'] != 1 or not isinstance(data, dict)
                    or not self.baseline.keys() <= data.keys()
                    or data['ndt_vars'].keys() != self.baseline['ndt_vars'].keys()
                    or data['ndt_costs'].keys() != self.baseline['ndt_costs'].keys()):
                raise ValueError('지원하지 않는 일일기록 임시저장 형식입니다.')
            index = data['editing']
            plans = data['inspection_batch']
            if not isinstance(plans, list) or (index is not None and
                    (type(index) is not int or not 0 <= index < len(plans))):
                raise ValueError('작업 목록의 수정 위치를 확인할 수 없습니다.')
            note = ('\n기존 기록 수정본입니다. 저장할 때 원본을 다시 확인하세요.'
                    if data['from_record'] else '')
            if messagebox.askyesno('일일기록 복구',
                    f"{record['saved']} 임시저장\n{data['date']} · {data['site'] or '현장 미입력'}"
                    f" · 목록 {len(plans)}건{note}\n\n작성 내용을 복구할까요?"
                    "\n‘아니요’를 선택하면 이 임시본을 삭제합니다.",
                    parent=self.app.root, default='yes'):
                self.app.notebook.select(self.app.tab_daily_usage)
                self.app.cb_daily_client.set(data['client'])
                self.app.inspection_batch.restore_editor(data, index)
                self.app._daily_recent_date_filter = self.app.ent_daily_date.get_date()
                self.app.update_recent_entries_view()
                self.last = self.capture()
                self.status('임시본 복구 · 미저장')
            else:
                self.path.unlink()
        self.ready = True
        self.timer = self.app.root.after(5000, self.tick)

    def tick(self):
        if self.ready:
            self.flush_all()
            self.timer = self.app.root.after(5000, self.tick)

    def flush_all(self):
        results = [self.flush()]
        results.extend(form.flush() for form in self.forms)
        return all(results)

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
                write_draft(self.path, dict(version=1, saved=f'{now:%Y-%m-%d %H:%M:%S}', editor=data))
                self.status(f'{now:%H:%M:%S} 임시저장')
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
    if getattr(app, 'daily_recovery', None) is not None:
        return
    recovery = app.daily_recovery = DailyRecovery(app, recovery_path())
    try:
        recovery.start()
        from site_apps.central.src.views.form_recovery import attach_draft
        attach_draft(app)
        tab = getattr(app, 'tab_daily_work_log', None)
        if tab is not None and hasattr(tab, '_saved_log_fields'):
            attach_draft(app, tab)
    except Exception as exc:
        recovery.stop()
        recovery.status('자동 임시저장 사용 불가', True)
        messagebox.showwarning('일일기록 임시저장',
            f'자동 임시저장을 시작하지 못했습니다. 도구에서 세션 저장을 이용하세요.\n'
            f'{recovery.path}\n{exc}', parent=app.root)
