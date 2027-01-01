"""Local work log and budget drafts under the daily recovery process lock."""
from datetime import date, datetime
import json
from tkinter import messagebox

from site_apps.central.src.inspection_batch import json_copy
from site_apps.central.src.views.daily_recovery import write_draft


def _replace(field, value):
    field.delete(0, 'end')
    field.insert(0, value)


def restore_log(tab, data, metadata):
    _replace(tab.weather_entry, data['weather'])
    tab.remarks_text.delete('1.0', 'end')
    tab.remarks_text.insert('1.0', data['remarks'])
    for group, entries in (('qty', tab.qty_entries), ('equipment', tab.equip_entries)):
        for key, fields in entries.items():
            for name, field in fields.items():
                _replace(field, data[group][key][name])
    for key, field in tab.personnel_entries.items():
        _replace(field, data['people'][key])
    tab._ensure_ndt_capacity(len(data['ndt']))
    for i, row in enumerate(tab.ndt_grid_entries):
        values = data['ndt'][i] if i < len(data['ndt']) else {}
        row.begin_batch()
        try:
            for key, cell in row.items():
                if hasattr(cell, 'set'):
                    cell.set(values.get(key, ''))
            section = row['구간정보']
            section._rt_retake_meta = metadata[i] if i < len(metadata) else {}
            section.apply_layout()
        finally:
            row.end_batch()
    tab._refresh_hot_summary()
    tab._refresh_ndt_visible_columns()


def restore_budget(app, data):
    for name in app._budget_baseline['details']:
        getattr(app, name).set_data(data['details'][name])
    # Detail widgets can recalculate totals. Restore manual entries last.
    for key in app._budget_baseline['fields']:
        _replace(app.budget_widgets[key], data['fields'][key])
    app._update_budget_kpis(flush=False)


class FormDraft:
    def __init__(self, app, tab=None):
        self.app = app
        self.tab = tab
        self.title = '작업/감독일보' if tab is not None else '실행예산서'
        self.label = tab.draft_status if tab is not None else app.budget_draft_status
        self.path = app.daily_recovery.path.with_name('work-log.json' if tab is not None else 'budget.json')
        self.last = None
        self.ready = False

    def capture(self):
        tab = self.tab
        if tab is not None:
            data = tab._capture_log_input()
            baseline = tab._log_baseline
            if data == baseline:
                return None
            return json_copy(dict(day=tab._loaded_log_date, editor=data, baseline=baseline,
                                  metadata=[row['구간정보']._rt_retake_meta for row in tab.ndt_grid_entries]))
        app = self.app
        site = app._budget_loaded_site
        if not site or site == '전체':
            return None
        data = app._capture_budget_input()
        if data == app._budget_baseline:
            return None
        _, start, end = app._budget_query
        return json_copy(dict(site=site, start=start.isoformat(), end=end.isoformat(),
                              editor=data, baseline=app._budget_baseline))

    def flush(self):
        if not self.ready:
            return False
        if self.tab is None and getattr(self.app, '_budget_filling', False):
            return True
        try:
            data = self.capture()
            if data == self.last:
                return True
            if data is None:
                self.path.unlink(missing_ok=True)
                self.label.configure(text='')
            else:
                now = datetime.now()
                write_draft(self.path, dict(version=1, saved=f'{now:%Y-%m-%d %H:%M:%S}', draft=data))
                self.label.configure(text=f'{now:%H:%M:%S} 임시저장', foreground='#125744')
            self.last = data
            return True
        except Exception as exc:
            print(f'{self.title} 임시저장 실패: {exc}')
            self.label.configure(text='임시저장 실패', foreground='#972433')
            return False

    def open_context(self, data):
        app, tab = self.app, self.tab
        if tab is not None:
            day = date.fromisoformat(data['day'])
            if tab._loaded_log_date != day.isoformat():
                tab.date_entry.set_date(day)
                tab.on_date_change()
            if tab._loaded_log_date != data['day'] or not hasattr(tab, '_saved_log_fields'):
                raise ValueError('해당 날짜의 일보를 불러오지 못했습니다.')
            return tab._log_baseline
        site = data['site']
        start, end = date.fromisoformat(data['start']), date.fromisoformat(data['end'])
        if not site or site == '전체' or start > end or site not in tuple(app.cb_budget_view_site['values']):
            raise ValueError('현장 목록과 조회 기간을 확인해 주세요.')
        app.notebook.select(app.tab_budget)
        app.cb_budget_view_site.set(site)
        app.budget_view_start.set_date(start)
        app.budget_view_end.set_date(end)
        app.refresh_budget_context(force=True)
        if app._budget_query != (site, start, end) or app._budget_loaded_site != site:
            raise ValueError('해당 현장의 예산서를 불러오지 못했습니다.')
        return app._budget_baseline

    def recover(self):
        if not self.path.exists():
            return
        record = json.loads(self.path.read_text(encoding='utf-8'))
        data = record['draft']
        if record['version'] != 1 or data['editor'].keys() != data['baseline'].keys():
            raise ValueError('임시본 형식이 올바르지 않습니다.')
        target = data['day'] if self.tab is not None else f"{data['site']} · {data['start']} ~ {data['end']}"
        if not messagebox.askyesno(self.title + ' 복구',
                f"{target}\n{record['saved']} 임시저장\n\n작성 내용을 복구할까요?"
                "\n‘아니요’를 선택하면 이 임시본을 삭제합니다.", parent=self.app.root, default='yes'):
            self.path.unlink()
            return
        if self.capture() is not None:
            raise ValueError('이미 입력한 내용이 있어 덮어쓰지 않았습니다.')
        baseline = self.open_context(data)
        if json_copy(baseline) != data['baseline'] and not messagebox.askyesno(
                self.title + ' 원본 변경', '기준 자료가 달라졌습니다. 임시본으로 화면 전체를 교체할까요?'
                '\n‘아니요’를 선택하면 현재 자료와 임시본을 모두 유지합니다.',
                parent=self.app.root, default='no'):
            raise ValueError('기준 자료가 변경되어 복구를 취소했습니다.')
        if self.tab is not None:
            restore_log(self.tab, data['editor'], data['metadata'])
        else:
            restore_budget(self.app, data['editor'])
        self.last = data
        self.label.configure(text='임시본 복구 · 미저장', foreground='#125744')


def attach_draft(app, tab=None):
    if not getattr(getattr(app, 'daily_recovery', None), 'ready', False):
        return
    owner = tab if tab is not None else app
    if hasattr(owner, 'form_draft'):
        return
    draft = owner.form_draft = FormDraft(app, tab)
    app.daily_recovery.forms.append(draft)
    try:
        draft.recover()
        draft.ready = True
    except Exception as exc:
        draft.label.configure(text='임시본 확인 필요', foreground='#972433')
        messagebox.showwarning(draft.title + ' 복구 실패',
            f'임시본을 유지하고 자동 임시저장을 중지했습니다.\n{draft.path}\n{exc}', parent=app.root)
