"""Read-only unified executive dashboard across all registered NDT-Pro profiles."""
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from ..services import executive as model
from ..services import sinincheon_refresh as sync
from .sinincheon_layout import fit_window


def open_dashboard(app):
    current = getattr(app, '_executive_window', None)
    if current is not None and current.winfo_exists():
        current.deiconify()
        current.lift()
        current.refresh()
        return current
    app._executive_window = ExecutiveDashboard(app)
    return app._executive_window


def money(value):
    return '미확인' if value is None else f'{value:,}'


class ExecutiveDashboard(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.paths = ()
        self.view_mode = 'all'  # 'all' (3개 사업장 자동 통합) | 'local' (현재 사업장만)
        self.site_reports = {}  # profile_id -> SiteReport
        self.selected_profile_id = getattr(getattr(app, 'site_profile', None), 'profile_id', None)
        self._row_to_profile = {}

        self.title('NDT-Pro · 통합 경영 현황')
        fit_window(self, 1260, 760)
        self.minsize(820, 560)
        self.configure(background='#EDF2F7')
        self.bind('<Escape>', lambda e: self.destroy())

        header = tk.Frame(self, bg='#143451', padx=16, pady=10)
        header.pack(fill='x')
        tk.Label(header, text='통합 경영 현황 (전 사업장 자동 통합)', font=('Malgun Gothic', 15, 'bold'),
                 foreground='white', bg='#143451').pack(side='left')
        ttk.Button(header, text='새로고침', command=self.refresh).pack(side='right')
        self.stamp = tk.Label(header, bg='#143451', fg='#DAE7F3', font=('Malgun Gothic', 10))
        self.stamp.pack(side='right', padx=12)

        body = ttk.Frame(self, padding=12)
        body.pack(expand=True, fill='both')

        actions = ttk.Frame(body)
        actions.pack(fill='x')
        self.btn_all = ttk.Button(actions, text='전체 사업장 통합', command=self.show_all, style='Primary.TButton')
        self.btn_all.pack(side='left')
        self.btn_local = ttk.Button(actions, text='현재 사업장만', command=self.show_local)
        self.btn_local.pack(side='left', padx=6)
        ttk.Button(actions, text='외부 요약 CSV 추가', command=self.choose).pack(side='left', padx=(6, 0))
        self.btn_clear_csv = ttk.Button(actions, text='외부 CSV 해제', command=self.clear_external)
        self.btn_clear_csv.pack(side='left', padx=6)
        self.export_button = ttk.Button(actions, text='현재 사업장 요약 저장', command=self.export)
        self.export_button.pack(side='right')

        self.scope = ttk.Label(body, font=('Malgun Gothic', 10, 'bold'))
        self.scope.pack(anchor='w', pady=(10, 5))

        cards = tk.Frame(body, bg='#CBD7E3')
        cards.pack(fill='x')
        self.cards = {}
        for i, (key, label) in enumerate([('revenue', '사후매출'), ('cost', '사후원가'), ('profit', '손익'),
                                          ('approved', '기성·청구액'), ('pending', '미청구 후보')]):
            cards.columnconfigure(i, weight=1, uniform='metric')
            box = tk.Frame(cards, bg='white', padx=6, pady=7)
            box.grid(row=0, column=i, sticky='nsew', padx=1, pady=1)
            tk.Label(box, text=label, bg='white', fg='#43546A', font=('Malgun Gothic', 10)).pack()
            value = tk.Label(box, bg='white', font=('Malgun Gothic', 12, 'bold'), width=1)
            value.pack(fill='x')
            self.cards[key] = value

        self.note = ttk.Label(body, justify='left', foreground='#925000', wraplength=1080)
        self.note.pack(side='bottom', fill='x', pady=(6, 0))
        self.note.bind('<Configure>', lambda e: self.note.configure(wraplength=max(500, e.width - 12)))
        ttk.Label(body,
                  text='기성·청구액: 중앙지사(기성 확정 누계) · 신인천(승인 검사비, 부가세·공제료 제외) · 중소업체(청구 등록액)  |  사업장 행을 더블클릭하면 세부 내역으로 이동합니다.',
                  font=('Malgun Gothic', 9)).pack(side='bottom', anchor='w', pady=(6, 0))
        ttk.Label(body,
                  text='사후원가에는 기존 실행예산·손익 대시보드 기준 간접비(17%)가 포함됩니다. 매출·원가가 모두 확인된 사업장 기준으로 손익을 합산합니다.',
                  font=('Malgun Gothic', 9)).pack(side='bottom', anchor='w')

        self.tabs = ttk.Notebook(body)
        self.tabs.pack(fill='both', expand=True, pady=(10, 4))

        sites_page = ttk.Frame(self.tabs)
        self.tabs.add(sites_page, text='사업장별 통합 현황')
        self.sites = self._build_tree(sites_page)
        self.sites.bind('<<TreeviewSelect>>', self._on_site_selected)
        self.sites.bind('<Double-1>', self._on_site_double_click)

        detail_page = ttk.Frame(self.tabs)
        self.tabs.add(detail_page, text='선택 사업장 세부 내역')
        self.detail_banner = ttk.Label(detail_page, font=('Malgun Gothic', 10, 'bold'),
                                       foreground='#18568B', padding=(4, 4))
        self.detail_banner.pack(fill='x')
        detail_table_frame = ttk.Frame(detail_page)
        detail_table_frame.pack(fill='both', expand=True)
        self.detail = self._build_tree(detail_table_frame)

        self.refresh()

    def _build_tree(self, parent):
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        columns = ('사업장 / 세부 구분', '사후매출', '사후원가', '손익', '이익률',
                   '기록 검사비', '기성·청구액', '미청구 후보', '집계 시각')
        tree = ttk.Treeview(parent, columns=columns, show='headings', height=8)
        for key, width in zip(columns, (240, 116, 116, 116, 78, 116, 116, 116, 138)):
            tree.heading(key, text=key)
            tree.column(key, width=width, minwidth=min(width, 90), anchor='w' if key == columns[0] else 'e')
        y = ttk.Scrollbar(parent, command=tree.yview)
        x = ttk.Scrollbar(parent, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
        tree.grid(row=0, column=0, sticky='nsew')
        y.grid(row=0, column=1, sticky='ns')
        x.grid(row=1, column=0, sticky='ew')
        tree.tag_configure('loss', foreground='#972433', background='#FFF1F2')
        tree.tag_configure('current', foreground='#0D47A1', background='#F0F7FF')
        tree.tag_configure('error', foreground='#925000', background='#FFF8E1')
        tree.tag_configure('total', foreground='#103B60', background='#DFEBF7', font=('Malgun Gothic', 10, 'bold'))
        return tree

    def insert(self, table, row, stamp='', *, total=False, current=False, error=False):
        label = f'{row.name} [현재]' if current else row.name
        values = (label, money(row.revenue), money(row.cost), money(row.profit),
                  '—' if row.margin is None else f'{row.margin:.1f}%', money(row.fees),
                  money(row.approved), money(row.pending), stamp)
        if total:
            tags = ('total',)
        elif error:
            tags = ('error',)
        elif (row.profit or 0) < 0:
            tags = ('loss',)
        elif current:
            tags = ('current',)
        else:
            tags = ()
        return table.insert('', 'end', values=values, tags=tags)

    def _update_mode_buttons(self):
        self.btn_all.configure(style='Primary.TButton' if self.view_mode == 'all' else 'TButton')
        self.btn_local.configure(style='Primary.TButton' if self.view_mode == 'local' else 'TButton')
        if self.paths:
            self.btn_clear_csv.state(['!disabled'])
        else:
            self.btn_clear_csv.state(['disabled'])

    def _render_detail(self, profile_id):
        self.detail.delete(*self.detail.get_children())
        report = self.site_reports.get(profile_id)
        if report is None:
            self.detail_banner.configure(text='세부 내역을 표시할 사업장을 선택하세요.')
            return
        note_text = ' · '.join(report.notes) if report.notes else ''
        header_txt = f'선택 사업장: {report.display_name}'
        if note_text:
            header_txt += f'   |   {note_text}'
        self.detail_banner.configure(text=header_txt)
        stamp_str = report.stamp.strftime('%Y-%m-%d %H:%M') if report.stamp else ''
        for row in report.details:
            self.insert(self.detail, row, stamp_str)
        self.insert(self.detail, report.summary, stamp_str, total=True)

    def _on_site_selected(self, _event=None):
        sel = self.sites.selection()
        if not sel:
            return
        pid = self._row_to_profile.get(sel[0])
        if pid:
            self.selected_profile_id = pid
            self._render_detail(pid)

    def _on_site_double_click(self, _event=None):
        self._on_site_selected()
        sel = self.sites.selection()
        if sel and self._row_to_profile.get(sel[0]):
            self.tabs.select(1)

    def current_report(self):
        if sync.enabled(self.app):
            sync.refresh_external(self.app)
            if getattr(self.app, '_refresh_notice', ''):
                raise ValueError(self.app._refresh_notice)
        return model.local_report(self.app)

    def refresh(self):
        self._update_mode_buttons()
        for tree in (self.sites, self.detail):
            tree.delete(*tree.get_children())
        self._row_to_profile.clear()
        self.site_reports.clear()
        for value in self.cards.values():
            value.configure(text='—')
        self.export_button.state(['disabled'])
        self.stamp.configure(text='누계 · 원')

        try:
            if sync.enabled(self.app):
                sync.refresh_external(self.app)
            now = datetime.now().strftime('%Y-%m-%d %H:%M')
            current_pid = self.app.site_profile.profile_id

            if self.view_mode == 'all':
                site_list = model.all_profiles_report(self.app)
            else:
                site_list = [model.profile_report(self.app.site_profile, app=self.app)]

            for rep in site_list:
                self.site_reports[rep.profile_id] = rep

            # Read optional external CSV snapshots (excluding already-loaded profile IDs)
            external_reports = {}
            if self.paths:
                loaded_ids = {r.profile_id.casefold() for r in site_list}
                for key, item in model.read_snapshots(self.paths, '__none__').items():
                    if key in loaded_ids:
                        raise ValueError(f'이미 자동 집계된 사업장과 중복된 CSV입니다 · {key}')
                    external_reports[key] = item

            metric_rows = []
            all_notes = []
            for rep in site_list:
                stamp_txt = '조회 보류' if rep.error else (rep.stamp.strftime('%Y-%m-%d %H:%M') if rep.stamp else now)
                iid = self.insert(self.sites, rep.summary, stamp_txt,
                                  current=rep.is_current, error=bool(rep.error))
                self._row_to_profile[iid] = rep.profile_id
                if not rep.error:
                    metric_rows.append(rep.summary)
                for n in rep.notes:
                    if rep.error or len(site_list) == 1:
                        all_notes.append(n)
                    else:
                        all_notes.append(f'[{rep.display_name}] {n}')

            for row, stamp in external_reports.values():
                self.insert(self.sites, row, stamp.strftime('%Y-%m-%d %H:%M'))
                metric_rows.append(row)

            combined, agg_notes = model.aggregate_summary(metric_rows, '전체 합계' if len(metric_rows) > 1 else '합계')
            self.insert(self.sites, combined, total=True)

            for key, label in self.cards.items():
                value = getattr(combined, key)
                color = '#637286' if value is None else '#972433' if value < 0 else '#18568B'
                if key == 'profit' and value is not None and value > 0:
                    color = '#125744'
                label.configure(text=money(value), fg=color)

            if self.selected_profile_id not in self.site_reports:
                self.selected_profile_id = current_pid if current_pid in self.site_reports else (
                    site_list[0].profile_id if site_list else None
                )
            self._render_detail(self.selected_profile_id)

            mode_label = '전 사업장 자동 통합' if self.view_mode == 'all' else '현재 사업장 단독'
            ext_txt = f' + 외부 CSV {len(external_reports)}개' if external_reports else ''
            self.scope.configure(
                text=f'{mode_label}   ·   등록 사업장 {len(site_list)}곳{ext_txt}   ·   전체 기간 누계 (원)'
            )
            self.stamp.configure(text=f'{now} 갱신')

            if sync.enabled(self.app) and sync.has_edits(self.app):
                all_notes.insert(0, '현재 창 저장 전 변경 내용 포함')
            all_notes.extend(agg_notes)
            if external_reports:
                all_notes.append('외부 CSV 요약은 각 파일의 집계 시각 기준')
            self.note.configure(text='   |   '.join(all_notes[:5]))
            self.export_button.state(['!disabled'])
        except Exception as exc:
            self.scope.configure(text='집계 보류 · 원본과 사업장 요약을 확인하세요.')
            self.note.configure(text=str(exc))

    def show_all(self):
        self.view_mode = 'all'
        self.refresh()

    def show_local(self):
        self.view_mode = 'local'
        self.refresh()

    def choose(self):
        paths = filedialog.askopenfilenames(parent=self, title='추가 사업장 경영 요약 선택',
                                            filetypes=[('경영 요약 CSV', '*.csv')])
        if paths:
            self.paths = paths
            self.refresh()

    def clear_external(self):
        self.paths = ()
        self.refresh()

    def export(self):
        profile_id = self.app.site_profile.profile_id
        path = filedialog.asksaveasfilename(parent=self, title='현재 사업장만 저장', defaultextension='.csv',
                                            initialfile=f'{profile_id}_경영요약.csv', filetypes=[('CSV', '*.csv')])
        if path:
            try:
                local, _, notes = self.current_report()
                if any('실행예산 실적 미리보기' in note for note in notes):
                    raise ValueError('실행예산 실적을 먼저 저장하세요.')
                if sync.enabled(self.app) and sync.has_edits(self.app):
                    raise ValueError('변경 내용을 먼저 저장하세요.')
                model.write_snapshot(path, profile_id, local)
                messagebox.showinfo('경영 요약 저장', f'현재 사업장 1곳의 요약을 저장했습니다.\n{path}', parent=self)
            except Exception as exc:
                messagebox.showerror('경영 요약 저장 실패', str(exc), parent=self)
