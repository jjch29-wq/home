from site_apps.central.src.utils.helpers import NAN_PATTERN, DOT_ZERO_PATTERN, MARKER_PATTERN
from site_apps.central.src.views.components import *
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import math
import re
import datetime
import json
from tkcalendar import DateEntry
import traceback


def _numeric_value(value):
    if pd.isna(value) or str(value).strip().lower() in ('', 'nan', 'none'):
        return 0.0
    cleaned = re.sub(r'[^0-9.\-]', '', str(value))
    try:
        return float(cleaned) if cleaned else 0.0
    except ValueError:
        return 0.0


def _add_base_unit_amount(frame):
    """Store quantity × base unit price separately from travel-inclusive fees."""
    qty_col = '검사량' if '검사량' in frame.columns else 'Usage'
    if qty_col in frame.columns and '단가' in frame.columns:
        frame['_기본단가금액'] = frame.apply(
            lambda row: _numeric_value(row.get(qty_col)) * _numeric_value(row.get('단가')),
            axis=1,
        )
    else:
        frame['_기본단가금액'] = 0.0


def _smb_supply(row):
    from site_apps.central.src.services.smb_statement_exporter import statement_amount, _to_float
    values = [_to_float(row.get(k)) for k in ("검사량", "단가", "출장비", "일식", "검사비")]
    supply = statement_amount(*values)
    if not math.isfinite(supply) or (supply <= 0 and not str(row.get("검사방법", "")).strip() and values[0] <= 0):
        return 0
    return round(supply)


def _fee_cells(smb, fee, trip, lump, supply, *, summary=False):
    if smb:
        return (f"{lump:,.0f}" if lump else "", f"{supply:,.0f}")
    return tuple(f"{value:,.0f}" if (abs(value) > 0.001 if summary else value > 0) else ""
                 for value in (fee, trip))


def setup_monthly_usage_tab_impl(self):
    """Setup the monthly usage aggregation tab (auto-aggregated from daily usage)"""
    smb_monthly = getattr(getattr(self, 'site_profile', None), 'site_type', '') == 'smb_general'
    group_label = '시공사명' if smb_monthly else '현장'
    # Display frame for aggregated monthly data
    display_frame = ttk.LabelFrame(self.tab_monthly_usage, text=f"📊 월별 사용량 집계 ({group_label}별 데이터 자동 집계)")
    display_frame.pack(expand=True, fill='both', padx=10, pady=10)
    
    # Filter controls
    filter_frame = ttk.Frame(display_frame)
    filter_frame.pack(fill='x', padx=5, pady=5)
    
    ttk.Label(filter_frame, text="🗓️ 연도:").pack(side='left', padx=(5, 2))
    current_year = datetime.datetime.now().year
    year_values = ['전체'] + [str(y) for y in range(max(2024, current_year-1), current_year + 3)]
    self.cb_filter_year = ttk.Combobox(filter_frame, values=year_values, width=9)
    self.cb_filter_year.pack(side='left', padx=(0, 5))
    self.cb_filter_year.set('전체')
    
    ttk.Label(filter_frame, text="📅 월:").pack(side='left', padx=(5, 2))
    current_month = datetime.datetime.now().month
    self.cb_filter_month = ttk.Combobox(filter_frame, values=['전체'] + [str(m) for m in range(1, 13)], width=7)
    self.cb_filter_month.pack(side='left', padx=(0, 5))
    self.cb_filter_month.set('전체')
    
    ttk.Label(filter_frame, text=f"🏢 {group_label}:").pack(side='left', padx=(5, 2))
    self.cb_filter_site_monthly = ttk.Combobox(filter_frame, width=14)
    self.cb_filter_site_monthly.pack(side='left', padx=(0, 5))
    self.cb_filter_site_monthly.set('전체')
    
    btn_site_mgr_monthly = tk.Button(filter_frame, text="⚙", font=('Arial', 7), bd=0, bg=self.theme_bg, fg='gray',
                                   command=lambda: self.open_list_management_dialog(
                                       'companies' if smb_monthly else 'sites', target_cb=self.cb_filter_site_monthly))
    btn_site_mgr_monthly.place(in_=self.cb_filter_site_monthly, relx=1.0, x=-18, rely=0.5, anchor='e', width=16, height=16)
    
    # [NEW] 특정 검사방법 필터 (전체, RT, PAUT, MT, PT)
    ttk.Label(filter_frame, text="🔬 검사방법:").pack(side='left', padx=(5, 2))
    self.cb_filter_method_monthly = ttk.Combobox(filter_frame, values=['전체', 'RT', 'PAUT', 'MT', 'PT'], width=9)
    self.cb_filter_method_monthly.pack(side='left', padx=(0, 5))
    self.cb_filter_method_monthly.set('전체')

    ttk.Label(filter_frame, text="📦 자재명:").pack(side='left', padx=(5, 2))
    self.cb_filter_material_monthly = ttk.Combobox(filter_frame, width=25)
    self.cb_filter_material_monthly.pack(side='left', padx=(0, 5))
    self.cb_filter_material_monthly.set('전체')
    
    # [UX IMPROVEMENT] 드롭다운(연도, 월, 현장, 검사방법, 자재명) 항목 클릭/선택 시 즉시 자동 조회 적용
    for cb in (self.cb_filter_year, self.cb_filter_month, self.cb_filter_site_monthly, self.cb_filter_method_monthly, self.cb_filter_material_monthly):
        cb.bind("<<ComboboxSelected>>", lambda e: self.update_monthly_usage_view())
        cb.bind("<Return>", lambda e: self.update_monthly_usage_view())

    btn_filter = ttk.Button(filter_frame, text="🔍 조회", command=lambda: self.update_monthly_usage_view(force=True), style="Primary.TButton")
    btn_filter.pack(side='left', padx=6)
    
    output_bar = filter_frame
    if smb_monthly:
        output_bar = ttk.Frame(display_frame)
        output_bar.pack(fill="x", padx=10, pady=(0, 5))
    btn_export = ttk.Button(output_bar, text="📊 엑셀 내보내기", command=self.export_monthly_usage_history, style="Action.TButton")
    btn_export.pack(side='left', padx=4)

    def _export_client_statement():
        from site_apps.central.src.services.smb_statement_exporter import export_smb_statement_excel
        year_val = self.cb_filter_year.get().strip()
        month_val = self.cb_filter_month.get().strip()
        site_val = self.cb_filter_site_monthly.get().strip()
        period_tag = f"{year_val if year_val != '전체' else '전체'}_{month_val if month_val != '전체' else '전체'}"
        site_tag = f"_{site_val}" if site_val and site_val != '전체' else ""
        default_name = f"거래명세서_{period_tag}{site_tag}.xlsx"
        fp = filedialog.asksaveasfilename(
            title="업체별 거래명세서 저장",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel 파일", "*.xlsx")],
        )
        if not fp:
            return
        try:
            profile = getattr(self, "site_profile", None)
            profile_name = profile.display_name if profile else "중앙지사"
            summary = export_smb_statement_excel(
                getattr(self, "daily_usage_df", None),
                fp,
                year=year_val,
                month=month_val,
                site=None if smb_monthly else site_val,
                company=site_val if smb_monthly else None,
                protect_existing=smb_monthly,
                profile_name=profile_name,
            )
            messagebox.showinfo(
                "거래명세서 저장 완료",
                f"총 {len(summary['rows'])}건 출력 완료\n"
                f"공급가액: {summary['supply_total']:,}원\n"
                f"부가세(10%): {summary['vat_total']:,}원\n"
                f"총 청구금액: {summary['grand_total']:,}원",
            )
        except Exception as err:
            messagebox.showerror("저장 오류", f"거래명세서 생성 중 오류가 발생했습니다.\n{err}")

    btn_statement = ttk.Button(output_bar, text="📄 거래명세서 출력", command=_export_client_statement, style="Success.TButton")
    btn_statement.pack(side='left', padx=4)

    btn_popout = ttk.Button(output_bar, text="🗗 팝업창 분리", command=self.open_detached_monthly_usage_view, style="Info.TButton")
    btn_popout.pack(side='left', padx=4)

    if smb_monthly:
        from site_apps.central.src.views.smb_monthly_review import open_review
        review_bar = output_bar
        from site_apps.central.src.views.smb_dashboard import open_dashboard
        ttk.Button(review_bar, text="업무 대시보드", style="Primary.TButton",
                   command=lambda: open_dashboard(self)).pack(side="left", padx=(0, 6))
        ttk.Button(review_bar, text="월 마감 점검", style="Primary.TButton",
                   command=lambda: open_review(self)).pack(side="left")
        from site_apps.central.src.views.smb_profit import open_profit
        ttk.Button(review_bar, text="업체별 손익 분석", style="Primary.TButton",
                   command=lambda: open_profit(self)).pack(side="left", padx=6)
        ttk.Label(review_bar, text="명세서·분석 기준  연도 / 월 / 시공사명").pack(
            side="left", padx=10)
    
    # Use a PanedWindow to allow resizing between main tree and summaries
    self.monthly_paned = ttk.PanedWindow(display_frame, orient="vertical")
    self.monthly_paned.pack(expand=True, fill='both', padx=5, pady=5)
    
    # 1. Top pane: Main Monthly Usage Tree
    tree_frame = ttk.Frame(self.monthly_paned)
    self.monthly_paned.add(tree_frame, weight=3) # Give main tree more weight
    
    # Scrollbars
    vsb = ttk.Scrollbar(tree_frame, orient="vertical")
    hsb = ttk.Scrollbar(tree_frame, orient="horizontal")
    
    # Treeview with columns: streamlined, intuitive order: method, material, quantity, unit price, amount, workers, OTs, consumables
    columns = ('연도', '월', '현장', '검사방법', '품목명', '수량', '단가', '검사금액', '출장비', '합계금액',
               '작업자', 'OT시간', 'OT금액',
               'OT1', 'OT2', 'OT3', 'OT4', 'OT5', 'OT6', 'OT7', 'OT8', 'OT9', 'OT10', 
               '센터미스', '농도', '마킹미스', '필름마크', '취급부주의', '고객불만', '기타', 'RTK총계', 
               '형광자분', '흑색자분', '백색페인트', '침투제', '세척제', '현상제', '형광침투제', '비고', '(Full작업자)')
    if smb_monthly:
        columns = columns[:9] + ('일식',) + columns[9:]
    self.monthly_usage_tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                           yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    
    # Hide the (Full작업자) and OT1~OT10 by default from initial display
    self.monthly_usage_tree['displaycolumns'] = [c for c in columns if c not in ('(Full작업자)', 'OT1', 'OT2', 'OT3', 'OT4', 'OT5', 'OT6', 'OT7', 'OT8', 'OT9', 'OT10')]
    
    vsb.config(command=self.monthly_usage_tree.yview)
    hsb.config(command=self.monthly_usage_tree.xview)
    
    # Column configuration with intuitive widths
    col_widths = {
        '연도': 65, '월': 50, '현장': 100, '검사방법': 75, '품목명': 160,
        '수량': 70, '단가': 85, '검사금액': 95, '출장비': 95, '합계금액': 100,
        '작업자': 110,
        'OT시간': 75, 'OT금액': 90,
        'OT1': 80, 'OT2': 80, 'OT3': 80, 'OT4': 80, 'OT5': 80,
        'OT6': 80, 'OT7': 80, 'OT8': 80, 'OT9': 80, 'OT10': 80,
        '센터미스': 65, '농도': 65, '마킹미스': 65,
        '필름마크': 65, '취급부주의': 65, '고객불만': 65, '기타': 65, 'RTK총계': 75,
        '형광자분': 75, '흑색자분': 75, '백색페인트': 75, '침투제': 75, '세척제': 75,
        '현상제': 75, '형광침투제': 75, '비고': 180
    }
    
    for col in columns:
        heading = ("자재명" if col == "품목명" else
                   "검사금액" if col == "금액" else
                   group_label if col == '현장' else col)
        self.monthly_usage_tree.heading(col, text=heading, command=lambda c=col: self.treeview_sort_column(self.monthly_usage_tree, c, False))
        width = col_widths.get(col, 80)
        self.monthly_usage_tree.column(col, width=width, minwidth=20, stretch=False, anchor='center')
    
    # [NEW] Enable column reordering via drag & drop and context menu
    def _show_monthly_usage_context_menu(event):
        region = self.monthly_usage_tree.identify_region(event.x, event.y)
        if region == "heading":
            self._show_heading_context_menu(event, self.monthly_usage_tree)
            return
        item = self.monthly_usage_tree.identify_row(event.y)
        if item:
            self.monthly_usage_tree.selection_set(item)
            menu = tk.Menu(self.root, tearoff=0)
            menu.add_command(label="👤 작업자 상세 내역 보기", command=lambda: self.show_worker_popup(event, self.monthly_usage_tree, is_menu=True))
            menu.add_separator()
            menu.add_command(label="🔍 조회 (새로고침)", command=lambda: self.update_monthly_usage_view(force=True))
            menu.add_command(label="📊 엑셀 내보내기", command=self.export_monthly_usage_history)
            menu.add_command(label="🔍 팝업창으로 열기", command=self.open_detached_monthly_usage_view)
            menu.add_separator()
            menu.add_command(label="⚙️ 컬럼 관리(숨기기/보이기)...", command=self.show_column_visibility_dialog)
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

    self.enable_tree_column_drag(self.monthly_usage_tree, context_menu_handler=_show_monthly_usage_context_menu)
    
    
    # Grid layout
    self.monthly_usage_tree.grid(row=0, column=0, sticky='nsew')
    vsb.grid(row=0, column=1, sticky='ns')
    hsb.grid(row=1, column=0, sticky='ew')
    
    tree_frame.grid_rowconfigure(0, weight=1)
    tree_frame.grid_columnconfigure(0, weight=1)
    
    # [NEW] Auto-save column widths when user resizes columns
    self.monthly_usage_tree.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())
    
    # [NEW] Bind selection to update site/worker summaries
    self.monthly_usage_tree.bind('<<TreeviewSelect>>', self.on_monthly_usage_select)

    # 2. Middle pane: Site Summary
    site_frame = ttk.LabelFrame(self.monthly_paned, text=f"🏢 {group_label}별 누계")
    self.monthly_paned.add(site_frame, weight=1)
    
    self.monthly_usage_tree.bind("<Button-1>", lambda e: self.show_worker_popup(e, self.monthly_usage_tree), add="+")
    
    site_cols = ('현장', '검사방법', '품목명', '수량', '단가', '검사금액', '출장비', '합계금액', '형광자분', '흑색자분', '백색페인트',
                 '침투제', '세척제', '현상제', '형광침투제', '센터미스', '농도', '마킹미스', '필름마크', '취급부주의', '고객불만', '기타', 'RTK총계')
    if smb_monthly:
        site_cols = site_cols[:7] + ('일식',) + site_cols[7:]
    self.site_summary_tree = ttk.Treeview(site_frame, columns=site_cols, show='headings')
    for col in site_cols:
        heading = ("자재명" if col == "품목명" else
                   "검사금액" if col == "금액" else
                   group_label if col == '현장' else col)
        self.site_summary_tree.heading(col, text=heading)
        # Adjust widths based on content
        if col in ['현장', '품목명']: width = 120
        elif col in ['검사방법']: width = 75
        elif col in ['단가', '검사금액', '출장비', '합계금액']: width = 95
        elif col in ['수량']: width = 70
        else: width = 75
        self.site_summary_tree.column(col, width=width, anchor='center', stretch=False)
    
    # [NEW] Auto-save site summary column widths
    self.site_summary_tree.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())
    self.enable_tree_column_drag(self.site_summary_tree, context_menu_handler=lambda e: self._show_generic_tree_heading_context_menu(e, self.site_summary_tree))
    
    site_vsb = ttk.Scrollbar(site_frame, orient="vertical", command=self.site_summary_tree.yview)
    self.site_summary_tree.configure(yscrollcommand=site_vsb.set)
    
    self.site_summary_tree.pack(side='left', expand=True, fill='both')
    site_vsb.pack(side='right', fill='y')
    
    # 3. Bottom pane: Worker Summary
    worker_frame = ttk.LabelFrame(self.monthly_paned, text="👷 작업자별 누계")
    self.monthly_paned.add(worker_frame, weight=1)
    
    worker_cols = ('작업자', '총공수', '연장(시간)', '야간(시간)', '휴일(시간)', '총OT(시간)', '연장(금액)', '야간(금액)', '휴일(금액)', '총OT(금액)')
    self.worker_summary_tree = ttk.Treeview(worker_frame, columns=worker_cols, show='headings')
    
    # Set column widths for worker summary
    worker_widths = {
        '작업자': 100, '총공수': 70, '연장(시간)': 70, '야간(시간)': 70, '휴일(시간)': 70, 
        '총OT(시간)': 80, '연장(금액)': 90, '야간(금액)': 90, '휴일(금액)': 90, '총OT(금액)': 100
    }
    for col in worker_cols:
        self.worker_summary_tree.heading(col, text=("자재명" if col == "품목명" else col))
        width = worker_widths.get(col, 80)
        # Disable stretching
        self.worker_summary_tree.column(col, width=width, anchor='center', stretch=False)
    
    # [NEW] Auto-save worker summary column widths
    self.worker_summary_tree.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())

    def _show_worker_summary_context_menu(event):
        region = self.worker_summary_tree.identify_region(event.x, event.y)
        if region == "heading":
            self._show_generic_tree_heading_context_menu(event, self.worker_summary_tree)
            return
        item = self.worker_summary_tree.identify_row(event.y)
        if item:
            self.worker_summary_tree.selection_set(item)
            menu = tk.Menu(self.root, tearoff=0)
            menu.add_command(label="📋 사후원가 특별근무에 적용", command=self.apply_worker_shift_hours_to_budget)
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

    self.enable_tree_column_drag(self.worker_summary_tree, context_menu_handler=_show_worker_summary_context_menu)
        
    worker_vsb = ttk.Scrollbar(worker_frame, orient="vertical", command=self.worker_summary_tree.yview)
    self.worker_summary_tree.configure(yscrollcommand=worker_vsb.set)
    
    self.worker_summary_tree.pack(side='left', expand=True, fill='both')
    worker_vsb.pack(side='right', fill='y')

    # [NEW] 공사탭 특별근무 자동 입력 버튼
    btn_apply_frame = ttk.Frame(worker_frame)
    btn_apply_frame.pack(fill='x', pady=3)
    ttk.Button(btn_apply_frame,
               text="📋 사후원가 특별근무에 적용",
               command=self.apply_worker_shift_hours_to_budget,
               style="Warning.TButton").pack(side='right', padx=5)

    # [NEW] 사용자가 구분선을 마우스로 조절했을 때 높이 자동 저장
    self.monthly_paned.bind('<ButtonRelease-1>', self._on_monthly_sash_changed, add="+")

    # Initial view update & 사진 높이 비율로 테이블 높이 자동 복원
    self.update_monthly_usage_view()
    self.root.after(150, self._ensure_monthly_sash_visibility)
    self.root.after(400, self._ensure_monthly_sash_visibility)


def update_monthly_usage_view_impl(self, force=False):
    """Update the monthly usage treeview with aggregated data from daily usage"""
    # Get filter values
    filter_year = self.cb_filter_year.get() if hasattr(self, 'cb_filter_year') else ''
    filter_month = self.cb_filter_month.get() if hasattr(self, 'cb_filter_month') else ''
    filter_site = (self.cb_filter_site_monthly.get().strip() if hasattr(self, 'cb_filter_site_monthly') else '') or '전체'
    filter_method = (self.cb_filter_method_monthly.get().strip() if hasattr(self, 'cb_filter_method_monthly') else '') or '전체'
    filter_material = (self.cb_filter_material_monthly.get().strip() if hasattr(self, 'cb_filter_material_monthly') else '') or '전체'
    
    # Return if daily usage data is empty
    if not hasattr(self, 'daily_usage_df') or self.daily_usage_df is None or self.daily_usage_df.empty:
        for item in self.monthly_usage_tree.get_children():
            self.monthly_usage_tree.delete(item)
        for item in self.site_summary_tree.get_children():
            self.site_summary_tree.delete(item)
        for item in self.worker_summary_tree.get_children():
            self.worker_summary_tree.delete(item)
        return

    # [PERF] Tab switch and filter caching: Skip recalculation if filters and data haven't changed
    current_cache_key = (
        filter_year,
        filter_month,
        filter_site,
        filter_method,
        filter_material,
        id(self.daily_usage_df),
        len(self.daily_usage_df),
        getattr(self, '_monthly_data_version', 0),
        'monthly' in getattr(self, 'detached_windows', {})
    )
    if not force and not getattr(self, '_monthly_view_dirty', True) and getattr(self, '_last_monthly_cache_key', None) == current_cache_key:
        return

    # Clear current views
    for item in self.monthly_usage_tree.get_children():
        self.monthly_usage_tree.delete(item)
    for item in self.site_summary_tree.get_children():
        self.site_summary_tree.delete(item)
    for item in self.worker_summary_tree.get_children():
        self.worker_summary_tree.delete(item)
        
    # [NEW] Clear detached monthly views if open
    if 'monthly' in self.detached_windows:
        detached = self.detached_windows['monthly']
        for key in ('tree', 'site_tree', 'worker_tree'):
            p_tree = detached[key]
            for item in p_tree.get_children():
                p_tree.delete(item)
    
    # Create a copy of daily usage data and extract year/month from Date column
    df = self.daily_usage_df.copy()
    # [CRITICAL] Normalize columns to ensure detection (matched_pairs) matches data lookups
    df.columns = [str(c).strip().replace(' ', '') for c in df.columns]
    
    # Normalize column names - remove ALL types of whitespace using regex
    import re
    df.columns = [re.sub(r'\s+', '', str(c)) for c in df.columns]
    
    df['Year'] = pd.to_datetime(df['Date'], errors='coerce').dt.year
    df['Month'] = pd.to_datetime(df['Date'], errors='coerce').dt.month
    # 날짜 파싱 실패 행 제거
    df = df.dropna(subset=['Year', 'Month'])
    df['Year'] = df['Year'].astype(int)
    df['Month'] = df['Month'].astype(int)
    smb_monthly = getattr(getattr(self, 'site_profile', None), 'site_type', '') == 'smb_general'
    
    # [ROBUST] Normalize Site names to prevent duplicate grouping/mismatches (e.g., merging "Site-A" and "Site - A")
    if 'Site' in df.columns:
        df['Site'] = df['Site'].astype(str).apply(self.normalize_site_name)
    if smb_monthly:
        company_col = '업체명' if '업체명' in df.columns else ('Company' if 'Company' in df.columns else None)
        df['_MonthlyGroup'] = df[company_col].fillna('').astype(str).str.strip() if company_col else ''
    else:
        df['_MonthlyGroup'] = df['Site'] if 'Site' in df.columns else ''
    
    # Apply filters
    if filter_year != '전체':
        df = df[df['Year'] == int(filter_year)]
    
    if filter_month != '전체':
        df = df[df['Month'] == int(filter_month)]
    
    if filter_site != '전체':
        df = df[df['_MonthlyGroup'] == filter_site]
        
    if filter_method != '전체':
        df = df[df['검사방법'].astype(str).str.strip().str.upper() == filter_method.strip().upper()]

    if filter_material != '전체':
        q = filter_material.strip()
        q_low = q.lower()
        q_compact = q_low.replace(' ', '')
        q_base = re.sub(r'\s*\[[^\]]*\]\s*$', '', q).strip()
        q_base = re.sub(r'\s*\([^)]*\)\s*$', '', q_base).strip().lower()

        if q_compact in ('mt약품', 'pt약품'):
            target_m = 'MT' if q_compact.startswith('mt') else 'PT'
            df = df[df.get('검사방법', pd.Series('', index=df.index)).astype(str).str.strip().str.upper() == target_m]
            if df.empty:
                self._last_monthly_cache_key = current_cache_key
                self._monthly_view_dirty = False
                return
        elif q_low.startswith('id:'):
            raw_id = self.normalize_id(q[3:].strip())
            df = df[df['MaterialID'].apply(self.normalize_id) == raw_id] if raw_id else df.iloc[0:0]
            if df.empty:
                self._last_monthly_cache_key = current_cache_key
                self._monthly_view_dirty = False
                return
        else:
            exact_ids = set()
            partial_ids = set()
            if hasattr(self, 'materials_df') and self.materials_df is not None and not self.materials_df.empty:
                disp_fn = getattr(self, 'get_material_display_name', None)
                for _, m_row in self.materials_df.iterrows():
                    mid_norm = self.normalize_id(m_row.get('MaterialID', ''))
                    if not mid_norm:
                        continue
                    item_nm = '' if pd.isna(m_row.get('품목명')) else str(m_row.get('품목명', '')).strip()
                    model_nm = '' if pd.isna(m_row.get('모델명')) else str(m_row.get('모델명', '')).strip()
                    spec_nm = '' if pd.isna(m_row.get('규격')) else str(m_row.get('규격', '')).strip()
                    disp_nm = disp_fn(m_row.get('MaterialID')) if callable(disp_fn) else ''
                    candidates = {c.lower() for c in (
                        item_nm,
                        model_nm,
                        disp_nm,
                        f"{item_nm} [{spec_nm}]" if item_nm and spec_nm else '',
                        f"{item_nm} ({model_nm})" if item_nm and model_nm else '',
                    ) if c}
                    if q_low in candidates or (q_base and item_nm.lower() == q_base):
                        exact_ids.add(mid_norm)
                    elif any(q_low in cand for cand in candidates):
                        partial_ids.add(mid_norm)

            matching_ids = exact_ids or partial_ids
            norm_series = df['MaterialID'].apply(self.normalize_id)
            raw_series = df['MaterialID'].fillna('').astype(str).str.strip().str.lower()
            mask = norm_series.isin(matching_ids) if matching_ids else pd.Series(False, index=df.index)
            if not matching_ids:
                mask = raw_series.str.contains(re.escape(q_low), na=False)
            df = df[mask]
            if df.empty:
                self._last_monthly_cache_key = current_cache_key
                self._monthly_view_dirty = False
                return
    
    # [NEW] Return early if filtered df is empty to avoid ValueError during assignment
    if df.empty:
        self._last_monthly_cache_key = current_cache_key
        self._monthly_view_dirty = False
        return
    # Populate site filter options from data
    if hasattr(self, 'cb_filter_site_monthly'):
        # [ROBUST] Use same collection logic as refresh_inquiry_filters to exclude hidden sites and maintain sync
        raw_sites = set()
        company_col = ('업체명' if '업체명' in self.daily_usage_df.columns
                       else ('Company' if 'Company' in self.daily_usage_df.columns else None))
        if smb_monthly and company_col:
            raw_sites.update(self.daily_usage_df[company_col].dropna().astype(str).str.strip().tolist())
        elif not self.daily_usage_df.empty and 'Site' in self.daily_usage_df.columns:
            raw_sites.update(self.daily_usage_df['Site'].dropna().astype(str).apply(self.normalize_site_name).tolist())
        if not smb_monthly and hasattr(self, 'sites'):
            for s in self.sites:
                norm = self.normalize_site_name(s)
                if norm: raw_sites.add(norm)
        if not smb_monthly and hasattr(self, 'budget_df') and not self.budget_df.empty and 'Site' in self.budget_df.columns:
            raw_sites.update(self.budget_df['Site'].dropna().astype(str).apply(self.normalize_site_name).tolist())
        
        unique_sites = ['전체'] + sorted([s for s in raw_sites 
                                         if s and str(s).lower() != 'nan'
                                        and s not in getattr(self, 'hidden_sites', [])])
        
        self.cb_filter_site_monthly['values'] = unique_sites
        if not self.cb_filter_site_monthly.get():
            self.cb_filter_site_monthly.set('전체')
    
    # Populate material filter options from data
    if hasattr(self, 'cb_filter_material_monthly'):
        m_id_col = 'MaterialID' if 'MaterialID' in self.daily_usage_df.columns else 'MaterialID'
        unique_mat_ids = self.daily_usage_df[m_id_col].dropna().unique()
        material_names = []
        equip_tokens = ('SCANNER', '스캐너', 'YOKE', '장비', 'CRAWLER', 'PAUT')
        for mat_id in unique_mat_ids:
            norm_mid = self.normalize_id(mat_id)
            if not norm_mid or norm_mid.lower() in ('nan', 'none', '0', '0.0'):
                continue
            m_label = ''
            if not self.materials_df.empty:
                matches = self.materials_df[
                    self.materials_df['MaterialID'].notna()
                    & (self.materials_df['MaterialID'].apply(self.normalize_id) == norm_mid)
                ]
                if not matches.empty:
                    raw_nm = matches.iloc[0].get('품목명', '')
                    m_label = '' if pd.isna(raw_nm) else str(raw_nm).strip()
            if m_label and not any(tok in m_label.upper() for tok in equip_tokens):
                material_names.append(m_label)
        if '검사방법' in self.daily_usage_df.columns:
            methods_present = set(self.daily_usage_df['검사방법'].dropna().astype(str).str.strip().str.upper())
            if 'MT' in methods_present:
                material_names.append('MT약품')
            if 'PT' in methods_present:
                material_names.append('PT약품')
        unique_materials = ['전체'] + sorted(set(material_names))
        self.cb_filter_material_monthly['values'] = unique_materials
        if not self.cb_filter_material_monthly.get():
            self.cb_filter_material_monthly.set('전체')

    # Populate method filter options from data
    if hasattr(self, 'cb_filter_method_monthly'):
        raw_methods = set(['RT', 'PAUT', 'MT', 'PT'])
        if not self.daily_usage_df.empty and '검사방법' in self.daily_usage_df.columns:
            for m in self.daily_usage_df['검사방법'].dropna():
                m_str = str(m).strip().upper()
                if m_str and m_str != 'NAN':
                    raw_methods.add(m_str)
        unique_methods = ['전체'] + sorted(raw_methods)
        self.cb_filter_method_monthly['values'] = unique_methods
        if not self.cb_filter_method_monthly.get():
            self.cb_filter_method_monthly.set('전체')

    # [NEW] Sync detached filters to main window state
    if 'monthly' in self.detached_windows:
        p_filters = self.detached_windows['monthly'].get('filters', {})
        if p_filters:
            p_filters['year'].set(self.cb_filter_year.get())
            p_filters['month'].set(self.cb_filter_month.get())
            p_filters['site'].set(self.cb_filter_site_monthly.get())
            if 'method' in p_filters and hasattr(self, 'cb_filter_method_monthly'):
                p_filters['method'].set(self.cb_filter_method_monthly.get())
            p_filters['mat'].set(self.cb_filter_material_monthly.get())
            
            # Also sync dropdown values for Site/Material/Method
            p_filters['site']['values'] = self.cb_filter_site_monthly['values']
            if 'method' in p_filters and hasattr(self, 'cb_filter_method_monthly'):
                p_filters['method']['values'] = self.cb_filter_method_monthly['values']
            p_filters['mat']['values'] = self.cb_filter_material_monthly['values']
    
    # Prepare aggregation dictionary for all numeric fields
    _add_base_unit_amount(df)
    agg_dict = {'Usage': 'sum', '_기본단가금액': 'sum'}
    if smb_monthly:
        df['_smb_supply'] = df.apply(_smb_supply, axis=1)
        agg_dict['_smb_supply'] = 'sum'
    
    # Helper for joining workers - clean internal spaces to avoid "11시간" vs "11 시간" mismatch
    def join_unique_non_empty(series):
        # Strip outer spaces and compress internal spaces for consistency
        vals = [" ".join(str(v).split()) for v in series if pd.notna(v) and str(v).strip()]
        return " | ".join(sorted(set(vals)))
    
    # Also define a sum helper that handles potential type issues and commas
    def safe_sum(series):
        def to_f(v):
            if pd.isna(v) or str(v).lower() in ('nan', 'none', ''): return 0.0
            s = str(v).strip().lower()
            try: 
                # Remove non-numeric markers (comma, unit, etc)
                clean_s = re.sub(r'[^0-9\.\-]', '', s)
                return float(clean_s) if clean_s else 0.0
            except: return 0.0
        return series.apply(to_f).sum()

    # [NEW] Hyper-Robust Column Detection for Workers/WorkTime/OT
    # Find all columns using exact name matching (not regex with optional suffix)
    def find_paired_cols(cols):
        pairs = []
        col_set = set(cols)
        for i in range(1, 11):
            # i=1: 'User', i=2: 'User2', etc.
            u_name = 'User' if i == 1 else f'User{i}'
            w_name = 'WorkTime' if i == 1 else f'WorkTime{i}'
            o_name = 'OT' if i == 1 else f'OT{i}'
            
            u_col = u_name if u_name in col_set else None
            w_col = w_name if w_name in col_set else None
            o_col = o_name if o_name in col_set else None
            
            if u_col: pairs.append((u_col, w_col, o_col))
        return pairs

    matched_pairs = find_paired_cols(df.columns)
    for u_c, w_c, o_c in matched_pairs:
        agg_dict[u_c] = join_unique_non_empty
        if w_c: agg_dict[w_c] = join_unique_non_empty
        if o_c: agg_dict[o_c] = join_unique_non_empty
    
    # Removed FilmCount aggregation as it is now integrated into Usage
    
    # Add RTK categories
    rtk_categories = ['RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크', 'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타']
    for cat in rtk_categories:
        if cat in df.columns:
            agg_dict[cat] = safe_sum
    
    # Add NDT materials and cost fields
    other_agg_cols = ['NDT_형광자분', 'NDT_자분', 'NDT_흑색자분', 'NDT_페인트', 'NDT_백색페인트', 'NDT_침투제', 'NDT_세척제', 'NDT_현상제', 'NDT_형광', 'NDT_형광침투제',
                      '검사량', '단가', '출장비', '일식', '검사비', '제경비', '기술료', '환산물량', '재료비', '인건비']
    for col in other_agg_cols:
        if col in df.columns:
            agg_dict[col] = safe_sum

    # [NEW] Pre-aggregation Deduping to ensure parity with Site Tab
    seen_m_times = set()
    seen_m_contents = set()
    
    # Robust mapping for worker columns in Monthly Tab
    matched_pairs = find_paired_cols(df.columns)

    # Pre-import ot_breakdown to avoid repetitive import overhead
    from site_apps.central.src.services.ot_calculator import ot_breakdown

    def sync_dedup_and_calc_ot(row):
        from site_apps.central.src.services.ot_calculator import ot_breakdown
        # 1. Calculate Activity-based OT (Max of all workers in this row)
        h_max = 0.0
        a_sum = 0
        w_count = 0
        raw_workers = []
        indiv_amounts = [0] * 10
        
        for idx, (u_c, w_c, o_c) in enumerate(matched_pairs):
            u_v = self.clean_nan(row.get(u_c, ''))
            if u_v:
                raw_workers.append(u_v)
                w_count += 1
                result = ot_breakdown(row.get(w_c, '') if w_c else '', row.get('Date'),
                                      row.get(o_c, '') if o_c else '')
                h_max += result['hours']
                a_sum += result['amount']
                if idx < 10:
                    indiv_amounts[idx] = result['amount']

        # Split rows share labor only when the participating crew and shifts match.
        n_date = self._safe_format_datetime(row.get('Date', ''), '%Y-%m-%d')
        n_site = str(row.get('_MonthlyGroup', '')).strip()
        c_worktime = str(row.get('WorkTime', '')).strip()
        n_mat = str(row.get('MaterialID', ''))
        
        crew = tuple(sorted((self.clean_nan(row.get(u_c, '')),
                             self.clean_nan(row.get(w_c, '')) if w_c else '')
                            for u_c, w_c, o_c in matched_pairs
                            if self.clean_nan(row.get(u_c, ''))))
        content_key = (n_date, n_site, c_worktime, crew)
        
        e_t_raw = row.get('EntryTime', '')
        try:
            if isinstance(e_t_raw, (pd.Timestamp, datetime.datetime)):
                t_key = e_t_raw.strftime('%Y-%m-%d %H:%M:%S')
            else:
                t_key = str(e_t_raw).split('.')[0].strip() if e_t_raw else ""
        except: t_key = ""
        
        time_key = (n_date, n_site, t_key, crew)
        is_dup = (t_key and time_key in seen_m_times) or (content_key in seen_m_contents)
        
        if not is_dup:
            if t_key: seen_m_times.add(time_key)
            seen_m_contents.add(content_key)
            
            # Primary row: return full values and per-slot OT amounts
            return pd.Series([h_max, a_sum, w_count, False] + indiv_amounts)
        else:
            # Duplicate row: Zero out quantitative impact for aggregation
            return pd.Series([0.0, 0, 0, True] + [0] * 10)

    # Apply calculation and marking
    ot_cols = [f'_indiv_ot_{i}' for i in range(1, 11)]
    calc_results = df.apply(sync_dedup_and_calc_ot, axis=1)
    df[['OT시간', 'OT금액', 'WorkerCount', '_is_m_dup'] + ot_cols] = calc_results

    # Group by Year, Month, Site, 검사방법, and separate film materials for RT
    def get_mat_group_m(r):
        m = str(r.get('검사방법', '')).strip().upper()
        if m == 'RT':
            mid = r.get('MaterialID', '')
            return '' if pd.isna(mid) else str(mid).strip()
        return ''
    df['_MatGroup'] = df.apply(get_mat_group_m, axis=1)
    df['_UnitPrice'] = pd.to_numeric(df.get('단가', 0), errors='coerce').fillna(0.0)

    agg_dict['OT시간'] = 'sum'
    agg_dict['OT금액'] = 'sum'
    agg_dict['WorkerCount'] = 'sum'
    for c in ot_cols:
        agg_dict[c] = 'sum'
    
    if '검사방법' in df.columns:
        df['검사방법'] = df['검사방법'].fillna('미지정').astype(str)
    else:
        df['검사방법'] = '미지정'

    # Different contract rates must remain separate. Averaging rows with
    # different rates produces a value that is not an actual contract price.
    month_keys = ['Year', 'Month', '_MonthlyGroup', '검사방법', '_MatGroup', '_UnitPrice']
    grouped = df.groupby(month_keys, dropna=False).agg(agg_dict).reset_index()
    linked_months, linked_month_total = _linked_chemical_rollup(df, month_keys)
    
    # Store df for selection handling
    self.current_monthly_df = df
    
    # Initialize totals for cumulative sum
    total_worker_count = 0.0
    total_ot_hours = 0.0
    total_ot_amount = 0.0
    total_test_amount = 0.0
    total_unit_price = 0.0
    total_base_unit_amount = 0.0
    total_travel_cost = 0.0
    total_meal_cost = 0.0
    total_test_fee = 0.0
    total_overhead_cost = 0.0
    total_tech_fee = 0.0
    total_total_billing = 0.0
    total_conv_qty = 0.0
    total_mat_cost = 0.0
    total_labor_cost = 0.0
    total_rtk_center = 0.0
    total_rtk_density = 0.0
    total_rtk_marking = 0.0
    total_rtk_film = 0.0
    total_rtk_handling = 0.0
    total_rtk_customer = 0.0
    total_rtk_other = 0.0
    total_ndt_fluorescent_mag = 0.0
    total_ndt_magnet = 0.0
    total_ndt_paint = 0.0
    total_ndt_penetrant = 0.0
    total_ndt_cleaner = 0.0
    total_ndt_developer = 0.0
    total_ndt_fluorescent_pen = 0.0
    total_indiv_ot_amounts = [0] * 10
    has_note = False
    
    # Display aggregated entries
    for _, entry in grouped.iterrows():
        def clean_str(val):
            return str(val).replace('nan', '').replace('None', '').strip()
            
        mat_id = entry.get('_MatGroup', '')
        method_str = str(entry.get('검사방법', '')).strip().upper()
        
        # [ROBUST] Material name logic
        mat_name = ""
        if pd.notna(mat_id) and str(mat_id).lower() not in ('nan', 'none', '', '0', '0.0'):
            mat_name = self.get_material_name_only(mat_id)
            if any(eq in mat_name.upper() for eq in ['SCANNER', '스캐너', 'YOKE', '장비', 'CRAWLER']):
                mat_name = "-"
        
        if not mat_name or mat_name in ("N/A", "품목 미지정"):
            if method_str == 'MT':
                mat_name = "MT약품"
            elif method_str == 'PAUT':
                mat_name = "-"
            elif method_str == 'PT':
                mat_name = "PT약품"
            else:
                mat_name = "-"
        
        # Get aggregated values from clean columns
        work_count = entry.get('WorkerCount', 0.0)
        ot_hours = entry.get('OT시간', 0.0)
        ot_amount = entry.get('OT금액', 0.0)
        test_amount = entry.get('검사량', 0.0)
        billed_total = entry.get('검사비', 0.0)
        base_unit_amount = entry.get('_기본단가금액', 0.0)
        unit_price = (base_unit_amount / test_amount) if test_amount > 0 else 0.0
        travel_cost = entry.get('출장비', 0.0)
        meal_cost = entry.get('일식', 0.0)
        # 검사비 is stored as base inspection amount + trip/lump-sum extras.
        # Display the extras separately and keep the saved contract rate.
        test_fee = max(float(billed_total or 0) - float(travel_cost or 0) - float(meal_cost or 0), 0.0)
        unit_price = float(entry.get('_UnitPrice', 0.0) or 0.0)
        if unit_price <= 0 and test_amount > 0 and test_fee > 0:
            unit_price = test_fee / test_amount
        overhead_cost = entry.get('제경비', 0.0)
        tech_fee = entry.get('기술료', 0.0)
        total_billing = test_fee + travel_cost + meal_cost + overhead_cost + tech_fee
        conv_qty = entry.get('환산물량', 0.0)
        mat_cost = entry.get('재료비', 0.0)
        labor_cost = entry.get('인건비', 0.0)
        
        # RTK values
        rtk_center = entry.get('RTK_센터미스', 0.0)
        rtk_density = entry.get('RTK_농도', 0.0)
        rtk_marking = entry.get('RTK_마킹미스', 0.0)
        rtk_film = entry.get('RTK_필름마크', 0.0)
        rtk_handling = entry.get('RTK_취급부주의', 0.0)
        rtk_customer = entry.get('RTK_고객불만', 0.0)
        rtk_other = entry.get('RTK_기타', 0.0)
        rtk_total = rtk_center + rtk_density + rtk_marking + rtk_film + rtk_handling + rtk_customer + rtk_other
        
        # NDT values
        ndt_fluorescent_mag = entry.get('NDT_형광자분', 0.0)
        ndt_magnet = entry.get('NDT_자분', 0.0) + entry.get('NDT_흑색자분', 0.0)
        ndt_paint = entry.get('NDT_페인트', 0.0) + entry.get('NDT_백색페인트', 0.0)
        ndt_penetrant = entry.get('NDT_침투제', 0.0)
        ndt_cleaner = entry.get('NDT_세척제', 0.0)
        ndt_developer = entry.get('NDT_현상제', 0.0)
        ndt_fluorescent_pen = entry.get('NDT_형광', 0.0) + entry.get('NDT_형광침투제', 0.0)
        
        # Accumulate totals
        total_worker_count += work_count
        total_ot_hours += ot_hours
        total_ot_amount += ot_amount
        total_test_amount += test_amount
        total_unit_price += unit_price
        total_base_unit_amount += base_unit_amount
        total_travel_cost += travel_cost
        total_meal_cost += meal_cost
        total_test_fee += entry['_smb_supply'] if smb_monthly else test_fee
        total_overhead_cost += overhead_cost
        total_tech_fee += tech_fee
        total_total_billing += total_billing
        total_conv_qty += conv_qty
        total_mat_cost += mat_cost
        total_labor_cost += labor_cost
        
        total_rtk_center += rtk_center
        total_rtk_density += rtk_density
        total_rtk_marking += rtk_marking
        total_rtk_film += rtk_film
        total_rtk_handling += rtk_handling
        total_rtk_customer += rtk_customer
        total_rtk_other += rtk_other
        total_ndt_fluorescent_mag += ndt_fluorescent_mag
        total_ndt_magnet += ndt_magnet
        total_ndt_paint += ndt_paint
        total_ndt_penetrant += ndt_penetrant
        total_ndt_cleaner += ndt_cleaner
        total_ndt_developer += ndt_developer
        total_ndt_fluorescent_pen += ndt_fluorescent_pen
        
        # Extract worker names from User, User2, ..., User10
        all_workers = []
        # [ROBUST] Extract workers from matched columns
        for u_c, _, _ in matched_pairs:
            val = self.clean_nan(entry.get(u_c, ''))
            if val:
                # Split in case it was already joined in aggregation
                all_workers.extend([v.strip() for v in val.split(' | ') if v.strip()])
        worker_str = self.format_worker_summary(all_workers)
        
        # Concatenate work times
        all_worktimes = []
        worktime_cols = ['WorkTime', 'WorkTime2', 'WorkTime3', 'WorkTime4', 'WorkTime5', 'WorkTime6', 'WorkTime7', 'WorkTime8', 'WorkTime9', 'WorkTime10']
        for col in worktime_cols:
            val = str(entry.get(col, '')).strip()
            if val and val != 'nan' and val != '0.0':
                all_worktimes.extend([v.strip() for v in val.split(' | ') if v.strip()])
        worktime_str = ", ".join(sorted(set(all_worktimes)))
        
        # Extract OT amounts only (suppress time strings)
        ot_values = []
        # [ROBUST] Pair-based OT extraction (and ensure exactly 10 items for column alignment)
        for i in range(1, 11):
            if i <= len(matched_pairs):
                u_c, _, o_c = matched_pairs[i-1]
                if not o_c:
                    ot_values.append('')
                    continue
                val = str(entry.get(o_c, '')).strip()
                
                # [FIX] Eliminate ghost OT values in monthly view: Skip if no worker is assigned to this slot
                user_val = str(entry.get(u_c, '')).strip()
                has_worker = user_val and user_val != 'nan'
                
                if has_worker:
                    try:
                        amount = int(round(float(entry.get(f'_indiv_ot_{i}', 0) or 0)))
                    except (ValueError, TypeError):
                        amount = 0
                    ot_values.append(f'{amount:,}' if amount else '')
                    total_indiv_ot_amounts[i-1] += amount
                else:
                    ot_values.append('')
            else:
                ot_values.append('')
        
        if clean_str(entry.get('Note', '')): has_note = True
        
        val_tuple = (
            int(entry['Year']),
            int(entry['Month']),
            entry.get('_MonthlyGroup', ''),
            method_str,
            mat_name,
            f"{test_amount:.1f}" if test_amount > 0 else '',
            f"{unit_price:,.0f}" if unit_price > 0 else '',
            f"{base_unit_amount:,.0f}" if base_unit_amount > 0 else '',
            f"{travel_cost:,.0f}" if travel_cost > 0 else '',
            *_fee_cells(smb_monthly, test_fee, travel_cost, meal_cost, entry.get('_smb_supply')),
            worker_str,
            f"{ot_hours:.1f}" if ot_hours > 0 else '',
            f"{ot_amount:,.0f}" if ot_amount > 0 else '',
            *ot_values,  # Index 11 to 20
            f"{rtk_center:.1f}" if rtk_center > 0 else '',
            f"{rtk_density:.1f}" if rtk_density > 0 else '',
            f"{rtk_marking:.1f}" if rtk_marking > 0 else '',
            f"{rtk_film:.1f}" if rtk_film > 0 else '',
            f"{rtk_handling:.1f}" if rtk_handling > 0 else '',
            f"{rtk_customer:.1f}" if rtk_customer > 0 else '',
            f"{rtk_other:.1f}" if rtk_other > 0 else '',
            f"{rtk_total:.1f}" if rtk_total > 0 else '',
            *_chemical_cells(
                (ndt_fluorescent_mag, ndt_magnet, ndt_paint, ndt_penetrant, ndt_cleaner, ndt_developer, ndt_fluorescent_pen),
                linked_months.get(tuple(entry[key] for key in month_keys), {}),
            ),
            clean_str(entry.get('Note', '')),
            ", ".join(sorted(set(all_workers)))
        )
        
        self.monthly_usage_tree.insert('', tk.END, values=val_tuple)
        
        # [NEW] Popup sync
        if 'monthly' in self.detached_windows:
            p_tree = self.detached_windows['monthly']['tree']
            p_tree.insert('', tk.END, values=val_tuple)
    
    # Add total row at the bottom if there's data
    if not grouped.empty:
        total_rtk_sum = total_rtk_center + total_rtk_density + total_rtk_marking + total_rtk_film + total_rtk_handling + total_rtk_customer + total_rtk_other
        overall_unit_price = (total_base_unit_amount / total_test_amount) if total_test_amount > 0 else 0.0
        
        # Configure tag for total row
        self.monthly_usage_tree.tag_configure('total', background='#E8F4F8', font=('Malgun Gothic', 10, 'bold'))
        
        total_values = (
            '',
            '',
            '--- 전체 누계 ---',
            '', # 검사방법
            '', # 품목명
            f"{total_test_amount:,.0f}" if total_test_amount > 0 else '',
            f"{overall_unit_price:,.0f}" if overall_unit_price > 0 else '',
            f"{total_base_unit_amount:,.0f}" if total_base_unit_amount > 0 else '',
            f"{total_travel_cost:,.0f}" if total_travel_cost > 0 else '',
            *_fee_cells(smb_monthly, total_test_fee, total_travel_cost, total_meal_cost, total_test_fee),
            '', # 작업자
            f"{total_ot_hours:.1f}" if total_ot_hours > 0 else '',
            f"{total_ot_amount:,.0f}" if total_ot_amount > 0 else '',
            *[f"{a:,.0f}" if a > 0 else '' for a in total_indiv_ot_amounts],
            f"{total_rtk_center:.1f}" if total_rtk_center > 0 else '',
            f"{total_rtk_density:.1f}" if total_rtk_density > 0 else '',
            f"{total_rtk_marking:.1f}" if total_rtk_marking > 0 else '',
            f"{total_rtk_film:.1f}" if total_rtk_film > 0 else '',
            f"{total_rtk_handling:.1f}" if total_rtk_handling > 0 else '',
            f"{total_rtk_customer:.1f}" if total_rtk_customer > 0 else '',
            f"{total_rtk_other:.1f}" if total_rtk_other > 0 else '',
            f"{total_rtk_sum:.1f}" if total_rtk_sum > 0 else '',
            *_chemical_cells(
                (total_ndt_fluorescent_mag, total_ndt_magnet, total_ndt_paint, total_ndt_penetrant,
                 total_ndt_cleaner, total_ndt_developer, total_ndt_fluorescent_pen), linked_month_total,
            ),
            '', # 비고
            ''  # (Full작업자) hidden storage
        )
        self.monthly_usage_tree.insert('', tk.END, values=total_values, tags=('total',))
        
        # [NEW] Popup sync for total row
        if 'monthly' in self.detached_windows:
            p_tree = self.detached_windows['monthly']['tree']
            p_tree.tag_configure('total', background='#E8F4F8', font=('Malgun Gothic', 10, 'bold'))
            p_tree.insert('', tk.END, values=total_values, tags=('total',))
        
        # --- [NEW] Populate Summaries (Initial/Total) ---
        self._populate_monthly_summary_trees(df, has_note)
        
        # --- Dynamic Column Auto-Hide (same logic as Site tab) ---
        def is_active_m(val):
            if val is None: return False
            s = str(val).strip().lower()
            if s in ('', '0', '0.0', '0.00', 'nan', 'none', '-', '0.0시간', '0시간', '0원'): return False
            try:
                import re as _rem
                clean = _rem.sub(r'[^0-9\.\-]', '', s)
                return bool(clean) and abs(float(clean)) > 0.001
            except:
                return bool(s)

        all_cols = list(self.monthly_usage_tree['columns'])
        monthly_hide = set()
        
        # Always hide OT1~OT10 and (Full작업자) by default in top table
        for i in range(1, 11):
            monthly_hide.add(f'OT{i}')
        monthly_hide.add('(Full작업자)')
        
        # Cost columns
        if not is_active_m(overall_unit_price): monthly_hide.add('단가')
        if not is_active_m(total_base_unit_amount): monthly_hide.add('검사금액')
        if not is_active_m(total_travel_cost): monthly_hide.add('출장비')
        if smb_monthly and not is_active_m(total_meal_cost): monthly_hide.add('일식')
        if not is_active_m(total_test_fee): monthly_hide.add('합계금액')
        if not is_active_m(total_test_amount): monthly_hide.add('수량')
        if not is_active_m(total_ot_hours): monthly_hide.add('OT시간')
        if not is_active_m(total_ot_amount): monthly_hide.add('OT금액')
        
        # RTK columns
        rtk_totals = [total_rtk_center, total_rtk_density, total_rtk_marking, total_rtk_film, total_rtk_handling, total_rtk_customer, total_rtk_other]
        rtk_col_names_m = ['센터미스', '농도', '마킹미스', '필름마크', '취급부주의', '고객불만', '기타', 'RTK총계']
        for i, col in enumerate(rtk_col_names_m[:7]):
            if not is_active_m(rtk_totals[i]): monthly_hide.add(col)
        rtk_sum = sum(rtk_totals)
        if not is_active_m(rtk_sum): monthly_hide.add('RTK총계')
        
        # NDT columns
        ndt_totals = [total_ndt_fluorescent_mag, total_ndt_magnet, total_ndt_paint, total_ndt_penetrant, total_ndt_cleaner, total_ndt_developer, total_ndt_fluorescent_pen]
        ndt_col_names_m = ['형광자분', '흑색자분', '백색페인트', '침투제', '세척제', '현상제', '형광침투제']
        for i, col in enumerate(ndt_col_names_m):
            if not is_active_m(ndt_totals[i]) and col not in linked_month_total: monthly_hide.add(col)
        
        # note column
        if not has_note: monthly_hide.add('비고')
        
        display_cols_m = [c for c in all_cols if c not in ('(Full작업자)',) and c not in monthly_hide]
        self.monthly_usage_tree['displaycolumns'] = display_cols_m
        if 'monthly' in self.detached_windows:
            self.detached_windows['monthly']['tree']['displaycolumns'] = display_cols_m
            
        # Ensure Total Row stays at bottom
        self.monthly_usage_tree.detach(self.monthly_usage_tree.get_children()[-1])
        self.monthly_usage_tree.insert('', tk.END, values=total_values, tags=('total',))
        
        # Save cache state
        self._last_monthly_cache_key = current_cache_key
        self._monthly_view_dirty = False
    else:
        # If empty data
        visible_cols = ['연도', '월', '현장', '검사방법', '품목명', '수량', '단가', '검사금액', '출장비', '합계금액', '작업자']
        self.monthly_usage_tree['displaycolumns'] = [c for c in visible_cols if c in self.monthly_usage_tree['columns']]
        for col in visible_cols:
            if col in self.monthly_usage_tree['columns']:
                self.monthly_usage_tree.column(col, stretch=False, minwidth=20)
        self._last_monthly_cache_key = current_cache_key
        self._monthly_view_dirty = False

import json
import shutil
import traceback
from tkinter import simpledialog


MONTHLY_CHEMICALS = ('형광자분', '흑색자분', '백색페인트', '침투제', '세척제', '현상제', '형광침투제')


def _linked_chemical_rollup(df, keys):
    from site_apps.central.src.inspection_batch import linked_chemical_quantities

    groups, totals, seen = {}, {}, set()
    if 'ClientRequestID' not in df:
        return groups, totals
    for record in df.to_dict('records'):
        source, usage = linked_chemical_quantities(record)
        if not usage or source in seen:
            continue
        seen.add(source)
        group = groups.setdefault(tuple(record[key] for key in keys), {})
        for name, amounts in usage.items():
            for bucket in (group.setdefault(name, {}), totals.setdefault(name, {})):
                for unit, amount in amounts.items():
                    bucket[unit] = bucket.get(unit, 0) + amount
    return groups, totals


def _chemical_cells(legacy, linked):
    from site_apps.central.src.inspection_batch import format_chemical_quantities

    return tuple(' / '.join(filter(None, (f'{qty:.1f}' if qty > 0.001 else '',
                                        format_chemical_quantities(linked.get(name, {})))))
                 for name, qty in zip(MONTHLY_CHEMICALS, legacy))


def _populate_monthly_summary_trees_impl(self, df, has_note=None):
    """Helper to fill site and worker summary trees with given data subset"""
    # Clear current views
    for item in self.site_summary_tree.get_children():
        self.site_summary_tree.delete(item)
    for item in self.worker_summary_tree.get_children():
        self.worker_summary_tree.delete(item)

    # [NEW] Clear detached views
    detached = self.detached_windows.get('monthly')
    if detached:
        for item in detached['site_tree'].get_children(): detached['site_tree'].delete(item)
        for item in detached['worker_tree'].get_children(): detached['worker_tree'].delete(item)

    if df.empty:
        return

    # --- Populate Site Summary ---
    # Include MaterialID in grouping and add relevant NDT/Cost fields to aggregation
    _add_base_unit_amount(df)
    site_agg_dict = {
        '검사비': 'sum',
        '출장비': 'sum',
        '제경비': 'sum',
        '기술료': 'sum',
        '환산물량': 'sum',
        '재료비': 'sum',
        '인건비': 'sum',
        'Usage': 'sum',
        '검사량': 'sum',
        '_기본단가금액': 'sum',
    }

    # Add RTK fields for RT매수 calculation
    rtk_fields = ['RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크', 'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타']
    for rf in rtk_fields:
        if rf in df.columns: 
            # [DEFENSIVE] Force numeric before aggregation
            df[rf] = pd.to_numeric(df[rf], errors='coerce').fillna(0.0)
            site_agg_dict[rf] = 'sum'

    # Add NDT fields
    ndt_map = {
        'NDT_형광자분': 'sum',
        'NDT_자분': 'sum',
        'NDT_흑색자분': 'sum',
        'NDT_페인트': 'sum',
        'NDT_백색페인트': 'sum',
        'NDT_침투제': 'sum',
        'NDT_세척제': 'sum',
        'NDT_현상제': 'sum',
        'NDT_형광': 'sum',
        'NDT_형광침투제': 'sum'
    }
    for nf in ndt_map:
        if nf in df.columns: 
            # [DEFENSIVE] Force numeric before aggregation
            df[nf] = pd.to_numeric(df[nf], errors='coerce').fillna(0.0)
            site_agg_dict[nf] = 'sum'

    # Separate film materials (for RT) while grouping equipment/empty together (for PAUT, MT, PT)
    def get_mat_group(r):
        m = str(r.get('검사방법', '')).strip().upper()
        if m == 'RT':
            mid = r.get('MaterialID', '')
            return '' if pd.isna(mid) else str(mid).strip()
        return ''

    df['_MatGroup'] = df.apply(get_mat_group, axis=1)
    if '_UnitPrice' not in df.columns:
        df['_UnitPrice'] = pd.to_numeric(df.get('단가', 0), errors='coerce').fillna(0.0)

    # Ensure grouping label and Method are strings and filled
    if 'Site' in df.columns: df['Site'] = df['Site'].fillna('').astype(str)
    if '_MonthlyGroup' not in df.columns:
        df['_MonthlyGroup'] = df['Site'] if 'Site' in df.columns else ''
    df['_MonthlyGroup'] = df['_MonthlyGroup'].fillna('').astype(str)
    if '검사방법' in df.columns: df['검사방법'] = df['검사방법'].fillna('미지정').astype(str)

    if 'MaterialID' in site_agg_dict:
        del site_agg_dict['MaterialID']

    smb_monthly = getattr(getattr(self, 'site_profile', None), 'site_type', '') == 'smb_general'
    if smb_monthly:
        if '_smb_supply' not in df:
            df['_smb_supply'] = df.apply(_smb_supply, axis=1)
        site_agg_dict['_smb_supply'] = 'sum'
        df['일식'] = df['일식'].map(_numeric_value) if '일식' in df else 0
        site_agg_dict['일식'] = 'sum'
    site_keys = ['_MonthlyGroup', '검사방법', '_MatGroup', '_UnitPrice']
    site_summary = df.groupby(site_keys, dropna=False).agg(site_agg_dict).reset_index()
    linked_sites, linked_site_total = _linked_chemical_rollup(df, site_keys)

    # [NEW] Track active columns for dynamic hiding
    site_cols = ('현장', '검사방법', '품목명', '수량', '단가', '검사금액', '출장비', '합계금액', '형광자분', '흑색자분', '백색페인트',
                 '침투제', '세척제', '현상제', '형광침투제', '센터미스', '농도', '마킹미스', '필름마크', '취급부주의', '고객불만', '기타', 'RTK총계')
    if smb_monthly:
        site_cols = self.site_summary_tree['columns']
    active_cols = set(['현장', '검사방법', '품목명', '수량', '단가', '검사금액', '합계금액']) # Mandatory columns

    # Define a robust active check for numeric data
    def is_active(val):
        if val is None: return False
        s = str(val).strip().lower()
        if s in ('', '0', '0.0', '0.00', 'nan', 'none', '-'):
            return False
        try:
            # Remove common separators and units for numeric check
            v = float(s.replace(',', '').replace('원', '').replace('시간', '').strip())
            return abs(v) > 0.001
        except:
            return bool(s)

    tot_site_qty = 0.0
    tot_site_test_fee = 0.0
    tot_site_travel_cost = 0.0
    tot_site_base_unit_amount = 0.0
    tot_site_black_mag = 0.0
    tot_site_white_paint = 0.0
    tot_site_rtk = 0.0

    for _, row in site_summary.iterrows():
        # Get RT film usage from unified Usage column
        film_total = row.get('Usage', 0.0)

        # Calculate values
        black_mag = row.get('NDT_자분', 0.0) + row.get('NDT_흑색자분', 0.0)
        white_paint = row.get('NDT_페인트', 0.0) + row.get('NDT_백색페인트', 0.0)
        pt_pen = row.get('NDT_침투제', 0.0)
        pt_cln = row.get('NDT_세척제', 0.0)
        pt_dev = row.get('NDT_현상제', 0.0)
        pt_fluoro = row.get('NDT_형광', 0.0) + row.get('NDT_형광침투제', 0.0)

        r_center = row.get('RTK_센터미스', 0.0)
        r_density = row.get('RTK_농도', 0.0)
        r_marking = row.get('RTK_마킹미스', 0.0)
        r_film = row.get('RTK_필름마크', 0.0)
        r_careless = row.get('RTK_취급부주의', 0.0)
        r_customer = row.get('RTK_고객불만', 0.0)
        r_other = row.get('RTK_기타', 0.0)
        rtk_sum = r_center + r_density + r_marking + r_film + r_careless + r_customer + r_other

        qty_v = row.get('검사량', 0.0)
        test_fee_v = row['_smb_supply'] if smb_monthly else row.get('검사비', 0.0)
        if smb_monthly and row['일식']:
            active_cols.add('일식')
        travel_cost_v = row.get('출장비', 0.0)
        base_unit_amount_v = row.get('_기본단가금액', 0.0)
        unit_price_v = (base_unit_amount_v / qty_v) if qty_v > 0 else 0.0

        tot_site_qty += qty_v
        tot_site_test_fee += test_fee_v
        tot_site_travel_cost += travel_cost_v
        tot_site_base_unit_amount += base_unit_amount_v
        tot_site_black_mag += black_mag
        tot_site_white_paint += white_paint
        tot_site_rtk += rtk_sum

        # Track which columns are active using robust threshold
        if is_active(unit_price_v): active_cols.add('단가')
        if is_active(base_unit_amount_v): active_cols.add('검사금액')
        if is_active(travel_cost_v): active_cols.add('출장비')
        if is_active(test_fee_v): active_cols.add('합계금액')
        if is_active(row.get('NDT_형광자분', 0.0)): active_cols.add('형광자분')
        if is_active(black_mag): active_cols.add('흑색자분')
        if is_active(white_paint): active_cols.add('백색페인트')
        if is_active(pt_pen): active_cols.add('침투제')
        if is_active(pt_cln): active_cols.add('세척제')
        if is_active(pt_dev): active_cols.add('현상제')
        if is_active(pt_fluoro): active_cols.add('형광침투제')
        linked = linked_sites.get(tuple(row[key] for key in site_keys), {})
        active_cols.update(linked)
        if is_active(r_center): active_cols.add('센터미스')
        if is_active(r_density): active_cols.add('농도')
        if is_active(r_marking): active_cols.add('마킹미스')
        if is_active(r_film): active_cols.add('필름마크')
        if is_active(r_careless): active_cols.add('취급부주의')
        if is_active(r_customer): active_cols.add('고객불만')
        if is_active(r_other): active_cols.add('기타')
        if is_active(rtk_sum): active_cols.add('RTK총계')

        # Get Material Name from _MatGroup
        curr_id = str(row.get('_MatGroup', '')).strip()
        mat_name = ""
        if curr_id and curr_id.lower() not in ('nan', 'none', '0', '0.0', ''):
            try: 
                m_f = float(curr_id)
                if m_f != 0.0:
                    matches = self.materials_df[pd.to_numeric(self.materials_df['MaterialID'], errors='coerce') == m_f]
                    if not matches.empty: mat_name = str(matches.iloc[0]['품목명'])
            except: pass
            if not mat_name:
                matches = self.materials_df[self.materials_df['MaterialID'].astype(str) == str(curr_id)]
                if not matches.empty: mat_name = str(matches.iloc[0]['품목명'])
            if not mat_name and curr_id not in ('0', '0.0'):
                mat_name = f"ID:{curr_id}"

        method_str = str(row.get('검사방법', '')).strip().upper()
        if not mat_name:
            if method_str == 'MT':
                mat_name = "MT약품"
            elif method_str == 'PAUT':
                mat_name = "-"
            elif method_str == 'PT':
                mat_name = "PT약품"
            else:
                mat_name = "-"

        values = (
            row['_MonthlyGroup'],
            row['검사방법'],
            mat_name,
            f"{qty_v:.1f}" if is_active(qty_v) else '',
            f"{unit_price_v:,.0f}" if is_active(unit_price_v) else '',
            f"{base_unit_amount_v:,.0f}" if is_active(base_unit_amount_v) else '',
            f"{travel_cost_v:,.0f}" if is_active(travel_cost_v) else '',
            *_fee_cells(smb_monthly, test_fee_v, travel_cost_v, row.get('일식'), test_fee_v, summary=True),
            *_chemical_cells(
                (row.get('NDT_형광자분', 0.0), black_mag, white_paint, pt_pen, pt_cln, pt_dev, pt_fluoro), linked,
            ),
            f"{r_center:.1f}" if is_active(r_center) else '',
            f"{r_density:.1f}" if is_active(r_density) else '',
            f"{r_marking:.1f}" if is_active(r_marking) else '',
            f"{r_film:.1f}" if is_active(r_film) else '',
            f"{r_careless:.1f}" if is_active(r_careless) else '',
            f"{r_customer:.1f}" if is_active(r_customer) else '',
            f"{r_other:.1f}" if is_active(r_other) else '',
            f"{rtk_sum:.1f}" if is_active(rtk_sum) else ''
        )
        self.site_summary_tree.insert('', tk.END, values=values)
        if detached:
            detached['site_tree'].insert('', tk.END, values=values)

    # Add overall summary row to Site Summary
    if not site_summary.empty:
        self.site_summary_tree.tag_configure('total', background='#E8F4F8', font=('Malgun Gothic', 10, 'bold'))
        overall_site_unit_price = (tot_site_base_unit_amount / tot_site_qty) if tot_site_qty > 0 else 0.0
        total_site_vals = (
            '--- 전체 누계 ---',
            '',
            '',
            f"{tot_site_qty:.1f}" if is_active(tot_site_qty) else '',
            f"{overall_site_unit_price:,.0f}" if is_active(overall_site_unit_price) else '',
            f"{tot_site_base_unit_amount:,.0f}" if is_active(tot_site_base_unit_amount) else '',
            f"{tot_site_travel_cost:,.0f}" if is_active(tot_site_travel_cost) else '',
            *_fee_cells(smb_monthly, tot_site_test_fee, tot_site_travel_cost,
                        site_summary['일식'].sum() if smb_monthly else 0, tot_site_test_fee, summary=True),
            *_chemical_cells((0, tot_site_black_mag, tot_site_white_paint, 0, 0, 0, 0), linked_site_total),
            '', '', '', '', '', '', '', # RTK 세부
            f"{tot_site_rtk:.1f}" if is_active(tot_site_rtk) else ''
        )
        self.site_summary_tree.insert('', tk.END, values=total_site_vals, tags=('total',))
        if detached:
            detached['site_tree'].tag_configure('total', background='#E8F4F8', font=('Malgun Gothic', 10, 'bold'))
            detached['site_tree'].insert('', tk.END, values=total_site_vals, tags=('total',))

    # Apply dynamic column hiding to Site Summary
    visible_sum_cols = [col for col in site_cols if col in active_cols]
    self.site_summary_tree['displaycolumns'] = visible_sum_cols
    if detached:
        detached['site_tree']['displaycolumns'] = visible_sum_cols

    # --- Populate Worker Summary ---
    worker_data = []

    # [ROBUST] Use the same precise column detection as update_monthly_usage_view
    def find_paired_cols_local(cols):
        pairs = []
        col_set = set(cols)
        for i in range(1, 11):
            u_n = 'User' if i == 1 else f'User{i}'
            w_n = 'WorkTime' if i == 1 else f'WorkTime{i}'
            o_n = 'OT' if i == 1 else f'OT{i}'
            if u_n in col_set:
                pairs.append((u_n, w_n if w_n in col_set else None, o_n if o_n in col_set else None))
        return pairs

    df_norm = df.copy()
    df_norm.columns = [str(c).strip().replace(' ', '') for c in df_norm.columns]

    pairs = find_paired_cols_local(df_norm.columns)
    for uc, wc, oc in pairs:
        temp_df = pd.DataFrame()
        temp_df['WorkerName'] = df_norm[uc]
        temp_df['ShiftType'] = df_norm[wc] if wc else '주간'
        temp_df['OTValue'] = df_norm[oc] if oc else ''

        # Context for deduping
        temp_df['Date'] = df_norm['Date'] if 'Date' in df_norm.columns else None
        temp_df['Site'] = df_norm['Site'] if 'Site' in df_norm.columns else ''
        temp_df['MaterialID'] = df_norm['MaterialID'] if 'MaterialID' in df_norm.columns else ''
        temp_df['WorkTime'] = df_norm[wc] if wc else '' # This worker's own shift

        worker_data.append(temp_df)

    if worker_data:
        # [NEW] Track active columns for dynamic hiding in Worker Summary
        worker_sum_cols = ('작업자', '총공수', '연장(시간)', '야간(시간)', '휴일(시간)', '총OT(시간)', '연장(금액)', '야간(금액)', '휴일(금액)', '총OT(금액)')
        active_worker_cols = set(['작업자', '총공수'])

        worker_df = pd.concat(worker_data)
        worker_df['WorkerName'] = worker_df['WorkerName'].apply(self.clean_nan)
        worker_df = worker_df[worker_df['WorkerName'] != '']

        # [NEW] Worker-level Deduping to prevent double-counting in split records
        if not worker_df.empty:
            def make_worker_key(row):
                d = self._safe_format_datetime(row.get('Date', ''), '%Y-%m-%d')
                s = str(row.get('Site', '')).strip()
                w = str(row.get('WorkTime', '')).strip()
                m = str(row.get('MaterialID', '')).strip()
                un = str(row.get('WorkerName', '')).strip()
                return (d, s, w, un)

            worker_df['_dedupe_key'] = worker_df.apply(make_worker_key, axis=1)
            # Keep the first instance of a worker in any given activity unit
            worker_df = worker_df.drop_duplicates(subset=['_dedupe_key']).drop(columns=['_dedupe_key'])

        if not worker_df.empty:
            from site_apps.central.src.services.ot_calculator import ot_breakdown
            calculated = worker_df.apply(lambda row: ot_breakdown(row['ShiftType'], row['Date'], row['OTValue']), axis=1)
            for column, key in (('H_Day', 'day'), ('H_Night', 'night'), ('H_Holiday', 'holiday'),
                                ('OT_H', 'hours'), ('A_Day', 'day_amount'), ('A_Night', 'night_amount'),
                                ('A_Holiday', 'holiday_amount'), ('OT_A', 'amount')):
                worker_df[column] = calculated.map(lambda result: result[key])
            # 시계 문자열(09:00~18:00 등)은 제외하고 일자 기준으로 공수 산정 (예: "0.5주간" -> 0.5)
            def parse_explicit_work_count(val):
                s = str(val).strip()
                if not s:
                    return (1.0, False)
                cleaned = re.sub(r'\d{1,2}:\d{2}', '', s)
                cleaned = re.sub(r'\d{1,2}\s*시(?:\s*\d{1,2}\s*분)?', '', cleaned)
                try:
                    match = re.search(r'(\d+(?:\.\d+)?)\s*(?:공수|일|주간|야간|휴일)', cleaned)
                    if match:
                        return (float(match.group(1)), True)
                    if re.fullmatch(r'\d+(?:\.\d+)?', cleaned.strip()):
                        return (float(cleaned.strip()), True)
                except (ValueError, TypeError):
                    pass
                return (1.0, False)

            worker_df['_date_key'] = [
                d if d else f"__nodate_{idx}"
                for idx, d in enumerate(
                    worker_df['Date'].apply(lambda v: self._safe_format_datetime(v, '%Y-%m-%d'))
                )
            ]
            worker_df['_parsed_count'] = worker_df['ShiftType'].apply(parse_explicit_work_count)

            def calc_worker_mandays(sub_df):
                total_days = 0.0
                for _, day_grp in sub_df.groupby('_date_key', sort=False):
                    explicit_vals = [cnt for cnt, is_exp in day_grp['_parsed_count'] if is_exp]
                    if explicit_vals:
                        total_days += max(max(explicit_vals), min(1.0, sum(explicit_vals)))
                    else:
                        total_days += 1.0
                return total_days

            manday_map = {
                w_name: calc_worker_mandays(w_grp)
                for w_name, w_grp in worker_df.groupby('WorkerName', sort=False)
            }

            worker_summary = worker_df.groupby('WorkerName').agg({
                'H_Day': 'sum',
                'H_Night': 'sum',
                'H_Holiday': 'sum',
                'OT_H': 'sum',
                'A_Day': 'sum',
                'A_Night': 'sum',
                'A_Holiday': 'sum',
                'OT_A': 'sum'
            }).reset_index()
            worker_summary['Count'] = worker_summary['WorkerName'].map(manday_map).fillna(0.0)

            for _, row in worker_summary.iterrows():
                # Track active columns using robust is_active helper
                if is_active(row['H_Day']): active_worker_cols.add('연장(시간)')
                if is_active(row['H_Night']): active_worker_cols.add('야간(시간)')
                if is_active(row['H_Holiday']): active_worker_cols.add('휴일(시간)')
                if is_active(row['OT_H']): active_worker_cols.add('총OT(시간)')
                if is_active(row['A_Day']): active_worker_cols.add('연장(금액)')
                if is_active(row['A_Night']): active_worker_cols.add('야간(금액)')
                if is_active(row['A_Holiday']): active_worker_cols.add('휴일(금액)')
                if is_active(row['OT_A']): active_worker_cols.add('총OT(금액)')

                values = (
                    row['WorkerName'],
                    f"{row['Count']:.1f}" if is_active(row['Count']) else "",
                    f"{row['H_Day']:.1f}" if is_active(row['H_Day']) else "",
                    f"{row['H_Night']:.1f}" if is_active(row['H_Night']) else "",
                    f"{row['H_Holiday']:.1f}" if is_active(row['H_Holiday']) else "",
                    f"{row['OT_H']:.1f}" if is_active(row['OT_H']) else "",
                    f"{row['A_Day']:,.0f}" if is_active(row['A_Day']) else "",
                    f"{row['A_Night']:,.0f}" if is_active(row['A_Night']) else "",
                    f"{row['A_Holiday']:,.0f}" if is_active(row['A_Holiday']) else "",
                    f"{row['OT_A']:,.0f}" if is_active(row['OT_A']) else ""
                )
                self.worker_summary_tree.insert('', tk.END, values=values)
                if detached:
                    detached['worker_tree'].insert('', tk.END, values=values)

            # Add overall summary row to Worker Summary
            if not worker_summary.empty:
                self.worker_summary_tree.tag_configure('total', background='#E8F4F8', font=('Malgun Gothic', 10, 'bold'))
                total_worker_vals = (
                    '--- 전체 누계 ---',
                    f"{worker_summary['Count'].sum():.1f}" if is_active(worker_summary['Count'].sum()) else "",
                    f"{worker_summary['H_Day'].sum():.1f}" if is_active(worker_summary['H_Day'].sum()) else "",
                    f"{worker_summary['H_Night'].sum():.1f}" if is_active(worker_summary['H_Night'].sum()) else "",
                    f"{worker_summary['H_Holiday'].sum():.1f}" if is_active(worker_summary['H_Holiday'].sum()) else "",
                    f"{worker_summary['OT_H'].sum():.1f}" if is_active(worker_summary['OT_H'].sum()) else "",
                    f"{worker_summary['A_Day'].sum():,.0f}" if is_active(worker_summary['A_Day'].sum()) else "",
                    f"{worker_summary['A_Night'].sum():,.0f}" if is_active(worker_summary['A_Night'].sum()) else "",
                    f"{worker_summary['A_Holiday'].sum():,.0f}" if is_active(worker_summary['A_Holiday'].sum()) else "",
                    f"{worker_summary['OT_A'].sum():,.0f}" if is_active(worker_summary['OT_A'].sum()) else ""
                )
                self.worker_summary_tree.insert('', tk.END, values=total_worker_vals, tags=('total',))
                if detached:
                    detached['worker_tree'].tag_configure('total', background='#E8F4F8', font=('Malgun Gothic', 10, 'bold'))
                    detached['worker_tree'].insert('', tk.END, values=total_worker_vals, tags=('total',))

            # Apply dynamic column hiding to Worker Summary
            visible_worker_cols = [col for col in worker_sum_cols if col in active_worker_cols]
            self.worker_summary_tree['displaycolumns'] = visible_worker_cols
            if detached:
                detached['worker_tree']['displaycolumns'] = visible_worker_cols


def export_monthly_usage_history_impl(self):
    """Export monthly usage data, site summaries, and worker summaries to a multi-sheet Excel file"""
    try:
        # 1. Collect Main Monthly Usage Data
        columns = self.monthly_usage_tree['columns']
        monthly_data = []
        for item in self.monthly_usage_tree.get_children():
            monthly_data.append(self.monthly_usage_tree.item(item, 'values'))

        if not monthly_data:
            messagebox.showinfo("알림", "내보낼 데이터가 없습니다.")
            return

        # 2. Collect Site Summary Data
        site_columns = self.site_summary_tree['columns']
        site_data = []
        for item in self.site_summary_tree.get_children():
            site_data.append(self.site_summary_tree.item(item, 'values'))

        # 3. Collect Worker Summary Data
        worker_columns = self.worker_summary_tree['columns']
        worker_data = []
        for item in self.worker_summary_tree.get_children():
            worker_data.append(self.worker_summary_tree.item(item, 'values'))

        # Prepare filename
        today = datetime.datetime.now().strftime('%Y%m%d')
        # Using a descriptive filename indicating it's a comprehensive report (종합)
        filename = f"월별집계_종합_{today}.xlsx"

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=filename,
            title="월별 집계(종합) 내역 저장",
            filetypes=[("Excel files", "*.xlsx")]
        )

        if not save_path:
            return

        # --- Process Monthly Usage Tree (Sheet 1) ---
        columns_to_export = [c for c in columns if c != '(Full작업자)']
        col_to_idx = {col: i for i, col in enumerate(columns)}

        final_monthly_data = []
        for row in monthly_data:
            new_row = list(row)
            # Swap summarized worker with full list if (Full작업자) exists
            if '작업자' in col_to_idx and '(Full작업자)' in col_to_idx:
                full_idx = col_to_idx['(Full작업자)']
                if full_idx < len(new_row):
                    full_val = new_row[full_idx]
                    if full_val:
                        new_row[col_to_idx['작업자']] = full_val

            # Filter only display columns
            final_row = [new_row[i] for i, c in enumerate(columns) if c != '(Full작업자)' and i < len(new_row)]
            final_monthly_data.append(final_row)

        monthly_df = pd.DataFrame(final_monthly_data, columns=columns_to_export)
        monthly_df = self.clean_df_export(monthly_df)

        # --- Process Site Summary (Sheet 2) ---
        site_df = pd.DataFrame(site_data, columns=site_columns)
        site_df = self.clean_df_export(site_df)

        # --- Process Worker Summary (Sheet 3) ---
        worker_df = pd.DataFrame(worker_data, columns=worker_columns)
        worker_df = self.clean_df_export(worker_df)

        # --- Save to Excel with Multiple Sheets and AutoFit ---
        with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
            # Local helper for autofitting to avoid polluting global namespace
            def write_sheet(df, sheet_name):
                df.to_excel(writer, index=False, sheet_name=sheet_name)
                worksheet = writer.sheets[sheet_name]

                def get_display_width(s):
                    width = 0
                    for char in str(s):
                        if ord(char) > 127: width += 2 # Double width for Korean
                        else: width += 1
                    return width

                for idx, col in enumerate(df.columns):
                    series = df[col].astype(str)
                    lengths = series.apply(get_display_width)
                    max_val_len = lengths.max() if not lengths.empty else 0
                    header_len = get_display_width(col)
                    # Cap at 40 to allow better horizontal density in summaries
                    final_width = min(max(max_val_len, header_len) + 2, 40)

                    col_letter = worksheet.cell(row=1, column=idx+1).column_letter
                    worksheet.column_dimensions[col_letter].width = final_width

            write_sheet(monthly_df, "월별집계_내역")
            write_sheet(site_df, "현장별_누계")
            write_sheet(worker_df, "작업자별_누계")

        messagebox.showinfo("완료", "월별 집계 내역(종합)이 저장되었습니다.\n(내역, 현장별, 작업자별 3개 시트 포함)")
    except Exception as e:
        messagebox.showerror("오류", f"저장 실패: {e}")
        traceback.print_exc()


def open_detached_monthly_usage_view_impl(self):
    """월별 집계 조회를 별도의 팝업창(모니터링 창)으로 엽니다. (메인 화면과 100% 동일한 구성)"""
    smb_monthly = getattr(getattr(self, 'site_profile', None), 'site_type', '') == 'smb_general'
    group_label = '시공사명' if smb_monthly else '현장'
    # 기존 창이 있으면 포커스만 이동
    if 'monthly' in self.detached_windows and self.detached_windows['monthly']['window'].winfo_exists():
        self.detached_windows['monthly']['window'].lift()
        return

    popup = tk.Toplevel(self.root)
    popup.title("📊 월별 집계 모니터링 (팝업)")
    popup.geometry("1600x900")

    main_frame = ttk.Frame(popup, padding=10)
    main_frame.pack(expand=True, fill='both')

    # 상단 정보/필터 안내
    info_frame = ttk.Frame(main_frame)
    info_frame.pack(fill='x', pady=(0, 5))

    # [NEW] Popup Search Filters
    filter_row = ttk.Frame(info_frame)
    filter_row.pack(side='left', fill='x', expand=True)

    def sync_and_refresh(event=None):
        # Mirror popup filters to main window
        self.cb_filter_year.set(p_cb_year.get())
        self.cb_filter_month.set(p_cb_month.get())
        self.cb_filter_site_monthly.set(p_cb_site.get())
        if hasattr(self, 'cb_filter_method_monthly'):
            self.cb_filter_method_monthly.set(p_cb_method.get())
        self.cb_filter_material_monthly.set(p_cb_mat.get())
        self.update_monthly_usage_view()

    ttk.Label(filter_row, text="🗓️ 연도:").pack(side='left', padx=2)
    p_cb_year = ttk.Combobox(filter_row, values=self.cb_filter_year['values'], width=8)
    p_cb_year.pack(side='left', padx=2)
    p_cb_year.set(self.cb_filter_year.get())
    p_cb_year.bind("<<ComboboxSelected>>", sync_and_refresh)

    ttk.Label(filter_row, text="📅 월:").pack(side='left', padx=2)
    p_cb_month = ttk.Combobox(filter_row, values=self.cb_filter_month['values'], width=6)
    p_cb_month.pack(side='left', padx=2)
    p_cb_month.set(self.cb_filter_month.get())
    p_cb_month.bind("<<ComboboxSelected>>", sync_and_refresh)

    ttk.Label(filter_row, text=f"🏢 {group_label}:").pack(side='left', padx=2)
    p_cb_site = ttk.Combobox(filter_row, values=self.cb_filter_site_monthly['values'], width=12)
    p_cb_site.pack(side='left', padx=2)
    p_cb_site.set(self.cb_filter_site_monthly.get())
    p_cb_site.bind("<<ComboboxSelected>>", sync_and_refresh)

    ttk.Label(filter_row, text="🔬 방법:").pack(side='left', padx=2)
    method_vals = getattr(self, 'cb_filter_method_monthly', {}).get('values', ['전체', 'RT', 'PAUT', 'MT', 'PT']) if hasattr(self, 'cb_filter_method_monthly') else ['전체', 'RT', 'PAUT', 'MT', 'PT']
    p_cb_method = ttk.Combobox(filter_row, values=method_vals, width=8)
    p_cb_method.pack(side='left', padx=2)
    p_cb_method.set(self.cb_filter_method_monthly.get() if hasattr(self, 'cb_filter_method_monthly') else '전체')
    p_cb_method.bind("<<ComboboxSelected>>", sync_and_refresh)

    ttk.Label(filter_row, text="📦 품목:").pack(side='left', padx=2)
    p_cb_mat = ttk.Combobox(filter_row, values=self.cb_filter_material_monthly['values'], width=18)
    p_cb_mat.pack(side='left', padx=2)
    p_cb_mat.set(self.cb_filter_material_monthly.get())
    p_cb_mat.bind("<<ComboboxSelected>>", sync_and_refresh)

    ttk.Button(filter_row, text="🔍 조회", command=sync_and_refresh, style="Primary.TButton").pack(side='left', padx=5)

    ttk.Button(filter_row, text="🔄 새로고침", command=sync_and_refresh, style="Secondary.TButton").pack(side='right', padx=5)

    paned = ttk.PanedWindow(main_frame, orient="vertical")
    paned.pack(expand=True, fill='both')

    # 1. 메인 트리뷰 (상단)
    tree_frame = ttk.Frame(paned)
    paned.add(tree_frame, weight=3) 

    vsb = ttk.Scrollbar(tree_frame, orient="vertical")
    hsb = ttk.Scrollbar(tree_frame, orient="horizontal")

    columns = ('연도', '월', '현장', '구분', '작업자', '작업시간', 'OT시간', 'OT금액', 'OT1', 'OT2', 'OT3', 'OT4', 'OT5', 'OT6', 'OT7', 'OT8', 'OT9', 'OT10', 
               '수량', '단가', '출장비', '일식', '검사비', '품목명', '센터미스', '농도', '마킹미스', '필름마크', 
               '취급부주의', '고객불만', '기타', 'RTK총계', '형광자분', '흑색자분', '백색페인트', '침투제', '세척제', '현상제', '형광침투제', '비고', '(Full작업자)')

    if smb_monthly:
        columns = self.monthly_usage_tree['columns']
    tree = ttk.Treeview(tree_frame, columns=columns, show='headings', yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    tree['displaycolumns'] = [c for c in columns if c != '(Full작업자)']

    vsb.config(command=tree.yview); hsb.config(command=tree.xview)

    col_widths = {'연도': 90, '월': 70, '현장': 140, '구분': 100, '작업자': 100, '작업시간': 100, 'OT시간': 100, 'OT금액': 110, '품목명': 200, '비고': 220}
    for col in columns:
        heading = "자재명" if col == "품목명" else (group_label if col == '현장' else col)
        tree.heading(col, text=heading, command=lambda c=col: self.treeview_sort_column(tree, c, False))
        tree.column(col, width=col_widths.get(col, 100), anchor='center', stretch=False)

    tree.grid(row=0, column=0, sticky='nsew')
    vsb.grid(row=0, column=1, sticky='ns')
    hsb.grid(row=1, column=0, sticky='ew')
    tree_frame.grid_rowconfigure(0, weight=1); tree_frame.grid_columnconfigure(0, weight=1)

    # [NEW] 인터랙티브 기능 복제
    self.enable_tree_column_drag(tree)
    tree.tag_configure('total', background='#E8F4F8', font=('Arial', 12, 'bold'))
    tree.bind("<Button-1>", lambda e: self.show_worker_popup(e, tree), add="+")
    tree.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())

    # 2. 현장별 요약 (중단 - 메인 UI는 3단 수직 분할)
    site_frame = ttk.LabelFrame(paned, text=f"🏢 {group_label}별 누계")
    paned.add(site_frame, weight=1)
    site_cols = ('현장', '검사방법', '품목명', '수량', '검사비', '출장비', '제경비', '기술료', '환산물량', '재료비', '인건비', '형광자분', '흑색자분', '백색페인트', 
                 '침투제', '세척제', '현상제', '형광침투제', '센터미스', '농도', '마킹미스', '필름마크', '취급부주의', '고객불만', '기타', 'RTK총계')
    if smb_monthly:
        site_cols = self.site_summary_tree['columns']
    site_tree = ttk.Treeview(site_frame, columns=site_cols, show='headings')
    site_vsb = ttk.Scrollbar(site_frame, orient="vertical", command=site_tree.yview)
    site_tree.configure(yscrollcommand=site_vsb.set)
    for col in site_cols:
        heading = "자재명" if col == "품목명" else (group_label if col == '현장' else col)
        site_tree.heading(col, text=heading, command=lambda c=col: self.treeview_sort_column(site_tree, c, False))
        w = 120 if col in ['현장', '검사방법', '품목명'] else (100 if col in ['검사비', '출장비', '제경비', '기술료', '재료비', '인건비'] else 80)
        site_tree.column(col, width=w, anchor='center', stretch=False)
    site_tree.pack(side='left', expand=True, fill='both')
    site_vsb.pack(side='right', fill='y')

    self.enable_tree_column_drag(site_tree, context_menu_handler=lambda e: self._show_generic_tree_heading_context_menu(e, site_tree))
    site_tree.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())

    # 3. 작업자별 요약 (하단)
    worker_frame = ttk.LabelFrame(paned, text="👷 작업자별 누계")
    paned.add(worker_frame, weight=1)
    worker_cols = ('작업자', '총공수', '연장(시간)', '야간(시간)', '휴일(시간)', '총OT(시간)', '연장(금액)', '야간(금액)', '휴일(금액)', '총OT(금액)')
    worker_tree = ttk.Treeview(worker_frame, columns=worker_cols, show='headings')
    worker_vsb = ttk.Scrollbar(worker_frame, orient="vertical", command=worker_tree.yview)
    worker_tree.configure(yscrollcommand=worker_vsb.set)
    worker_widths = {'작업자': 100, '총공수': 70, '총OT(시간)': 80, '총OT(금액)': 100}
    for col in worker_cols:
        worker_tree.heading(col, text=("자재명" if col == "품목명" else col), command=lambda c=col: self.treeview_sort_column(worker_tree, c, False))
        worker_tree.column(col, width=worker_widths.get(col, 80), anchor='center', stretch=False)
    worker_tree.pack(side='left', expand=True, fill='both')
    worker_vsb.pack(side='right', fill='y')

    self.enable_tree_column_drag(worker_tree, context_menu_handler=lambda e: self._show_generic_tree_heading_context_menu(e, worker_tree))
    worker_tree.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())

    # [NEW] 메인 UI의 분할 배율 동기화
    def sync_sash():
        try:
            main_h = self.monthly_paned.winfo_height()
            if main_h > 0:
                popup_h = paned.winfo_height()
                if popup_h > 0:
                    s1 = self.monthly_paned.sashpos(0)
                    s2 = self.monthly_paned.sashpos(1)
                    paned.sashpos(0, int(s1 * popup_h / main_h))
                    paned.sashpos(1, int(s2 * popup_h / main_h))
        except: pass
    popup.after(500, sync_sash) # UI 렌더링 후 적용

    # 상태 등록
    self.detached_windows['monthly'] = {
        'window': popup,
        'tree': tree,
        'site_tree': site_tree,
        'worker_tree': worker_tree,
        'filters': {
            'year': p_cb_year,
            'month': p_cb_month,
            'site': p_cb_site,
            'method': p_cb_method,
            'mat': p_cb_mat
        }
    }

    def on_close():
        if 'monthly' in self.detached_windows:
            del self.detached_windows['monthly']
        popup.destroy()
    popup.protocol("WM_DELETE_WINDOW", on_close)

    # 데이터 복사
    self.update_monthly_usage_view()

    # [FIXED] Extraction using standardized indices (Year=0, Month=1, Site=2)
    def on_popup_select(event):
        selection = tree.selection()
        if not selection: return
        item = selection[0]
        try:
            vals = tree.item(item, 'values')
            if not vals: return
            tags = tree.item(item, 'tags')

            if not hasattr(self, 'current_monthly_df'): return

            if 'total' in tags:
                subset = self.current_monthly_df
            else:
                # Robust extraction
                try:
                    y = int(vals[0]) 
                    m = int(vals[1])
                    s = str(vals[2]).strip()

                    # Material name is at index 22 in our formatted tuple
                    mat_name = str(vals[22]).strip() if len(vals) > 22 else None

                    group_col = '_MonthlyGroup' if '_MonthlyGroup' in self.current_monthly_df.columns else 'Site'
                    mask = (self.current_monthly_df['Year'] == y) & \
                           (self.current_monthly_df['Month'] == m) & \
                           (self.current_monthly_df[group_col] == s)

                    if mat_name:
                        ids = self.materials_df[self.materials_df['품목명'] == mat_name]['MaterialID'].tolist()
                        if ids:
                            mask = mask & (self.current_monthly_df['MaterialID'].isin(ids))

                    subset = self.current_monthly_df[mask]
                except:
                    subset = pd.DataFrame()

            # Update summaries
            self._populate_monthly_summary_trees(subset)
        except Exception as e:
            print(f"DEBUG: Detached selection error: {e}")

    tree.bind("<<TreeviewSelect>>", on_popup_select)

    if hasattr(self, 'current_monthly_df'):
        self._populate_monthly_summary_trees(self.current_monthly_df)

