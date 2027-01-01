from site_apps.central.src.utils.helpers import NAN_PATTERN, DOT_ZERO_PATTERN, MARKER_PATTERN
from site_apps.central.src.views.components import *
from site_apps.central.src.utils.helpers import MARKER_PATTERN
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import math
import os
import datetime
import json
import re
from tkcalendar import DateEntry
import traceback


def format_inspection_decimal(event):
    """Group the integer part without rounding a measured quantity or unit price."""
    field = event.widget
    original = field.get()
    value = original.strip().replace(',', '')
    if not re.fullmatch(r'[+-]?\d+(?:\.\d*)?', value):
        return
    whole, point, fraction = value.partition('.')
    grouped = re.sub(r'(?<=\d)(?=(?:\d{3})+$)', ',', whole) + point + fraction
    if grouped != original:
        field.delete(0, 'end')
        field.insert(0, grouped)


def get_contract_labor_location(location, method):
    if location in ("열수송관", "핫태핑") or (method in ("MT", "PT") and location.startswith("PAD")):
        return "열배관"
    return location

def ensure_dashboard_panes_visible(dashboard):
    """Repair collapsed panes after a hidden notebook page becomes visible."""
    if not dashboard.winfo_ismapped():
        return
    width = dashboard.winfo_width()
    count = len(dashboard.panes())
    if count != 3 or width < 300:
        return
    first, second = dashboard.sashpos(0), dashboard.sashpos(1)
    minimum = min(180, width // 5)
    vehicle_width = min(600, int(width * 0.40))
    if (min(first, second - first, width - second) < minimum
            or abs(second - first - vehicle_width) > 24):
        memo_width = max(minimum, int(width * 0.20))
        recent_width = width - vehicle_width - memo_width
        dashboard.sashpos(0, recent_width)
        dashboard.sashpos(1, recent_width + vehicle_width)

def setup_daily_usage_tab_impl(self):
    """Setup the daily usage entry tab"""
    # Top frame for entry form
    # We use a canvas or large frame to allow free movement? 
    # Actually, we keep the entry_frame as the parent but use grid for initial layout
    # The user can then move them out of grid into place
    
    # Main Frame (No longer PanedWindow since we separated tabs)
    self.daily_usage_paned = ttk.Frame(self.tab_daily_usage)
    self.daily_usage_paned.pack(fill='both', expand=True, padx=5, pady=5)  # Reduced padding
    
    self.daily_usage_sash_locked = getattr(self, 'daily_usage_sash_locked', False)
    
    entry_frame = ttk.LabelFrame(self.daily_usage_paned, text="현장별 일일 사용량 기입")
    entry_frame.pack(fill='both', expand=True) # Changed from add to pack
    
    # Keep routine actions visible and group secondary actions in menus.
    header_container = ttk.Frame(entry_frame)
    header_container.pack(fill='x', padx=4, pady=3)
    
    # 상단 툴바 전용 파스텔톤 아기자기한 스타일 정의
    try:
        self.style.configure("ToolbarGuide.TLabel",
                             font=('Malgun Gothic', 9, 'bold'),
                             background='#ecfdf5',
                             foreground='#047857',
                             padding=(10, 4),
                             relief='solid',
                             borderwidth=1)
        self.style.configure("ToolbarMenu.TMenubutton",
                             font=('Malgun Gothic', 9),
                             background='#f8fafc',
                             foreground='#334155',
                             bordercolor='#cbd5e1',
                             padding=(8, 3))
        self.style.map("ToolbarMenu.TMenubutton",
                       background=[('active', '#e2e8f0'), ('pressed', '#cbd5e1')],
                       foreground=[('active', '#0f172a')])
    except Exception:
        pass

    row1 = ttk.Frame(header_container)
    row1.pack(fill='x', pady=1)
    
    # Row 1: Primary Actions (고정 width 제거 및 파스텔톤 아기자기 스타일 적용)
    from site_apps.central.src.views.form_actions import bind_save, confirm_reset
    bind_save(entry_frame, lambda: self.add_daily_usage_entry(action='review'))
    ttk.Label(row1, text='① 검사 입력 → ② 목록 확인 → ③ 저장 (Ctrl+S)', style="ToolbarGuide.TLabel").pack(side='left', padx=(2, 6))

    def reset_daily():
        def clear():
            self.clear_daily_usage_form_all()
            if hasattr(self, 'inspection_batch'):
                self.inspection_batch.editing = None
                self.inspection_batch.render()
            recovery = getattr(self, 'daily_recovery', None)
            if recovery is not None:
                if self.inspection_batch.plans or self.main_memo_text.get('1.0', 'end-1c').strip():
                    recovery.flush()
                else:
                    recovery.reset()
        confirm_reset(self.root, '일일기록 입력 초기화',
                      '작성 중인 검사·작업자·차량 입력을 지울까요?\n담아 둔 작업 목록과 상시 메모는 유지됩니다.', clear)

    ttk.Button(row1, text="🧹 초기화", command=reset_daily, style="Danger.TButton").pack(side='left', padx=3)
    self.daily_save_status = ttk.Label(row1, text='')
    self.daily_save_status.pack(side='left', padx=4)

    if hasattr(self, 'trigger_mobile_sync'):
        ttk.Button(row1, text="📱 모바일 동기화", command=self.trigger_mobile_sync, style="Primary.TButton").pack(side='left', padx=3)
    
    tools_button = ttk.Menubutton(row1, text='⚙️ 도구 / 설정', style="ToolbarMenu.TMenubutton")
    tools_menu = tk.Menu(tools_button, tearoff=False)
    for label, command in (
        ('NDT 품목 매핑', self.open_ndt_product_map_dialog),
        ('작업자 일괄 적용', self.sync_worker_times),
        ('추가 차량 점검', self.add_vehicle_inspection_box),
        ('출력 설정', self.open_report_mapping_dialog),
        ('세션 저장', self.save_form_session),
        ('세션 불러오기', self.load_form_session),
    ):
        tools_menu.add_command(label=label, command=command)
    if hasattr(self, 'open_google_sync_dialog'):
        tools_menu.add_command(label='📱 구글 클라우드 URL 설정', command=self.open_google_sync_dialog)
    tools_button.configure(menu=tools_menu)
    tools_button.pack(side='right', padx=3)

    output_button = ttk.Menubutton(row1, text='📊 일보 출력', style="ToolbarMenu.TMenubutton")
    output_menu = tk.Menu(output_button, tearoff=False)
    output_menu.add_command(label='작업일보 출력', command=self.export_daily_work_report)
    output_menu.add_command(label='중앙지사 일보', command=self.export_central_daily_work_report)
    output_menu.add_command(label='기술용역 품질불량 기록표 (C 401-1)',
                            command=self.export_rt_quality_report)
    output_button.configure(menu=output_menu)
    output_button.pack(side='right', padx=3)

    btn_load_prev = ttk.Button(row1, text="⏮️ 전일 데이터 불러오기", command=self.load_previous_day_data, style="Info.TButton")
    btn_load_prev.pack(side='right', padx=5)
    
    # [UI REVISION] Removed dynamic add buttons (Vehicle, Checklist, Memo) 
    # as they are now permanently embedded at the bottom of the entry tab.
    if self.daily_usage_sash_locked:
        try:
            self.style.configure("SashLock.TButton", foreground="red")
            self.btn_sash_lock.configure(style="SashLock.TButton")
        except Exception: pass

    # [STABILITY FIX] Use a Canvas to hold the entry form for draggable support.
    # [REVISION] Restored scrollbar to satisfy the user request.
    # Reserve the footer before packing the expanding canvas.
    self.daily_save_bar = ttk.Frame(entry_frame, padding=(8, 6))
    self.daily_save_bar.pack(side='bottom', fill='x')
    common_frame = ttk.LabelFrame(entry_frame, text='공통 정보', padding=5)
    self.daily_edit_header = common_frame
    common_frame.pack(fill='x', padx=5, pady=3)
    self.daily_work_split = tk.PanedWindow(entry_frame, orient=tk.VERTICAL,
                                         sashwidth=7, sashrelief='raised',
                                         borderwidth=0, bg=self.theme_bg)
    self.daily_work_split.pack(fill='both', expand=True)
    canvas_parent = ttk.Frame(self.daily_work_split)
    self.daily_work_split.add(canvas_parent, minsize=220, stretch='always')
    lower_panel = ttk.Frame(self.daily_work_split)
    self.daily_work_split.add(lower_panel, minsize=240, stretch='always')
    work_notebook = ttk.Notebook(lower_panel)
    work_notebook.pack(fill='both', expand=True)
    pending_panel = ttk.Frame(work_notebook)
    history_panel = ttk.Frame(work_notebook)
    self.daily_work_notebook = work_notebook
    self.daily_history_panel = history_panel
    work_notebook.add(pending_panel, text='등록할 작업 목록')
    work_notebook.add(history_panel, text='최근 기록 · 차량점검 · 메모')
    self.daily_input_actions = ttk.Frame(canvas_parent, padding=(8, 3))
    self.daily_input_actions.pack(side='bottom', fill='x')
    
    self.entry_canvas = tk.Canvas(canvas_parent, highlightthickness=0, bg=self.theme_bg)
    entry_vsb = ttk.Scrollbar(canvas_parent, orient="vertical", command=self.entry_canvas.yview)
    entry_vsb.pack(side='right', fill='y')
    self.entry_canvas.configure(yscrollcommand=entry_vsb.set)
    self.entry_canvas.pack(side='left', fill='both', expand=True)
    
    self.entry_inner_frame = ttk.Frame(self.entry_canvas)
    # Use a window to place the frame inside the canvas
    self.entry_canvas_window = self.entry_canvas.create_window((0, 0), window=self.entry_inner_frame, anchor='nw')
    
    def _on_entry_config(e):
        # Update canvas window width
        target_w = e.width
        
        # Use winfo_reqheight() so the frame can naturally expand when new widgets (like NDT) appear.
        # If it's forced to a fixed height, bottom elements like the treeview will be hidden.
        req_h = self.entry_inner_frame.winfo_reqheight()
        target_h = max(e.height, req_h)
        
        self.entry_canvas.itemconfig(self.entry_canvas_window, width=target_w, height=target_h)
        self._ensure_canvas_scroll_region()
    
    self.entry_inner_frame.bind("<Configure>", lambda e: self._ensure_canvas_scroll_region())
    self.entry_canvas.bind("<Configure>", _on_entry_config)
    
    # [NOTE] Mousewheel scrolling is handled by the global handler in __init__

    
    self.entry_inner_frame.columnconfigure(0, weight=1)
    self.entry_inner_frame.rowconfigure(0, weight=1)
    self.master_form_panel = ttk.Frame(self.entry_inner_frame)
    self.master_form_panel.grid(row=0, column=0, sticky='nsew', padx=5, pady=5)
    self.daily_entry_notebook = ttk.Notebook(self.master_form_panel)
    self.daily_entry_notebook.pack(fill='both', expand=True)
    inspection_page = ttk.Frame(self.daily_entry_notebook)
    self.daily_method_page = ttk.Frame(self.daily_entry_notebook)
    workers_page = ttk.Frame(self.daily_entry_notebook)
    self.daily_entry_notebook.add(inspection_page, text='검사 정보')
    self.daily_entry_notebook.add(self.daily_method_page, text='검사방법 상세')
    self.daily_entry_notebook.add(workers_page, text='작업자')
    self.daily_method_page.columnconfigure(0, weight=1)
    self.daily_method_page.columnconfigure(1, weight=1)
    workers_page.columnconfigure(0, weight=1)
    form_content = ttk.Frame(inspection_page, padding=10)
    form_content.grid(row=0, column=0, sticky='nw')
    inspection_page.columnconfigure(1, weight=1)
    inspection_page.rowconfigure(0, weight=1)
    for c in range(4):
        form_content.columnconfigure(c, weight=0)

    # Row 0: 발주처, 시공사, 현장명, 날짜
    ttk.Label(common_frame, text="발주처:").grid(row=0, column=0, padx=(5, 0), pady=1, sticky='e')
    client_container = ttk.Frame(common_frame)
    client_container.grid(row=0, column=1, padx=(2, 8), pady=1, sticky='w')
    self.cb_daily_client = ttk.Combobox(client_container, width=18, values=['한국지역난방공사', '한국지역난방공사 중앙지사'])
    self.cb_daily_client.set('한국지역난방공사')
    self.cb_daily_client.pack(side='left')

    ttk.Label(common_frame, text="시공사:").grid(row=0, column=2, padx=(5, 0), pady=1, sticky='e')
    co_container = ttk.Frame(common_frame)
    co_container.grid(row=0, column=3, padx=(2, 8), pady=1, sticky='w')
    self.cb_daily_company = ttk.Combobox(co_container, width=18, values=self.companies)
    self.cb_daily_company.pack(side='left')
    btn_company_mgr = tk.Button(co_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                               command=lambda: self.open_list_management_dialog('companies', target_cb=self.cb_daily_company))
    btn_company_mgr.pack(side='left', padx=(2, 0))

    ttk.Label(common_frame, text="현장명:").grid(row=0, column=4, padx=(5, 0), pady=1, sticky='e')
    site_container = ttk.Frame(common_frame)
    site_container.grid(row=0, column=5, padx=(2, 8), pady=1, sticky='w')
    self.cb_daily_site = ttk.Combobox(site_container, width=16, values=self.sites)
    self.cb_daily_site.pack(side='left')
    btn_site_mgr = tk.Button(site_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                            command=lambda: self.open_list_management_dialog('sites', target_cb=self.cb_daily_site))
    btn_site_mgr.pack(side='left', padx=(2, 0))

    def _on_daily_company_selected(event=None):
        comp = self.cb_daily_company.get().strip()
        if not comp or comp == '전체':
            self.cb_daily_site['values'] = self.sites
        elif hasattr(self, 'daily_usage_df') and not self.daily_usage_df.empty:
            co_col = '업체명' if '업체명' in self.daily_usage_df.columns else ('Company' if 'Company' in self.daily_usage_df.columns else None)
            site_col = '현장' if '현장' in self.daily_usage_df.columns else ('Site' if 'Site' in self.daily_usage_df.columns else None)
            if co_col and site_col:
                matched_sites = sorted(set(self.daily_usage_df[self.daily_usage_df[co_col] == comp][site_col].dropna().astype(str).str.strip().unique()))
                matched_sites = [s for s in matched_sites if s and s != 'nan']
                self.cb_daily_site['values'] = matched_sites or self.sites
            else:
                self.cb_daily_site['values'] = self.sites
        else:
            self.cb_daily_site['values'] = self.sites

    self.cb_daily_company.bind('<<ComboboxSelected>>', _on_daily_company_selected, add='+')

    # 날짜
    from site_apps.central.src.views.date_controls import day_navigation
    from site_apps.central.src.views.daily_date_context import move_daily_date
    ttk.Label(common_frame, text="날짜:").grid(row=1, column=0, padx=(5, 0), pady=2, sticky='e')
    dates = ttk.Frame(common_frame)
    dates.grid(row=1, column=2, columnspan=4, sticky='w', padx=2, pady=2)
    from tkcalendar import DateEntry
    self.ent_daily_date = DateEntry(common_frame, width=13, background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd', locale='ko_KR', state='readonly')
    self.ent_daily_date.grid(row=1, column=1, padx=(2, 8), pady=1, sticky='w')
    day_navigation(dates, lambda days: move_daily_date(self, days)).pack(side='left')
    from site_apps.central.src.views.calendar_work_summary import CalendarWorkSummary
    self.daily_calendar_summary = CalendarWorkSummary(self.ent_daily_date, self)
    ttk.Label(dates, text='달력의 초록색은 저장된 작업', foreground='#2E7D32',
              font=('맑은 고딕', 10)).pack(side='left', padx=5)

    ttk.Label(form_content, text="주 장비:").grid(row=1, column=2, padx=(5, 0), pady=1, sticky='e')
    equip_container = ttk.Frame(form_content)
    equip_container.grid(row=1, column=3, padx=(2, 5), pady=1, sticky='w')
    
    self.ent_daily_equip = ttk.Entry(equip_container, width=28)
    self.ent_daily_equip.pack(side='left', fill='x', expand=True)
    
    # Link to the old variable name to avoid breaking other parts of the code
    self.cb_daily_equip = self.ent_daily_equip 
    
    # [MODERN] Place the search button INSIDE the entry widget at the right end
    btn_equip_search = tk.Button(self.ent_daily_equip, text="🔍", font=('Arial', 8), 
                                bd=0, bg='white', cursor='hand2',
                                command=self.open_equipment_search_dialog)
    btn_equip_search.place(relx=1.0, x=-2, rely=0.5, anchor='e', width=18, height=18)

    from site_apps.central.src.aux_equipment import add_selector, bind_main_selector
    bind_main_selector(equip_container, self, self.ent_daily_equip)
    
    btn_equip_mgr = tk.Button(equip_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                             command=lambda: self.open_list_management_dialog('equipments', target_cb=self.ent_daily_equip))
    btn_equip_mgr.pack(side='left', padx=(2, 0))

    self.daily_aux_equipment_var = tk.StringVar(value='')
    ttk.Label(form_content, text="보조장비:").grid(row=2, column=2, padx=(5, 0), pady=1, sticky='e')
    add_selector(form_content, self, self.daily_aux_equipment_var, width=28).grid(
        row=2, column=3, padx=(2, 5), pady=1, sticky='w')

    # Row 2: 품목명
    ttk.Label(form_content, text="자재명:").grid(row=1, column=0, padx=(5, 0), pady=1, sticky='e')
    mat_container = ttk.Frame(form_content)
    mat_container.grid(row=1, column=1, padx=(2, 5), pady=1, sticky='w')
    
    self.cb_daily_material = ttk.Entry(mat_container, width=25)
    self.cb_daily_material.pack(side='left')
    
    # [MODERN] Place the search button INSIDE the entry
    btn_material_search = tk.Button(self.cb_daily_material, text="🔍", font=('Arial', 8), 
                                   bd=0, bg='white', cursor='hand2',
                                   command=lambda: self.open_material_search_dialog(target_form='daily_usage'))
    btn_material_search.place(relx=1.0, x=-2, rely=0.5, anchor='e', width=18, height=18)
    
    btn_material_mgr = tk.Button(mat_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                                command=lambda: self.open_list_management_dialog('materials', target_cb=self.cb_daily_material))
    btn_material_mgr.pack(side='left', padx=(2, 0))

    # Left column stays consecutive; the right column groups the two equipment fields.
    ttk.Label(form_content, text="방법:").grid(row=2, column=0, padx=(5, 0), pady=1, sticky='e')
    self.cb_daily_test_method = ttk.Combobox(form_content, width=15, values=[' ', 'RT', 'PAUT', 'UT', 'MT', 'PT', 'ETC'])
    self.cb_daily_test_method.grid(row=2, column=1, padx=(2, 10), pady=1, sticky='w')
    ttk.Label(form_content, text='방법별 선택 목록 · 방법 변경 시 기존 선택은 유지되므로 확인해주세요.',
              foreground='#725500').grid(row=8, column=0, columnspan=4, sticky='w', padx=5, pady=6)
    
    ttk.Label(form_content, text="검사품명:").grid(row=3, column=2, padx=(5, 0), pady=1, sticky='e')
    insp_container = ttk.Frame(form_content)
    insp_container.grid(row=3, column=3, padx=(2, 5), pady=1, sticky='w')
    self.ent_daily_inspection_item = ttk.Entry(insp_container, width=15)
    self.ent_daily_inspection_item.pack(side='left')
    
    btn_insp_item_mgr = tk.Button(insp_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                                 command=lambda: self.open_list_management_dialog('test_items', target_cb=self.ent_daily_inspection_item))
    btn_insp_item_mgr.pack(side='left', padx=(2, 0))

    # Row 4: 수량, 단위
    ttk.Label(form_content, text="수량:").grid(row=3, column=0, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_test_amount = ttk.Entry(form_content, width=15)
    self.ent_daily_test_amount.grid(row=3, column=1, padx=(2, 10), pady=1, sticky='w')
    
    ttk.Label(form_content, text="단위:").grid(row=4, column=2, padx=(5, 0), pady=1, sticky='e')
    unit_container = ttk.Frame(form_content)
    unit_container.grid(row=4, column=3, padx=(2, 5), pady=1, sticky='w')
    self.cb_daily_unit = ttk.Combobox(unit_container, width=12, values=self.daily_units)
    self.cb_daily_unit.pack(side='left')
    
    btn_unit_mgr = tk.Button(unit_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                            command=lambda: self.open_list_management_dialog('daily_units', target_cb=self.cb_daily_unit))
    btn_unit_mgr.pack(side='left', padx=(2, 0))

    # Row 5: 단가, 출장비
    ttk.Label(form_content, text="단가:").grid(row=4, column=0, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_unit_price = ttk.Entry(form_content, width=15)
    self.ent_daily_unit_price.grid(row=4, column=1, padx=(2, 10), pady=1, sticky='w')

    ttk.Label(form_content, text="출장비:").grid(row=5, column=2, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_travel_cost = ttk.Entry(form_content, width=15)
    self.ent_daily_travel_cost.grid(row=5, column=3, padx=(2, 5), pady=1, sticky='w')

    # Row 6: 적용코드, 성적서번호
    ttk.Label(form_content, text="적용코드:").grid(row=5, column=0, padx=(5, 0), pady=1, sticky='e')
    app_container = ttk.Frame(form_content)
    app_container.grid(row=5, column=1, padx=(2, 10), pady=1, sticky='w')
    self.ent_daily_applied_code = ttk.Entry(app_container, width=20)
    self.ent_daily_applied_code.pack(side='left')
    
    btn_app_code_mgr = tk.Button(app_container, text="⚙️ 관리", font=('Malgun Gothic', 8), bd=0, bg=self.theme_bg, fg='blue', cursor='hand2',
                                command=lambda: self.open_list_management_dialog('applied_codes', target_cb=self.ent_daily_applied_code))
    btn_app_code_mgr.pack(side='left', padx=(2, 0))

    ttk.Label(form_content, text="성적서번호:").grid(row=6, column=2, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_report_no = ttk.Entry(form_content, width=18)
    self.ent_daily_report_no.grid(row=6, column=3, padx=(2, 5), pady=1, sticky='w')

    # Row 7: 비고, 일식
    ttk.Label(form_content, text="비고:").grid(row=6, column=0, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_note = ttk.Entry(form_content, width=15)
    self.ent_daily_note.grid(row=6, column=1, padx=(2, 10), pady=1, sticky='w')

    ttk.Label(form_content, text="일식:").grid(row=7, column=2, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_meal_cost = ttk.Entry(form_content, width=15)
    self.ent_daily_meal_cost.grid(row=7, column=3, padx=(2, 5), pady=1, sticky='w')

            # Row 8: 검사비
    ttk.Label(form_content, text="검사비:").grid(row=7, column=0, padx=(5, 0), pady=1, sticky='e')
    self.ent_daily_test_fee = ttk.Entry(form_content, width=15)
    self.ent_daily_test_fee.grid(row=7, column=1, padx=(2, 10), pady=1, sticky='w')

    # --- NDT 자동 산출 패널 ---
    self.ndt_calc_frame = ttk.LabelFrame(self.daily_method_page, text="NDT 상세 조건 및 자동 계산", padding=5)
    self.ndt_calc_frame.grid(row=0, column=0, sticky='new', padx=5, pady=5)
    self.ndt_calc_frame.grid_remove() # 기본 숨김

    self.ndt_work_time_var = tk.StringVar(value="일반")
    self.ndt_loc_type_var = tk.StringVar(value="열수송관")
    self.ndt_source_var = tk.StringVar(value="Ir-192 또는 Se-75 (1.0)")
    self.ndt_thickness_var = tk.StringVar(value="15mm 이하 (1.0)")
    self.ndt_pipe_var = tk.StringVar(value="250mm 초과 [10인치 이상] (1.0)")
    self.ndt_overhead_var = tk.DoubleVar(value=110.0)
    self.ndt_tech_var = tk.DoubleVar(value=20.0)
    self.ndt_ori_joint_var = tk.StringVar(value="")
    self.ndt_ori_qty_var = tk.StringVar(value="")
    self.ndt_rep_joint_var = tk.StringVar(value="")
    self.ndt_rep_qty_var = tk.StringVar(value="")
    self.ndt_rej_joint_var = tk.StringVar(value="")
    self.ndt_report_pipe_var = tk.StringVar(value="")

    row0 = ttk.Frame(self.ndt_calc_frame)
    row0.pack(fill='x', pady=2)
    ttk.Label(row0, text="구분:").pack(side='left')
    base_locations = ("열수송관", "핫태핑")
    pad_locations = ("PAD", "PAD(C심)", "PAD(L심)", "PAD(CAP)")
    location_box = ttk.Combobox(row0, textvariable=self.ndt_loc_type_var, values=base_locations, width=18, state="readonly")
    location_box.pack(side='left', padx=2)
    ttk.Label(row0, text="  작업형태:").pack(side='left', padx=(5,0))
    for t in ["일반", "야간", "휴일"]:
        ttk.Radiobutton(row0, text=t, value=t, variable=self.ndt_work_time_var).pack(side='left', padx=2)

    from site_apps.central.src.hot_tapping import LENGTHS, STAGES, inspection_length
    self.hot_tap_stage_var = tk.StringVar(value='1차')
    self.hot_tap_size_var = tk.StringVar(value='600A')
    self.hot_tap_location_var = tk.StringVar()
    self.hot_tap_parts_var = tk.StringVar()
    hot_row = ttk.Frame(self.ndt_calc_frame)
    for label, var, values, width in (
        ('검사 차수:', self.hot_tap_stage_var, list(STAGES), 5),
        (' 관경(A):', self.hot_tap_size_var, [f'{n}A' for n in LENGTHS], 7),
        (' 개소명/번호:', self.hot_tap_location_var, None, 14)):
        ttk.Label(hot_row, text=label).pack(side='left')
        widget = ttk.Combobox(hot_row, textvariable=var, values=values, state='readonly', width=width) if values else ttk.Entry(hot_row, textvariable=var, width=width)
        widget.pack(side='left')
    hot_parts = ttk.Label(self.ndt_calc_frame, textvariable=self.hot_tap_parts_var)

    def _sync_pad_from_work_log(silent=False):
        try:
            from site_apps.central.src.data_sync import get_history_path
            p = get_history_path()
            if not p or not os.path.exists(p):
                return None, None
            with open(p, 'r', encoding='utf-8') as f:
                hist = json.load(f)

            cur_date = str(self.ent_daily_date.get()).strip()
            day_data = hist.get(cur_date, {})
            ndt_results = day_data.get('ndt_results', [])

            ndt_type = self.cb_daily_test_method.get().strip().upper() or 'MT'
            selected_loc = self.ndt_loc_type_var.get().strip()

            from collections import OrderedDict
            grouped = OrderedDict()
            for r in ndt_results:
                method = str(r.get('검사방법', '')).strip().upper()
                work_type = str(r.get('작업구분', '')).strip()
                if method == ndt_type and work_type.startswith('PAD'):
                    if selected_loc not in ('PAD', '') and work_type != selected_loc:
                        continue
                    pipe = str(r.get('관경', '')).strip()
                    if pipe and pipe.isdigit():
                        pipe += 'A'
                    joint = str(r.get('Joint No.', '')).strip()
                    sec = str(r.get('구간', '')).strip()
                    shift = str(r.get('근무구분', '')).strip() or '주간'
                    length_val = r.get(ndt_type, '')
                    try:
                        val = float(str(length_val).replace(',', '').strip())
                    except (ValueError, TypeError):
                        val = 0.0

                    key = (work_type, pipe, shift)
                    if key not in grouped:
                        grouped[key] = {
                            'work_type': work_type,
                            'pipe_size': pipe,
                            'method': method,
                            'shift': shift,
                            'points': 0,
                            'quantity': 0.0,
                            'joints': [],
                            'sections': []
                        }
                    grouped[key]['points'] += 1
                    grouped[key]['quantity'] += val
                    if joint and joint not in grouped[key]['joints']:
                        grouped[key]['joints'].append(joint)
                    if sec and sec not in grouped[key]['sections']:
                        grouped[key]['sections'].append(sec)

            if grouped:
                total_len = sum(g['quantity'] for g in grouped.values())
                total_joints = sum(g['points'] for g in grouped.values())
                self.ndt_ori_joint_var.set(str(total_joints))
                self.ndt_ori_qty_var.set(f"{total_len:.4f}")
                self.ent_daily_test_amount.delete(0, tk.END)
                self.ent_daily_test_amount.insert(0, f"{total_len:.4f}")

                # 세부내역 문자열 구성 및 비고(ent_daily_note) 자동 반영
                parts = []
                summary_parts = []
                for (wt, pipe, shift), g in grouped.items():
                    pipe_disp = f" {pipe}" if pipe else ""
                    parts.append(f"{wt}{pipe_disp}: {g['points']}개소({g['quantity']:.4f}m)")
                    summary_parts.append(f"{wt}{pipe_disp}:{g['points']}")

                breakdown_str = "[PAD 세부내역] " + " / ".join(parts)
                cur_note = self.ent_daily_note.get().strip() if hasattr(self, 'ent_daily_note') else ''
                if not cur_note or cur_note.startswith('[PAD 세부내역]'):
                    self.ent_daily_note.delete(0, tk.END)
                    self.ent_daily_note.insert(0, breakdown_str)

                self._last_pad_synced_breakdown = list(grouped.values())

                if hasattr(self, 'lbl_ndt_calc_result'):
                    self.lbl_ndt_calc_result.config(
                        text=f"📋 작업일보 {selected_loc} 연동: {total_len:.4f}m ({total_joints}건 - {', '.join(summary_parts)})",
                        foreground="#047857"
                    )
                return total_len, total_joints
        except Exception as e:
            print("Error syncing PAD from work log:", e)
        return None, None

    def update_hot_panel(*_):
        loc = self.ndt_loc_type_var.get()
        if loc == '핫태핑':
            hot_row.pack(fill='x', pady=2)
            hot_parts.pack(fill='x')
            self.hot_tap_parts_var.set(STAGES[self.hot_tap_stage_var.get()] + ' (1개소 기준)')
        else:
            hot_row.pack_forget()
            hot_parts.pack_forget()
        if loc.startswith('PAD') and self.cb_daily_test_method.get().strip() in ('MT', 'PT'):
            _sync_pad_from_work_log()
    self.ndt_loc_type_var.trace_add('write', update_hot_panel)
    self.hot_tap_stage_var.trace_add('write', update_hot_panel)

    row1 = ttk.Frame(self.ndt_calc_frame)
    row1.pack(fill='x', pady=2)
    ttk.Label(row1, text="조건1:").pack(side='left', padx=(0,0))
    self.cb_ndt_cond1 = ttk.Combobox(row1, textvariable=self.ndt_source_var, width=22, state='readonly')
    self.cb_ndt_cond1.pack(side='left', padx=2)
    ttk.Label(row1, text="  조건2:").pack(side='left', padx=(5,0))
    self.cb_ndt_cond2 = ttk.Combobox(row1, textvariable=self.ndt_thickness_var, width=22, state='readonly')
    self.cb_ndt_cond2.pack(side='left', padx=2)

    row2 = ttk.Frame(self.ndt_calc_frame)
    row2.pack(fill='x', pady=2)
    ttk.Label(row2, text="보고서용 관경(Inch):").pack(side='left', padx=(0,0))
    def _pipe_size_sort_key(value):
        """관경 문자열을 숫자 크기로 정렬하기 위한 키를 반환한다."""
        match = re.search(r"\d+(?:\.\d+)?", str(value))
        return float(match.group()) if match else -1.0

    report_pipe_values = sorted(
        getattr(self, 'SIZE_LENGTH', {}).keys(),
        key=_pipe_size_sort_key,
        reverse=True,
    )
    self.cb_ndt_report_pipe = ttk.Combobox(row2, textvariable=self.ndt_report_pipe_var, width=10, values=report_pipe_values)
    self.cb_ndt_report_pipe.pack(side='left', padx=2)
    ttk.Label(row2, text="  제경비율(%):").pack(side='left', padx=(5,0))
    ttk.Entry(row2, textvariable=self.ndt_overhead_var, width=5).pack(side='left')
    ttk.Label(row2, text=" 기술료율(%):").pack(side='left', padx=(5,0))
    ttk.Entry(row2, textvariable=self.ndt_tech_var, width=5).pack(side='left')
    
    row3 = ttk.Frame(self.ndt_calc_frame)
    row3.pack(fill='x', pady=2)
    ttk.Label(row3, text="[ORI] 조인트:").pack(side='left', padx=(0,0))
    ttk.Entry(row3, textvariable=self.ndt_ori_joint_var, width=5).pack(side='left', padx=2)
    ttk.Label(row3, text=" 물량:").pack(side='left', padx=(0,0))
    ttk.Entry(row3, textvariable=self.ndt_ori_qty_var, width=5).pack(side='left', padx=2)
    ttk.Label(row3, text="  [REP] 조인트:").pack(side='left', padx=(5,0))
    ttk.Entry(row3, textvariable=self.ndt_rep_joint_var, width=5).pack(side='left', padx=2)
    ttk.Label(row3, text=" 물량:").pack(side='left', padx=(0,0))
    rep_entry = ttk.Entry(row3, textvariable=self.ndt_rep_qty_var, width=9)
    rep_entry.pack(side='left', padx=2)

    def edit_rep_total(*_):
        value = self.ndt_rep_qty_var.get().strip()
        if (self.cb_daily_test_method.get().strip().upper() != 'PAUT'
                or value == getattr(self, '_paut_auto_rep', None)):
            return
        self._paut_auto_rep = None
        if value and self.ndt_rep_joint_var.get().strip():
            try:
                float(value)
            except ValueError:
                return
            _calculate_ndt_fee()

    self.ndt_rep_qty_var.trace_add('write', edit_rep_total)
    
    row4 = ttk.Frame(self.ndt_calc_frame)
    row4.pack(fill='x', pady=2)
    ttk.Label(row4, text="당일 불량(REJ)수 (RT: 매):").pack(side='left', padx=(0,0))
    ttk.Entry(row4, textvariable=self.ndt_rej_joint_var, width=5).pack(side='left', padx=2)
    ttk.Label(row4, text='RT 총 물량 = ORI 매수 · REJ는 그중 불량매수 · REP 별도').pack(side='left', padx=5)

    row5 = ttk.Frame(self.ndt_calc_frame)
    row5.pack(fill='x', pady=3)
    self.lbl_ndt_calc_result = ttk.Label(row5, text="", font=('Malgun Gothic', 9, 'bold'), foreground="#047857")
    self.lbl_ndt_calc_result.pack(side='left', padx=5)
    ttk.Button(row5, text="👉 검사정보 확인", command=lambda: self.daily_entry_notebook.select(0), width=0).pack(side='right', padx=5)

    def _calculate_ndt_fee():
        try:
            from site_apps.central.src.ndt_billing_tab import MATERIAL_COST, LABOR_COST
            ndt_type = self.cb_daily_test_method.get().strip().upper()
            work_time = self.ndt_work_time_var.get()
            if self.ndt_loc_type_var.get() == '핫태핑' and ndt_type not in ('MT', 'PT'):
                raise ValueError('핫태핑 길이표는 MT/PT 검사에 적용됩니다.')
            
            # --- 수량(Usage) 자동 산출 로직 추가 ---
            if ndt_type in ('PAUT', 'PT', 'MT', 'RT'):
                pipe_val = getattr(self, 'ndt_report_pipe_var').get().strip().upper()
                if pipe_val and pipe_val.isdigit():
                    pipe_val += 'A'
                
                size_lookup = getattr(self, 'SIZE_LENGTH', {})
                is_hot = self.ndt_loc_type_var.get() == '핫태핑'
                is_pad = ndt_type in ('MT', 'PT') and str(self.ndt_loc_type_var.get()).startswith('PAD')

                if is_pad:
                    pad_len, pad_j = _sync_pad_from_work_log(silent=True)
                    if pad_len is not None and pad_len > 0:
                        calculated_qty = pad_len
                    else:
                        try:
                            calculated_qty = float(self.ndt_ori_qty_var.get().replace(',', ''))
                        except (ValueError, TypeError):
                            raise ValueError("PAD 검사 수량을 숫자로 입력하세요 (MT/PT는 m 단위).")
                    self.ent_daily_test_amount.delete(0, tk.END)
                    self.ent_daily_test_amount.insert(0, f"{calculated_qty:.4f}")
                elif is_hot:
                    from site_apps.central.src.hot_tapping import inspection_length
                    length = inspection_length(self.hot_tap_size_var.get(), self.hot_tap_stage_var.get())
                    total_joints = 0.0
                    ori_str = getattr(self, 'ndt_ori_joint_var').get().strip().replace(',', '')
                    if ori_str:
                        try:
                            j = float(ori_str)
                            total_joints += j
                            getattr(self, 'ndt_ori_qty_var').set(f"{j * length:g}" if ndt_type == 'RT' else f"{j * length:.4f}")
                        except ValueError: pass
                    rep_str = getattr(self, 'ndt_rep_joint_var').get().strip().replace(',', '')
                    if rep_str:
                        try:
                            j = float(rep_str)
                            total_joints += j
                            getattr(self, 'ndt_rep_qty_var').set(f"{j * length:g}" if ndt_type == 'RT' else f"{j * length:.4f}")
                        except ValueError: pass
                    if total_joints > 0:
                        calculated_qty = total_joints * length
                        self.ent_daily_test_amount.delete(0, tk.END)
                        self.ent_daily_test_amount.insert(0, f"{calculated_qty:.4f}")
                else:
                    from site_apps.central.src.services.inspection_quantity import quantity_per_joint
                    length = quantity_per_joint(ndt_type, pipe_val, size_lookup)
                    if length is not None and ndt_type == 'PAUT':
                        from site_apps.central.src.services.inspection_quantity import paut_total
                        calculated_qty = paut_total(self, length)
                        if self.ndt_ori_joint_var.get().strip() or self.ndt_rep_joint_var.get().strip():
                            self.ent_daily_test_amount.delete(0, tk.END)
                            self.ent_daily_test_amount.insert(0, f'{calculated_qty:.4f}')
                    elif length is not None:
                        total_joints = 0.0
                        ori_str = getattr(self, 'ndt_ori_joint_var').get().strip().replace(',', '')
                        if ori_str:
                            try:
                                j = float(ori_str)
                                total_joints += j
                                getattr(self, 'ndt_ori_qty_var').set(f"{j * length:g}" if ndt_type == 'RT' else f"{j * length:.4f}")
                            except ValueError: pass
                        rep_str = getattr(self, 'ndt_rep_joint_var').get().strip().replace(',', '')
                        if rep_str:
                            try:
                                j = float(rep_str)
                                total_joints += j
                                getattr(self, 'ndt_rep_qty_var').set(f"{j * length:g}" if ndt_type == 'RT' else f"{j * length:.4f}")
                            except ValueError: pass
                        if total_joints > 0:
                            calculated_qty = total_joints * length
                            if ndt_type == 'RT':
                                calculated_qty = float(self.ndt_ori_qty_var.get() or 0)
                            self.ent_daily_test_amount.delete(0, tk.END)
                            self.ent_daily_test_amount.insert(0, f"{calculated_qty:g}" if ndt_type == 'RT' else f"{calculated_qty:.4f}")
            # ---------------------------------------
            
            qty_str = self.ent_daily_test_amount.get().replace(',','')
            if not qty_str: return
            qty = float(qty_str)
            
            factor = 1.0
            if ndt_type == "RT":
                if "1.3" in self.ndt_source_var.get(): factor *= 1.3
                if "1.4" in self.ndt_thickness_var.get(): factor *= 1.4
                elif "2.2" in self.ndt_thickness_var.get(): factor *= 2.2
            elif ndt_type == "UT":
                pipe_val = self.ndt_pipe_var.get()
                if "1.2" in pipe_val: factor *= 1.2
                elif "1.4" in pipe_val: factor *= 1.4
                elif "1.7" in pipe_val: factor *= 1.7
                elif "2.0" in pipe_val: factor *= 2.0
                if "1.2" in self.ndt_thickness_var.get(): factor *= 1.2
            elif ndt_type == "PT":
                if "1.2" in self.ndt_pipe_var.get(): factor *= 1.2
                elif "1.4" in self.ndt_pipe_var.get(): factor *= 1.4
            
            adj_qty = qty * factor
            mat_type = self.cb_daily_material.get().strip().lower()
            billing_key = ndt_type
            if ndt_type == "RT":
                # 중앙지사 계약은 RT 필름 규격별로 단가가 구분된다.
                billing_key = 'RT_3 1/3 x 6"' if "6" in mat_type and "12" not in mat_type else 'RT_3 1/3 x 12"'
            elif ndt_type == "PT":
                billing_key = "PT_PT"
            elif ndt_type == "MT":
                billing_key = "MT_MT"
            elif ndt_type == "PAUT":
                paut_cond = self.ndt_pipe_var.get().split('(')[0].strip()
                billing_key = f"PAUT_{paut_cond}"

            # 신규 중앙지사 계약 키를 우선 사용하고, UT 등 기존 항목은
            # 과거 설정 키도 계속 읽을 수 있도록 검사방법명으로 보완한다.
            mat_unit_cost = MATERIAL_COST.get(billing_key, MATERIAL_COST.get(ndt_type, 0))
            
            total_mat = int(qty * mat_unit_cost)
            
            loc_type_val = self.ndt_loc_type_var.get().strip()
            # 화면 명칭은 계약 명칭인 '열수송관'으로 표시하되,
            # 기존 단가 설정 파일의 '열배관' 키와 호환한다.
            contract_loc = get_contract_labor_location(loc_type_val, ndt_type)
            
            if contract_loc in LABOR_COST:
                labor_rates = LABOR_COST[contract_loc].get(work_time, {})
                lab_unit = labor_rates.get(billing_key, labor_rates.get(ndt_type, 0))
            else:
                # 과거 설정 파일의 작업형태 최상위 구조도 호환한다.
                labor_rates = LABOR_COST.get(work_time, {})
                lab_unit = labor_rates.get(billing_key, labor_rates.get(ndt_type, 0))
                
            import math
            try:
                overhead_rate = float(self.ndt_overhead_var.get()) / 100
                if math.isnan(overhead_rate): overhead_rate = 0.0
            except:
                overhead_rate = 0.0
            try:
                tech_rate = float(self.ndt_tech_var.get()) / 100
                if math.isnan(tech_rate): tech_rate = 0.0
            except:
                tech_rate = 0.0
                
            # [FIX] Calculate fixed base unit price first to prevent 1-won fluctuations
            base_mat = mat_unit_cost
            base_lab = int(factor * lab_unit)
            base_overhead = int(base_lab * overhead_rate)
            base_tech = int((base_lab + base_overhead) * tech_rate)
            
            unit_price = base_mat + base_lab + base_overhead + base_tech
            subtotal = int(qty * unit_price)
            
            # Store proportional totals for internal logs
            total_mat = int(qty * base_mat)
            total_lab = int(qty * base_lab)
            overhead = int(qty * base_overhead)
            tech = int(qty * base_tech)
            
            self.ent_daily_unit_price.delete(0, tk.END)
            self.ent_daily_unit_price.insert(0, f"{unit_price:,.0f}")
            
            self.ent_daily_test_fee.delete(0, tk.END)
            self.ent_daily_test_fee.insert(0, f"{subtotal:,.0f}")

            if hasattr(self, 'lbl_ndt_calc_result'):
                self.lbl_ndt_calc_result.config(
                    text=f"⚡ 산출 완료: 단가 {unit_price:,.0f}원 | 수량 {qty:g} | 검사비 {subtotal:,.0f}원 (검사정보 탭 반영)",
                    foreground="#1d4ed8"
                )
            
            self._last_ndt_factor = factor
            self._last_ndt_adj_qty = adj_qty
            self._last_ndt_mat_cost = total_mat
            self._last_ndt_lab_cost = total_lab
            self._last_ndt_overhead = overhead
            self._last_ndt_tech = tech
            
        except Exception as e:
            import traceback; traceback.print_exc()

    self._calculate_daily_ndt_fee = _calculate_ndt_fee
    ttk.Button(row2, text="⚡ 자동 산출", command=_calculate_ndt_fee, style="Warning.TButton").pack(side='right', padx=5)

    def on_batch_pipe_change(*_):
        # Report diameter also determines the PAUT contract bracket.
        if self.cb_daily_test_method.get().strip().upper() != 'PAUT':
            return
        pipe = self.ndt_report_pipe_var.get().strip().upper().removesuffix('A')
        brackets = {250: '250A', 200: '200A', 150: '150A-125A', 125: '150A-125A'}
        if pipe.isdigit():
            size = int(pipe)
            bracket = '300A 이상' if size >= 300 else brackets.get(size, '100A 이하' if size <= 100 else None)
            if bracket:
                self.ndt_pipe_var.set(f'{bracket} (1.0)')
                _calculate_ndt_fee()
    self.ndt_report_pipe_var.trace_add('write', on_batch_pipe_change)

    
    # Restore focus transitions and defaults
    self.ent_daily_inspection_item.insert(0, "Piping")
    self.ent_daily_inspection_item.bind('<Return>', lambda e: self.ent_daily_test_amount.focus_set())
    self.cb_daily_unit.set('매')
    self.ndt_work_time_var.set("일반")
    self.ndt_source_var.set("Ir-192 또는 Se-75 (1.0)")
    self.ndt_thickness_var.set("15mm 이하 (1.0)")
    self.ndt_pipe_var.set("250mm 초과 [10인치 이상] (1.0)")
    self.ndt_overhead_var.set(110.0)
    self.ndt_tech_var.set(20.0)
    self.ndt_calc_frame.grid_remove()
    self.cb_daily_unit.bind('<Return>', lambda e: self.ent_daily_unit_price.focus_set())
    self.cb_daily_unit.bind('<<ComboboxSelected>>', lambda e: self.ent_daily_unit_price.focus_set())
    self.ent_daily_applied_code.insert(0, "KS")
    self.ent_daily_applied_code.bind('<Return>', lambda e: self.ent_daily_report_no.focus_set())
    self.ent_daily_report_no.bind('<Return>', lambda e: self.ent_daily_note.focus_set())
    self.ent_daily_note.bind('<Return>', lambda e: self.ent_daily_travel_cost.focus_set())
    self.ent_daily_meal_cost.insert(0, "0")
    self.ent_daily_meal_cost.bind('<Return>', lambda e: self.ent_daily_test_fee.focus_set())
    
    def on_method_select_focus(e):
        self.root.after(10, self.ent_daily_inspection_item.focus_set)
    self.cb_daily_test_method.bind('<<ComboboxSelected>>', on_method_select_focus, add='+')
    self.cb_daily_test_method.bind('<Return>', on_method_select_focus, add='+')
    
    def on_method_change_auto_unit_logic(e):
        method = self.cb_daily_test_method.get().strip()
        location_box.configure(values=base_locations + pad_locations if method in ('MT', 'PT') else base_locations)
        leaving_pad = method not in ('MT', 'PT') and self.ndt_loc_type_var.get().startswith('PAD')
        if leaving_pad:
            self.ndt_loc_type_var.set('열수송관')
        # Refresh choices only: restored records and current input are never erased.
        if isinstance(self.cb_daily_material, ttk.Combobox):
            try:
                self.cb_daily_material.configure(values=self._get_material_candidates())
            except Exception:
                pass
        unit_map = {'RT': '매', 'UT': 'P,M,I/D', 'MT': 'P,M,I/D', 'PT': 'P,M,I/D', 'PAUT': 'M,I/D'}
        if method in unit_map: self.cb_daily_unit.set(unit_map[method])

        import sys
        if "롯데건설 바이오로직스" in sys.argv[0]:
            contract_prices = {'PT': 4200, 'MT': 4200, 'RT': 25500, 'PAUT': 18500, 'PMI': 14300, 'UT': 9300}
            if method in contract_prices:
                try:
                    self.ent_daily_unit_price.delete(0, 'end')
                    self.ent_daily_unit_price.insert(0, f"{contract_prices[method]:,}")
                except Exception:
                    pass
        
        if method in ["MT", "PT"]:
            try:
                self.ndt_frame.grid()
                self.empty_guide_frame.grid_remove() # Hide guide
            except:
                pass
        else:
            try:
                self.ndt_frame.grid_remove()
            except:
                pass

        
        if method in ["RT", "UT", "PT", "PAUT", "MT"]:
            try:
                self.ndt_calc_frame.grid(row=0, column=0, sticky='new', padx=5, pady=5)
                self.ndt_calc_frame.lift()
                self.root.after(50, self._ensure_canvas_scroll_region)
            except Exception as ex:
                print(f"Error in grid: {ex}")
            if method == "RT":
                self.rtk_grid.grid() # [NEW] Show RTK
                self.empty_guide_frame.grid_remove() # Hide guide
                self.rtk_grid.lift() # [FIX] Prevent overlay click-blocking
                self.master_form_panel.update_idletasks()
                self.cb_ndt_cond1.config(textvariable=self.ndt_source_var, values=["Ir-192 또는 Se-75 (1.0)", "X-ray 발생장치 (1.3)"])
                self.cb_ndt_cond2.config(textvariable=self.ndt_thickness_var, values=["15mm 이하 (1.0)", "15mm초과~25mm이하 (1.4)", "25mm초과~40mm이하 (2.2)"])
                self.ndt_source_var.set("Ir-192 또는 Se-75 (1.0)")
                self.ndt_thickness_var.set("15mm 이하 (1.0)")
            elif method == "UT":
                self.rtk_grid.grid_remove() # [NEW] Hide RTK
                self.empty_guide_frame.grid() # Show guide
                self.cb_ndt_cond1.config(textvariable=self.ndt_pipe_var, values=["250mm 초과 [10인치 이상] (1.0)", "200~250mm [8인치] (1.2)", "150~200mm [6인치] (1.4)", "100~150mm [4인치] (1.7)", "100mm 이하 [3인치 이하] (2.0)"])
                self.cb_ndt_cond2.config(textvariable=self.ndt_thickness_var, values=["조건없음 (1.0)"])
                self.ndt_pipe_var.set("250mm 초과 [10인치 이상] (1.0)")
                self.ndt_thickness_var.set("조건없음 (1.0)")
            elif method in ["PT", "MT"]:
                self.rtk_grid.grid_remove() # [NEW] Hide RTK
                # guide already hidden above
                self.cb_ndt_cond1.config(textvariable=self.ndt_pipe_var, values=["조건없음 (1.0)"])
                self.cb_ndt_cond2.config(textvariable=self.ndt_thickness_var, values=["조건없음 (1.0)"])
                self.ndt_pipe_var.set("조건없음 (1.0)")
                self.ndt_thickness_var.set("조건없음 (1.0)")
            elif method == "PAUT":
                self.rtk_grid.grid_remove() # [NEW] Hide RTK
                self.empty_guide_frame.grid() # Show guide
                self.cb_ndt_cond1.config(textvariable=self.ndt_pipe_var, values=["300A 이상 (1.0)", "250A (1.0)", "200A (1.0)", "150A-125A (1.0)", "100A 이하 (1.0)"])
                self.cb_ndt_cond2.config(textvariable=self.ndt_thickness_var, values=["조건없음 (1.0)"])
                self.ndt_pipe_var.set("300A 이상 (1.0)")
                self.ndt_thickness_var.set("조건없음 (1.0)")
        else:
            self.ndt_calc_frame.grid_remove()
            self.rtk_grid.grid_remove() # [NEW] Hide RTK
            try: self.empty_guide_frame.grid_remove() 
            except: pass 
        if leaving_pad and method == 'PAUT':
            self.ent_daily_test_amount.delete(0, tk.END)
            self.ent_daily_unit_price.delete(0, tk.END)
            self.ndt_ori_qty_var.set('')
            on_batch_pipe_change()
    self.cb_daily_test_method.bind('<<ComboboxSelected>>', on_method_change_auto_unit_logic, add='+')
    self.cb_daily_test_method.bind('<KeyRelease>', on_method_change_auto_unit_logic, add='+')
    
    # [ROBUST_AUTOCOMPLETE] Use standardized suggest system for Entry Form
    self._bind_combobox_word_suggest(self.cb_daily_site, lambda: sorted(list(set(self.sites))))
    self._bind_combobox_word_suggest(self.cb_daily_material, lambda: self._get_material_candidates(include_all=False))
    from site_apps.central.src.aux_equipment import equipment_candidates
    self._bind_combobox_word_suggest(self.cb_daily_equip, lambda: equipment_candidates(self, 'main'))
    self.cb_daily_equip._allow_multi = True
    self._bind_combobox_word_suggest(self.ent_daily_inspection_item, lambda: self._get_inspection_item_candidates())
    self._bind_combobox_word_suggest(self.ent_daily_applied_code, lambda: self._get_applied_code_candidates())
    
    def _get_pipe_candidates():
        base_candidates = list(getattr(self, 'SIZE_LENGTH', {}).keys())
        if not hasattr(self, 'daily_usage_df') or self.daily_usage_df.empty: 
            return sorted(base_candidates, key=_pipe_size_sort_key, reverse=True)
        
        # '관경(Inch)' 컬럼명은 인코딩 문제 방지를 위해 안전하게 처리
        pipe_col = None
        for col in self.daily_usage_df.columns:
            if 'Inch' in col or '관경' in col:
                pipe_col = col
                break
                
        if not pipe_col:
            return sorted(base_candidates, key=_pipe_size_sort_key, reverse=True)
        
        df_candidates = [str(x).strip() for x in self.daily_usage_df[pipe_col].dropna() if str(x).strip()]
        candidates = list(dict.fromkeys(base_candidates + df_candidates))
        return sorted(candidates, key=_pipe_size_sort_key, reverse=True)
    self._bind_combobox_word_suggest(self.cb_ndt_report_pipe, _get_pipe_candidates)

    # Category definitions for focus flow and loops
    ndt_materials = self.ndt_materials_all
    rtk_cats = ["센터미스", "농도", "마킹미스", "필름마크", "취급부주의", "고객불만", "코드적용 부적합", "기타", "재검사", "총계"]



    # Row 1: NDT with Multi-Company Support
    # NDT 자재 소모량 프레임 (버튼을 타이틀 위치로 이동)
    lbl_frame = ttk.Frame(self.daily_method_page)
    ttk.Label(lbl_frame, text="NDT 자재 소모량 (회사별)", font=('Arial', 9, 'bold')).pack(side='left', padx=(0, 10))
    ttk.Button(lbl_frame, text="+ 회사 추가", command=self.add_ndt_company_section, width=12).pack(side='left', padx=2)
    ttk.Button(lbl_frame, text="- 마지막 회사 삭제", command=self.remove_last_ndt_company, width=15).pack(side='left', padx=2)
    
    self.ndt_frame = ttk.LabelFrame(self.daily_method_page, labelwidget=lbl_frame)
    self.ndt_frame.grid(row=0, column=1, padx=5, pady=5, sticky='new')
    self.ndt_frame.grid_remove() # [NEW] Hide NDT frame by default
    
    # Container for company-specific NDT sections
    self.ndt_company_container = ttk.Frame(self.ndt_frame)
    self.ndt_company_container.pack(fill='x', expand=True, padx=5, pady=2)
    
    # Store NDT entries by company index: {0: {mat: entry, ...}, 1: {...}}
    self.ndt_company_entries = []
    
    # Buttons are now placed inline inside add_ndt_company_section
    
    # Add default first company section
    self.add_ndt_company_section()

    # Removed draggable container logic

    # Row 2: RTK
    self.rtk_grid = ttk.LabelFrame(self.daily_method_page, text="RTK 분류")
    self.rtk_grid.grid(row=0, column=1, padx=5, pady=5, sticky='new')
    self.rtk_grid.grid_remove() # [NEW] Hide RTK by default
    
    for c in range(0, 6, 2):
        self.rtk_grid.columnconfigure(c, uniform="rtk_labels")
        self.rtk_grid.columnconfigure(c + 1, weight=1, uniform="rtk_inputs")
    self.rtk_entries = {}
    for i, cat in enumerate(rtk_cats):
        r = i // 3; col = (i % 3) * 2
        label = 'RTK재검사(매)' if cat == '재검사' else cat
        ttk.Label(self.rtk_grid, text=f"{label}:", font=('Arial', 8)).grid(
            row=r, column=col, padx=(3, 2), pady=1, sticky='e')
        e = ttk.Entry(self.rtk_grid, width=6)
        e.grid(row=r, column=col+1, padx=(0, 8), pady=1, sticky='ew')
        self.rtk_entries[cat] = e
        
        # Focus transition to next RTK entry
        if i + 1 < len(rtk_cats) - 1: # Skip "총계" (the last one)
            next_cat = rtk_cats[i+1]
            e.bind('<Return>', lambda e, nc=next_cat: self.rtk_entries[nc].focus_set())
        elif cat != "총계": # From last editable RTK to save button container (approx)
            # We don't have a direct handle to the button, but we can focus the first worker's name
            e.bind('<Return>', lambda e: self.cb_daily_user.focus_set())
        
        # Bind auto-calculation
        if cat != "총계":
            e.bind('<KeyRelease>', lambda e: self.calculate_rtk_total())
    
    self.rtk_entries["총계"].config(state='readonly')
    # Removed draggable container logic

    # [NEW] PAUT/UT 빈 공간 채우기용 통합 안내 패널
    self.empty_guide_frame = ttk.LabelFrame(self.daily_method_page, text="PAUT / UT 검사 안내")
    self.empty_guide_frame.grid(row=0, column=1, padx=5, pady=5, sticky='new')
    self.empty_guide_frame.grid_remove() # Hide by default
    
    guide_lbl = ttk.Label(self.empty_guide_frame, text="💡 PAUT 및 UT 검사는 NDT 자재 및 RTK 입력이 필요하지 않습니다.\n(특이사항은 하단의 메모를 활용해 주세요.)", justify='center', padding=10)
    guide_lbl.pack(fill='both', expand=True)

    # [LAYOUT FIX] Removed obsolete minsize row configurations


    # [MIGRATION] Convert existing times to "익일" format and sort
    self.worktimes = self._migrate_worktimes(self.worktimes if hasattr(self, 'worktimes') else [])
    
    # Create a single container for all workers inside the master panel summerly
    workers_box_frame = ttk.Frame(workers_page)
    workers_box_frame.grid(row=0, column=0, sticky='nw', padx=5, pady=5)
    workers_box_frame.columnconfigure(0, weight=1)
    workers_box_frame.rowconfigure(2, weight=0)
    
    worker_hdr = ttk.Frame(workers_box_frame)
    worker_hdr.grid(row=0, column=0, sticky='ew', pady=(0, 2))
    ttk.Label(worker_hdr, text="당일 작업자 명단 · 현재 검사 참여자 체크", font=('Malgun Gothic', 9, 'bold')).pack(side='left')
    from site_apps.central.src.worker_selection import select_workers
    ttk.Button(worker_hdr, text='전체 참여', command=lambda: select_workers(self, True), width=9).pack(side='left', padx=3)
    ttk.Button(worker_hdr, text='전체 해제', command=lambda: select_workers(self, False), width=9).pack(side='left')
    ttk.Button(worker_hdr, text="⚙", width=2, 
               command=lambda: self.open_list_management_dialog('users')).pack(side='right')

    # One row per worker. Keep headers and fields aligned with shared widths.
    crew_columns = ((180, 1), (85, 0), (210, 0), (120, 0), (140, 0))
    crew_header = ttk.Frame(workers_box_frame)
    crew_header.grid(row=1, column=0, sticky='ew')
    crew_header_blocks = []
    for block_index in range(2):
        block = ttk.Frame(crew_header)
        block.grid(row=0, column=block_index, sticky='ew')
        crew_header_blocks.append(block)
        ttk.Label(block, text='참여', width=6, anchor='center').pack(side='left')
        titles = ttk.Frame(block, padding=2)
        titles.pack(side='left', fill='x', expand=True)
        for column, (title, (width, weight)) in enumerate(zip(
                ('작업자', '근무구분', '작업시간', 'OT 금액 (원)', '일비 (원)'), crew_columns)):
            titles.columnconfigure(column, minsize=width, weight=weight)
            ttk.Label(titles, text=title, anchor='center').grid(row=0, column=column, sticky='ew')
    crew_header_blocks[1].grid_remove()

    crew_area = ttk.Frame(workers_box_frame)
    crew_area.grid(row=2, column=0, sticky='ew')
    crew_canvas = tk.Canvas(crew_area, width=sum(width for width, _ in crew_columns) + 80,
                           height=170, highlightthickness=0, bg=self.theme_bg)
    crew_scroll = ttk.Scrollbar(crew_area, orient='vertical', command=crew_canvas.yview)
    crew_scroll.pack(side='right', fill='y')
    crew_canvas.pack(side='left', fill='x', expand=True)
    crew_canvas.configure(yscrollcommand=crew_scroll.set)
    workers_inner = ttk.Frame(crew_canvas)
    crew_window = crew_canvas.create_window((0, 0), window=workers_inner, anchor='nw')
    workers_inner.columnconfigure(0, weight=1)
    crew_canvas.bind('<Configure>', lambda event: crew_canvas.itemconfigure(crew_window, width=event.width))
    workers_inner.bind('<Configure>', lambda event: crew_canvas.configure(scrollregion=crew_canvas.bbox('all')))
    # Reserve the scrollbar width beside the headers too.
    ttk.Frame(crew_header, width=crew_scroll.winfo_reqwidth()).grid(row=0, column=2, sticky='ns')

    self.crew_summary = ttk.Label(workers_box_frame)
    self.crew_summary.grid(row=3, column=0, sticky='w', pady=3)

    def update_crew_summary(*args):
        count, total = 0, 0.0
        invalid = False
        for index in range(1, 11):
            worker = getattr(self, f'worker_group{index}', None)
            if worker is None or not worker.participation_var.get() or not worker.get_worker():
                continue
            count += 1
            try:
                amount = float(worker.get_meal().replace(',', '').strip() or '0')
                if not math.isfinite(amount) or amount < 0:
                    raise ValueError
                total += amount
            except ValueError:
                invalid = True
        suffix = ' · 일비 입력 확인 필요' if invalid else ''
        self.crew_summary.configure(text=f'참여 {count}명 · 일비 합계 {total:,.0f}원{suffix}')

    def apply_crew_values():
        source = next((getattr(self, f'worker_group{i}') for i in range(1, 11)
                       if getattr(self, f'worker_group{i}').participation_var.get()
                       and getattr(self, f'worker_group{i}').get_worker()), None)
        if source is None:
            messagebox.showinfo('일괄 적용', '참여 작업자를 먼저 선택하세요.')
            return
        if not messagebox.askyesno('일괄 적용',
                f'{source.get_worker()}의 근무구분·시간·일비를 다른 참여 작업자에게 적용할까요?'):
            return
        for i in range(1, 11):
            target = getattr(self, f'worker_group{i}')
            if not target.participation_var.get() or not target.get_worker():
                continue
            if target is not source:
                target.cb_shift.set(source.cb_shift.get())
                target.ent_worktime.set(source.ent_worktime.get())
                target.set_meal(source.get_meal())
            self.calculate_and_update_ot(target.ent_worktime.get(), target.ent_worktime)
        update_crew_summary()

    ttk.Button(worker_hdr, text='첫 참여자 기준 일괄 적용', command=apply_crew_values).pack(side='left', padx=3)

    def setup_worker_group(idx, row, col):
        # Each worker group is no longer individually draggable
        # Instead, they are sub-frames within the main workers_inner
        group_frame = ttk.Frame(workers_inner)
        participation_var = tk.BooleanVar(value=True)
        participation_check = ttk.Checkbutton(group_frame, text=f'{idx:02d}', width=6, variable=participation_var)
        participation_check.pack(side='left')
        group_frame.grid(row=row, column=col, padx=2, pady=1, sticky='ew')
        
        group = WorkerDataGroup(
            group_frame, worker_index=idx, users_list=getattr(self, 'users', []),
            enable_autocomplete=True,
            time_list=self.worktimes
        )
        # Reuse the existing data widget and bindings; only change its layout.
        fields = (group.composite, group.cb_shift, group.ent_worktime, group.ent_ot, group.ent_meal)
        for child in group.winfo_children():
            child.pack_forget()
            if child not in fields:
                child.destroy()
        for column, (field, (width, weight)) in enumerate(zip(fields, crew_columns)):
            group.columnconfigure(column, minsize=width, weight=weight)
            field.grid(row=0, column=column, sticky='ew', padx=2)
        group.cb_name.configure(width=10)
        group.ent_worktime.configure(width=16)
        group.ent_ot.configure(width=6, justify='right')
        group.ent_meal.configure(width=10, justify='right')
        group.pack(side='left', fill='x', expand=True)

        group.participation_var = participation_var

        # Store global references for all workers (1-10)
        if idx == 1:
            self.cb_daily_user = group.composite
            self.ent_worktime1 = group.ent_worktime
            self.ent_ot1 = group.ent_ot
        
        # Always set index-specific attributes for sync/data access
        setattr(self, f'worker_group{idx}', group)
        setattr(self, f'cb_daily_user{idx}', group.composite)
        setattr(self, f'ent_worktime{idx}', group.ent_worktime)
        setattr(self, f'ent_ot{idx}', group.ent_ot)
        
        # Bindings for auto-save & auto-OT
        group.bind_name('<FocusOut>', lambda e: self.auto_save_to_list(e, group.cb_name, self.users, 'users'))
        group.bind_name('<Return>', lambda e: self.auto_save_to_list(e, group.cb_name, self.users, 'users'))
        
        group.bind_time('<FocusOut>', lambda e: self.auto_save_worktime(e, group.ent_worktime, 'worktimes'))
        group.bind_time('<Return>', lambda e: self.auto_save_worktime(e, group.ent_worktime, 'worktimes'))
        
        group.bind_ot('<FocusOut>', lambda e: self.auto_save_ot(e, group.ent_ot, 'ot_times'))
        group.bind_ot('<Return>', lambda e: self.auto_save_ot(e, group.ent_ot, 'ot_times'))
        
        group.summary_vars = []
        for widget in (group.cb_name, group.ent_meal):
            value = tk.StringVar(value=widget.get())
            widget.configure(textvariable=value)
            value.trace_add('write', update_crew_summary)
            group.summary_vars.append(value)
        participation_var.trace_add('write', update_crew_summary)

        def scroll_crew(event):
            crew_canvas.yview_scroll(-1 if event.delta > 0 else 1, 'units')
            return 'break'

        def bind_crew_scroll(widget):
            widget.bind('<MouseWheel>', scroll_crew)
            for child in widget.winfo_children():
                bind_crew_scroll(child)
        bind_crew_scroll(group_frame)
        return group_frame, group

    crew_rows = [setup_worker_group(i, i - 1, 0)[0] for i in range(1, 11)]
    crew_layout = None

    def layout_workers(event=None):
        nonlocal crew_layout
        available = workers_page.winfo_width()
        if available < 2:
            return
        row_width = max(sum(width for width, _ in crew_columns) + 70,
                        max(row.winfo_reqwidth() for row in crew_rows))
        scroll_width = crew_scroll.winfo_reqwidth()
        columns = 2 if available >= row_width * 2 + 16 + scroll_width + 20 else 1
        layout = (columns, row_width)
        if layout == crew_layout:
            return
        crew_layout = layout
        for index, row in enumerate(crew_rows):
            column = index // 5 if columns == 2 else 0
            row.grid_configure(row=index % 5 if columns == 2 else index, column=column,
                               padx=(2, 18 if columns == 2 and column == 0 else 2))
        for column in range(2):
            active = column < columns
            span = row_width + (16 if columns == 2 and column == 0 else 0) if active else 0
            workers_inner.columnconfigure(column, minsize=span, weight=0)
            crew_header.columnconfigure(column, minsize=span, weight=0)
        crew_header_blocks[0].grid_configure(padx=(0, 16 if columns == 2 else 0))
        if columns == 2:
            crew_header_blocks[1].grid()
        else:
            crew_header_blocks[1].grid_remove()
        crew_canvas.configure(width=row_width * columns + (16 if columns == 2 else 0))
        crew_canvas.yview_moveto(0)
        workers_inner.update_idletasks()
        crew_canvas.configure(scrollregion=crew_canvas.bbox('all'))

    workers_page.bind('<Configure>', layout_workers, add='+')
    self.root.after_idle(layout_workers)
    update_crew_summary()

    # Removed draggable worker box logic

    # Bindings & Finalization
    calc_trigger = lambda e: self.update_daily_test_fee_calc()
    
    def on_qty_change(e):
        # The save path stores ORI/REP quantities separately.  Keep the active
        # quantity synchronized when a loaded record is edited in the main
        # quantity field; otherwise the old hidden value overwrites the edit.
        quantity = self.ent_daily_test_amount.get().strip().replace(',', '')
        inspection_type = getattr(
            self, 'ndt_inspection_type_var', tk.StringVar(value='ORI')
        ).get().strip().upper()
        if inspection_type == 'REP':
            self.ndt_rep_qty_var.set(quantity)
        else:
            self.ndt_ori_qty_var.set(quantity)
        self.update_daily_test_fee_calc()
        
    # A new date starts a new job, rather than repricing the previous job.
    def on_date_change(e=None):
        from site_apps.central.src.views.daily_date_context import change_daily_date
        change_daily_date(self)

    self.ent_daily_date.bind('<<DateEntrySelected>>', on_date_change, add='+')
    
    # Initial call to set last known date for change detection
    try:
        self._last_daily_date = self.ent_daily_date.get_date()
    except:
        self._last_daily_date = None
    
    # The notebook populates the query after all filter widgets are ready.
    self.ent_daily_test_amount.bind('<KeyRelease>', on_qty_change)
    
    # [NEW] Add comma auto-formatting and Focus Transition on FocusOut/Return
    cost_steps = (
        (self.ent_daily_test_amount, self.cb_daily_unit),
        (self.ent_daily_unit_price, self.ent_daily_applied_code),
        (self.ent_daily_travel_cost, self.ent_daily_meal_cost),
        (self.ent_daily_test_fee, None),
    )
    for ent, next_field in cost_steps:
        ent.bind('<KeyRelease>', calc_trigger, add='+')
        if ent in (self.ent_daily_test_amount, self.ent_daily_unit_price):
            ent.bind('<FocusOut>', format_inspection_decimal, add='+')
        else:
            ent.bind('<FocusOut>', lambda e, widget=ent: self.format_entry_with_commas(e, widget), add='+')
        
        # Define focus transition
        def on_return(e, target=next_field):
            if target is None:
                self.btn_daily_add.focus_set()
            else:
                target.focus_set()
            return "break"
            
        ent.bind('<Return>', on_return)
    
    self.update_material_combo()
    
    input_actions = self.daily_input_actions
    self.daily_draft_status = ttk.Label(input_actions, font=('맑은 고딕', 9))
    self.daily_draft_status.pack(side='right', padx=4)
    self.btn_daily_add = ttk.Button(input_actions, text='＋ 작업 목록에 추가',
                                    command=lambda: self.inspection_batch.add(),
                                    style='Primary.TButton')
    self.btn_daily_add.pack(side='left', padx=3)
    ttk.Label(input_actions, text='Ctrl+Enter 목록 담기  ·  Ctrl+S 저장',
              foreground='#42576A', font=('맑은 고딕', 10)).pack(side='left', padx=6)

    def stage_inspection(event):
        self.btn_daily_add.invoke()
        return 'break'

    for field in (self.ent_daily_inspection_item, self.ent_daily_test_amount, self.cb_daily_unit,
                  self.ent_daily_unit_price, self.ent_daily_applied_code, self.ent_daily_report_no,
                  self.ent_daily_note, self.ent_daily_travel_cost, self.ent_daily_meal_cost,
                  self.ent_daily_test_fee):
        field.bind('<Control-Return>', stage_inspection)

    # --- Bottom Dashboard (Recent Entries + Fixed Panels) ---
    self.bottom_dashboard = ttk.PanedWindow(history_panel, orient=tk.HORIZONTAL)
    self.bottom_dashboard.pack(fill='both', expand=True, padx=5, pady=5)
    from site_apps.central.src.inspection_batch import InspectionBatch
    self.inspection_batch = InspectionBatch(pending_panel, self)
    self.inspection_batch.pack(fill='both', expand=True, padx=5, pady=5)

    # 1. Left: Recent Entries Mini-table
    self.recent_frame = ttk.LabelFrame(self.bottom_dashboard, text="최근 기록 (최신 날짜순 · 최대 30건)")
    self.bottom_dashboard.add(self.recent_frame, weight=9)
    recent_tools = ttk.Frame(self.recent_frame)
    recent_tools.pack(side='top', fill='x', padx=2, pady=2)
    from site_apps.central.src.views.daily_date_context import show_recent_scope
    ttk.Button(recent_tools, text='📋 전체 기록',
               command=lambda: show_recent_scope(self),
               style='Secondary.TButton').pack(side='left', padx=2)
    ttk.Button(recent_tools, text='📅 선택일 기록',
               command=lambda: show_recent_scope(self, selected_only=True),
               style='Secondary.TButton').pack(side='left', padx=3)
    self.recent_scope_status = ttk.Label(recent_tools, text='최근 기록 · 조회 중',
                                        font=('Malgun Gothic', 9, 'bold'))
    self.recent_scope_status.pack(side='left', padx=8)
    
    # Create Treeview for recent entries
    columns = ("id", "date", "site", "loc_type", "method", "inspection_item", "material", "qty", "worker", "insp_type", "joint_count", "rej_count", "pipe_size")
    self.tv_recent = ttk.Treeview(self.recent_frame, columns=columns, show='headings', height=5)
    self.tv_recent['displaycolumns'] = ("date", "loc_type", "method", "qty", "worker", "pipe_size", "inspection_item", "material", "joint_count", "rej_count")
    
    self.tv_recent.heading("date", text="날짜")
    self.tv_recent.heading("site", text="현장명")
    self.tv_recent.heading("loc_type", text="구분")
    self.tv_recent.heading("method", text="검사방법")
    self.tv_recent.heading("qty", text="수량")
    self.tv_recent.heading("worker", text="작업자")
    self.tv_recent.heading("pipe_size", text="관경")
    self.tv_recent.heading("inspection_item", text="검사품명")
    self.tv_recent.heading("material", text="자재명")
    self.tv_recent.heading("insp_type", text="검사구분")
    self.tv_recent.heading("joint_count", text="조인트수")
    self.tv_recent.heading("rej_count", text="불량수")
    
    self.tv_recent.column("date", width=85, minwidth=80, stretch=False, anchor='center')
    self.tv_recent.column("site", width=80, minwidth=80, stretch=False, anchor='center')
    self.tv_recent.column("loc_type", width=85, minwidth=80, stretch=False, anchor='center')
    self.tv_recent.column("method", width=65, minwidth=60, stretch=False, anchor='center')
    self.tv_recent.column("qty", width=60, minwidth=50, stretch=False, anchor='center')
    self.tv_recent.column("worker", width=120, minwidth=80, stretch=False, anchor='center')
    self.tv_recent.column("pipe_size", width=70, minwidth=60, stretch=False, anchor='center')
    self.tv_recent.column("inspection_item", width=80, minwidth=80, stretch=False, anchor='center')
    self.tv_recent.column("material", width=120, minwidth=100, stretch=False, anchor='center')
    self.tv_recent.column("insp_type", width=60, minwidth=60, stretch=False, anchor='center')
    self.tv_recent.column("joint_count", width=60, minwidth=60, stretch=False, anchor='center')
    self.tv_recent.column("rej_count", width=60, minwidth=60, stretch=False, anchor='center')
    
    # Selection also changes when opening the context menu. Load only on an
    # explicit action, so a right-click never replaces the current editor.
    self.tv_recent.bind('<Double-1>', self.on_recent_record_click)
    self.tv_recent.bind('<Return>', self.on_recent_record_click)
    self.tv_recent.bind('<Delete>', self.delete_recent_entry)
    self.tv_recent.bind('<ButtonRelease-1>', lambda e: self.save_tab_config())
    self.cb_daily_site.bind('<<ComboboxSelected>>',
                            lambda e: self.update_recent_entries_view(), add='+')
    
    # Right-click menu for deletion
    self.recent_menu = tk.Menu(self.tv_recent, tearoff=0)
    self.recent_menu.add_command(label="불러오기", command=lambda: self.on_recent_record_click(None))
    self.recent_menu.add_command(label="삭제", command=self.delete_recent_entry)
    
    def show_recent_menu(event):
        item = self.tv_recent.identify_row(event.y)
        if item:
            self.tv_recent.selection_set(item)
            self.recent_menu.tk_popup(event.x_root, event.y_root)
            
    self.tv_recent.bind("<Button-3>", show_recent_menu)
    
    recent_hsb = ttk.Scrollbar(self.recent_frame, orient="horizontal", command=self.tv_recent.xview)
    recent_hsb.pack(side='bottom', fill='x')
    
    self.tv_recent.pack(side='left', fill='both', expand=True, padx=2, pady=2)
    
    recent_vsb = ttk.Scrollbar(self.recent_frame, orient="vertical", command=self.tv_recent.yview)
    recent_vsb.pack(side='right', fill='y')
    self.tv_recent.configure(yscrollcommand=recent_vsb.set, xscrollcommand=recent_hsb.set)
    
    # 2. Middle: Vehicle Inspection (Fixed)
    self.fixed_vehicle_frame = ttk.LabelFrame(self.bottom_dashboard, text="차량점검 (상시 패널)")
    self.bottom_dashboard.add(self.fixed_vehicle_frame, weight=9)
    
    from site_apps.central.src.views.vehicle_panel import VehiclePanel
    self.vehicle_panel = VehiclePanel(self.fixed_vehicle_frame, self)
    self.vehicle_panel.pack(fill='both', expand=True)

    # 3. Right: Memo (Fixed)
    self.fixed_memo_frame = ttk.LabelFrame(self.bottom_dashboard, text="메모 (상시 패널)")
    self.bottom_dashboard.add(self.fixed_memo_frame, weight=2)
    
    # [NEW] Add toolbar for memo history
    memo_toolbar = ttk.Frame(self.fixed_memo_frame)
    memo_toolbar.pack(fill='x', padx=2, pady=2)
    ttk.Button(memo_toolbar, text="메모 이력", command=lambda: getattr(self, 'open_usage_memo_history', lambda: None)()).pack(side='right')
    self.fixed_memo_text = tk.Text(self.fixed_memo_frame, wrap='word', height=5, width=10, font=('Arial', 10), bg=self.theme_bg, highlightthickness=0)
    self.fixed_memo_text.pack(fill='both', expand=True, padx=2, pady=2)
    # Store for data retrieval
    self.main_memo_text = self.fixed_memo_text
    # Store for data retrieval
    self.main_memo_text = self.fixed_memo_text

    # A hidden notebook page can have width 1 while saved sashes are restored.
    # Recheck once mapped, and after resizing, so all three panels stay usable.
    def schedule_dashboard_layout(event=None):
        self.bottom_dashboard.after_idle(
            lambda: ensure_dashboard_panes_visible(self.bottom_dashboard))

    self.bottom_dashboard.bind('<Map>', schedule_dashboard_layout, add='+')
    self.bottom_dashboard.bind('<Configure>', schedule_dashboard_layout, add='+')

    dashboard_tools = ttk.Frame(history_panel)
    dashboard_tools.pack(side='bottom', fill='x', padx=5)
    self.daily_aux_visible = tk.BooleanVar(value=True)

    def toggle_aux_panels():
        if self.daily_aux_visible.get():
            self.bottom_dashboard.add(self.fixed_vehicle_frame, weight=9)
            self.bottom_dashboard.add(self.fixed_memo_frame, weight=2)
            schedule_dashboard_layout()
        else:
            self.bottom_dashboard.forget(self.fixed_vehicle_frame)
            self.bottom_dashboard.forget(self.fixed_memo_frame)
        self.entry_inner_frame.after_idle(self._ensure_canvas_scroll_region)

    ttk.Checkbutton(dashboard_tools, text='차량점검 · 메모 패널 표시',
                    variable=self.daily_aux_visible, command=toggle_aux_panels).pack(side='right')

    def initialize_split():
        height = self.daily_work_split.winfo_height()
        if height > 480:
            list_height = max(240, self.inspection_batch.winfo_reqheight() + 35)
            self.daily_work_split.paneconfigure(lower_panel, minsize=list_height)
            self.daily_work_split.sash_place(0, 0, max(220, height - list_height))
    self.root.after(100, initialize_split)

    from site_apps.central.src.views.daily_input_summary import DailyInputSummary
    self.daily_input_summary = DailyInputSummary(inspection_page, self, form_content)

    # Programmatic set()/record restore must refresh visibility too, without
    # resetting restored calculation conditions or quantities.
    self.daily_method_hint = ttk.Label(
        self.daily_method_page,
        text='검사 정보 탭에서 검사방법을 선택하면 상세 입력 항목이 표시됩니다.',
        padding=15)
    self.daily_method_hint.grid(row=1, column=0, columnspan=2, sticky='nw')
    self.daily_method_var = tk.StringVar(value=self.cb_daily_test_method.get())
    self.cb_daily_test_method.configure(textvariable=self.daily_method_var)
    self.daily_method_var.trace_add('write', lambda *args: refresh_method_details(self))
    self.daily_entry_notebook.bind(
        '<<NotebookTabChanged>>', lambda event: refresh_method_details(self), add='+')
    refresh_method_details(self)

    # No longer clamp entry_inner_frame height
    pass


def refresh_method_details(self):
    """Show method panels for both interactive selection and record restoration."""
    method = self.daily_method_var.get().strip().upper()
    supported = method in {'RT', 'UT', 'PAUT', 'MT', 'PT'}
    for panel, visible in (
            (self.ndt_calc_frame, supported),
            (self.ndt_frame, method in {'MT', 'PT'}),
            (self.rtk_grid, method == 'RT'),
            (self.empty_guide_frame, method in {'UT', 'PAUT'}),
            (self.daily_method_hint, not supported)):
        if visible:
            panel.grid()
        else:
            panel.grid_remove()
    if not supported:
        self.daily_method_hint.configure(text=(
            '기타 검사는 검사 정보 탭에서 검사량·단가·메모를 입력하세요.'
            if method == 'ETC' else
            '검사 정보 탭에서 검사방법을 선택하면 상세 입력 항목이 표시됩니다.'))
    self.root.after_idle(self._ensure_canvas_scroll_region)


def update_daily_usage_view_impl(self):
    """Update the daily usage treeview with smarter filters and shift classification"""
    getattr(self, "_history_tab_cache", {}).pop("daily", None)
    import re
    marker_pattern = MARKER_PATTERN
    
    # [PERF OPTIMIZATION] Reload latest data from Excel only if file on disk was modified externally (mtime changed)
    if hasattr(self, 'load_data') and hasattr(self, 'db_path') and os.path.exists(self.db_path):
        try:
            current_mtime = os.path.getmtime(self.db_path)
            last_mtime = getattr(self, '_last_loaded_db_mtime', 0)
            if current_mtime > last_mtime:
                self.load_data()
                self._last_loaded_db_mtime = current_mtime
        except Exception:
            pass
    
    # [FIX] Aggressively hide any active suggestion window
    filter_widgets = [
        getattr(self, 'cb_daily_filter_site', None),
        getattr(self, 'cb_daily_filter_material', None),
        getattr(self, 'cb_daily_filter_equipment', None),
        getattr(self, 'cb_daily_filter_worker', None),
        getattr(self, 'cb_daily_filter_vehicle', None)
    ]
    for widget in filter_widgets:
        if widget and hasattr(widget, '_suggestion_win'):
            widget._suggestion_win.hide()

    # [REMOVED] focus_set here stoles focus from the entry form after saving
    # if hasattr(self, 'daily_usage_tree'):
    #     self.daily_usage_tree.focus_set()

    # Clear current view
    self.daily_usage_tree.delete(*self.daily_usage_tree.get_children())
    
    # Get filter values
    start_date_str = self.ent_daily_start_date.get().strip()
    end_date_str = self.ent_daily_end_date.get().strip()
    filter_site = self.cb_daily_filter_site.get().strip() if hasattr(self, 'cb_daily_filter_site') else '전체'
    filter_company = self.cb_daily_filter_company.get().strip() if hasattr(self, 'cb_daily_filter_company') else '전체'
    filter_material = self.cb_daily_filter_material.get().strip() if hasattr(self, 'cb_daily_filter_material') else '전체'
    filter_equipment = self.cb_daily_filter_equipment.get().strip() if hasattr(self, 'cb_daily_filter_equipment') else '전체'
    filter_worker = self.cb_daily_filter_worker.get().strip() if hasattr(self, 'cb_daily_filter_worker') else '전체'
    filter_vehicle = self.cb_daily_filter_vehicle.get().strip() if hasattr(self, 'cb_daily_filter_vehicle') else '전체'
    filter_shift = self.cb_daily_filter_shift.get().strip() if hasattr(self, 'cb_daily_filter_shift') else '전체'
    filter_method = self.cb_daily_filter_method.get().strip() if hasattr(self, 'cb_daily_filter_method') else '전체'
    
    # Ensure default values if empty
    if not filter_site: filter_site = '전체'
    if not filter_material: filter_material = '전체'
    if not filter_equipment: filter_equipment = '전체'
    if not filter_worker: filter_worker = '전체'
    if not filter_shift: filter_shift = '전체'
    if not filter_method: filter_method = '전체'
    
    # (Dropdown population moved to refresh_inquiry_filters for stability)
    
    # Parse dates
    try:
        start_date = datetime.datetime.strptime(start_date_str, '%Y-%m-%d') if start_date_str else None
        end_date = datetime.datetime.strptime(end_date_str, '%Y-%m-%d') if end_date_str else None
        if end_date:
            # Include the entire end date
            end_date = end_date + datetime.timedelta(days=1) - datetime.timedelta(seconds=1)
    except ValueError:
        # Silently handle or log if needed, avoid blocking the entire view
        start_date = datetime.datetime(2024, 1, 1)
        end_date = datetime.datetime.now()
    
    # Filter data
    from site_apps.central.src.services.data_loader import normalize_and_coalesce_columns
    filtered_df = normalize_and_coalesce_columns(self.daily_usage_df)
    
    print(f"DEBUG: [Daily Usage] Total records in DB: {len(filtered_df)}")
    
    # [V17_CRASH_PROOF_DATE] Maximum resilience to prevent Exit Code 1
    def robust_date_parse(val):
        if val is None or pd.isna(val) or str(val).strip() == '': return pd.NaT
        try:
            # 1. Handle already parsed dates
            if isinstance(val, (pd.Timestamp, datetime.datetime)):
                return val.replace(tzinfo=None)
            if isinstance(val, datetime.date):
                return pd.Timestamp(val)
                
            # 2. Handle Numeric/Excel Serial
            if isinstance(val, (int, float)):
                if 30000 < val < 60000:
                    return pd.to_datetime(val, unit='D', origin='1899-12-30').round('min').replace(tzinfo=None)
            
            # 3. Handle Strings
            s_val = str(val).strip()
            if s_val.replace('.','').isdigit():
                num = float(s_val)
                if 30000 < num < 60000:
                    return pd.to_datetime(num, unit='D', origin='1899-12-30').round('min').replace(tzinfo=None)
            
            # Standard pandas parse with dot-to-hyphen cleanup
            clean_val = s_val.replace('.', '-').replace(' ', '')
            d = pd.to_datetime(clean_val, errors='coerce')
            if pd.notna(d): return d.replace(tzinfo=None)
            
            # Final raw parse attempt
            d = pd.to_datetime(s_val, errors='coerce')
            if pd.notna(d): return d.replace(tzinfo=None)
        except:
            pass
        return pd.NaT

    # Scope repeated string dates to one refresh. Timestamp equality can hide
    # different local times, so always parse non-string values individually.
    from functools import lru_cache
    parse_string = lru_cache(maxsize=1024)(robust_date_parse)

    def parse_date(value):
        return parse_string(value) if isinstance(value, str) else robust_date_parse(value)

    def parsed_dates(column):
        if isinstance(column.dtype, pd.DatetimeTZDtype):
            return column.dt.tz_localize(None)
        if pd.api.types.is_datetime64_any_dtype(column):
            return column
        return column.apply(parse_date)

    filtered_df['Date'] = parsed_dates(filtered_df['Date'])
    if 'EntryTime' not in filtered_df.columns:
        # Preserve the legacy single-column ordering of same-day records.
        filtered_df = filtered_df.sort_values('Date', ascending=False, na_position='last')
    
    if start_date is not None:
        filtered_df = filtered_df[filtered_df['Date'] >= start_date]
    
    if end_date is not None:
        filtered_df = filtered_df[filtered_df['Date'] <= end_date]

    # Keep the source index for edits. Only parse and sort times in the requested period.
    if 'EntryTime' in filtered_df.columns:
        filtered_df = filtered_df.assign(EntryTime=parsed_dates(filtered_df['EntryTime']))
        filtered_df = filtered_df.sort_values(['Date', 'EntryTime'], ascending=False, na_position='last')
    
    if filter_site != '전체' and 'Site' in filtered_df.columns:
        # [V18_LOOSE_FILTER] Use partial match for site to avoid missing records with minor spacing/naming differences
        filtered_df = filtered_df[filtered_df['Site'].astype(str).str.contains(filter_site, case=False, na=False, regex=False)]
    
    if filter_company != '전체' and '업체명' in filtered_df.columns:
        filtered_df = filtered_df[filtered_df['업체명'].astype(str).str.contains(filter_company, case=False, na=False, regex=False)]
        
    if filter_material != '전체' and 'MaterialID' in filtered_df.columns and not filtered_df.empty:
        names = filtered_df['MaterialID'].map(self.get_material_display_name).fillna('').astype(str)
        # Selecting a full catalog name must not include similarly named variants.
        if self.cb_daily_filter_material.current() >= 0:
            filtered_df = filtered_df[names == filter_material]
        else:
            filtered_df = filtered_df[names.str.contains(filter_material, case=False, regex=False)]
        
    if filter_equipment != '전체':
        equipment_text = pd.Series('', index=filtered_df.index, dtype=str)
        for column in ('장비명', '보조장비'):
            if column in filtered_df:
                equipment_text = equipment_text + ' ' + filtered_df[column].fillna('').astype(str)
        filtered_df = filtered_df[equipment_text.str.contains(filter_equipment, na=False, case=False, regex=False)]

    if filter_vehicle != '전체' and '차량번호' in filtered_df.columns:
        # Support partial match for vehicle number
        filtered_df = filtered_df[filtered_df['차량번호'].astype(str).str.contains(filter_vehicle, na=False, case=False, regex=False)]
    
    if filter_method != '전체':
        for col_cand in ['검사방법', 'InspectionMethod', 'Method']:
            if col_cand in filtered_df.columns:
                filtered_df = filtered_df[filtered_df[col_cand].astype(str).str.strip().str.upper() == filter_method.upper()]
                break
    
    if hasattr(self, 'daily_search'):
        from site_apps.central.src.views.table_search import search_rows
        filtered_df = search_rows(filtered_df, self.daily_search.get(), (
            'Date', 'Site', '업체명', '장비명', '보조장비', '차량번호', '검사방법', '검사품명', '검사구분',
            'Note', 'DailyMemo', '차량비고', 'InspectionMethod', 'Method', 'User',
            *(f'User{n}' for n in range(2, 11))
        ), self.get_material_display_name)

    # Filter by worker or shift (Smarter & Marker-Insensitive)
    if not filtered_df.empty and (filter_worker != '전체' or filter_shift != '전체'):
        worker_cols = ['User', 'User2', 'User3', 'User4', 'User5', 'User6', 'User7', 'User8', 'User9', 'User10']
        time_cols = ['WorkTime', 'WorkTime2', 'WorkTime3', 'WorkTime4', 'WorkTime5', 'WorkTime6', 'WorkTime7', 'WorkTime8', 'WorkTime9', 'WorkTime10']
        
        # Normalize filter text: remove spaces and lowercase for maximum flexibility
        fw_clean = filter_worker.replace(' ', '').lower()
        if fw_clean == '': fw_clean = '전체' # Handle empty input as showing all

        def row_matches(row):
            if fw_clean == '전체' and filter_shift == '전체':
                return True
            
            # Pre-clean filter text for comparison
            f_worker = fw_clean
            f_shift = f"({filter_shift})" if filter_shift != '전체' else None
            
            for i in range(len(worker_cols)):
                # Securely get worker and time data
                w_col = worker_cols[i]
                t_col = time_cols[i]
                
                if w_col not in row: continue
                w_val_raw = str(row[w_col]).strip()
                
                if not w_val_raw or w_val_raw.lower() in ['nan', '0.0', 'none', '']:
                    continue
                    
                t_val = str(row.get(t_col, '')).strip()
                
                # Worker match (Substring match on cleaned names)
                w_match = True
                if f_worker != '전체':
                    w_val_clean = w_val_raw.replace(' ', '').lower()
                    # Also handle records where marker is still in User column
                    w_val_clean = marker_pattern.sub('', w_val_clean).strip()
                    w_match = f_worker in w_val_clean
                
                # Shift match (Look for marker in WorkTime column)
                s_match = True
                if f_shift:
                    s_match = f_shift in t_val
                
                if w_match and s_match:
                    return True
            return False

        # Apply robust filtering
        filtered_df = filtered_df[filtered_df.apply(row_matches, axis=1)]
    
    # [V10] Sorting is now handled at the beginning of the function for better reliability
    
    # Define RTK categories
    rtk_categories = ["센터미스", "농도", "마킹미스", "필름마크", "취급부주의", "고객불만", "코드적용 부적합", "기타", "총계"]
    
    # Display entries and calculate totals
    total_rtk = [0.0] * len(rtk_categories)
    total_ndt = [0.0] * 7
    total_test_amount = 0.0
    method_totals = {}
    total_unit_price = 0.0
    total_travel_cost = 0.0
    total_meal_cost = 0.0
    total_test_fee = 0.0
    total_film_count = 0.0 # [NEW] Added for film count
    total_ot_hours = 0.0
    total_ot_amount = 0
    total_work_hours = 0.0 # Added for Total Working Time
    total_mileage = 0.0    # Sum of individual entries if applicable
    min_mileage = float('inf')
    max_mileage = float('-inf')
    total_indiv_ot_hours = [0.0] * 10
    total_indiv_ot_amounts = [0] * 10
    
    has_equip = False
    has_method = False
    has_note = False
    has_product = False
    has_entry_time = False
    has_vehicle_no = False
    has_mileage = False
    has_veh_insp = False
    has_veh_note = False
    has_co_code = False
    has_company = False
    has_applied_code = False # [NEW]
    has_insp_item = False    # [NEW]
    has_report_no = False    # [NEW]
    has_meal_cost = False    # [NEW]
    has_unit = False         # [NEW]
    
    
    from site_apps.central.src.views.memo_details import daily_memo_lookup, record_notes
    memo_lookup = daily_memo_lookup(self.daily_usage_df)
    current_date = None
    
    # Seen sets for deduping
    seen_entry_times = set()
    seen_contents = set()
    seen_labor_signatures = set()
    seen_vehicle_days = set()
    
    tree_cols = self.daily_usage_tree['columns']
    for idx, fields in zip(filtered_df.index, filtered_df.itertuples(index=False, name=None)):
        entry = dict(zip(filtered_df.columns, fields))
        
        # Metadata formatting
        usage_date = self._safe_format_datetime(entry.get('Date', ''), '%Y-%m-%d')
        if not usage_date: usage_date = "Unknown"
        
        mat_id = entry.get('MaterialID', '')
        mat_name = self.get_material_display_name(mat_id)
        
        # Re-calculate workers/worktime early for deduping
        import re as _re
        def clean_s(v): return self.clean_nan(v)
        has_job_labor = bool(clean_s(entry.get('작업별인원', '')))
        raw_workers = []
        worker_time_pairs = []
        for j in range(1, 11):
            u_k = 'User' if j == 1 else f'User{j}'
            wt_k = 'WorkTime' if j == 1 else f'WorkTime{j}'
            u_v = clean_s(entry.get(u_k, ''))
            if u_v:
                raw_workers.append(u_v)
                worker_time_pairs.append((u_v, clean_s(entry.get(wt_k, ''))))
        
        c_workers = self.format_worker_summary(raw_workers)
        c_worktime = clean_s(entry.get('WorkTime', '')) if raw_workers else ""

        # Timestamp-based Key (Safety) - Define early for use in deduplication keys
        e_t_raw = entry.get('EntryTime', '')
        try:
            if isinstance(e_t_raw, (pd.Timestamp, datetime.datetime)):
                t_key = e_t_raw.strftime('%Y-%m-%d %H:%M:%S')
            else:
                t_key = str(e_t_raw).split('.')[0].strip()
        except:
            t_key = str(e_t_raw).strip()

        # Content-based Unique Key (Date, Site, WorkTime, Method, EntryTime, ItemInfo)
        # [FIX] Include EntryTime (t_key) to ensure separate saves are never merged visually.
        # Also include Material, Item, and Code for maximum granularity within a single save if needed.
        n_site = str(entry.get('Site', '')).strip()
        n_date = usage_date
        n_method = str(entry.get('검사방법', '')).strip()
        n_insp = str(entry.get('검사품명', '')).strip()
        n_code = str(entry.get('적용코드', '')).strip()
        n_pipe = str(entry.get('관경(Inch)', entry.get('관경', ''))).strip()
        n_worktype = str(entry.get('작업형태', '')).strip()
        n_qty = str(entry.get('Usage', entry.get('검사량', ''))).strip()

        # 규격(700A/200A)별로 따로 저장된 행이어도 동일 날짜/현장/작업자/근무시간은
        # 작업시간과 OT KPI에서 한 번만 반영한다. 화면의 작업 행과 검사물량은 유지한다.
        labor_signature = (n_date, n_site, tuple(worker_time_pairs))
        is_duplicate_labor = labor_signature in seen_labor_signatures
        if worker_time_pairs:
            seen_labor_signatures.add(labor_signature)
        
        content_key = (n_date, n_site, c_worktime, n_method, t_key, mat_id, n_insp, n_code, n_pipe, n_worktype, n_qty)
        
        # Record is duplicate split ONLY IF exact content (Date, Site, WorkTime, Method, Material, Item, Code) matches
        is_duplicate_split = content_key in seen_contents
        
        if t_key: seen_entry_times.add(t_key)
        seen_contents.add(content_key)

        # Metadata formatting (re-mapped for display later)
        entry_time_display = self._safe_format_datetime(entry.get('EntryTime', ''), '%Y-%m-%d %H:%M:%S')

        # Worker extraction and WorkTime determination (for display)
        consolidated_workers = c_workers
        display_worktime = ""
        
        # Worker filtering logic
        if filter_worker != '전체':
            consolidated_workers = filter_worker
            f_w_c = filter_worker.replace(' ', '').lower()
            for j in range(1, 11):
                u_k = 'User' if j == 1 else f'User{j}'
                u_v_raw = clean_s(entry.get(u_k, ''))
                u_v_c = marker_pattern.sub('', u_v_raw.replace(' ', '').lower()).strip()
                if u_v_c == f_w_c:
                    wt_k = 'WorkTime' if j == 1 else f'WorkTime{j}'
                    display_worktime = clean_s(entry.get(wt_k, ''))
                    break
        else:
            display_worktime = c_worktime

        # Numeric calculations
        def to_f_local(v):
            try:
                if pd.isna(v) or str(v).lower() == 'nan': return 0.0
                return float(str(v).replace(',', ''))
            except: return 0.0

        q_val = to_f_local(entry.get('검사량', entry.get('수량', 0.0)))
        p_val = to_f_local(entry.get('단가', 0.0))
        t_val_cost = to_f_local(entry.get('출장비', 0.0))
        m_val_cost = to_f_local(entry.get('일식', 0.0))
        f_val_cost = to_f_local(entry.get('검사비', 0.0))
        
        # Sum totals (Guarded by duplicate check to prevent double-counting)
        if not is_duplicate_split:
            total_test_amount += q_val
            method = str(entry.get('검사방법', '')).strip().upper()
            if method:
                method_totals[method] = method_totals.get(method, 0.0) + q_val
            total_unit_price += p_val
            total_travel_cost += t_val_cost
            total_meal_cost += m_val_cost
            total_test_fee += f_val_cost
            total_film_count += to_f_local(entry.get('FilmCount', 0.0))

        # Cumulative mileage: 같은 날짜에 같은 차량이 여러 규격 행에 반복돼도 1회만 합산
        milk = to_f_local(entry.get('주행거리', entry.get('거리', 0)))
        vehicle_no = clean_s(entry.get('차량번호', ''))
        vehicle_day_key = (n_date, vehicle_no)
        is_duplicate_vehicle_day = bool(vehicle_no) and vehicle_day_key in seen_vehicle_days
        if vehicle_no:
            seen_vehicle_days.add(vehicle_day_key)
        if not is_duplicate_vehicle_day:
            total_mileage += milk
        if milk > 0.001 and not is_duplicate_vehicle_day:
            min_mileage = min(min_mileage, milk) if min_mileage != float('inf') else milk
            max_mileage = max(max_mileage, milk) if max_mileage != float('-inf') else milk

        # OT hours and amounts calculation
        row_ot_hours = 0.0
        row_ot_amount = 0
        row_ots = []
        
        # Exact column name matching for each worker slot
        site_pairs = []
        all_keys = set(entry.keys())
        for j in range(1, 11):
            # j=1: 'User', j=2: 'User2', etc.
            uk = ('User' if j == 1 else f'User{j}') if ('User' if j == 1 else f'User{j}') in all_keys else None
            wk = ('WorkTime' if j == 1 else f'WorkTime{j}') if ('WorkTime' if j == 1 else f'WorkTime{j}') in all_keys else None
            ok = ('OT' if j == 1 else f'OT{j}') if ('OT' if j == 1 else f'OT{j}') in all_keys else None
            if uk:
                site_pairs.append((uk, wk, ok))
        
        for i in range(1, 11):
            if i <= len(site_pairs):
                uk, wk, ok = site_pairs[i-1]
                uv = clean_s(entry.get(uk, ''))
                
                if not uv or (filter_worker != '전체' and uv != filter_worker):
                    row_ots.append("")
                    continue

                ots = str(entry.get(ok, '')).strip()
                wts = str(entry.get(wk, '')).strip()
                
                if wts or (ots and ots not in ('nan', '0.0', '0')):
                    try:
                        from site_apps.central.src.services.ot_calculator import ot_breakdown
                        result = ot_breakdown(wts, entry.get('Date'), ots)
                        h_p, a_p = result['hours'], result['amount']

                        # Activity-based hours: Max of all workers in this row
                        row_ot_hours = row_ot_hours + h_p if has_job_labor else max(row_ot_hours, h_p)
                        # Cost-based amounts: Always sum across all workers
                        row_ot_amount += a_p
                        
                        if has_job_labor or (not is_duplicate_split and not is_duplicate_labor):
                            # Update global individual totals (primarily for column data presence/amounts)
                            total_ot_amount += a_p
                            total_indiv_ot_hours[i-1] += h_p
                            total_indiv_ot_amounts[i-1] += a_p
                            
                        row_ots.append(f"{a_p:,}")
                    except:
                        row_ots.append(ots)
                else:
                    row_ots.append("")  # Empty when no OT data (not '0')
            else: row_ots.append("")
        
        # Trim trailing empty OT slots so inactive workers don't create visible columns
        while row_ots and row_ots[-1] == "":
            row_ots.pop()
        # Re-pad to 10 with empty strings (the Treeview expects 10 slots)
        while len(row_ots) < 10:
            row_ots.append("")

        # Global OT Hours: Sum of per-activity maximums
        if has_job_labor or (not is_duplicate_split and not is_duplicate_labor):
            total_ot_hours += row_ot_hours

        # Global Work Hours (ONLY for primary rows)
        if has_job_labor:
            from site_apps.central.src.inspection_batch import work_interval
            for j in range(1, 11):
                user_key = 'User' if j == 1 else f'User{j}'
                if not clean_s(entry.get(user_key, '')):
                    continue
                if filter_worker != '전체' and clean_s(entry.get(user_key, '')) != filter_worker:
                    continue
                interval = work_interval(entry.get('WorkTime' if j == 1 else f'WorkTime{j}', ''))
                if interval:
                    total_work_hours += (interval[1] - interval[0]) / 60
        elif not is_duplicate_split and not is_duplicate_labor and display_worktime and '~' in str(display_worktime):
            try:
                cwt = marker_pattern.sub('', str(display_worktime)).strip()
                if '~' in cwt:
                    pts = cwt.split('~')
                    sh, sm = map(int, pts[0].split(':'))
                    eh, em = map(int, pts[1].split(':'))
                    sm_t = sh * 60 + sm
                    em_t = eh * 60 + em
                    if em_t < sm_t: em_t += 1440
                    total_work_hours += (em_t - sm_t) / 60.0
            except: pass

        # RTK values
        def robust_to_f(v):
            if pd.isna(v) or str(v).lower() in ('nan', 'none', ''): return 0.0
            try:
                cl = _re.sub(r'[^0-9\.\-]', '', str(v))
                return float(cl) if cl else 0.0
            except: return 0.0

        rtk_vals = []
        row_rtk_sum = 0.0
        for i, cat in enumerate(['센터미스', '농도', '마킹미스', '필름마크', '취급부주의', '고객불만', '코드적용 부적합', '기타']):
            v = robust_to_f(entry.get(f'RTK_{cat}', 0))
            rtk_vals.append(f"{v:.1f}" if abs(v) > 0.001 else "")
            row_rtk_sum += v
            if not is_duplicate_split: total_rtk[i] += v
        rtk_vals.append(f"{row_rtk_sum:.1f}" if abs(row_rtk_sum) > 0.001 else "")
        if not is_duplicate_split: total_rtk[-1] += row_rtk_sum
        
        # NDT values
        ndt_vals = []
        for i, mat in enumerate(["형광자분", "흑색자분", "백색페인트", "침투제", "세척제", "현상제", "형광침투제"]):
            v = robust_to_f(entry.get(f'NDT_{mat}'))
            if v == 0:
                if mat == "흑색자분": v = robust_to_f(entry.get('NDT_자분'))
                elif mat == "백색페인트": v = robust_to_f(entry.get('NDT_페인트'))
                elif mat == "형광침투제": v = robust_to_f(entry.get('NDT_형광'))
            ndt_vals.append(f"{v:.1f}" if abs(v) > 0.001 else "")
            if not is_duplicate_split: total_ndt[i] += v

        # Remarks and visibility checks
        note_raw = str(entry.get('Note', '')).strip() if not pd.isna(entry.get('Note')) else ""
        display_remark = f"[{consolidated_workers}] {note_raw}" if consolidated_workers and note_raw else note_raw
        
        def has_content(v):
            if pd.isna(v) or str(v).lower() in ('nan', 'none', '') or str(v).strip() in ('', '-', '0', '0.0', '0시간'): return False
            return True
        
        if has_content(entry.get('장비명')): has_equip = True
        if has_content(entry.get('검사방법')): has_method = True
        if has_content(note_raw): has_note = True
        if has_content(entry.get('MaterialID')): has_product = True
        if has_content(entry.get('EntryTime')): has_entry_time = True
        if has_content(entry.get('차량번호')): has_vehicle_no = True
        if has_content(entry.get('주행거리')) or has_content(entry.get('거리')): has_mileage = True
        if has_content(entry.get('차량점검')): has_veh_insp = True
        if has_content(entry.get('차량비고')): has_veh_note = True
        if has_content(entry.get('회사코드')): has_co_code = True
        if has_content(entry.get('업체명')): has_company = True
        if has_content(entry.get('적용코드')): has_applied_code = True
        if has_content(entry.get('검사품명')): has_insp_item = True
        if has_content(entry.get('성적서번호')): has_report_no = True
        if has_content(entry.get('일식')): has_meal_cost = True
        if has_content(entry.get('Unit')): has_unit = True
        
        # [VISUAL DEDUPING] If duplicate split row, clear numeric values for cleaner view/export
        disp_q = f"{q_val:.1f}"
        disp_p = f"{p_val:,.0f}"
        disp_t = f"{t_val_cost:,.0f}"
        disp_f = f"{f_val_cost:,.0f}"
        disp_m = f"{m_val_cost:,.0f}"
        disp_oth = f"{row_ot_hours:.1f}"
        disp_ota = f"{row_ot_amount:,}"

        disp_row_ots = row_ots
        disp_rtk = rtk_vals
        disp_ndt = ndt_vals
        disp_vehicle_no = self.clean_nan(entry.get('차량번호', ''))
        disp_mileage = self.clean_nan(entry.get('주행거리', ''))
        disp_vehicle_check = self.clean_nan(entry.get('차량점검', ''))
        disp_vehicle_note = self.clean_nan(entry.get('차량비고', ''))

        # 같은 근무가 규격별 행에 반복 저장된 경우 OT는 첫 행에만 표시한다.
        if is_duplicate_labor:
            disp_oth = ""
            disp_ota = ""
            disp_row_ots = [""] * 10

        # 같은 날짜의 같은 차량 정보도 첫 행에만 표시한다.
        if is_duplicate_vehicle_day:
            disp_vehicle_no = ""
            disp_mileage = ""
            disp_vehicle_check = ""
            disp_vehicle_note = ""
        
        if is_duplicate_split:
            disp_q = ""
            disp_p = ""
            disp_t = ""
            disp_m = ""
            disp_f = ""
            disp_oth = ""
            disp_ota = ""
            disp_row_ots = [""] * 10
            disp_rtk = [""] * 8
            disp_ndt = [""] * 7
        
        v_tuple = (
            usage_date,
            self.clean_nan(entry.get('업체명', '')),
            self.clean_nan(entry.get('적용코드', '')),
            self.clean_nan(entry.get('Site', '')),
            self.clean_nan(entry.get('구분', '')),
            self.clean_nan(entry.get('검사품명', '')),
            self.clean_nan(entry.get('성적서번호', '')),
            consolidated_workers, # Header: '작업자' (Index 6)
            display_worktime,     # Header: '작업시간' (Index 7)
            *disp_row_ots,        # OT1..OT10 (Index 8..17)
            self.clean_nan(entry.get('장비명', '')), # Header: '장비명' (Index 18)
            self.clean_nan(entry.get('검사방법', '')),# Header: '검사방법' (Index 19)
            self.clean_nan(entry.get('회사코드', '')), # Index 20
            disp_q,               # Index 21 (수량)
            self.clean_nan(entry.get('Unit', '')), # Index 22 (단위) [NEW]
            disp_p,               # Index 23 (단가)
            disp_t,               # Index 23 (출장비)
            disp_m,               # Index 24 (일식)
            disp_f,               # Index 25 (검사비)
            disp_oth,             # Index 26 (OT시간)
            disp_ota,             # Index 27 (OT금액)
            mat_name,             # Index 28 (품목명)
            *disp_rtk,            # Index 29..36
            *disp_ndt,            # Index 37..43
            display_remark,       # Index 44
            str(entry.get('EntryTime', '')),
            disp_vehicle_no,
            disp_mileage,
            disp_vehicle_check,
            disp_vehicle_note,
            ", ".join(raw_workers)
        )


        v_list = list(v_tuple)
        while len(v_list) < len(tree_cols): v_list.append("")
        
        for c_idx, c_name in enumerate(tree_cols):
            if c_name == '메모':
                note, daily_memo = record_notes(entry, memo_lookup)
                v_list[c_idx] = '📝' if note or daily_memo else ''
            if c_name in ('보조장비', '원본매수', '재검사매수', '참여인원', '참여시간', '참여OT'):
                value = entry.get(c_name, '')
                v_list[c_idx] = '' if pd.isna(value) else value
            if c_name in ['작업형태', '조건1', '조건2', '보정계수', '제경비', '기술료', '환산물량', '재료비', '인건비', '검사구분', '조인트수', '불량수', '관경(Inch)', '핫태핑차수', '핫태핑개소', '핫태핑관경']:
                val = entry.get(c_name, '')
                if c_name in ['보정계수', '환산물량'] and val:
                    try: 
                        f_val = float(val)
                        val = f"{int(f_val)}" if f_val.is_integer() else f"{f_val}"
                    except: pass
                elif c_name in ['재료비', '인건비', '제경비', '기술료'] and val:
                    try: val = f"{int(float(val)):,}"
                    except: pass
                v_list[c_idx] = val
        v_tuple = tuple(v_list)
        self.daily_usage_tree.insert('', tk.END, values=v_tuple, tags=(str(idx),))
        
    # Insert last daily subtotal and final total row if data exists
    if not filtered_df.empty:
        
        # Final overall total
        self.daily_usage_tree.tag_configure('total', background='#E8F4F8', font=('Arial', 9, 'bold'))
        
        total_rtk_ready = [f"{v:.1f}" if abs(v) > 0.001 else "" for v in total_rtk]
        while len(total_rtk_ready) < 8: total_rtk_ready.append("")
        
        total_ndt_ready = [f"{v:.1f}" if abs(v) > 0.001 else "" for v in total_ndt]
        while len(total_ndt_ready) < 7: total_ndt_ready.append("")

        total_values = [
            '--- 전체 누계 ---',
            '', # 업체명 (1)
            '', # 적용코드 (2)
            '', # 현장 (3)
            '', # 구분 (4)
            '', # 검사품명 (5)
            '', # 성적서번호 (6)
            '', # 작업자 (6)
            f"{total_work_hours:.1f} Hrs" if total_work_hours > 0.001 else "", # 작업시간 (7)
            # Individual OT Totals (Simplified: Amount only)
            *[f"{a:,}" if a > 0.001 else "" for a in total_indiv_ot_amounts],
            '', # 장비명
            '', # 검사방법
            '', # 회사코드
            f"{total_test_amount:.1f}" if total_test_amount > 0.001 else "",
            '', # 단위 (Unit)
            '', # 단가 (Unit Price is not summed)
            f"{total_travel_cost:,.0f}" if total_travel_cost > 0.001 else "",
            f"{total_meal_cost:,.0f}" if total_meal_cost > 0.001 else "", # Added back missing index
            f"{total_test_fee:,.0f}" if total_test_fee > 0.001 else "",
            f"{total_ot_hours:.1f}" if total_ot_hours > 0.001 else "", # OT시간 합계
            f"{total_ot_amount:,}" if total_ot_amount > 0.001 else "",  # OT금액 합계
            '', # 품목명
            *total_rtk_ready,
            *total_ndt_ready,
            '',   # 비고
            '',   # 입력시간
            '',   # 차량번호
            f"누계: {total_mileage:,.1f} km" if total_mileage > 0.001 else "0 km",   # 주행거리 합계
            '',   # 차량점검
            '',   # 차량비고
            ''    # (Full작업자)
        ]
        # [DEFENSIVE] Ensure Total row matches header count exactly
        while len(total_values) < len(self.daily_usage_tree['columns']): total_values.append("")
        self.daily_usage_tree.tag_configure('total', background='#E8F4F8', font=('Arial', 12, 'bold'))
        self.daily_usage_tree.insert('', tk.END, values=total_values, tags=('total',))
        
        # --- Dynamic Column Hiding ---
        # Mandatory cols (always show to maintain core row identity)
        # [USER REQUEST] Force '센터미스' and '농도' to be mandatory/always shown
        mandatory_cols = ['날짜', '현장', '작업자']
        
        # Use a slightly more robust threshold for data presence
        # Also handle potential string '0.0' leftovers and common empty markers
        def is_active(val):
            if val is None: return False
            s = str(val).strip().lower()
            # Explicitly list all known 'zero' or 'empty' string representations
            if s in ('', '0', '0.0', '0.00', 'nan', 'none', '-', '0.0시간', '0.0(0원)', '0.0 (0원)', '0시간', '0원', '0(0원)', '0 (0원)'):
                return False
            try:
                # Robust cleaning: remove everything except numbers, dots, and minus
                clean_s = re.sub(r'[^0-9\.\-]', '', s)
                if not clean_s: return False # Only markers, but no number? Treat as empty.
                v = float(clean_s)
                return abs(v) > 0.001 # Slightly wider epsilon
            except:
                # If it's a non-numeric string (like a note), return True if not empty
                return bool(s)
        
        dynamic_col_status = {
            '작업시간': is_active(total_work_hours),
            '수량': is_active(total_test_amount),
            '단가': is_active(total_unit_price),
            '출장비': is_active(total_travel_cost),
            '검사비': is_active(total_test_fee),
            'OT시간': is_active(total_ot_hours),
            'OT금액': is_active(total_ot_amount),
            '장비명': has_equip,
            '검사방법': has_method,
            '비고': has_note,
            '차량번호': has_vehicle_no,
            '주행거리': has_mileage,
            '차량점검': has_veh_insp,
            '차량비고': has_veh_note,
            '품목명': has_product, # Now content-based
            '입력시간': has_entry_time, # Now content-based
            '회사코드': has_co_code,
            '업체명': has_company,
            '적용코드': has_applied_code,
            '검사품명': has_insp_item,
            '성적서번호': has_report_no,
            '일식': has_meal_cost,
            '단위': has_unit,
            '수량': is_active(total_test_amount), # [FIX] Ensure these are explicitly handled
            '단가': is_active(total_unit_price),
            '출장비': is_active(total_travel_cost),
            '검사비': is_active(total_test_fee)
        }
        
        # Individual OT columns
        for i in range(1, 11):
            col_name = f'OT{i}'
            dynamic_col_status[col_name] = is_active(total_indiv_ot_amounts[i-1])
        
        # RTK Columns
        rtk_col_names = ["센터미스", "농도", "마킹미스", "필름마크", "취급부주의", "고객불만", "코드적용 부적합", "기타"]
        for i, col_name in enumerate(rtk_col_names):
            active_status = is_active(total_rtk[i])
            # [USER REQUEST] Force hide '마킹미스' and others if they have no significant data
            if col_name in ["마킹미스", "필름마크", "취급부주의", "고객불만", "코드적용 부적합", "기타"]:
                dynamic_col_status[col_name] = active_status
            else:
                # '센터미스' and '농도' should follow mandatory_cols but we safeguard here too
                dynamic_col_status[col_name] = active_status
        
        # Diagnostic Log (visible in terminal for aid)
        # print(f"DEBUG RTK Totals: {dict(zip(rtk_col_names, total_rtk[:7]))}, Total: {total_rtk[-1]}")
        
        dynamic_col_status['RTK총계'] = is_active(total_rtk[-1])
        
        # NDT Columns
        ndt_col_names = ["형광자분", "흑색자분", "백색페인트", "침투제", "세척제", "현상제", "형광침투제"]
        for i, col_name in enumerate(ndt_col_names):
            dynamic_col_status[col_name] = is_active(total_ndt[i])
            
        # --- BUILD FINAL VISIBILITY (MERGED LOGIC) ---
        all_cols = list(self.daily_usage_tree['columns'])
        
        # [OPTIMIZED] 목적에 맞춘 추천 컬럼 정렬 순서 (원가 세부항목 대신 단가·검사금액으로 통합)
        preferred_order = [
            '날짜', '메모', '구분', '검사방법', '품목명', '수량', '단위', '단가', '검사비', '작업자', '작업시간', 'OT금액', '장비명', '업체명', '비고'
        ]

        # manual_set: columns user explicitly selected via column manager
        manual_visible_list = getattr(self, 'manual_visible_cols', [])
        
        # 레거시 노이즈 컬럼 제거 (조건1, 조건2, 보정계수, 제경비, 기술료, 환산물량, 재료비, 인건비 등 세부원가 및 개별OT1~10)
        noisy_cols = {'작업형태', '조건1', '조건2', '보정계수', '제경비', '기술료', '환산물량', '재료비', '인건비', '적용코드', '현장'}
        if manual_visible_list:
            cleaned_manual = [c for c in manual_visible_list if c not in noisy_cols and not (c.startswith('OT') and c[2:].isdigit())]
            if len(cleaned_manual) != len(manual_visible_list):
                self.manual_visible_cols = cleaned_manual
                manual_visible_list = cleaned_manual

        if manual_visible_list and '품목명' not in manual_visible_list:
            if '검사방법' in manual_visible_list:
                idx = manual_visible_list.index('검사방법')
                manual_visible_list.insert(idx + 1, '품목명')
            elif '수량' in manual_visible_list:
                idx = manual_visible_list.index('수량')
                manual_visible_list.insert(idx, '품목명')
            else:
                manual_visible_list.append('품목명')
            self.manual_visible_cols = manual_visible_list

        is_custom_selection = bool(manual_visible_list and set(manual_visible_list) != set(preferred_order) and set(manual_visible_list) != set(all_cols))
        
        # displaycolumns 결정: 사용자가 직접 커스텀 조정한 경우 외에는 무조건 깔끔한 preferred_order만 노출
        if is_custom_selection:
            final_visible = [c for c in manual_visible_list if c in all_cols]
        else:
            final_visible = [c for c in preferred_order if c in all_cols]

        if '메모' in all_cols and '메모' not in final_visible:
            final_visible.insert(final_visible.index('날짜') + 1 if '날짜' in final_visible else 0, '메모')

        # [STABILITY] Clear the Treeview's displayed columns
        self.daily_usage_tree['displaycolumns'] = final_visible
        

        
        # Header renames & column alignment
        for col in final_visible:
            disp_title = "자재명" if col == "품목명" else ("검사금액" if col == "검사비" else col)
            self.daily_usage_tree.heading(col, text=disp_title)
            anchor = 'e' if col in ('수량', '단가', '검사비', 'OT금액', '출장비', '일식') else 'center'
            self.daily_usage_tree.column(col, stretch=False, minwidth=20, anchor=anchor)

        # Re-apply saved column widths if available
        if hasattr(self, 'tab_config') and 'daily_usage_col_widths' in self.tab_config:
            saved_widths = self.tab_config['daily_usage_col_widths']
            for col in final_visible:
                if col in saved_widths:
                    try:
                        self.daily_usage_tree.column(col, width=int(saved_widths[col]), stretch=False)
                        # Enforce minimums for high-precision cols to prevent truncation
                        if col == '날짜':
                            self.daily_usage_tree.column(col, width=max(int(saved_widths[col]), 160), stretch=False)
                        elif col == '입력시간':
                            self.daily_usage_tree.column(col, width=max(int(saved_widths[col]), 300), stretch=False)
                    except: pass
        
    else:
        # If empty, show only mandatory columns to keep the view clean
        all_cols = self.daily_usage_tree['columns']
        final_visible = ['날짜', '구분', '검사방법', '품목명', '수량', '작업자']
        self.daily_usage_tree['displaycolumns'] = final_visible
        
        # Standard column setup for display
        for col in final_visible:
            self.daily_usage_tree.column(col, stretch=False, minwidth=20)
            
        # Re-apply saved column widths if available
        if hasattr(self, 'tab_config') and 'daily_usage_col_widths' in self.tab_config:
            saved_widths = self.tab_config['daily_usage_col_widths']
            for col in final_visible:
                if col in saved_widths:
                    try:
                        self.daily_usage_tree.column(col, width=int(saved_widths[col]), stretch=False)
                    except: pass

    # KPI Update [NEW]
    # KPI Update [NEW]
    if hasattr(self, 'lbl_kpi_summary'):
        if filtered_df.empty:
            self.lbl_kpi_summary.config(text="조회된 데이터가 없습니다.")
        else:
            method_strs = []
            # Sort methods for consistent display (RT, UT, MT, PT, etc.)
            for m in sorted(method_totals.keys()):
                q = method_totals[m]
                if q > 0:
                    method_strs.append(f"{m} 합계: {q:,.1f}")
            method_text = "  |  ".join(method_strs) if method_strs else "검사물량 없음"
            
            kpi_text = (f"조회 결과: {len(filtered_df):,.0f}건  |  "
                        f"총 작업시간: {total_work_hours:,.1f} 시간  |  "
                        f"총 OT 시간: {total_ot_hours:,.1f} 시간  |  "
                        f"{method_text}  |  "
                        f"총 주행거리: {total_mileage:,.0f} km")
            self.lbl_kpi_summary.config(text=kpi_text)

    self.update_recent_entries_view()


