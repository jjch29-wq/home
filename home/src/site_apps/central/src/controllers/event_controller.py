import time
import os
from copy import deepcopy
import pandas as pd
import tkinter as tk
from tkinter import messagebox, filedialog
import math
from datetime import datetime
import json
import traceback
from tkcalendar import DateEntry
from site_apps.central.src.utils.helpers import *

def _on_daily_usage_sash_changed_impl(self, event=None):
    """Handle sash position change to save ratio"""
    try:
        # Skip saving if locked
        if hasattr(self, 'daily_usage_sash_locked') and self.daily_usage_sash_locked:
            return

        if hasattr(self, 'daily_usage_paned'):
            self.daily_usage_paned.update_idletasks()
            total_h = self.daily_usage_paned.winfo_height()
            if total_h > 0:
                sash_pos = 500
                ratio = sash_pos / total_h
                
                if not hasattr(self, 'tab_config'):
                    self.tab_config = {}
                
                self.tab_config['daily_usage_sash_ratio'] = ratio
                self.tab_config['daily_usage_sash_pos'] = sash_pos
                
                self.save_tab_config()
                print(f"Sash ratio saved: {ratio:.3f}")
    except Exception as e:
        print(f"Error saving sash position: {e}")


def on_material_selected_impl(self, event=None):
    """Update the model listbox based on selected material"""
    selection = self.cb_material.get()
    if not selection:
        return
        
    # Clear existing models
    self.list_models.delete(0, tk.END)
    
    # Extract pure material name
    mat_name = selection
    if " - " in mat_name:
        mat_name = mat_name.split(" - ")[0]
    if " (SN: " in mat_name:
        mat_name = mat_name.split(" (SN: ")[0]
    
    pure_mat_name = mat_name
    
    # Find unique models for this material in materials_df
    if not self.materials_df.empty:
        relevant_mats = self.materials_df[self.materials_df['품목명'] == pure_mat_name]
        if not relevant_mats.empty:
            unique_models = relevant_mats['모델명'].dropna().unique()
            unique_models = sorted([str(m).strip() for m in unique_models if str(m).strip()])
            
            for model in unique_models:
                self.list_models.insert(tk.END, model)
        # If no models found, add a placeholder
            if not unique_models:
                self.list_models.insert(tk.END, "(등록된 모델명 없음)")


def _on_trans_site_return_impl(self, event):
    self.auto_save_to_list(event, self.cb_trans_site, self.sites, 'sites')
    self.cb_warehouse.focus_set()


def _on_warehouse_return_impl(self, event):
    self.auto_save_to_list(event, self.cb_warehouse, self.warehouses, 'warehouses')
    self.ent_user.focus_set()


def _on_user_return_impl(self, event):
    self.auto_save_to_list(event, self.ent_user, self.users, 'users')
    self.ent_note.focus_set()


def on_monthly_usage_select_impl(self, event):
    """Update site and worker summaries when a row is selected in monthly usage tree"""
    selection = self.monthly_usage_tree.selection()
    if not selection:
        return
        
    item = selection[0]
    values = self.monthly_usage_tree.item(item, 'values')
    tags = self.monthly_usage_tree.item(item, 'tags')
    
    # If no data stored yet or error
    if not hasattr(self, 'current_monthly_df') or self.current_monthly_df.empty:
        return
        
    # If total row is selected, show total summaries
    if 'total' in tags:
        self._populate_monthly_summary_trees(self.current_monthly_df)
        return
        
    # Extract row info (Year, Month, Site, Method, Material) dynamically by column name
    try:
        cols = self.monthly_usage_tree['columns']
        row_dict = dict(zip(cols, values))
        
        year_val = row_dict.get('연도', values[0] if len(values) > 0 else '')
        month_val = row_dict.get('월', values[1] if len(values) > 1 else '')
        if not str(year_val).strip() or not str(month_val).strip():
            return
        year = int(year_val)
        month = int(month_val)
        site = str(row_dict.get('현장', '')).strip()
        method = str(row_dict.get('검사방법', '')).strip()
        mat_name = str(row_dict.get('품목명', '')).strip()
        
        matching_ids = []
        # Find matching MaterialIDs for this mat_name from master data
        if hasattr(self, 'materials_df') and not self.materials_df.empty:
            matches = self.materials_df[self.materials_df['품목명'].astype(str).str.contains(mat_name, case=False, na=False)]
            if not matches.empty:
                matching_ids = matches['MaterialID'].tolist()

        # Filter the current monthly dataset
        mask = (self.current_monthly_df['Year'] == year) & \
               (self.current_monthly_df['Month'] == month)
        if site:
            mask = mask & (self.current_monthly_df['Site'] == site)
        if method and method not in ('미지정', '-'):
            mask = mask & (self.current_monthly_df['검사방법'] == method)

        # [ROBUST] Material Filter: matches 품목명 or direct MaterialID (for manual entries)
        if mat_name and mat_name not in ('-', 'MT약품', 'PT약품', '품목 미지정'):
            if not matching_ids:
                # If not in master materials, check if mat_name itself exists as an ID in the data
                if mat_name in self.current_monthly_df['MaterialID'].astype(str).values:
                    matching_ids = [mat_name]
                else:
                    # Fallback: check case/space insensitive match in data
                    m_norm = mat_name.replace(' ', '').upper()
                    possible_ids = self.current_monthly_df['MaterialID'].dropna().unique()
                    for p_id in possible_ids:
                        if str(p_id).replace(' ', '').upper() == m_norm:
                            matching_ids.append(p_id)
            
            if matching_ids:
                mask = mask & (self.current_monthly_df['MaterialID'].isin(matching_ids))
        
        filtered_subset = self.current_monthly_df[mask]
        self._populate_monthly_summary_trees(filtered_subset)
        
    except Exception as e:
        print(f"DEBUG: Error in on_monthly_usage_select: {e}")


def on_drag_stop_impl(self, event, widget=None):
    """Handle end of dragging or resizing and auto-save"""
    if widget is None:
        widget = event.widget
    if hasattr(widget, '_interaction_mode'):
        mode = getattr(widget, '_interaction_mode')
        del widget._interaction_mode
        
        # Update parent height if something moved or resized
        self._adjust_parent_height(widget.master, force=True)
        
        # Auto-save layout
        self.save_tab_config()


def on_drag_start_impl(self, event, widget=None):
    """Begin dragging widget"""
    if self.layout_locked:
        return "break" # Prevent movement and stop propagation
        
    if widget is None:
        widget = event.widget
    widget._interaction_mode = 'move'
    
    # Save absolute start position of mouse
    widget._drag_start_root_x = event.x_root
    widget._drag_start_root_y = event.y_root
    
    # Save initial widget position relative to parent
    widget._drag_start_pos_x = widget.winfo_x()
    widget._drag_start_pos_y = widget.winfo_y()
    
    # Ensure we have grid info (redundant but safe)
    if not hasattr(widget, '_original_grid_info') and widget.grid_info():
        widget._original_grid_info = widget.grid_info()


def on_resize_start_impl(self, event, widget=None):
    """Begin resizing widget"""
    if self.layout_locked:
        return "break"
        
    if widget is None:
        widget = event.widget
    widget._interaction_mode = 'resize'
    
    # Save absolute start position of mouse
    widget._drag_start_root_x = event.x_root
    widget._drag_start_root_y = event.y_root
    
    # Save initial size
    widget._start_width = widget.winfo_width()
    widget._start_height = widget.winfo_height()
    
    # Ensure we have grid info
    if not hasattr(widget, '_original_grid_info') and widget.grid_info():
        widget._original_grid_info = widget.grid_info()
    return "break"


def on_mouse_motion_impl(self, event, widget=None):
    """Handle dragging or resizing motion with performance throttling"""
    if self.layout_locked:
        return "break"
        
    if widget is None:
        widget = event.widget
    
    if not hasattr(widget, '_interaction_mode'):
        return
    
    # PERFORMANCE THROTTLE: Limit updates to ~60fps (16ms)
    curr_time = time.time()
    if curr_time - self._last_motion_time < 0.016:
        # Still update the physical position of the widget being interacted with
        # or the user will feel lag in the initial drag/resize itself.
        self._update_widget_position(event, widget)
        return
    
    self._last_motion_time = curr_time
    
    # Apply positioning only (No collision, No auto-resize)
    self._update_widget_position(event, widget)


def on_recent_record_click_impl(self, event):
    """최근 기록 테이블의 항목을 클릭했을 때 상단 입력 폼에 해당 데이터를 로드"""
    selection = self.tv_recent.selection()
    if not selection: return
    item = self.tv_recent.item(selection[0])
    values = item.get('values')
    if not values: return
    
    record_id = values[0]
    
    if hasattr(self, 'daily_usage_df') and not self.daily_usage_df.empty:
        try:
            record_idx = int(record_id)
            if record_idx in self.daily_usage_df.index:
                record = self.daily_usage_df.loc[record_idx].to_dict()
                # Use existing method to populate the form
                from site_apps.central.src.views.daily_date_context import load_recent_record
                if not load_recent_record(self, record):
                    return
                from site_apps.central.src.views.daily_record_save import remember_source
                remember_source(self, record_idx)
        except Exception as e:
            print(f"Error loading recent record: {e}")


def _on_daily_usage_select_impl(self, event):
    """Load the selected record into the entry form."""
    if not hasattr(self, 'daily_usage_tree'):
        return
    selection = self.daily_usage_tree.selection()
    if not selection:
        return
    tags = self.daily_usage_tree.item(selection[0], 'tags')
    if tags and tags[0].isdigit():
        idx = int(tags[0])
        if idx in self.daily_usage_df.index:
            from site_apps.central.src.views.daily_date_context import load_recent_record
            if not load_recent_record(self, self.daily_usage_df.loc[idx].to_dict()):
                return
            from site_apps.central.src.views.daily_record_save import remember_source
            remember_source(self, idx)


def on_budget_tree_select_impl(self, event):
    """No-op - 하단 목록 제거됨"""
    pass


def _on_daily_usage_resize_impl(self, event):
    """Handle window resize to maintain sash ratio or absolute position if locked"""
    try:
        if not hasattr(self, 'daily_usage_paned'): return
        
        # If locked, maintain absolute position from top
        if hasattr(self, 'daily_usage_sash_locked') and self.daily_usage_sash_locked:
            self._restore_locked_position()
            return

        # Otherwise maintain ratio
        if hasattr(self, 'tab_config') and 'daily_usage_sash_ratio' in self.tab_config:
            ratio = self.tab_config['daily_usage_sash_ratio']
            total_h = self.daily_usage_paned.winfo_height()
            
            if total_h > 200:
                new_pos = int(total_h * ratio)
                min_pos, max_pos = 50, total_h - 50
                new_pos = max(min_pos, min(new_pos, max_pos))
                
            getattr(self.daily_usage_paned, "sashpos", lambda *args: 500)(0, new_pos)
    except Exception as e:
        print(f"Error handling resize: {e}")


def _on_main_window_resize_impl(self, event):
    """Restore pane positions once after a burst of root geometry events."""
    if event.widget is not self.root:
        return
    size = (event.width, event.height)
    if getattr(self, '_last_root_size', None) == size:
        return
    self._last_root_size = size
    pending = getattr(self, '_resize_panes_job', None)
    if pending is not None:
        self.root.after_cancel(pending)

    def restore():
        self._resize_panes_job = None
        config = getattr(self, 'tab_config', {})
        if hasattr(self, 'daily_usage_paned') and 'daily_usage_sash_ratio' in config:
            self._ensure_daily_usage_sash_visibility()
        if hasattr(self, 'inout_paned') and 'inout_sash_ratio' in config:
            self._ensure_inout_sash_visibility()
        if hasattr(self, 'monthly_paned'):
            self._ensure_monthly_sash_visibility()

    self._resize_panes_job = self.root.after(100, restore)


def on_daily_usage_tree_select_impl(self, event):
    """No-op: details panel removed"""
    pass


def on_tab_drag_start_impl(self, event):
    """No-op: tab drag reordering disabled to prevent accidental moves"""
    pass


def on_tab_drag_impl(self, event):
    """No-op: tab drag reordering disabled to prevent accidental moves"""
    pass


def on_tab_drag_end_impl(self, event):
    """No-op: tab drag reordering disabled to prevent accidental moves"""
    pass


def _cancel_tab_config_save(app):
    pending = getattr(app, '_tab_config_save_after_id', None)
    if pending is not None:
        app.root.after_cancel(pending)
        app._tab_config_save_after_id = None


def _schedule_tab_config_save(app):
    if not getattr(app, 'is_ready', False):
        return
    # Update selected tab in memory immediately; debounce full disk/Tcl width dump to idle
    try:
        idx = app.notebook.index("current")
        if hasattr(app, 'tab_config') and isinstance(app.tab_config, dict):
            app.tab_config['selected_tab'] = idx
            app.tab_config['selected_tab_text'] = app.notebook.tab(idx, "text")
    except Exception:
        pass
    _cancel_tab_config_save(app)

    def save():
        app._tab_config_save_after_id = None
        app._tab_only_config_save = True
        try:
            app.save_tab_config()
        finally:
            app._tab_only_config_save = False

    app._tab_config_save_after_id = app.root.after(1200, save)


_HISTORY_TAB_INPUTS = {
    "daily": (
        ("daily_usage_df", "materials_df", "budget_df"),
        ("ent_daily_start_date", "ent_daily_end_date", "cb_daily_filter_site",
         "cb_daily_filter_company", "cb_daily_filter_material", "cb_daily_filter_equipment",
         "cb_daily_filter_worker", "cb_daily_filter_vehicle", "cb_daily_filter_shift",
         "cb_daily_filter_method", "daily_search"),
    ),
    "inout": (
        ("transactions_df", "daily_usage_df", "materials_df"),
        ("cb_trans_filter_mat", "cb_trans_filter_site", "cb_trans_filter_vehicle", "trans_search"),
    ),
    "budget": (
        ("daily_usage_df", "materials_df", "budget_df"),
        ("cb_budget_view_site", "budget_view_start", "budget_view_end"),
    ),
}


def _history_tab_file_state(app):
    path = getattr(app, "db_path", None)
    if not path:
        return None
    try:
        stat = os.stat(path)
    except OSError:
        return None
    return (os.path.abspath(path), stat.st_ino, stat.st_size, stat.st_mtime_ns, stat.st_mtime)


def _refresh_history_tab_on_entry(app, tab, refresh):
    """Reuse a rendered view only when its file, filters and in-memory data agree."""
    frame_names, filter_names = _HISTORY_TAB_INPUTS[tab]
    cache = vars(app).setdefault("_history_tab_cache", {})
    file_state = _history_tab_file_state(app)

    def options():
        return (
            tuple(getattr(app, name).get() if hasattr(app, name) else None for name in filter_names),
            tuple(getattr(app, "sites", ())),
            tuple(getattr(app, "hidden_sites", ())),
            datetime.now().date(),
        )

    previous = cache.get(tab)
    if file_state and file_state[-1] != getattr(app, "_last_loaded_db_mtime", None):
        app.load_data()
        previous = None
    elif previous and previous[0] != file_state and file_state:
        # The file may have been replaced even when its modification time was preserved.
        app.load_data()
        previous = None

    def matches_frame(name, saved):
        current = getattr(app, name, None)
        return current is saved if current is None or saved is None else current.equals(saved)

    if (previous and file_state and not getattr(app, "_inventory_load_failed", False)
            and previous[:2] == (file_state, options())
            and all(matches_frame(name, saved) for name, saved in zip(frame_names, previous[2]))):
        return

    cache.pop(tab, None)
    if (refresh() is not False and file_state and file_state == _history_tab_file_state(app)
            and not getattr(app, "_inventory_load_failed", False)):
        snapshots = []
        for name in frame_names:
            frame = getattr(app, name, None)
            snapshot = None if frame is None else frame.copy(deep=True)
            if snapshot is not None:
                for column in snapshot.select_dtypes(include="object"):
                    for index, value in enumerate(snapshot[column]):
                        if isinstance(value, (dict, list, set, tuple)):
                            snapshot.iat[index, snapshot.columns.get_loc(column)] = deepcopy(value)
            snapshots.append(snapshot)
        cache[tab] = (file_state, options(), snapshots)


def refresh_daily_history_on_entry(app):
    """Share the first render across startup, data entry and query tabs."""
    def refresh():
        app.refresh_inquiry_filters()
        return app.update_daily_usage_view()

    _refresh_history_tab_on_entry(app, "daily", refresh)


def on_tab_changed_impl(self, event=None):
    """Handle tab selection change event"""
    try:
        _schedule_tab_config_save(self)

        # 1-1. 탭 이동 시 실제 데이터(Excel)는 변경사항이 있을 때만 안전하게 저장
        # (단순 탭 이동/조회 시 동기식 대용량 엑셀 디스크 쓰기로 인한 UI 멈춤 현상 제거)
        if getattr(self, 'is_ready', False) and getattr(self, '_data_dirty', False):
            if self.save_data():
                self._data_dirty = False
        
        # 2. Handle specific tab UI adjustments
        current_tab = self.notebook.select()
        if not current_tab:
            return
            
        # Convert widget path to index if needed
        try:
            current_tab_idx = self.notebook.index("current")
            tab_text = self.notebook.tab(current_tab_idx, "text")
        except:
            tab_text = ""

        # Check for Daily Usage tab
        if (hasattr(self, 'tab_daily_usage') and str(current_tab) == str(self.tab_daily_usage)) or \
           tab_text == '현장별 일일 사용량 기입':
            
            print("Daily usage tab selected - ensuring visibility")
            refresh_daily_history_on_entry(self)
            self.root.after(80, self._ensure_daily_usage_sash_visibility)
            self.root.after(200, self._ensure_canvas_scroll_region)
            self.root.after(150, self._ensure_sash_visible)
        
        elif tab_text == '현장 일일기록 조회 및 관리':
            refresh_daily_history_on_entry(self)
        elif tab_text == '월별 집계':
            if not getattr(self, '_inquiry_filters_synced', False) or getattr(self, '_monthly_view_dirty', True):
                self.refresh_inquiry_filters()
                self._inquiry_filters_synced = True
            self.update_monthly_usage_view()
            self.root.after(50, self._ensure_monthly_sash_visibility)
        elif tab_text == '공사실행예산서':
            _refresh_history_tab_on_entry(self, "budget", self.update_budget_site_view)
        elif tab_text == '입출고 관리':
            print("In/Out Management tab selected - refreshing history")
            _refresh_history_tab_on_entry(self, "inout", self.refresh_inout_history)
        elif tab_text == '비파괴검사 성적서/보고서':
            if hasattr(self, 'tab_ndt_report') and hasattr(self.tab_ndt_report, 'ensure_initialized'):
                self.tab_ndt_report.ensure_initialized()
    except Exception as e:
        print(f"Error in tab change handler: {e}")


def on_closing_impl(self):
    """Handle window closing event"""
    if getattr(self, 'batch_export_active', False):
        messagebox.showinfo('보고서 일괄 출력', '일괄 출력이 끝난 뒤 앱을 종료해 주세요.', parent=self.root)
        return
    work_log = getattr(self, "tab_daily_work_log", None)
    stage = getattr(work_log, "monthly_report_active_stage", None)
    if stage:
        messagebox.showinfo(
            "월간진도보고서 생성 중",
            f"현재 단계: {stage}\n생성이 끝난 뒤 앱을 종료할 수 있습니다.",
            parent=self.root,
        )
        return
    drafts = []
    if getattr(work_log, '_log_baseline', None) is not None:
        if getattr(work_log, '_active_editor_state', None):
            work_log._commit_active_cell_editor()
        if work_log._capture_log_input() != work_log._log_baseline:
            drafts.append('작업/감독일보')
    if (getattr(self, '_budget_baseline', None) is not None
            and getattr(self, '_budget_loaded_site', '') != '전체'
            and self._capture_budget_input() != self._budget_baseline):
        drafts.append('실행예산서')
    recovery = getattr(self, 'daily_recovery', None)
    can_keep = recovery is not None and all(
        any(form.ready and form.title == title for form in recovery.forms) for title in drafts)
    if drafts and not messagebox.askyesno(
            '저장하지 않은 변경 사항',
            '다음 화면에 저장하지 않은 내용이 있습니다.\n\n' + '\n'.join(drafts)
            + ('\n\n임시저장 후 종료할까요? 다음에 화면을 열 때 복구할 수 있습니다.'
               if can_keep else '\n\n변경 내용을 버리고 종료할까요?')
            + '\n계속 작성하려면 ‘아니요’를 선택하세요.',
            parent=self.root, default=messagebox.NO):
        return
    if recovery is not None and not recovery.flush_all():
        if not messagebox.askyesno('임시저장 실패',
                '최근 입력을 임시저장하지 못했습니다. 그래도 종료할까요?', parent=self.root, default='no'):
            return
    _cancel_tab_config_save(self)
    if work_log is not None and hasattr(work_log, 'capture_visible_sash_before_close'):
        work_log.capture_visible_sash_before_close()
    self.save_tab_config(force=True)
    if hasattr(self, 'ndt_calculator') and hasattr(self.ndt_calculator, 'save_ui_state'):
        self.ndt_calculator.save_ui_state()
    if hasattr(self, 'tab_ndt_report') and hasattr(self.tab_ndt_report, 'on_closing'):
        try:
            self.tab_ndt_report.on_closing()
        except Exception:
            pass
    self.is_ready = False  # 프로그램 종료 중 발생하는 UI 이벤트가 설정을 덮어쓰는 것 방지
    if recovery is not None:
        recovery.stop()
    self.root.destroy()


