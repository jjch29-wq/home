import logging
import pandas as pd
import json
import os
import time
from datetime import datetime
import traceback
import tkinter as tk
from tkinter import messagebox

logger = logging.getLogger(__name__)

POWER_MATERIALS_COLUMN = '소모성자재 사용'
SUPERVISOR_CHEMICALS_COLUMN = '감독일보 약품'


def normalize_inventory_headers(df):
    import re

    columns = [re.sub(r'\s+', '', str(column)) for column in df.columns]
    for canonical in (POWER_MATERIALS_COLUMN, SUPERVISOR_CHEMICALS_COLUMN):
        compact = canonical.replace(' ', '')
        aliases = [i for i, column in enumerate(columns) if re.fullmatch(fr'{compact}(?:\.\d+)?', column)]
        if not aliases:
            continue
        if len(aliases) > 1:
            # Keep the canonical value first, and recover historical rows from
            # compact or pandas-suffixed copies left by older saves.
            priority = sorted(aliases, key=lambda i: str(df.columns[i]).strip() != canonical)
            values = df.iloc[:, priority[0]].replace(r'^\s*$', pd.NA, regex=True)
            for index in priority[1:]:
                values = values.combine_first(df.iloc[:, index].replace(r'^\s*$', pd.NA, regex=True))
            keep = [i for i in range(len(columns)) if i not in aliases[1:]]
            df = df.iloc[:, keep].copy()
            columns = [columns[i] for i in keep]
            df.isetitem(keep.index(aliases[0]), values)
        columns[aliases[0]] = canonical
    df.columns = columns
    return df


def _resolve_operations_workbook_path(self):
    """Return (inv_path, ops_path, separate_ops) for the active profile."""
    inv_path = os.path.abspath(self.db_path)
    active_profile = getattr(self, 'site_profile', None)
    if active_profile is None:
        try:
            from site_apps.central.src.site_profile import get_active_profile
            active_profile = get_active_profile()
        except Exception:
            active_profile = None
    if (
        active_profile is not None
        and not active_profile.is_central
        and getattr(active_profile, 'inventory_mode', 'shared') == 'shared'
    ):
        from site_apps.central.src.site_profile import resolve_operations_db_path
        ops_path = os.path.abspath(resolve_operations_db_path(active_profile, self.db_path))
        return inv_path, ops_path, (ops_path != inv_path)
    return inv_path, inv_path, False


def _dataframe_signature(df):
    """Return a stable digest for change detection on shared inventory sheets."""
    import hashlib
    if df is None:
        return None
    try:
        csv_bytes = df.to_csv(index=False).encode('utf-8', errors='replace')
    except Exception:
        csv_bytes = repr(df.to_dict(orient='list')).encode('utf-8', errors='replace')
    return hashlib.sha256(csv_bytes).hexdigest()


def load_data_impl(self):
    import re
    import hashlib
    self._inventory_load_failed = False
    inv_path, ops_path, separate_ops = _resolve_operations_workbook_path(self)
    power = separate_ops and getattr(getattr(self, 'site_profile', None), 'profile_id', '') == 'sinincheon'
    self._operations_db_path = ops_path
    self._separate_operations_db = separate_ops
    # Keep the version read by this editor; never silently overwrite a newer file.
    try:
        with open(self.db_path, 'rb') as stream:
            self._inventory_version = (inv_path, hashlib.sha256(stream.read()).hexdigest())
    except FileNotFoundError:
        self._inventory_version = (inv_path, None)
    if separate_ops:
        try:
            with open(ops_path, 'rb') as stream:
                self._operations_version = (ops_path, hashlib.sha256(stream.read()).hexdigest())
        except FileNotFoundError:
            self._operations_version = (ops_path, None)
    else:
        self._operations_version = self._inventory_version
    def normalize_cols(df):
        if df is not None:
            # 1. Standardize whitespace and handle numeric column names
            df = normalize_inventory_headers(df)
            
            # 2. [ROBUST] Fallback mapping for common garbled column names
            # Instead of a complex map, we focus on the most critical ones using partial matches
            new_cols = {}
            for col in df.columns:
                c = str(col)
                if 'ǰ' in c: new_cols[col] = '품목명'
                elif '𵨸' in c: new_cols[col] = '모델명'
                elif 'â' in c: new_cols[col] = '창고'
                elif '˻' in c: 
                    if '緮' in c or '量' in c: new_cols[col] = '검사량'
                    else: new_cols[col] = '검사방법'
                elif 'ܰ' in c: new_cols[col] = '단가'
                elif 'ȸڵ' in c: new_cols[col] = '회사코드'
            
            if new_cols:
                df.rename(columns=new_cols, inplace=True)
        return df

    try:
        logger.debug("Loading data from %s...", self.db_path)
        
        # Check if database exists in app_dir. If not, try to restore from bundle_dir
        if not os.path.exists(self.db_path):
            db_basename = os.path.basename(self.db_path)
            bundled_db = os.path.join(self.bundle_dir, db_basename)
            logger.debug("Main DB not found. Trying to restore from bundle: %s", bundled_db)
            if os.path.exists(bundled_db):
                import shutil
                try:
                    shutil.copy2(bundled_db, self.db_path)
                    with open(self.db_path, 'rb') as stream:
                        self._inventory_version = (os.path.abspath(self.db_path), hashlib.sha256(stream.read()).hexdigest())
                    logger.debug("Restored DB from bundle.")
                    # Also try to copy config if it exists in bundle but not in app_dir
                    config_basename = os.path.basename(self.config_path)
                    bundled_config = os.path.join(self.bundle_dir, config_basename)
                    if os.path.exists(bundled_config) and not os.path.exists(self.config_path):
                        shutil.copy2(bundled_config, self.config_path)
                        logger.debug("Restored Config from bundle.")
                except Exception as e:
                    print(f"Failed to restore data from bundle: {e}")

        if not os.path.exists(self.db_path):
            logger.debug("DB still not found. Initializing new DataFrames.")
            # Initialize with new schema if still not found
            self.materials_df = pd.DataFrame(columns=[
                'MaterialID', '회사코드', '관리품번', '품목명', 'SN', '창고',
                '모델명', '규격', '품목군코드', '공급업체', '제조사', '제조국', 
                '가격', '원가', '관리단위', '수량', '재고하한', 'Active'
            ])
            self.transactions_df = pd.DataFrame(columns=['Date', 'MaterialID', 'Site', 'Type', 'Quantity', 'Note', 'User', '차량번호', '주행거리', '차량점검', '차량비고'])
            self.monthly_usage_df = pd.DataFrame(columns=['MaterialID', 'Year', 'Month', 'Site', 'Usage', 'Note', 'Entry Date'])
            self.daily_usage_df = pd.DataFrame(columns=['Date', 'Site', '업체명', 'MaterialID', 'Usage', 'Note', 'EntryTime',
                                            'RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크',
                                            'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타', '장비명', '검사방법', '검사량',
                                            '단가', '출장비', '일식', '검사비', '회사코드',
                                            'User', 'WorkTime', 'OT',
                                            'User2', 'WorkTime2', 'OT2',
                                            'User3', 'WorkTime3', 'OT3',
                                            'User4', 'WorkTime4', 'OT4',
                                            'User5', 'WorkTime5', 'OT5',
                                            'User6', 'WorkTime6', 'OT6',
                                            'User7', 'WorkTime7', 'OT7',
                                            'User8', 'WorkTime8', 'OT8',
                                            'User9', 'WorkTime9', 'OT9',
                                            'User10', 'WorkTime10', 'OT10',
                                            '차량번호', '주행거리', '차량점검', '차량비고'])
            self.budget_df = pd.DataFrame(columns=['Site', 'Period', 'Revenue', 'UnitPrice', 'LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost', 'Profit', 'Note', 'LaborDetail', 'MaterialDetail', 'ExpenseDetail', 'Actual_Period', 'Actual_Revenue', 'Actual_UnitPrice', 'Actual_LaborCost', 'Actual_MaterialCost', 'Actual_Expense', 'Actual_OutsourceCost', 'Actual_Profit', 'Actual_Note', 'Actual_LaborDetail', 'Actual_MaterialDetail', 'Actual_ExpenseDetail'])
        else:
            logger.debug("DB found. Reading Excel...")
            # 1. Materials
            self.materials_df = pd.read_excel(self.db_path, sheet_name='Materials')
            self.materials_df = normalize_cols(self.materials_df)
            self.materials_df = self._sync_dataframe_schema(self.materials_df, 'Materials')
            
            # Handle column rename from '품명' to '품목명'
            if '품명' in self.materials_df.columns and '품목명' not in self.materials_df.columns:
                self.materials_df.rename(columns={'품명': '품목명'}, inplace=True)
            
            # [NEW] Handle various quantity column aliases to prevent 0.0 readings
            qty_aliases = {'기초재고': '수량', '현재고': '수량', 'Stock': '수량', 'Quantity': '수량', 'Qty': '수량', '재고': '수량'}
            for alias, target in qty_aliases.items():
                if alias in self.materials_df.columns and target not in self.materials_df.columns:
                    logger.debug("Mapping %s to %s", alias, target)
                    self.materials_df.rename(columns={alias: target}, inplace=True)
            
            logger.debug("Materials columns loaded: %s", self.materials_df.columns.tolist())
            
            # Ensure Active is numeric and handle NaNs (treat as Active=1)
            self.materials_df['Active'] = pd.to_numeric(self.materials_df['Active'], errors='coerce').fillna(1)
            
            # [STABILITY] Ensure MaterialID is consistently numeric
            if 'MaterialID' in self.materials_df.columns:
                self.materials_df['MaterialID'] = pd.to_numeric(self.materials_df['MaterialID'], errors='coerce')
            
            # Force specific columns to string type and clean numeric artifacts (.0, -0.0)
            str_cols = ['회사코드', '관리품번', '품목명', 'SN', '창고', '모델명', '규격', 
                        '품목군코드', '공급업체', '제조사', '제조국', '관리단위']
            for col in str_cols:
                if col in self.materials_df.columns:
                    # Ensure all strings are stripped and nan-free
                    self.materials_df[col] = self.materials_df[col].astype(str).str.strip().replace(['nan', 'None', 'NULL', '-0.0', '0.0', 'NaN', 'NaN.0'], '')
                    self.materials_df[col] = self.materials_df[col].str.replace(r'\.0$', '', regex=True)
            
            # [NEW] One-time Data Migration: Strip "MT " and "PT " prefixes from NDT medicine models
            # This ensures existing records are correctly summarized in the Inventory Status tab.
            if not self.materials_df.empty:
                ndt_parent_cats = ["PT약품", "MT약품", "NDT약품"]
                # Normalize category names for matching
                temp_cats = self.materials_df['품목명'].astype(str).str.replace(' ', '').str.upper()
                mask = temp_cats.isin(ndt_parent_cats)
                if mask.any():
                    def strip_ndt_prefix(model):
                        s = str(model).strip()
                        # Check for PT or MT prefix followed by a space
                        if s.upper().startswith("MT "): return s[3:].strip()
                        if s.upper().startswith("PT "): return s[3:].strip()
                        return s
                    
                    self.materials_df.loc[mask, '모델명'] = self.materials_df.loc[mask, '모델명'].apply(strip_ndt_prefix)
                    
                    # [FIX] NDT 약품(MT/PT) 중 파일 원본의 Active 값이 없는(NaN) 경우에만 기본값 처리하고,
                    # 이미 명시적으로 지정된 Active 값(0 또는 1)은 임의로 덮어쓰지 않고 보존
                    if 'Active' in self.materials_df.columns:
                        self.materials_df['Active'] = pd.to_numeric(self.materials_df['Active'], errors='coerce').fillna(0).astype(int)
                    print(f"DEBUG: Migrated {mask.sum()} NDT items by stripping prefixes.")
            
            # 2. Transactions
            self.transactions_df = pd.read_excel(self.db_path, sheet_name='Transactions')
            self.transactions_df = normalize_cols(self.transactions_df)
            self.transactions_df = self._sync_dataframe_schema(self.transactions_df, 'Transactions')
            
            # Ensure Date column is datetime and MaterialID is numeric
            if not self.transactions_df.empty:
                self.transactions_df['Date'] = pd.to_datetime(self.transactions_df['Date'], errors='coerce')
                self.transactions_df['MaterialID'] = pd.to_numeric(self.transactions_df['MaterialID'], errors='coerce')
                
                # Force string columns and clean numeric artifacts
                for col in ['Type', 'Note', 'User', 'Site', '차량번호', '주행거리', '차량점검', '차량비고']:
                    self.transactions_df[col] = self.transactions_df[col].astype(str).replace(['nan', 'None', 'NULL', '-0.0', '0.0', 'NaN'], '')
                    self.transactions_df[col] = self.transactions_df[col].str.replace(r'\.0$', '', regex=True)
                
                # One-time cleanup: Remove '현장사용' and redundant model names from historical notes
                self.transactions_df['Note'] = self.transactions_df['Note'].astype(str).str.replace('현장사용', '', regex=False).str.strip()
                
                # Clean up notes that are identical to model names
                if not self.transactions_df.empty and not self.materials_df.empty:
                    # Create a map for MaterialID -> Model Name
                    id_to_model = self.materials_df.set_index('MaterialID')['모델명'].astype(str).to_dict()
                    
                    def clean_redundant_note(row):
                        note = str(row['Note']).strip()
                        mat_id = row['MaterialID']
                        model = str(id_to_model.get(mat_id, '')).strip()
                        if note and model and note == model:
                            return ''
                        return note
                        
                    self.transactions_df['Note'] = self.transactions_df.apply(clean_redundant_note, axis=1)
                
                # Normalize OUT transaction quantities to negative and strip Site names
                if not self.transactions_df.empty:
                    if 'Site' in self.transactions_df.columns:
                        self.transactions_df['Site'] = self.transactions_df['Site'].astype(str).str.strip().replace(['nan', 'None'], '')
                    
                    out_mask = (self.transactions_df['Type'] == 'OUT') & (self.transactions_df['Quantity'] > 0)
                    if out_mask.any():
                        self.transactions_df.loc[out_mask, 'Quantity'] = -self.transactions_df.loc[out_mask, 'Quantity']
                        print(f"DEBUG: Normalized {out_mask.sum()} OUT transactions to negative.")
            
            # 3. Monthly Usage (profile-isolated when separate_ops is True)
            ops_source = ops_path if separate_ops else self.db_path
            power_sheets = set()
            if power and self._operations_version[1] is not None:
                with pd.ExcelFile(ops_source, engine='openpyxl') as book:
                    power_sheets = set(book.sheet_names)
                if 'DailyUsage' not in power_sheets:
                    raise ValueError('신인천 업무 파일에 DailyUsage 시트가 없습니다.')
            try:
                if separate_ops and not os.path.exists(ops_source):
                    raise FileNotFoundError(ops_source)
                self.monthly_usage_df = pd.read_excel(ops_source, sheet_name='MonthlyUsage', dtype={'Site': str, 'Note': str})
                self.monthly_usage_df = normalize_cols(self.monthly_usage_df)
                self.monthly_usage_df = self._sync_dataframe_schema(self.monthly_usage_df, 'MonthlyUsage')
                
                if not self.monthly_usage_df.empty:
                    self.monthly_usage_df['MaterialID'] = pd.to_numeric(self.monthly_usage_df['MaterialID'], errors='coerce')
                    self.monthly_usage_df['EntryDate'] = pd.to_datetime(self.monthly_usage_df['EntryDate'])
                    
                    self.monthly_usage_df['Site'] = self.monthly_usage_df['Site'].astype(str).str.strip().replace(['nan', 'None'], '')
            except Exception as e:
                if 'MonthlyUsage' in power_sheets:
                    raise
                print(f"DEBUG: Failed to load MonthlyUsage: {e}")
                self.monthly_usage_df = pd.DataFrame(columns=['MaterialID', 'Year', 'Month', 'Site', 'Usage', 'Note', 'EntryDate'])
            
            # 4. Daily Usage (profile-isolated when separate_ops is True)
            try:
                if separate_ops and not os.path.exists(ops_source):
                    raise FileNotFoundError(ops_source)
                # Explicitly set dtypes for vehicle and note columns to avoid float inference for empty cells
                self.daily_usage_df = pd.read_excel(ops_source, sheet_name='DailyUsage',
                                                    dtype={'Site': str, 'Note': str, 'User': str,
                                                           '차량번호': str, '주행거리': str, '차량점검': str, '차량비고': str,
                                                           'MaterialID': object})  # [FIX] Keep text MaterialIDs (e.g. 'JIREH Scanner') as-is, prevent NaN coercion
                logger.debug("Loaded %d records from DailyUsage sheet.", len(self.daily_usage_df))
                self.daily_usage_df = normalize_cols(self.daily_usage_df)
                
                # [NEW] Column Name Migration for Daily Usage
                if '날짜' in self.daily_usage_df.columns:
                    if 'Date' not in self.daily_usage_df.columns:
                        self.daily_usage_df.rename(columns={'날짜': 'Date'}, inplace=True)
                    else:
                        # Merge if both exist
                        self.daily_usage_df['Date'] = self.daily_usage_df['Date'].fillna(self.daily_usage_df['날짜'])
                        self.daily_usage_df.drop(columns=['날짜'], inplace=True)

                if '현장' in self.daily_usage_df.columns:
                    if 'Site' not in self.daily_usage_df.columns:
                        self.daily_usage_df.rename(columns={'현장': 'Site'}, inplace=True)
                    else:
                        self.daily_usage_df['Site'] = self.daily_usage_df['Site'].fillna(self.daily_usage_df['현장'])
                        self.daily_usage_df.drop(columns=['현장'], inplace=True)

                if '수량' in self.daily_usage_df.columns:
                    if 'Usage' not in self.daily_usage_df.columns:
                        self.daily_usage_df.rename(columns={'수량': 'Usage'}, inplace=True)
                    else:
                        self.daily_usage_df['Usage'] = self.daily_usage_df['Usage'].fillna(self.daily_usage_df['수량'])
                        self.daily_usage_df.drop(columns=['수량'], inplace=True)

                self.daily_usage_df = self._sync_dataframe_schema(self.daily_usage_df, 'DailyUsage')

                # [NEW] Migrate FilmCount to Usage/수량 if needed (for legacy data)
                if 'FilmCount' in self.daily_usage_df.columns or '필름매수' in self.daily_usage_df.columns:
                    f_col = 'FilmCount' if 'FilmCount' in self.daily_usage_df.columns else '필름매수'
                    u_col = 'Usage' if 'Usage' in self.daily_usage_df.columns else ('수량' if '수량' in self.daily_usage_df.columns else None)
                    
                    if u_col and f_col:
                        # If usage is 0/empty, take FilmCount as fallback for legacy records
                        self.daily_usage_df[u_col] = pd.to_numeric(self.daily_usage_df[u_col], errors='coerce').fillna(0)
                        self.daily_usage_df[f_col] = pd.to_numeric(self.daily_usage_df[f_col], errors='coerce').fillna(0)
                        mask = (self.daily_usage_df[u_col] == 0) & (self.daily_usage_df[f_col] > 0)
                        # self.daily_usage_df.loc[mask, u_col] = self.daily_usage_df.loc[mask, f_col]
                        # [DEFENSIVE] Do NOT migrate if we want to keep them separate now. 
                        # We just keep both columns.
                        pass 

                                                    
                if not self.daily_usage_df.empty:
                    self.daily_usage_df['Date'] = pd.to_datetime(self.daily_usage_df['Date'])
                    self.daily_usage_df['EntryTime'] = pd.to_datetime(self.daily_usage_df['EntryTime'])
                    
                    # Fill NaNs and clean numeric artifacts in string columns
                    string_columns = ['Site', 'Note', '장비명', '보조장비', '검사방법', '업체명', '차량번호', '주행거리', '차량점검', '차량비고', '검사품명', '적용코드', '성적서번호']
                    # Add all users, worktimes and OT columns
                    for i in range(1, 11):
                        u_col = 'User' if i == 1 else f'User{i}'
                        w_col = 'WorkTime' if i == 1 else f'WorkTime{i}'
                        o_col = 'OT' if i == 1 else f'OT{i}'
                        string_columns.extend([u_col, w_col, o_col])
                        
                    for col in string_columns:
                        if col not in self.daily_usage_df.columns:
                            self.daily_usage_df[col] = ''
                        
                        # [SAFE] Ensure NO numeric-locked columns receive an empty string by accident
                        # Only apply string replacement if the column is NOT designated as numeric later
                        numeric_intended = ['Usage', '검사량', '단가', '출장비', '일식', '검사비', '수량', 'OT', 'OT금액']
                        for i in range(1, 11): numeric_intended.append(f'OT{i}')
                        
                        if col not in numeric_intended:
                            # Ensure all strings are stripped and nan-free
                            self.daily_usage_df[col] = self.daily_usage_df[col].astype(str).str.strip().replace(['nan', 'None', 'NULL', '-0.0', '0.0', 'NaN', 'NAN', 'nan.0'], '')
                    
                    # Normalize worker titles (e.g. '박상태' -> '계장 박상태')
                    worker_name_map = {'박상태': '계장 박상태'}
                    for i in range(1, 11):
                        u_col = 'User' if i == 1 else f'User{i}'
                        if u_col in self.daily_usage_df.columns:
                            self.daily_usage_df[u_col] = self.daily_usage_df[u_col].replace(worker_name_map)
                    
                    # Add/Fix columns for auto-calculation
                    if '검사방법' not in self.daily_usage_df.columns and '검사량' in self.daily_usage_df.columns:
                        # Migrate old string '검사량' (PAUT, UT...) to '검사방법'
                        self.daily_usage_df['검사방법'] = self.daily_usage_df['검사량'].astype(str)
                        self.daily_usage_df['검사량'] = 0.0
                    
                    for col in ['검사량', '단가', '출장비', '일식', '검사비', '수량']:
                        if col not in self.daily_usage_df.columns:
                            self.daily_usage_df[col] = 0.0
                        else:
                            # [ROBUST] Handle strings with commas before conversion
                            def clean_num(s):
                                if pd.isna(s): return 0.0
                                try:
                                    # Remove commas and handle currency/unit markers if any
                                    clean_s = str(s).replace(',', '').replace('원', '').strip()
                                    return float(clean_s) if clean_s else 0.0
                                except (ValueError, TypeError):
                                    return 0.0
                                
                            self.daily_usage_df[col] = self.daily_usage_df[col].apply(clean_num)
                        
                    # [SELF-HEALING] Recover historical Inspection Fees that were saved as 0 due to previous bugs
                    # Inspection Fee = (Amount * Unit Price) + Travel Expense + Meal Cost
                    if not self.daily_usage_df.empty:
                        zero_fee_mask = (self.daily_usage_df['검사비'] == 0) | (self.daily_usage_df['검사비'].isna())
                        if zero_fee_mask.any():
                            # Only recover if we have the inputs
                            can_recover_mask = zero_fee_mask & (self.daily_usage_df['검사량'] > 0) & (self.daily_usage_df['단가'] > 0)
                            if can_recover_mask.any():
                                recovered_fees = (
                                    (self.daily_usage_df.loc[can_recover_mask, '검사량'] * self.daily_usage_df.loc[can_recover_mask, '단가']) + 
                                    self.daily_usage_df.loc[can_recover_mask, '출장비'].fillna(0)
                                )
                                self.daily_usage_df.loc[can_recover_mask, '검사비'] = recovered_fees
                                print(f"DEBUG: Auto-recovered {can_recover_mask.sum()} historical inspection fees.")
                    
                    # [NEW] Compatibility: If '수량' exists but '검사량' is empty/missing, map '수량' to '검사량'
                    if '수량' in self.daily_usage_df.columns:
                         # If both exist, we prefer '수량' if '검사량' is all zeros or NaNs
                         if '검사량' in self.daily_usage_df.columns:
                             mask = (self.daily_usage_df['검사량'] == 0) | (self.daily_usage_df['검사량'].isna())
                             self.daily_usage_df.loc[mask, '검사량'] = self.daily_usage_df.loc[mask, '수량']
                         else:
                             self.daily_usage_df['검사량'] = self.daily_usage_df['수량']
                    
                    # Ensure MaterialID is numeric
                    if 'MaterialID' in self.daily_usage_df.columns:
                        self.daily_usage_df['MaterialID'] = pd.to_numeric(self.daily_usage_df['MaterialID'], errors='coerce')
                    rtk_columns = ['RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크', 
                                  'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타']
                    for col in rtk_columns:
                        if col not in self.daily_usage_df.columns:
                            self.daily_usage_df[col] = 0.0
                        else:
                            # [CRITICAL] Ensure numeric type for smart hiding aggregation
                            self.daily_usage_df[col] = pd.to_numeric(self.daily_usage_df[col], errors='coerce').fillna(0.0)
                    
                    # Also ensure RTK Category column is removed
                    if 'RTK Category' in self.daily_usage_df.columns:
                        self.daily_usage_df = self.daily_usage_df.drop('RTK Category', axis=1)
                    
            except Exception as e:
                if 'DailyUsage' in power_sheets:
                    raise
                print(f"DEBUG: Failed to load DailyUsage: {e}")
                self.daily_usage_df = pd.DataFrame(columns=['Date', 'Site', 'MaterialID', 'Usage', 'Note', 'EntryTime',
                                                    'RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크',
                                                    'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타', 'User', '장비명', '검사량',
                                                    '단가', '출장비', '일식', '검사비',
                                                    '차량번호', '주행거리', '차량점검', '차량비고', '검사구분', '조인트수', '불량수', '관경(Inch)'])
            
            # 5. Migrate vehicle data from daily_usage_df to transactions_df
            if hasattr(self, 'daily_usage_df') and hasattr(self, 'transactions_df'):
                if not self.daily_usage_df.empty and not self.transactions_df.empty:
                    # Group daily usage by date, site, material to match transactions
                    for _, daily_row in self.daily_usage_df.iterrows():
                        # Handle NaT values safely
                        daily_date = pd.to_datetime(daily_row['Date'], errors='coerce')
                        if pd.isna(daily_date):
                            continue  # Skip rows with invalid dates
                        daily_date = daily_date.normalize()
                        daily_site = str(daily_row['Site']).strip()
                        daily_mat = daily_row['MaterialID']
                        
                        # Find matching transactions
                        mask = (
                            (pd.to_datetime(self.transactions_df['Date'], errors='coerce').dt.normalize() == daily_date) &
                            (self.transactions_df['Site'].str.strip() == daily_site) &
                            (self.transactions_df['MaterialID'] == daily_mat)
                        )
                        
                        # Update vehicle info for matching transactions - ensured string conversion to match Transactions_df dtype
                        if mask.any():
                            self.transactions_df.loc[mask, '차량번호'] = str(daily_row.get('차량번호', '')).strip()
                            self.transactions_df.loc[mask, '주행거리'] = str(daily_row.get('주행거리', '')).strip()
                            self.transactions_df.loc[mask, '차량점검'] = str(daily_row.get('차량점검', '')).strip()
                            self.transactions_df.loc[mask, '차량비고'] = str(daily_row.get('차량비고', '')).strip()


            
            # Add SN column if it doesn't exist (for backward compatibility)
            if 'SN' not in self.materials_df.columns:
                self.materials_df['SN'] = ''
            
            # Migrate old schema if needed
            if 'Equipment Code' in self.materials_df.columns and '회사코드' not in self.materials_df.columns:
                self.migrate_old_schema()
            
            # Apply SN extraction from Model Name to existing data
            if not self.materials_df.empty:
                updated = False
                for idx, row in self.materials_df.iterrows():
                    model = row.get('모델명', '')
                    sn = row.get('SN', '')
                    new_model, new_sn = self.extract_sn_from_model(model, sn)
                    
                    if str(model) != str(new_model) or str(sn) != str(new_sn):
                        self.materials_df.at[idx, '모델명'] = new_model
                        self.materials_df.at[idx, 'SN'] = new_sn
                        updated = True
                
                if updated and not power:
                    self.save_data()

            # 6. Budget (profile-isolated when separate_ops is True)
            try:
                if separate_ops and not os.path.exists(ops_source):
                    raise FileNotFoundError(ops_source)
                self.budget_df = pd.read_excel(ops_source, sheet_name='Budget',
                                               dtype={'Site': str, 'Note': str, 'LaborDetail': str, 'MaterialDetail': str, 'ExpenseDetail': str})
                self.budget_df = normalize_cols(self.budget_df)
                # Add missing detail columns for backward compatibility
                # [FIX] Use 0.0 instead of '' for numeric columns to prevent TypeError: Invalid value '' for dtype 'float64'
                if 'UnitPrice' not in self.budget_df.columns:
                    self.budget_df['UnitPrice'] = 0.0
                if 'LaborDetail' not in self.budget_df.columns:
                    self.budget_df['LaborDetail'] = '{}'
                if 'MaterialDetail' not in self.budget_df.columns:
                    self.budget_df['MaterialDetail'] = '{}'
                if 'ExpenseDetail' not in self.budget_df.columns:
                    self.budget_df['ExpenseDetail'] = '{}'
                if 'Period' not in self.budget_df.columns:
                    self.budget_df['Period'] = ''
                if 'Actual_Period' not in self.budget_df.columns:
                    self.budget_df['Actual_Period'] = ''
                if 'Actual_LaborDetail' not in self.budget_df.columns:
                    self.budget_df['Actual_LaborDetail'] = '{}'
                if 'Actual_MaterialDetail' not in self.budget_df.columns:
                    self.budget_df['Actual_MaterialDetail'] = '{}'
                if 'Actual_ExpenseDetail' not in self.budget_df.columns:
                    self.budget_df['Actual_ExpenseDetail'] = '{}'
            except Exception as e:
                if 'Budget' in power_sheets:
                    raise
                print(f"DEBUG: Budget sheet not found or load failed: {e}")
                self.budget_df = pd.DataFrame(columns=['Site', 'Period', 'Revenue', 'UnitPrice', 'LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost', 'Profit', 'Note', 'LaborDetail', 'MaterialDetail', 'ExpenseDetail', 'Actual_Period', 'Actual_Revenue', 'Actual_UnitPrice', 'Actual_LaborCost', 'Actual_MaterialCost', 'Actual_Expense', 'Actual_OutsourceCost', 'Actual_Profit', 'Actual_Note', 'Actual_LaborDetail', 'Actual_MaterialDetail', 'Actual_ExpenseDetail'])
            
            # [NEW] 7. Settings (Excel-based Rate Management)
            try:
                self.settings_df = pd.read_excel(ops_source if power else self.db_path, sheet_name='Settings')
                self.settings_df = normalize_cols(self.settings_df)
                logger.debug("Loaded Settings sheet.")
            except Exception as e:
                if 'Settings' in power_sheets:
                    raise
                logger.debug("Settings sheet missing or load failed: %s. Initializing defaults.", e)
                # Initialize with hardcoded defaults
                labor_defaults = [
                    ['Labor', r, '', '', s] for r, s in {
                        "이사": 55250000, "부장": 55250000, "차장": 47670000, "과장": 41170000,
                        "대리": 37920000, "계장": 34670000, "주임": 31420000, "기사": 29250000
                    }.items()
                ]
                material_defaults = [
                    ['Material', item, spec, unit, price] for item, spec, unit, price in [
                        ("PT 약품", "세척제", "CAN", 1500), ("PT 약품", "침투제", "CAN", 2300),
                        ("PT 약품", "현상제", "CAN", 2000), ("MT 약품", "백색페인트", "CAN", 2350),
                        ("MT 약품", "흑색자분", "CAN", 1800), ("방사선투과검사 필름", "MX125", "매", 990),
                        ("글리세린", "20L", "통", 100000), ("필름 현상액", "3L", "통", 16500),
                        ("필름 정착액", "3L", "통", 16500), ("수적방지액", "200mL", "통", 2500)
                    ]
                ]
                expense_defaults = [
                    ['Expense', '차량유지비', '주유, 수리, 통행, 주차 등', '일', 150000 // 30],
                    ['Expense', '소모품비', '장갑,일회용 작업복외', '일', 15000 // 30],
                    ['Expense', '복리후생비', '생수, 음료 외 기타', '일', 50000 // 30],
                    ['Expense', 'Se-175', '방사성동위원소 구매', '일', 10000000 // 210]
                ]
                outsource_defaults = [
                    ['Outsource', '케이엔디이', '방사선투과검사', '공수', 15000]
                ]
                self.settings_df = pd.DataFrame(labor_defaults + material_defaults + expense_defaults + outsource_defaults, 
                                               columns=['Category', 'Name', 'Spec', 'Unit', 'Rate'])
                if not power:
                    self.save_data() # Save the newly created sheet

            # [NEW] Ensure budget columns are numeric to prevent NaN assignment errors in some pandas versions
            numeric_cols = ['Revenue', 'UnitPrice', 'LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost', 'Profit', 'Actual_Revenue', 'Actual_UnitPrice', 'Actual_LaborCost', 'Actual_MaterialCost', 'Actual_Expense', 'Actual_OutsourceCost', 'Actual_Profit']
            for col in numeric_cols:
                if col in self.budget_df.columns:
                    self.budget_df[col] = pd.to_numeric(self.budget_df[col], errors='coerce').fillna(0).astype(float)
    except Exception as e:
        self._inventory_load_failed = True
        import traceback
        traceback.print_exc()
        self.show_error_dialog("Error", f"데이터를 불러오는데 실패했습니다: {e}")
        self.materials_df = pd.DataFrame(columns=[
            'MaterialID', '회사코드', '관리품번', '품목명', 'SN', '창고',
            '모델명', '규격', '품목군코드', '공급업체', '제조사', '제조국', 
            '가격', '원가', '관리단위', '수량', '재고하한', 'Active'
        ])
        self.transactions_df = pd.DataFrame(columns=['Date', 'MaterialID', 'Site', 'Type', 'Quantity', 'Note', 'User', '차량번호', '주행거리', '차량점검', '차량비고'])
        self.monthly_usage_df = pd.DataFrame(columns=['MaterialID', 'Year', 'Month', 'Site', 'Usage', 'Note', 'Entry Date'])
        self.daily_usage_df = pd.DataFrame(columns=['Date', 'Site', 'MaterialID', 'Usage', 'Note', 'EntryTime',
                                            'RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크',
                                            'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타', '장비명', '검사량', '회사코드',
                                            '업체명', '단가', '출장비', '일식', '검사비', 'FilmCount',
                                            '차량번호', '주행거리', '차량점검', '차량비고', '검사구분', '조인트수', '불량수'])
        self.budget_df = pd.DataFrame(columns=['Site', 'Period', 'Revenue', 'UnitPrice', 'LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost', 'Profit', 'Note', 'LaborDetail', 'MaterialDetail', 'ExpenseDetail', 'Actual_Period', 'Actual_Revenue', 'Actual_UnitPrice', 'Actual_LaborCost', 'Actual_MaterialCost', 'Actual_Expense', 'Actual_OutsourceCost', 'Actual_Profit', 'Actual_Note', 'Actual_LaborDetail', 'Actual_MaterialDetail', 'Actual_ExpenseDetail'])

    
    # --- [NEW] Global Data Sanitization & Dtype Enforcement ---
    # This definitively prevents "TypeError: Invalid value '' for dtype 'float64'" by ensuring 
    # that all numeric columns are strictly float64 and free of empty strings or text.
    sanitization_map = {
        'budget_df': ['Revenue', 'UnitPrice', 'LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost', 'Profit', 'Actual_Revenue', 'Actual_UnitPrice', 'Actual_LaborCost', 'Actual_MaterialCost', 'Actual_Expense', 'Actual_OutsourceCost', 'Actual_Profit'],
        'daily_usage_df': ['Usage', '검사량', '단가', '출장비', '일식', '검사비', '수량', 
                            'RTK_센터미스', 'RTK_농도', 'RTK_마킹미스', 'RTK_필름마크', 
                            'RTK_취급부주의', 'RTK_고객불만', 'RTK_기타'],
        'materials_df': ['가격', '원가', '수량', '재고하한'],
        'transactions_df': ['Quantity']
    }
    
    for attr, cols in sanitization_map.items():
        if hasattr(self, attr):
            df = getattr(self, attr)
            if df is not None:
                for col in cols:
                    if col in df.columns:
                        # Convert to numeric, turn errors to NaN, then NaN to 0.0, then force float
                        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0).astype(float)
                setattr(self, attr, df)

    # Standardize headers and drop empty Unnamed:* ghost columns.
    for df_attr in ['materials_df', 'transactions_df', 'daily_usage_df', 'budget_df']:
        if hasattr(self, df_attr):
            df = getattr(self, df_attr)
            if df is not None:
                df = normalize_inventory_headers(df)
                ghost_cols = [
                    c for c in df.columns
                    if str(c).startswith('Unnamed:')
                    and df[c].replace('', pd.NA).isna().all()
                ]
                if ghost_cols:
                    df = df.drop(columns=ghost_cols)
                setattr(self, df_attr, df)
        
    # Refresh all inquiry filters once data is loaded
    try:
        self.refresh_inquiry_filters()
    except Exception as e:
        print(f"DEBUG: Initial refresh_inquiry_filters failed: {e}")

    # [PERF] Record latest file modification time to prevent redundant reloads on tab switch
    if hasattr(self, 'db_path') and os.path.exists(self.db_path):
        try:
            self._last_loaded_db_mtime = os.path.getmtime(self.db_path)
        except OSError as error:
            import logging
            logging.getLogger(__name__).warning('Failed to read inventory mtime after load (%s)', type(error).__name__)
    self._shared_inv_snapshot = (
        _dataframe_signature(getattr(self, 'materials_df', None)),
        _dataframe_signature(getattr(self, 'transactions_df', None)),
    )
    self._monthly_view_dirty = True


def save_data_impl(self, require_primary=True):
    """Serialize a complete workbook beside the original before replacing it."""
    import tempfile
    import hashlib
    import logging
    from site_apps.central.src.services.inventory_backup import read_current, snapshot
    logger = logging.getLogger(__name__)
    stage = 'preflight'
    def version(path):
        try:
            with open(path, 'rb') as stream:
                return hashlib.sha256(stream.read()).hexdigest()
        except FileNotFoundError:
            return None

    def resolve_ops_workbook():
        inv_p = os.path.abspath(self.db_path)
        active_profile = getattr(self, 'site_profile', None)
        if active_profile is None:
            try:
                from site_apps.central.src.site_profile import get_active_profile
                active_profile = get_active_profile()
            except Exception:
                active_profile = None
        if (
            active_profile is not None
            and not active_profile.is_central
            and getattr(active_profile, 'inventory_mode', 'shared') == 'shared'
        ):
            from site_apps.central.src.site_profile import resolve_operations_db_path
            ops_p = os.path.abspath(resolve_operations_db_path(active_profile, self.db_path))
            return inv_p, ops_p, (ops_p != inv_p)
        return inv_p, inv_p, False

    def df_signature(df):
        if df is None:
            return None
        try:
            csv_bytes = df.to_csv(index=False).encode('utf-8', errors='replace')
        except Exception:
            csv_bytes = repr(df.to_dict(orient='list')).encode('utf-8', errors='replace')
        return hashlib.sha256(csv_bytes).hexdigest()

    temp_path = None
    power_save = None
    try:
        if getattr(self, '_inventory_load_failed', False):
            raise RuntimeError('불러오기에 실패한 자료는 저장할 수 없습니다. 원본을 다시 불러와 주세요.')
        target = os.path.abspath(self.db_path)
        baseline = getattr(self, '_inventory_version', (target, version(target)))
        inv_path, ops_path, separate_ops = resolve_ops_workbook()
        self._operations_db_path = ops_path
        self._separate_operations_db = separate_ops
        if not separate_ops and baseline != (target, version(target)):
            raise RuntimeError('파일이 다른 앱 또는 동기화에서 변경되었습니다. 입력을 보존한 뒤 최신 자료를 다시 불러와 주세요.')
        frames = {}
        for sheet, attr in (('Materials', 'materials_df'), ('Transactions', 'transactions_df'),
                            ('MonthlyUsage', 'monthly_usage_df'), ('DailyUsage', 'daily_usage_df'),
                            ('Budget', 'budget_df'), ('Settings', 'settings_df')):
            if not hasattr(self, attr):
                continue
            frame = getattr(self, attr).copy(deep=True)
            if 'MaterialID' in frame:
                def normalize(value):
                    if pd.isna(value) or not str(value).strip(): return value
                    try:
                        number = float(str(value).replace(',', ''))
                        return int(number) if number.is_integer() else number
                    except (ValueError, TypeError): return str(value).strip()
                frame['MaterialID'] = frame['MaterialID'].map(normalize)
            if 'Active' in frame:
                frame['Active'] = pd.to_numeric(frame['Active'], errors='coerce').fillna(1).astype(int)
            frames[sheet] = frame
        target = os.path.abspath(self.db_path)
        inv_path, ops_path, separate_ops = resolve_ops_workbook()
        self._operations_db_path = ops_path
        self._separate_operations_db = separate_ops

        if separate_ops:
            power = getattr(getattr(self, 'site_profile', None), 'profile_id', '') == 'sinincheon'
            if power and (not hasattr(self, '_operations_version') or
                          not {'DailyUsage', 'MonthlyUsage', 'Budget', 'Settings'} <= frames.keys()):
                raise RuntimeError('신인천 업무 자료를 모두 불러온 뒤 저장해 주세요.')
            # 1) Save profile-scoped operational sheets atomically to Operations_Data.xlsx
            ops_baseline = getattr(self, '_operations_version', (ops_path, version(ops_path)))
            if ops_baseline != (ops_path, version(ops_path)):
                raise RuntimeError('프로필 업무 파일이 다른 창에서 변경되었습니다. 최신 자료를 다시 불러와 주세요.')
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
                with pd.ExcelWriter(ops_temp_path, engine='openpyxl') as writer:
                    for sheet, frame in ops_frames.items():
                        frame.to_excel(writer, sheet_name=sheet, index=False)
                stage = 'replace-ops'
                ops_saved_version = version(ops_temp_path)
                if power:
                    from .sinincheon_save import OperationsSave
                    power_save = OperationsSave(ops_path, ops_baseline[1])
                    power_save.prepare(ops_temp_path, ops_saved_version)
                else:
                    os.replace(ops_temp_path, ops_path)
                    self._operations_version = (ops_path, ops_saved_version)
                ops_temp_path = None
            finally:
                if ops_temp_path and os.path.exists(ops_temp_path):
                    try:
                        os.remove(ops_temp_path)
                    except OSError:
                        pass

            # 2) Only touch shared Material_Inventory.xlsx if Materials/Transactions actually changed,
            #    and always preserve all non-inventory sheets (e.g. central DailyUsage/MonthlyUsage/Budget).
            current_inv_snapshot = (
                df_signature(getattr(self, 'materials_df', None)),
                df_signature(getattr(self, 'transactions_df', None)),
            )
            if current_inv_snapshot == getattr(self, '_shared_inv_snapshot', None) and os.path.exists(target):
                if power_save:
                    power_save.commit(self)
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
        with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
            for sheet, frame in write_frames.items():
                frame.to_excel(writer, sheet_name=sheet, index=False)
        stage = 'backup'
        previous = read_current(target)
        if previous is not None:
            if hashlib.sha256(previous).hexdigest() != baseline[1]:
                raise RuntimeError('저장 준비 중 원본이 변경되었습니다. 최신 자료를 다시 불러와 주세요.')
            try:
                snapshot(target, previous)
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
                    power_save.commit(self, replace_inventory)
                else:
                    os.replace(temp_path, target)
                temp_path = None
                self._inventory_version = (target, saved_version)
                self._shared_inv_snapshot = (
                    df_signature(getattr(self, 'materials_df', None)),
                    df_signature(getattr(self, 'transactions_df', None)),
                )
                try:
                    self._last_loaded_db_mtime = os.path.getmtime(target)
                except OSError as error:
                    logger.warning('Inventory saved; mtime refresh failed (%s)', type(error).__name__)
                self._monthly_view_dirty = True
                self._inventory_backup_failed = False
                try:
                    snapshot(target, saved_bytes)
                except Exception:
                    self._inventory_backup_failed = True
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
                self.show_error_dialog('데이터 저장 지연/충돌',
                    f'원본 파일을 교체하지 못했습니다. 임시 백업: {conflict}\n'
                    '원본 파일을 닫은 뒤 다시 저장해주세요.')
                return False # A conflict copy is not a successful save of the primary workbook.
    except Exception as error:
        logger.error('Inventory save failed at %s (%s)', stage, type(error).__name__)
        notice = '신인천 저장 미완료' if power_save else '원본 파일은 교체하지 않았습니다.'
        self.show_error_dialog('데이터 저장 실패',
            f'{notice}\n{error}\n파일 상태를 확인하고 다시 저장해주세요.')
        return False
    finally:
        if power_save:
            power_save.close()
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError as error:
                logger.warning('Inventory temporary file cleanup failed (%s)', type(error).__name__)
