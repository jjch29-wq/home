import openpyxl
from openpyxl.styles import Alignment, Border, Side, Font
from openpyxl.cell.cell import MergedCell, Cell
import os
import datetime
from site_apps.central.src.services.report_materials import numeric
from site_apps.central.src.vehicle_records import format_vehicle_numbers

class DailyWorkReportManager:
    def __init__(self, template_path):
        self.template_path = template_path
        # Default mapping for fallback
        self.default_mapping = {
            'header': {'date': 'F2'},
            'general': {
                'company': 'E5', 'project_name': 'E6', 'standard': 'E7', 'equipment': 'E8',
                'report_no': 'K5', 'inspection_item': 'K6', 'inspector': 'K7', 'inspector_n8': 'N8', 'car_no': 'N9'
            },
            'methods': {
                'RT': {'row': 13}, 'UT': {'row': 14}, 'MT': {'row': 15}, 'PT': {'row': 16},
                'HT': {'row': 17}, 'VT': {'row': 18}, 'LT': {'row': 19}, 'ET': {'row': 20},
                'PAUT': {'row': 21}
            },
            'rtk': {
                'center_miss': 'D34', 'density': 'F34', 'marking_miss': 'H34', 'film_mark': 'J34',
                'handling': 'L34', 'customer_complaint': 'N34', 'etc': 'P34', 'total': 'R34'
            },
            'ot': {
                'row1_name': 'B38', 'row1_company': 'F38', 'row1_method': 'I38', 'row1_hours': 'K38', 'row1_amount': 'N38',
                'row2_name': 'B39', 'row2_company': 'F39', 'row2_method': 'I39', 'row2_hours': 'K39', 'row2_amount': 'N39'
            },
            'slim_widths': {
                'A': 1, 'B': 5, 'C': 1, 'D': 6, 'E': 2, 'F': 8, 'G': 1, 'H': 5, 
                'I': 4, 'J': 4, 'K': 5, 'L': 4, 'M': 5, 'N': 4, 'O': 5, 
                'P': 4, 'Q': 5, 'R': 4, 'S': 7
            },
            'materials': {
                'RT T200': 43, 'RT AA400': 44, 'RT Other': 45,
                'MT WHITE': 46, 'MT 7C-BLACK': 47, 'MT FLUORESCENT': 48,
                'PT Penetrant': 49, 'PT Cleaner': 50, 'PT Developer': 51
            },
            'vehicles': {
                'row_start': 26, 
                'col_map': {'vehicle_info': 'B', 'mileage': 'H', 'fuel': 'C', 'clean': 'E', 'oil': 'G', 'tire': 'I', 'light': 'K', 'safety': 'M'}
            }
        }
        res_mapping = os.path.join(os.path.dirname(template_path), 'report_mapping.json')
        if not os.path.exists(res_mapping):
            res_mapping = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'resources', 'report_mapping.json')
        if os.path.exists(res_mapping):
            try:
                import json
                with open(res_mapping, 'r', encoding='utf-8') as f:
                    loaded = json.load(f)
                    if isinstance(loaded, dict) and loaded:
                        for k, v in loaded.items():
                            if k in self.default_mapping and isinstance(v, dict):
                                self.default_mapping[k].update(v)
                            else:
                                self.default_mapping[k] = v
            except Exception:
                pass

    def generate_report(self, data, output_path, custom_mapping=None):
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        import re as _re
        from copy import copy
        import openpyxl.utils

        custom_mapping = custom_mapping or {}
        if not os.path.exists(self.template_path):
            raise FileNotFoundError(f"Template not found at {self.template_path}")

        wb = openpyxl.load_workbook(self.template_path)
        sheet = wb.active
        mapping = custom_mapping if custom_mapping else self.default_mapping

        from openpyxl.cell.cell import Cell as RealCell
        from openpyxl.cell.read_only import EmptyCell
        from openpyxl.styles import Font, Alignment, Border, Side
        
        black_font = Font(name='맑은 고딕', size=10, bold=False, color='000000')
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=False)
        thin = Side(style='thin')
        thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Helper 1: free a cell by unmerging (used BEFORE merge_cells)
        def free_cell(sheet, row, col):
            for m_range in list(sheet.merged_cells.ranges):
                if row >= m_range.min_row and row <= m_range.max_row and col >= m_range.min_col and col <= m_range.max_col:
                    sheet.unmerge_cells(m_range.coord)
            key = (row, col)
            if key not in sheet._cells or isinstance(sheet._cells[key], MergedCell):
                sheet._cells[key] = Cell(sheet, row=row, column=col)

        # Helper 2: write to cell via _cells dict WITHOUT unmerging (used AFTER merge_cells)
        def write_cell(sheet, row, col, value, font=None, align=None, border=None):
            key = (row, col)
            if key not in sheet._cells or isinstance(sheet._cells[key], MergedCell):
                sheet._cells[key] = Cell(sheet, row=row, column=col)
            cell = sheet._cells[key]
            cell.value = value
            if border: cell.border = border
            elif not cell.border or cell.border == Border(): cell.border = thin_border
            if font: cell.font = font
            if align: cell.alignment = align

        def safe_write(cell_coord, value, is_currency=False, is_bold=False, shrink_to_fit=False):
            if not cell_coord: return
            try:
                cell = sheet[cell_coord]
                if isinstance(cell, MergedCell):
                    for m_range in sheet.merged_cells.ranges:
                        if cell_coord in m_range:
                            cell = sheet.cell(row=m_range.min_row, column=m_range.min_col)
                            break
                cell.value = value
                cell.font = Font(name='맑은 고딕', size=9, bold=is_bold)
                
                if shrink_to_fit:
                    cell.alignment = Alignment(shrink_to_fit=True, vertical='center', horizontal='center')
                else:
                    cell.alignment = Alignment(wrapText=True, vertical='center', horizontal='center')
                    
                if is_currency:
                    cell.number_format = '#,##0 "원"'
            except: pass

        # 1. Header & General
        d = data.get('date', datetime.date.today())
        weekdays = ["월", "화", "수", "목", "금", "토", "일"]
        date_str = f"{d.year}년 {d.month}월 {d.day}일 ({weekdays[d.weekday()]})"
        safe_write(mapping.get('header', {}).get('date', 'F2'), date_str)
        
        # 담당 결재란 서명 삽입
        # safe_write('L3', '주진철', is_bold=True)

        # [AUTO-RECOVERY] 검사자가 비어있는 경우 ot_status 등에서 자동 복구
        if not data.get('inspector'):
            for ot_item in data.get('ot_status', []):
                ot_name = str(ot_item.get('names', '')).strip()
                if ot_name:
                    clean_n = ot_name
                    titles = ['부장', '차장', '과장', '대리', '주임', '기사', '선임', '수석', '책임',
                              '팀장', '이사', '본부장', '실장', '소장', '직장', '반장', '팀원', '계장']
                    for t in titles:
                        clean_n = _re.sub(r'[\s/(\[]*' + t + r'[\s)\]]*$', '', clean_n)
                        clean_n = _re.sub(r'^[\s/(\[]*' + t + r'[\s)\]]*', '', clean_n)
                    if clean_n.strip():
                        data['inspector'] = clean_n.strip()
                        break

        gen_map = mapping.get('general', {})
        car_text = format_vehicle_numbers(data.get('car_no', ''))
        car_row = sheet[gen_map.get('car_no') or 'N9'].row
        equip_coord = gen_map.get('equipment') or 'E9'
        equip_row = sheet[equip_coord].row
        equip_text = str(data.get('equipment', '') or '').strip()
        for key in ['company', 'project_name', 'standard', 'equipment', 'report_no', 'inspection_item', 'inspector', 'car_no', 'inspector_n8']:
            val_key = 'inspector' if key == 'inspector_n8' else key
            val = data.get(val_key, '')
            if key == 'car_no':
                val = car_text
            if key == 'inspection_item' and not val:
                continue
            safe_write(gen_map.get(key), val)
            if key == 'car_no' and gen_map.get(key):
                car_cell = sheet[gen_map[key]]
                if isinstance(car_cell, MergedCell):
                    for merged in sheet.merged_cells.ranges:
                        if car_cell.coordinate in merged:
                            car_cell = sheet.cell(merged.min_row, merged.min_col)
                            break
                car_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            if key == 'equipment' and gen_map.get(key):
                equip_cell = sheet[gen_map[key]]
                if isinstance(equip_cell, MergedCell):
                    for merged in sheet.merged_cells.ranges:
                        if equip_cell.coordinate in merged:
                            equip_cell = sheet.cell(merged.min_row, merged.min_col)
                            break
                equip_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                if len(equip_text) > 100:
                    equip_cell.font = Font(name='맑은 고딕', size=8, bold=False)
                elif len(equip_text) > 50:
                    equip_cell.font = Font(name='맑은 고딕', size=8.5, bold=False)
                else:
                    equip_cell.font = Font(name='맑은 고딕', size=9, bold=False)

        # 2. Methods (Dynamic Offset)
        methods_data = data.get('methods', {})
        current_methods = list(methods_data.keys())
        method_offset = max(0, len(current_methods) - 4)
        
        import re as _re
        def fix_c(coord, offset):
            if not coord or not isinstance(coord, str): return coord
            match = _re.match(r"([A-Z]+)([0-9]+)", coord)
            if match:
                col, row = match.groups()
                row_val = int(row)
                if row_val >= 18: return f"{col}{row_val + offset}"
            return coord

        method_base_rows = [13, 14, 15, 16]
        if method_offset > 0:
            sheet.insert_rows(17, method_offset)
            for i in range(method_offset):
                target_r = 18 + method_offset + i
                if target_r <= 25 + method_offset:
                    sheet.row_dimensions[target_r].height = 5
            method_base_rows += list(range(17, 17 + method_offset))

        # Clear default method rows (13-16) first to ensure only saved data is shown
        for r_clear in [13, 14, 15, 16]:
            for c_clear in ['B', 'E', 'H', 'K', 'N', 'Q']:
                safe_write(f"{c_clear}{r_clear}", "")

        for idx, m_name in enumerate(current_methods):
            if idx < len(method_base_rows):
                r = method_base_rows[idx]; m = methods_data[m_name]
                safe_write(f'B{r}', m.get('label', m_name)); safe_write(f'E{r}', m.get('unit', ''))
                safe_write(f'H{r}', m.get('qty', 0)); safe_write(f'K{r}', m.get('price', 0), is_currency=True)
                safe_write(f'N{r}', m.get('travel', 0), is_currency=True); safe_write(f'Q{r}', m.get('total', 0), is_currency=True)

        # 3. Section 2 (Notes) - Styling & Normalize
        h10 = sheet.row_dimensions[10].height if sheet.row_dimensions[10].height else 15
        sheet.row_dimensions[17].height = h10
        # 4. Section 4 (RTK Quality Defect Rate)
        rtk_header_row = None
        for r_search in range(25, 45): # Target common area
            for c_search in range(1, 20):
                cell_val = str(sheet.cell(row=r_search, column=c_search).value or "")
                if any(k in cell_val for k in ["품질", "RTK"]):
                    rtk_header_row = r_search
                    print(f"DEBUG: RTK Header found at row {rtk_header_row} (Col {c_search}, Val: '{cell_val}')")
                    break
            if rtk_header_row: break
        
        if rtk_header_row:
            rtk_label_row = rtk_header_row + 1
            found_label = False
            for r_chk in range(rtk_header_row, rtk_header_row + 5):
                for c_chk in range(1, 10):
                    if "센터미스" in str(sheet.cell(row=r_chk, column=c_chk).value or ""):
                        rtk_label_row = r_chk
                        found_label = True; break
                if found_label: break
            
            target_r = rtk_label_row + 1
            rtk_data = data.get('rtk', {})
            rtk_cols = {'센터미스': 4, '농도': 6, '마킹미스': 8, '필름마크': 10, '취급부주의': 12, '고객불만': 14, '기타': 16}
            for kor, col_idx in rtk_cols.items():
                val = rtk_data.get(kor, 0)
                write_cell(sheet, target_r, col_idx, val, black_font, center_align)
            
            rtk_total = data.get('rtk_total', rtk_data.get('총계', 0))
            display_total = f"{rtk_total}매" if rtk_total else "0매"
            write_cell(sheet, target_r, 18, display_total, black_font, center_align)
            write_cell(sheet, target_r, 19, display_total, black_font, center_align)
        
        # 5. Section 5 (OT)
        ot_header_row = None
        for r_search in range(1, 100):
            if sheet.cell(row=r_search, column=2).value == "검사자":
                ot_header_row = r_search; break
        
        if ot_header_row is None:
            ot_header_row = 37 + method_offset
        else:
            if ot_header_row != 37 + method_offset:
                ot_header_row = 37 + method_offset

        ot_list = data.get('ot_status', [])
        grouped_ot = {}
        for ot in ot_list:
            comp = str(ot.get('company', '')).strip()
            meth = str(ot.get('method', '')).strip()
            raw_h = str(ot.get('ot_hours', '')).replace('₩', '').replace(',', '').strip()
            clean_h = _re.sub(r'\(.*?\)', '', raw_h).strip()
            amt = str(ot.get('ot_amount', '')).strip()
            key = (comp, meth, clean_h, amt)
            if key not in grouped_ot:
                grouped_ot[key] = {'names': [], 'company': comp, 'method': meth, 'ot_hours': raw_h, 'ot_amount': amt}
            name = str(ot.get('names', '')).strip()
            if name and name not in grouped_ot[key]['names']:
                grouped_ot[key]['names'].append(name)
        
        final_ot_list = []
        seen_ot_workers_prep = set()
        for key in grouped_ot:
            item = grouped_ot[key]
            # 이미 처리된 작업자를 제외한 새로운 인원만 필터링
            new_names = [n for n in item['names'] if n not in seen_ot_workers_prep]
            if new_names:
                item['names'] = new_names
                item['names_display'] = ", ".join(new_names)
                for n in new_names:
                    seen_ot_workers_prep.add(n)
                final_ot_list.append(item)

        ot_count = len(final_ot_list)
        ot_extra = max(0, ot_count - 2)
        if ot_extra > 0:
            print(f"DEBUG: Inserting {ot_extra} OT rows and compressing Remarks section")
            # 1. Insert rows after 39
            for i in range(ot_extra):
                new_row_idx = 40 + method_offset + i
                source_row_idx = 39 + method_offset
                sheet.insert_rows(new_row_idx)
                
                # Copy style (Font, Alignment, Border, Fill) from source row
                import copy as _copy
                for c_idx in range(2, 20): # B to S
                    source_cell = sheet.cell(row=source_row_idx, column=c_idx)
                    target_cell = sheet.cell(row=new_row_idx, column=c_idx)
                    if source_cell.has_style:
                        target_cell.font = _copy.copy(source_cell.font)
                        target_cell.alignment = _copy.copy(source_cell.alignment)
                        target_cell.border = _copy.copy(source_cell.border)
                        target_cell.fill = _copy.copy(source_cell.fill)
                
                # Copy row height too
                sheet.row_dimensions[new_row_idx].height = sheet.row_dimensions[source_row_idx].height
                
                # [DYNAMIC MERGE COPY] Re-apply all merges from the source row to the new row
                for m_range in list(sheet.merged_cells.ranges):
                    if m_range.min_row == source_row_idx and m_range.max_row == source_row_idx:
                        new_range_coord = f"{openpyxl.utils.get_column_letter(m_range.min_col)}{new_row_idx}:{openpyxl.utils.get_column_letter(m_range.max_col)}{new_row_idx}"
                        try: sheet.merge_cells(new_range_coord)
                        except: pass

            # 2. Compress Remarks section (18-25) by reducing row heights
            for i in range(min(ot_extra, 8 - method_offset)):
                target_r = 18 + method_offset + i
                sheet.row_dimensions[target_r].height = 5
        
        base_shift = method_offset + ot_extra
        for i in range(2 + ot_extra):
            r = ot_header_row + 1 + i
            for col_let in ['B', 'F', 'I', 'K', 'N', 'S']:
                safe_write(f"{col_let}{r}", '')
        
        total_ot_hours = 0.0
        for i, ot in enumerate(final_ot_list):
            r = ot_header_row + 1 + i
            
            raw_h = ot.get('ot_hours', '')
            clean_h = _re.sub(r'\(.*?\)', '', raw_h).strip()
            try: h_val = float(clean_h)
            except: h_val = clean_h
            
            ot_amount = ot.get('ot_amount', '')
            worker_name_display = ot.get('names_display', '')
            
            if isinstance(h_val, float):
                total_ot_hours += h_val
            
            safe_write(f"B{r}", worker_name_display, shrink_to_fit=True)
            safe_write(f"F{r}", ot.get('company', ''), shrink_to_fit=True)
            safe_write(f"I{r}", ot.get('method', ''))
            safe_write(f"K{r}", h_val)
            safe_write(f"N{r}", ot_amount, is_currency=True)
            
        # 6. Section 6 (Materials)
        materials_data = data.get('materials', {}); active_rt = []
        for k, v in materials_data.items():
            if isinstance(v, dict) and (k.startswith('RT ') or k.startswith('RT_ROW_') or v.get('is_rt')):
                name = v.get('name', '').strip()
                if not name: continue
                item = v.copy(); item['name'] = name; active_rt.append(item)
        
        rt_count = len(active_rt)
        base_rt_limit = 3
        rt_extra = max(0, rt_count - base_rt_limit)
        
        if rt_extra > 0:
            sheet.insert_rows(46 + base_shift, rt_extra)
            for r_new in range(46 + base_shift, 46 + base_shift + rt_extra):
                sheet.row_dimensions[r_new].height = 30
                for col in range(1, 20):
                    try:
                        source_cell = sheet.cell(row=45 + base_shift, column=col)
                        target_cell = sheet.cell(row=r_new, column=col)
                        if source_cell.has_style:
                            target_cell.font = copy(source_cell.font)
                            target_cell.border = copy(source_cell.border)
                            target_cell.fill = copy(source_cell.fill)
                            target_cell.alignment = copy(source_cell.alignment)
                            target_cell.number_format = source_cell.number_format
                    except: pass
        
        total_offset = base_shift + rt_extra
        # Reserve a third MT row before PT, including when RT/OT sections expand.
        sheet.insert_rows(48 + total_offset)
        for column in range(1, 20):
            source = sheet.cell(row=47 + total_offset, column=column)
            target = sheet.cell(row=48 + total_offset, column=column)
            if source.has_style:
                target._style = copy(source._style)

        def safe_merge(sheet, s_row, s_col, e_row, e_col, value):
            for m_range in list(sheet.merged_cells.ranges):
                if not (e_row < m_range.min_row or s_row > m_range.max_row or 
                        e_col < m_range.min_col or s_col > m_range.max_col):
                    try: sheet.unmerge_cells(m_range.coord)
                    except: pass
            try:
                sheet.merge_cells(start_row=s_row, start_column=s_col, end_row=e_row, end_column=e_col)
                cell = sheet.cell(row=s_row, column=s_col)
                cell.value = value
                cell.alignment = Alignment(horizontal='center', vertical='center')
            except: pass

        rt_display_count = max(1, rt_count)
        rt_start_row = 43 + base_shift
        rt_end_row = (rt_start_row - 1) + rt_display_count
        
        safe_merge(sheet, rt_start_row, 2, rt_end_row, 3, "RT") 
        safe_merge(sheet, 46 + total_offset, 2, 48 + total_offset, 3, "MT")
        safe_merge(sheet, 49 + total_offset, 2, 51 + total_offset, 3, "PT")

        sheet.column_dimensions['D'].width = 12
        sheet.column_dimensions['E'].width = 12

        for r in range(43 + base_shift, 53 + total_offset):
            try:
                for m_range in list(sheet.merged_cells.ranges):
                    if m_range.min_row == r and m_range.max_row == r and (m_range.min_col >= 4 and m_range.max_col <= 7):
                        sheet.unmerge_cells(m_range.coord)
                sheet.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
                sheet.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
                for s_c, e_c in [(9,10), (11,12), (13,14), (15,16), (17,19)]:
                    try:
                        for m_range in list(sheet.merged_cells.ranges):
                            if m_range.min_row == r and m_range.max_row == r and m_range.min_col == s_c:
                                sheet.unmerge_cells(m_range.coord)
                        sheet.merge_cells(start_row=r, start_column=s_c, end_row=r, end_column=e_c)
                    except: pass
            except: pass

        mat_start = 43 + base_shift
        for r in range(mat_start, mat_start + 4 + rt_extra):
            for col in range(4, 20):
                cell = sheet.cell(row=r, column=col); 
                if not isinstance(cell, MergedCell): cell.value = None

        def strip_brand(name):
            for prefix in ['Carestream ', 'AGFA ', 'Fuji ', 'Kodak ']:
                if name.startswith(prefix): return name[len(prefix):]
            return name

        for idx, m in enumerate(active_rt):
            r = mat_start + idx
            if r >= 46 + total_offset: break
            display_name = strip_brand(m.get('name', ''))
            safe_write(f'D{r}', display_name)
            cell_name = sheet.cell(row=r, column=4)
            cell_name.font = Font(name='맑은 고딕', size=9)
            cell_name.alignment = Alignment(horizontal='center', vertical='center', wrapText=True)
            sheet.row_dimensions[r].height = 30
            safe_write(f'F{r}', m.get('spec', ''))
            sheet.cell(row=r, column=6).alignment = Alignment(horizontal='center', vertical='center', wrapText=True)
            safe_write(f'H{r}', m.get('unit', '매'))
            safe_write(f'K{r}', '-'); safe_write(f'M{r}', f"{int(m.get('used', 0))} 매")
            safe_write(f'O{r}', f"{int(m.get('in', 0))} 매")

        for r_clear in range(18 + method_offset, 26 + method_offset):
            for c_clear in range(2, 20):
                cell = sheet.cell(row=r_clear, column=c_clear)
                if not isinstance(cell, MergedCell): cell.value = None

        tiny_font = Font(size=1); no_wrap = Alignment(wrap_text=False, horizontal='center', vertical='center')
        note_range_start = 18 + method_offset; note_range_end = 25 + method_offset
        
        # [DYNAMIC HEIGHT ADJUSTMENT]
        # 위아래 여백을 일정하게 맞추기 위해, 추가된 OT, 자재, Method 행의 높이를 합산하여
        # 18~25행(비고란 버퍼)의 전체 높이에서 그만큼을 정확히 빼줍니다.
        base_total_height = 72.0  # 검사 상세의 불필요한 빈 공간을 줄인다.
        extra_h = (ot_extra * 18.0) + (rt_extra * 30.0) + (method_offset * 15.0)
        
        # 남은 높이를 계산하되 최소 24.0(행당 3.0)은 유지
        total_buffer = max(24.0, base_total_height - extra_h)
        dynamic_height = total_buffer / (note_range_end - note_range_start + 1)
        
        for r in range(note_range_start, note_range_end + 1):
            sheet.row_dimensions[r].height = dynamic_height; sheet.row_dimensions[r].custom_height = True
        
        merges_to_kill = [m for m in list(sheet.merged_cells.ranges) if m.min_row >= note_range_start and m.max_row <= note_range_end]
        for m in merges_to_kill:
            try: sheet.unmerge_cells(str(m))
            except: pass

        for r in range(note_range_start, note_range_end + 1):
            for c in range(1, 20):
                cell = sheet.cell(row=r, column=c)
                if not isinstance(cell, MergedCell):
                    cell.value = None

        inspection_lines = []
        pad_details = data.get('pad_details', [])
        has_pad = bool(pad_details) or str(data.get('inspection_item', '')).upper() == 'PAD'

        for detail in data.get('inspection_details', []):
            method = str(detail.get('method', '')).strip().upper()
            shift = str(detail.get('shift', '')).strip()
            label = f"{method}({shift})" if shift else method
            pipe_size = str(detail.get('pipe_size', '')).strip()
            points = detail.get('points', 0)
            quantity = detail.get('quantity', detail.get('length', 0))
            try:
                point_text = f"{float(points):g}"
            except (TypeError, ValueError):
                point_text = str(points)
            try:
                quantity_text = f"{float(quantity):.4f}".rstrip('0').rstrip('.')
            except (TypeError, ValueError):
                quantity_text = str(quantity)
            if pipe_size:
                quantity_label = '검사매수' if method == 'RT' else '검사길이'
                quantity_unit = '매' if method == 'RT' else 'M'
                # If this method is covered by pad_details, skip redundant generic line
                if has_pad and pad_details and any(p.get('method') == method for p in pad_details):
                    continue
                if method == 'RT':
                    rejects = float(detail.get('reject_films', 0) or 0)
                    inspection_lines.append(f"• {label} {pipe_size}: {point_text}P / REJ {rejects:g}매 / 검사매수 {quantity_text}매")
                else:
                    inspection_lines.append(
                        f"• {label} {pipe_size}: {point_text} POINT / {quantity_label} {quantity_text} {quantity_unit}"
                    )

        if pad_details:
            pad_total_pts = 0
            pad_total_len = 0.0
            for pd_item in pad_details:
                wt = pd_item.get('work_type', 'PAD')
                pipe = pd_item.get('pipe_size', '')
                pts = pd_item.get('points', 0)
                qty = pd_item.get('quantity', 0.0)
                joints = pd_item.get('joints', [])
                pad_total_pts += pts
                pad_total_len += qty
                pipe_str = f" {pipe}" if pipe else ""
                joint_str = f" (Joint: {', '.join(joints[:8])}{' 외' if len(joints) > 8 else ''})" if joints else ""
                inspection_lines.append(f"• {wt}{pipe_str} : {pts} POINT / 검사길이 {qty:.4f} M{joint_str}")
            if len(pad_details) > 1:
                inspection_lines.append(f"• [PAD 소계] : {pad_total_pts} POINT / 총 검사길이 {pad_total_len:.4f} M")

        detail_header = "검사 상세 (PAD 세부내역)\n" if pad_details else "검사 상세\n"
        detail_text = detail_header + "\n".join(inspection_lines) if inspection_lines else ""
        memo_text = str(data.get('note', '') or '').strip()
        if pad_details and memo_text.startswith('[PAD 세부내역]'):
            memo_text = ""
        ndt_memo = str(data.get('ndt_diameter_memo', '') or '').strip()
        if ndt_memo and ndt_memo in memo_text:
            ndt_memo = ''
        note_text = "\n\n".join(text for text in (detail_text, memo_text, ndt_memo) if text)
        if note_text:
            start_cell = sheet.cell(row=note_range_start, column=2)
            start_cell.value = note_text
            
            # Keep detail text readable; grow its rows instead of shrinking to 5–6 pt.
            import math
            import unicodedata
            font_size = 10
            est_lines = sum(max(1, math.ceil(sum(
                2 if unicodedata.east_asian_width(char) in ('W', 'F') else 1
                for char in line) / 90)) for line in note_text.split('\n'))
            total_buffer = max(total_buffer, est_lines * 15.0 + 8.0)
            for row in range(note_range_start, note_range_end + 1):
                sheet.row_dimensions[row].height = total_buffer / (note_range_end - note_range_start + 1)
                
            start_cell.font = Font(name='맑은 고딕', size=font_size)
            start_cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            
        for r in range(13, 18 + method_offset):
            sheet.row_dimensions[r].height = 15.0; sheet.row_dimensions[r].custom_height = True
        for r in range(43 + base_shift, 43 + base_shift + rt_count):
            sheet.row_dimensions[r].height = 25.0; sheet.row_dimensions[r].custom_height = True
        title_row = 41 + base_shift; header_row = 42 + base_shift
        sheet.row_dimensions[title_row].height = 20; sheet.row_dimensions[header_row].height = 20
        sheet.row_dimensions[title_row].custom_height = True; sheet.row_dimensions[header_row].custom_height = True

        if rt_count < 4:
            for r in range(43 + base_shift + rt_count, 46 + base_shift):
                sheet.row_dimensions[r].height = 0; sheet.row_dimensions[r].hidden = True
                for col in range(1, 20):
                    cell = sheet.cell(row=r, column=col)
                    if not isinstance(cell, MergedCell):
                        cell.value = None; cell.border = Border(left=Side(style=None), right=Side(style=None), top=Side(style=None), bottom=Side(style=None))

        for r in range(43 + base_shift, 43 + base_shift + rt_count):
            if r >= mat_start + len(active_rt):
                safe_write(f'K{r}', '-'); safe_write(f'M{r}', '매'); safe_write(f'O{r}', '0 매')
            
        synonyms = {
            'MT WHITE': ['MT WHITE', '백색페인트', '백색', '백색자분', 'WHITE'],
            'MT FLUORESCENT': ['MT FLUORESCENT', '형광자분'],
            'MT 7C-BLACK': ['MT 7C-BLACK', '7C', '자분', 'BLACK', '7C-BLACK'],
            'PT Penetrant': ['PT Penetrant', '침투', '침투액', 'Penetrant'],
            'PT Cleaner': ['PT Cleaner', '세척', '세척액', 'Cleaner'],
            'PT Developer': ['PT Developer', '현상', '현상액', '현상제', 'Developer']
        }
        mat_map = {
            'MT WHITE': 46 + total_offset, 'MT 7C-BLACK': 47 + total_offset, 'MT FLUORESCENT': 48 + total_offset,
            'PT Penetrant': 49 + total_offset, 'PT Cleaner': 50 + total_offset, 'PT Developer': 51 + total_offset
        }
        display_names = {
            'MT WHITE': '백색페인트', 'MT 7C-BLACK': '흑색자분', 'MT FLUORESCENT': '형광자분',
            'PT Penetrant': '침투액', 'PT Cleaner': '세척액', 'PT Developer': '현상액'
        }
        
        def _chem_display_name(m_key):
            base_name = display_names.get(m_key, m_key)
            m_d = {}
            for syn in synonyms.get(m_key, []):
                m_d = data.get('materials', {}).get(syn)
                if m_d:
                    break
            co_str = str(m_d.get('company', '') or '').strip() if isinstance(m_d, dict) else ''
            if m_d and numeric(m_d.get('used', 0)) > 0 and co_str:
                return f"{base_name} ({co_str})"
            return base_name

        for m_key, r in mat_map.items():
            display_name = _chem_display_name(m_key)
            safe_write(f'D{r}', display_name)
            try:
                for m_range in list(sheet.merged_cells.ranges):
                    if m_range.min_row == r and m_range.max_row == r and (m_range.min_col >= 4 and m_range.max_col <= 7):
                        sheet.unmerge_cells(m_range.coord)
                sheet.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
            except: pass
            safe_write(f'H{r}', "CAN")
            m_d = {}
            for syn in synonyms.get(m_key, []):
                m_d = data.get('materials', {}).get(syn)
                if m_d: break
            if m_d:
                safe_write(f'K{r}', '-'); safe_write(f'M{r}', numeric(m_d.get('used', 0)))
                safe_write(f'O{r}', numeric(m_d.get('in', 0)))

        thin = Side(style='thin')
        for r in range(41 + base_shift, 53 + total_offset):
            for col in range(2, 20):
                cell = sheet.cell(row=r, column=col)
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                cell.alignment = center_align
        
        # [CLEANUP] Explicitly remove borders from the row after the table
        for col in range(1, 21):
            sheet.cell(row=52 + total_offset, column=col).border = Border()

        for m_key, r in mat_map.items():
            display_name = _chem_display_name(m_key)
            cell = sheet.cell(row=r, column=4); cell.value = display_name
            cell.font = Font(name='맑은 고딕', size=9)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
            safe_write(f'H{r}', "CAN")
            m_d = {}
            for syn in synonyms.get(m_key, []):
                m_d = data.get('materials', {}).get(syn)
                if m_d: break
            if m_d:
                safe_write(f'K{r}', '-'); safe_write(f'M{r}', numeric(m_d.get('used', 0)))
                safe_write(f'O{r}', numeric(m_d.get('in', 0)))

        sheet.row_breaks.brk = []; sheet.print_area = f'A1:S{52 + total_offset}'
        from openpyxl.worksheet.pagebreak import Break
        sheet.row_breaks.append(Break(id=52 + total_offset))
        sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.fitToWidth = 1; sheet.page_setup.fitToHeight = 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True

        veh_list = data.get('vehicles', []); v = veh_list[0] if veh_list else {}
        veh_row = 27 + method_offset
        # [REMOVED] 차량번호/주행거리는 N9 셀(car_no)에만 표시하므로 B27/H27에는 출력하지 않음
        chk_rows = {'out': 29 + total_offset, 'in': 30 + total_offset}
        for rs in range(25+total_offset, 35+total_offset):
            val = sheet.cell(row=rs, column=2).value
            if val == "출차시": chk_rows['out'] = rs
            if val == "입차시": chk_rows['in'] = rs
        # Range of columns for each category to handle different templates and merged/unmerged cells
        chk_map_ranges = {
            'exterior': range(3, 7),     # C to F
            'cleanliness': range(7, 11), # G to J
            'cleaning': range(11, 15),   # K to N
            'locking': range(15, 20)     # O to S
        }
        import re
        for rk, row_idx in chk_rows.items():
            for ck, col_range in chk_map_ranges.items():
                val = v.get(f"{rk}_{ck}")
                if val:
                    pattern = r"([\u25a1\u2610\u3141]|\[\s*\]|\(\s*\))(\s*)" + re.escape(val)
                    for c in col_range:
                        cell = sheet.cell(row=row_idx, column=c)
                        if isinstance(cell, MergedCell) or cell.value is None:
                            for mr in sheet.merged_cells.ranges:
                                if cell.coordinate in mr:
                                    cell = sheet.cell(row=mr.min_row, column=mr.min_col)
                                    break
                        
                        if cell.value and isinstance(cell.value, str):
                            if re.search(pattern, cell.value):
                                cell.value = re.sub(pattern, f"\u25a0\\2{val}", cell.value)
                                break # Found and checked!

        sheet.print_options.horizontalCentered = True
        sheet.print_options.verticalCentered = False
        
        # [REMOVED] B31 내용 비우기 (사용자 요청)
        rem_cell = f"B{31 + method_offset}"
        safe_write(rem_cell, "")

        sheet.page_margins.top = 0.4; sheet.page_margins.bottom = 0.4
        sheet.page_margins.left = 10 / 25.4; sheet.page_margins.right = 10 / 25.4
        for r in range(1, 12):
            sheet.row_dimensions[r].height = 15

        def _estimate_wrapped_lines(text, chars_per_line=30):
            if not text:
                return 1
            total = 0
            for para in str(text).splitlines():
                if not para.strip():
                    total += 1
                    continue
                cur = 0
                lines = 1
                for ch in para:
                    w = 2 if ord(ch) > 127 else 1
                    if cur + w > chars_per_line:
                        lines += 1
                        cur = w
                    else:
                        cur += w
                total += max(1, lines)
            return max(1, total)

        equip_chars_per_line = 33 if len(equip_text) > 100 else 30 if len(equip_text) > 50 else 28
        equip_lines = _estimate_wrapped_lines(equip_text, equip_chars_per_line)
        equip_line_h = 11.5 if len(equip_text) > 100 else 12.5 if len(equip_text) > 50 else 13.5
        equip_height = max(15, equip_lines * equip_line_h + 4) if equip_text else 15

        car_lines = max(1, len(car_text.splitlines()))
        car_height = max(15, car_lines * 15 + 4) if car_text else 15

        if car_row == equip_row:
            sheet.row_dimensions[car_row].height = max(15, car_height, equip_height)
        else:
            sheet.row_dimensions[car_row].height = car_height
            sheet.row_dimensions[equip_row].height = equip_height
        for t_row in [12, 26, 31, 37, 42]:
            try: sheet.row_dimensions[t_row + method_offset].height = 20
            except: pass
        for v_row in [27, 28, 29, 30]: 
            try: sheet.row_dimensions[v_row + method_offset].height = 32
            except: pass
        for r in range(41 + base_shift, 53 + total_offset): sheet.row_dimensions[r].height = 18
        compact_height = 10
        for r in [5, 10, 17, 26 + method_offset, 31 + method_offset, 35 + method_offset, 40 + base_shift]:
            try: sheet.row_dimensions[r].height = compact_height
            except: pass
            
        # 8. Final Print Setup
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 1
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.print_options.horizontalCentered = True
        sheet.print_options.verticalCentered = False
        sheet.page_margins.top = 10 / 25.4; sheet.page_margins.bottom = 10 / 25.4
        sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT
        sheet.print_area = f"A1:S{52 + total_offset}"
        
        rt_start_final = 43 + base_shift; rt_end_final = (rt_start_final - 1) + max(1, rt_count)
        thin_side = Side(style='thin'); thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        title_row_idx = 41 + base_shift; header_row_idx = 42 + base_shift
        for r_fix in [title_row_idx, header_row_idx]:
            for c_idx in range(1, 20): free_cell(sheet, r_fix, c_idx)
        write_cell(sheet, title_row_idx, 1, "6.자재수불현황", Font(name='맑은 고딕', size=9, bold=True), Alignment(horizontal='left', vertical='center'))
        header_merges = [(2,3, "구분"), (4,5, "품명"), (6,7, "규격"), (8,8, "단위"), (9,10, "Lot. No."), (11,12, "입고"), (13,14, "사용"), (15,16, "잔고"), (17,19, "비고")]
        header_font = Font(name='맑은 고딕', size=9, bold=True)
        for sc, ec, label in header_merges:
            if sc != ec: sheet.merge_cells(start_row=header_row_idx, start_column=sc, end_row=header_row_idx, end_column=ec)
            write_cell(sheet, header_row_idx, sc, label, header_font, center_align)
            for c_idx in range(sc, ec + 1): sheet.cell(row=header_row_idx, column=c_idx).border = thin_border
        
        merge_plan = [
            (rt_start_final, 2, rt_end_final, 3, "RT"), 
            (46 + total_offset, 2, 48 + total_offset, 3, "MT"),
            (49 + total_offset, 2, 51 + total_offset, 3, "PT")
        ]
        for s_row, s_col, e_row, e_col, label in merge_plan:
            for r in range(s_row, e_row + 1):
                for c in range(s_col, e_col + 1): free_cell(sheet, r, c)
            try: sheet.merge_cells(start_row=s_row, start_column=s_col, end_row=e_row, end_column=e_col)
            except: pass
            write_cell(sheet, s_row, s_col, label, black_font, center_align)
            for r in range(s_row, e_row + 1):
                for c in range(s_col, e_col + 1):
                    key = (r, c)
                    if key not in sheet._cells or isinstance(sheet._cells[key], MergedCell): sheet._cells[key] = Cell(sheet, row=r, column=c)
                    sheet._cells[key].border = thin_border
        
        for m_key, r in mat_map.items():
            write_cell(sheet, r, 4, _chem_display_name(m_key), black_font, center_align)

        def apply_section_style(sheet, s_row, s_col, e_row, e_col, b_style='thin', inner_style='hair'):
            main_s = Side(style=b_style); inner_side = Side(style=inner_style) if inner_style else Side(style=None)
            for r in range(s_row, e_row + 1):
                for c in range(s_col, e_col + 1):
                    cell = sheet.cell(row=r, column=c)
                    t = inner_side; b = inner_side; l = inner_side; ri = inner_side
                    if r == s_row: t = main_s
                    if r == e_row: b = main_s
                    if c == s_col: l = main_s
                    if c == e_col: ri = main_s
                    cell.border = Border(top=t, bottom=b, left=l, right=ri)

        s2_start = 18 + method_offset; s2_end = 25 + method_offset
        for m_range in list(sheet.merged_cells.ranges):
            if s2_start <= m_range.min_row and m_range.max_row <= s2_end:
                try: sheet.unmerge_cells(m_range.coord)
                except: pass
        
        try: sheet.merge_cells(start_row=s2_start, start_column=2, end_row=s2_end, end_column=19)
        except: pass
        apply_section_style(sheet, s2_start, 2, s2_end, 19, 'thin', inner_style=None)
        apply_section_style(sheet, 12, 2, 16 + method_offset, 19, 'thin')
        apply_section_style(sheet, 6, 2, 9, 19, 'thin')
        v_title_row = 26 + method_offset; v_data_start = 28 + method_offset; v_data_end = 30 + method_offset
        apply_section_style(sheet, v_data_start, 2, v_data_end, 19, 'thin')
        for c_idx in range(2, 20): sheet.cell(row=v_title_row, column=c_idx).border = Border(top=thin_side) 
        
        # 31행 좌/우/하단 선 제거 (상단선만 유지하거나 테두리 전체 제거)
        v_remark_row = 31 + method_offset
        for c_idx in range(2, 20):
            c = sheet.cell(row=v_remark_row, column=c_idx)
            # 기존 위쪽 선은 유지하고 좌,우,아래는 없앰
            top_border = c.border.top if c.border else Side(style=None)
            c.border = Border(top=top_border, bottom=Side(style=None), left=Side(style=None), right=Side(style=None))
        apply_section_style(sheet, ot_header_row, 2, ot_header_row + 2 + ot_extra, 19, 'thin')
        apply_section_style(sheet, 43 + base_shift, 2, 51 + total_offset, 19, 'thin')
        for c in range(1, 20):
            # 자재수불현황 제목행(41+base_shift)은 윗선을 포함한 모든 선을 완전히 제거
            sheet.cell(row=41 + base_shift, column=c).border = Border()
        if rtk_header_row: apply_section_style(sheet, rtk_header_row + 1, 2, rtk_header_row + 2, 19, 'thin')
        for r_idx in [3, 4]:
            c = sheet.cell(row=r_idx, column=19); c.border = Border(left=c.border.left, top=c.border.top, bottom=c.border.bottom, right=thin_side)
        c5 = sheet.cell(row=5, column=19); c5.border = Border(left=c5.border.left, top=c5.border.top, bottom=c5.border.bottom, right=Side(style=None))
        
        # [RESTORED] Column Widths Setup
        slim_widths = {
            'A': 1, 'B': 5, 'C': 1, 'D': 6, 'E': 6, 'F': 6, 'G': 1, 'H': 5, 
            'I': 4, 'J': 4, 'K': 5, 'L': 4, 'M': 5, 'N': 5, 'O': 4, 
            'P': 4, 'Q': 4, 'R': 4, 'S': 5
        }
        # Approximate Excel's default-font column widths in pixels (96 dpi).
        # Use the full 190 mm A4 body while preserving each column's proportions.
        body_pixels = 190 / 25.4 * 96
        original_pixels = sum(width * 7 + 5 for width in slim_widths.values())
        for col, width in slim_widths.items():
            sheet.column_dimensions[col].width = ((width * 7 + 5) * body_pixels / original_pixels - 5) / 7

        # Keep height within the printable page so fit-to-page does not shrink
        # the widened table again. Hidden rows do not consume printed height.
        end_row = 52 + total_offset
        visible_rows = [sheet.row_dimensions[r] for r in range(1, end_row + 1)
                        if not sheet.row_dimensions[r].hidden]
        total_height = sum(row.height or sheet.sheet_format.defaultRowHeight or 15
                           for row in visible_rows)
        body_height = 277 / 25.4 * 72
        if total_height > body_height:
            protected_rows = set(range(note_range_start, note_range_end + 1)) | {car_row, equip_row}
            protected_height = sum(row.height or 15 for row in visible_rows if row.index in protected_rows)
            other_rows = [row for row in visible_rows if row.index not in protected_rows]
            other_height = sum(row.height or sheet.sheet_format.defaultRowHeight or 15 for row in other_rows)
            if protected_height < body_height and other_height:
                ratio = (body_height - protected_height) / other_height
                for row in other_rows:
                    row.height = (row.height or sheet.sheet_format.defaultRowHeight or 15) * ratio
            else:
                # Exceptionally long notes can continue rather than becoming unreadable.
                sheet.page_setup.fitToHeight = 0
            
        wb.save(output_path); return output_path
