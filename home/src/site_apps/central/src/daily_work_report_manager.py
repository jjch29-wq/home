import openpyxl
from openpyxl.styles import Alignment, Border, Side, Font
from openpyxl.cell.cell import MergedCell, Cell
import os
import datetime
from site_apps.central.src.services.report_materials import numeric
from site_apps.central.src.services.ot_calculator import ot_breakdown
from site_apps.central.src.vehicle_records import format_vehicle_numbers


def contractor_price_travel_remark(price, unit='', travel=0):
    notes = [f'단가 {price:,.0f}원/{unit}' if unit else f'단가 {price:,.0f}원'] if price else []
    if travel:
        notes.append(f'출장비 {travel:,.0f}원')
    return '\n'.join(notes)


def requires_multiline_cell(column, line_count, shared, value_count):
    return (column == 'Q' and line_count > 1) or (not shared and value_count > 1)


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
            if (key == 'company' and data.get('c401_inspection_section')
                    and not data.get('company_is_contractor')
                    and data.get('site') == '중앙지사' and val in ('', '한국지역난방공사')):
                val = '한국지역난방공사 중앙지사'
            if key == 'car_no':
                val = car_text
            if key == 'inspection_item' and not val:
                continue
            safe_write(gen_map.get(key), val,
                       shrink_to_fit=data.get('c401_inspection_section', False) and key in ('company', 'project_name'))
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
        c401 = data.get('c401_inspection_section', False)
        if c401:
            groups = {}
            for key, item in methods_data.items():
                method = item.get('method') or key.split('(', 1)[0]
                groups.setdefault(method, []).append(item)
            order = ['RT', 'UT', 'MT', 'PT']
            if 'PAUT' in groups:
                order[1:2] = ['UT', 'PAUT'] if 'UT' in groups else ['PAUT']
            order.extend(method for method in groups if method not in order)
            report_rows = []
            for method in order:
                items = groups.get(method, [{}])
                report_rows.extend([(method, items)] if method in ('PAUT', 'MT')
                                   else [(method, [item]) for item in items])
        else:
            report_rows = list(methods_data.items())
        method_offset = max(0, len(report_rows) - 4)
        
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
            separator_merges = [str(m) for m in sheet.merged_cells.ranges
                                if m.min_row == m.max_row == 17] if c401 else []
            for merged in separator_merges:
                sheet.unmerge_cells(merged)
            sheet.insert_rows(17, method_offset)
            if c401:
                for r in range(17, 17 + method_offset):
                    for col in range(2, 20, 3):
                        sheet.merge_cells(start_row=r, end_row=r, start_column=col, end_column=col + 2)
                for merged in separator_merges:
                    start, end = merged.split(':')
                    sheet.merge_cells(f'{start[:-2]}{17 + method_offset}:{end[:-2]}{17 + method_offset}')
            for i in range(method_offset):
                target_r = 18 + method_offset + i
                if target_r <= 25 + method_offset:
                    sheet.row_dimensions[target_r].height = 5
            method_base_rows += list(range(17, 17 + method_offset))

        # Clear default method rows (13-16) first to ensure only saved data is shown
        for r_clear in [13, 14, 15, 16]:
            for c_clear in ['B', 'E', 'H', 'K', 'N', 'Q']:
                safe_write(f"{c_clear}{r_clear}", "")

        if c401:
            for col, heading in zip('BEHKNQ', ('검사방법', '규격', '단위', '검사량', '금액', '비고')):
                safe_write(f'{col}12', heading, is_bold=True)
        method_line_counts = {}
        for r, (m_name, entry) in zip(method_base_rows, report_rows):
            if c401:
                portions = []
                for m in entry:
                    amount = m.get('total')
                    remark = ''
                    quantity = m.get('qty')
                    unit = m.get('unit', '')
                    if data.get('company_is_contractor'):
                        travel = numeric(m.get('travel'))
                        price = numeric(m.get('price'))
                        if amount is not None:
                            amount = numeric(amount) - travel
                        remark = contractor_price_travel_remark(price, unit, travel)
                    if unit.upper() == 'M' and m.get('points') and quantity is not None:
                        quantity = f"{m['points']:g} POINT / {quantity:.10g} M"
                    portions.append((m.get('spec', ''), unit, quantity, amount, remark))
                safe_write(f'B{r}', m_name, shrink_to_fit=True)
                remark_line_counts = [remark.count('\n') + 1 for *_, remark in portions]
                line_count = sum(remark_line_counts)
                for col, values in zip('EHKNQ', zip(*portions)):
                    shared = col in 'EHQ' and all(value == values[0] for value in values)
                    if col == 'E' and m_name == 'MT' and data.get('company_is_contractor'):
                        shared = len(values) == 1
                    # A single contractor item can still have a two-line remark
                    # (base unit price + travel expense). Keep the explicit line
                    # break instead of shrinking both notes into one tiny line.
                    multiline = requires_multiline_cell(col, line_count, shared, len(values))
                    if multiline:
                        lines = ['' if v is None else f'{v:,.0f}원' if col == 'N' else str(v)
                                 for v in values]
                        if col in 'EKN':
                            lines = [line + '\n' * (count - 1) for line, count in zip(lines, remark_line_counts)]
                        value = '\n'.join(lines)
                    else:
                        value = values[0]
                    if col == 'E' and shared and isinstance(value, str):
                        kinds = value.split(', ')
                        if len(kinds) > 1 and all(kind in ('GEAR', 'PINION', 'SHAFT') for kind in kinds):
                            value = '\n'.join(kinds)
                            multiline = True
                            line_count = max(line_count, len(kinds))
                    safe_write(f'{col}{r}', value, is_currency=col == 'N' and not multiline,
                               shrink_to_fit=not multiline)
                    if multiline:
                        font_size = 7 if col == 'E' and m_name == 'MT' and data.get('company_is_contractor') else 8
                        sheet[f'{col}{r}'].font = Font(name='맑은 고딕', size=font_size)
                method_line_counts[r] = line_count
                sheet[f'K{r}'].number_format = 'General'
            else:
                m = entry
                safe_write(f'B{r}', m.get('label', m_name)); safe_write(f'E{r}', m.get('unit', ''))
                safe_write(f'H{r}', m.get('qty', 0)); safe_write(f'K{r}', m.get('price', 0), is_currency=True)
                safe_write(f'N{r}', m.get('travel', 0), is_currency=True); safe_write(f'Q{r}', m.get('total', 0), is_currency=True)

        # 3. Section 2 (Notes) - Styling & Normalize
        h10 = sheet.row_dimensions[10].height if sheet.row_dimensions[10].height else 15
        sheet.row_dimensions[17].height = h10
        # 4. Section 4 (RTK Quality Defect Rate)
        rtk_header_row = None
        for r_search in range(25 + method_offset, 45 + method_offset):
            for c_search in range(1, 20):
                cell_val = str(sheet.cell(row=r_search, column=c_search).value or "")
                if any(k in cell_val for k in ["품질", "RTK"]):
                    rtk_header_row = r_search
                    print(f"DEBUG: RTK Header found at row {rtk_header_row} (Col {c_search}, Val: '{cell_val}')")
                    break
            if rtk_header_row: break
        
        if rtk_header_row:
            if c401:
                sheet.cell(rtk_header_row, 1).value = '3. 품질불량율(RTK)'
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
            if c401:
                rtk_cols.update({'코드적용 부적합': 16, '기타': 18})
                labels = {'농도': '농도\n(현상불량)', '코드적용 부적합': '코드적용\n부적합'}
                header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
                for row, first_label in ((rtk_label_row, 'RTK원인'), (target_r, 'RTK수량')):
                    for col in range(2, 20):
                        free_cell(sheet, row, col)
                        sheet.cell(row, col).value = None
                    for col in range(2, 18, 2):
                        sheet.merge_cells(start_row=row, end_row=row, start_column=col, end_column=col + 1)
                    write_cell(sheet, row, 2, first_label, black_font, header_align)
                for category, col in rtk_cols.items():
                    label_font = Font(name='맑은 고딕', size=8, color='FF000000') if category == '농도' else black_font
                    write_cell(sheet, rtk_label_row, col, labels.get(category, category), label_font, header_align)
                write_cell(sheet, rtk_label_row, 19, '총계', black_font, header_align)
                sheet.row_dimensions[rtk_label_row].height = 30
            for kor, col_idx in rtk_cols.items():
                val = rtk_data.get(kor, 0)
                count = numeric(val) if c401 else val
                display_count = (f'{count:g}매' if count else '매') if c401 else count
                write_cell(sheet, target_r, col_idx, display_count, black_font, center_align)
            
            rtk_total = data.get('rtk_total', rtk_data.get('총계', 0))
            display_total = f"{rtk_total}매" if rtk_total else "0매"
            if c401:
                total = numeric(rtk_total)
                display_total = f'{total:g}매' if total else '매'
            else:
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

        attendance_names = list(dict.fromkeys(str(item.get('names', '')).strip()
                                              for item in ot_list if str(item.get('names', '')).strip()))
        personal_ot = {}
        if c401:
            for item in ot_list:
                name = str(item.get('names', '')).strip()
                worktime = item.get('worktime', '')
                legacy_ot = item.get('legacy_ot', '')
                result = ot_breakdown(worktime, d, legacy_ot)
                if not name or not result['hours']:
                    continue
                key = (name, worktime, result['hours'], result['amount'])
                entry = personal_ot.setdefault(key, {'companies': [], 'methods': []})
                for field, value in (('companies', item.get('client')), ('methods', item.get('method'))):
                    if value and value not in entry[field]:
                        entry[field].append(value)

        ot_count = len(final_ot_list)
        ot_summary_rows = 2 if c401 else 0
        ot_extra = (ot_summary_rows + max(0, (len(personal_ot) + 1) // 2 - 3)
                    if c401 else max(0, ot_count - 2))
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
        for i, ot in enumerate([] if c401 else final_ot_list):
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

        if c401:
            summary_row = ot_header_row
            sheet.cell(summary_row - 1, 1).value = '4. 근태 및 O/T현황'
            for row in (summary_row, summary_row + 1):
                sheet.row_dimensions[row].height = 16
                for col in range(2, 20):
                    free_cell(sheet, row, col)
                    cell = sheet.cell(row, col)
                    cell.value = None
                    cell.border = thin_border
            for first, last, value in ((2, 3, '총인원\n(이름)'), (4, 11, ', '.join(attendance_names))):
                sheet.merge_cells(start_row=summary_row, end_row=summary_row + 1,
                                  start_column=first, end_column=last)
                cell = sheet.cell(summary_row, first)
                safe_write(cell.coordinate, value, shrink_to_fit=first != 2)
            for col, title, value in ((12, '결원', '명'), (14, '현재원', f'{len(attendance_names)}명'),
                                      (16, '소계', '명'), (18, '비고', '')):
                for row, text in ((summary_row, title), (summary_row + 1, value)):
                    sheet.merge_cells(start_row=row, end_row=row, start_column=col, end_column=col + 1)
                    safe_write(sheet.cell(row, col).coordinate, text, shrink_to_fit=True)

            # Two independent five-field blocks, with three rows in the base form.
            ot_header_row += ot_summary_rows
            spans = [(2, 3), (4, 5), (6, 6), (7, 8), (9, 10),
                     (11, 12), (13, 14), (15, 15), (16, 17), (18, 19)]
            headings = ('검사업체명', '검사자', '검사방법', 'O/T금액', 'O/T시간') * 2
            for row in range(ot_header_row, ot_header_row + 4 + ot_extra - ot_summary_rows):
                for col in range(2, 20):
                    free_cell(sheet, row, col)
                    cell = sheet.cell(row, col)
                    cell.value = None
                    cell.border = thin_border
                for (first, last), title in zip(spans, headings):
                    if first != last:
                        sheet.merge_cells(start_row=row, end_row=row, start_column=first, end_column=last)
                    cell = sheet.cell(row, first)
                    safe_write(cell.coordinate, title if row == ot_header_row else None,
                               is_bold=row == ot_header_row, shrink_to_fit=True)
                sheet.row_dimensions[row].height = 18

            for i, ((name, worktime, _, amount), entry) in enumerate(personal_ot.items()):
                row = ot_header_row + 1 + i // 2
                first_slot = (i % 2) * 5
                match = _re.search(r'(\d{1,2}:\d{2})\s*[~−-]\s*(익일\s*)?(\d{1,2}:\d{2})', worktime)
                time_range = ''
                if match:
                    start, next_day, end = match.groups()
                    time_range = f"{start.zfill(5)}~{'익일 ' if next_day else ''}{end.zfill(5)}"
                company = ', '.join(entry['companies'])
                if not company and data.get('site') == '중앙지사':
                    company = '한국지역난방공사 중앙지사'
                company = company.replace('한국지역난방공사 중앙지사', '한국지역난방공사\n중앙지사')
                values = (company, name, ', '.join(entry['methods']), amount, time_range)
                for j, value in enumerate(values):
                    col = spans[first_slot + j][0]
                    cell = sheet.cell(row, col)
                    multiline_company = j == 0 and '\n' in company
                    safe_write(cell.coordinate, value, is_currency=j == 3,
                               shrink_to_fit=not multiline_company)
                    if multiline_company:
                        cell.font = Font(name='맑은 고딕', size=7.5)
            
        # 6. Section 6 (Materials)
        materials_data = data.get('materials', {}); active_rt = []
        for k, v in materials_data.items():
            if isinstance(k, str) and isinstance(v, dict) and (k.startswith('RT ') or k.startswith('RT_ROW_') or v.get('is_rt')):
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

        for detail in ([] if c401 else data.get('inspection_details', [])):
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

        if pad_details and not c401:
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
            m_d = {}
            for syn in synonyms.get(m_key, []):
                m_d = data.get('materials', {}).get(syn)
                if m_d: break
            units = (m_d or {}).get('units', {})
            safe_write(f'H{r}', next(iter(units)) if len(units) == 1 else ("혼합" if units else "CAN"))
            if units:
                used = ' / '.join(f'{qty:g} {unit}' for unit, qty in sorted(units.items())) if len(units) > 1 else numeric(m_d['used'])
                safe_write(f'M{r}', used, shrink_to_fit=True)
            elif m_d:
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
        compact_rows = [5, 10, 17 + (method_offset if c401 else 0), 26 + method_offset, 31 + method_offset, 35 + method_offset]
        if not c401:
            compact_rows.append(40 + base_shift)
        for r in compact_rows:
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
        material_title = '5. 자재수불현황' if c401 else '6.자재수불현황'
        write_cell(sheet, title_row_idx, 1, material_title, Font(name='맑은 고딕', size=9, bold=True),
                   Alignment(horizontal='left', vertical='center'))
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
        
        if c401 and not note_text:
            for row in range(s2_start, s2_end + 1):
                sheet.row_dimensions[row].hidden = True
        else:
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
        if not c401:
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
        if c401:
            # The two O/T blocks each span nine columns with matching merge boundaries.
            # Give the company name room for eight Hangul characters at 7.5 pt.
            widths = (5, 6, 3, 4, 6, 4, 5, 4, 5) if data.get('company_is_contractor') else (6, 7, 3, 3, 5, 3, 5, 4, 6)
            for left, right, width in zip('BCDEFGHIJ', 'KLMNOPQRS', widths):
                slim_widths[left] = slim_widths[right] = width
        body_pixels = 190 / 25.4 * 96
        original_pixels = sum(width * 7 + 5 for width in slim_widths.values())
        for col, width in slim_widths.items():
            sheet.column_dimensions[col].width = ((width * 7 + 5) * body_pixels / original_pixels - 5) / 7

        # Keep height within the printable page so fit-to-page does not shrink
        # the widened table again. Hidden rows do not consume printed height.
        end_row = 52 + total_offset
        if c401:
            # The vehicle number remains in general information. Omit the inspection checklist.
            for row in range(v_title_row, v_remark_row + 1):
                for col in range(1, 20):
                    free_cell(sheet, row, col)
                    sheet.cell(row, col).value = None
                sheet.row_dimensions[row].hidden = True

            material_rows = {'RT': [], 'MT': [], 'PT': []}
            for key, item in materials_data.items():
                key = key[0] if isinstance(key, tuple) else key
                used = numeric(item.get('used', 0))
                if used <= 0:
                    continue
                method = key.split(' ', 1)[0] if key in display_names else ''
                spec = item.get('spec', '')
                if item.get('is_rt') or key.startswith(('RT ', 'RT_ROW_')):
                    method = 'RT'
                    name = item.get('name', '') or key.removeprefix('RT ')
                    model = _re.search(r'\b(?:T200|AA400|MX125)\b', name, _re.IGNORECASE)
                    film = model.group().upper() if model else name
                    spec = '-'.join(part for part in (film, spec) if part)
                    remark = ''
                elif method:
                    spec = ' / '.join(part for part in (display_names[key], spec) if part)
                    remark = item.get('company', '')
                else:
                    continue
                unit = item.get('unit') or ('매' if method == 'RT' else 'CAN')
                material_rows[method].append((method, spec, unit, item.get('lot', ''), used, remark))

            rows = []
            material_line_counts = []
            for method, entries in material_rows.items():
                material_line_counts.append(max(1, len(entries)))
                if len(entries) < 2:
                    rows.append(entries[0] if entries else (method, '', '', '', None, ''))
                    continue
                columns = []
                for values in zip(*(entry[1:] for entry in entries)):
                    lines = [f'{value:g}' if isinstance(value, float) else str(value or '') for value in values]
                    columns.append('\n'.join(lines) if any(lines) else '')
                rows.append((method, *columns))
            header_row = 42 + base_shift
            last_row = header_row + len(rows)
            for row in range(header_row, max(end_row, last_row) + 1):
                for col in range(2, 20):
                    free_cell(sheet, row, col)
                    cell = sheet.cell(row, col)
                    cell.value = None
                    cell.border = Border()
            material_spans = ((2, 3), (4, 7), (8, 10), (11, 13), (14, 16), (17, 19))
            for row, values in enumerate(
                    [('품명', '규격', '단위', 'Lot No.', '일일사용량', '비고'), *rows],
                    header_row):
                sheet.row_dimensions[row].hidden = False
                sheet.row_dimensions[row].height = 18
                for (first, last), value in zip(material_spans, values):
                    for edge in range(first, last + 1):
                        sheet.cell(row, edge).border = thin_border
                    sheet.merge_cells(start_row=row, end_row=row, start_column=first, end_column=last)
                    multiline = isinstance(value, str) and '\n' in value
                    safe_write(sheet.cell(row, first).coordinate, value,
                               is_bold=row == header_row, shrink_to_fit=not multiline)
            end_row = last_row + 1
            sheet.row_dimensions[end_row].hidden = False
            sheet.row_dimensions[end_row].height = 18
            for first, last, label, alignment in (
                (2, 7, '양식 C 401-2', 'left'),
                (8, 13, '서울검사(주)', 'center'),
                (14, 19, 'A4(210X297)', 'right'),
            ):
                for col in range(first, last + 1):
                    free_cell(sheet, end_row, col)
                    sheet.cell(end_row, col).border = Border()
                sheet.merge_cells(start_row=end_row, end_row=end_row, start_column=first, end_column=last)
                cell = sheet.cell(end_row, first)
                cell.value = label
                cell.font = Font(name='맑은 고딕', size=11, bold=True, color='FF000000')
                cell.alignment = Alignment(horizontal=alignment, vertical='center', shrink_to_fit=True)
            sheet.print_area = f'A1:S{end_row}'
            sheet.row_breaks.brk = []

        protected_rows = set(range(note_range_start, note_range_end + 1)) | {car_row, equip_row}
        if c401:
            for row, height in enumerate((14, 24, 20, 18, 18), 1):
                sheet.row_dimensions[row].height = height
                for col in range(1, 20):
                    free_cell(sheet, row, col)
                    cell = sheet.cell(row, col)
                    cell.value = None
                    cell.border = thin_border if row >= 2 and col >= 13 else Border()

            sheet.merge_cells('B1:L2')
            sheet['B1'] = '작 업 내 역 서'
            sheet['B1'].font = Font(name='맑은 고딕', size=24, bold=True, underline='single')
            sheet['B1'].alignment = center_align
            sheet.merge_cells('B3:L4')
            sheet['B3'] = f'{d.year}년     {d.month}월     {d.day}일     {weekdays[d.weekday()]}요일'
            sheet['B3'].font = Font(name='맑은 고딕', size=12, bold=True)
            sheet['B3'].alignment = center_align
            sheet.merge_cells('B5:L5')
            sheet['B5'] = '1. 일반현황'
            sheet['B5'].font = Font(name='맑은 고딕', size=10)
            sheet['B5'].alignment = Alignment(horizontal='left', vertical='bottom')

            sheet.merge_cells('M2:M5')
            sheet['M2'] = '결\n재'
            sheet['M2'].font = Font(name='맑은 고딕', size=9)
            sheet['M2'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            for first, last, label in (('N', 'O', '담 당'), ('P', 'Q', '검 토'), ('R', 'S', '승 인')):
                sheet.merge_cells(f'{first}2:{last}2')
                sheet.merge_cells(f'{first}3:{last}5')
                cell = sheet[f'{first}2']
                cell.value = label
                cell.font = Font(name='맑은 고딕', size=10)
                cell.alignment = center_align

            table_rows = set(range(6, 10)) | set(range(12, 17 + method_offset))
            if rtk_header_row:
                table_rows.update((rtk_label_row, rtk_label_row + 1))
            table_rows.update(range(summary_row, ot_header_row + 4 + ot_extra - ot_summary_rows))
            common_height = 32
            for row in table_rows:
                sheet.row_dimensions[row].height = common_height
            for row, required_height in ((car_row, car_height), (equip_row, equip_height)):
                dimension = sheet.row_dimensions[row]
                dimension.height = max(dimension.height or common_height, required_height)
            for row, lines in method_line_counts.items():
                if lines > 1:
                    sheet.row_dimensions[row].height = max(common_height, lines * 14 + 4)
            # Preserve the total height of the former item-by-item table.
            material_height = common_height + 3
            line_count = sum(material_line_counts)
            header_height = round(material_height * 0.65, 2)
            sheet.row_dimensions[header_row].height = header_height
            extra_line_height = 14
            extra_lines = line_count - len(material_line_counts)
            base_row_height = (
                (line_count + 1) * material_height - header_height - extra_lines * extra_line_height
            ) / len(material_line_counts)
            for row, lines in enumerate(material_line_counts, header_row + 1):
                sheet.row_dimensions[row].height = base_row_height + (lines - 1) * extra_line_height

            # Reclaim only the height added by data, and only from empty body rows.
            added_height = sum(sheet.row_dimensions[row].height - common_height for row in table_rows)
            added_height += (method_offset + ot_extra - ot_summary_rows) * common_height
            added_height += extra_lines * material_height
            empty_method_rows = [row for row, (_, entries) in zip(method_base_rows, report_rows)
                                 if not any(entries)]
            first_ot_row = ot_header_row + 1
            empty_ot_rows = range(first_ot_row + (len(personal_ot) + 1) // 2,
                                  first_ot_row + 3 + ot_extra - ot_summary_rows)
            empty_material_rows = [row for row, entries in enumerate(material_rows.values(), header_row + 1)
                                   if not entries]
            min_empty_height = 18
            empty_rows = [sheet.row_dimensions[row]
                          for row in (*empty_method_rows, *empty_ot_rows, *empty_material_rows)]
            available_height = sum(max(0, row.height - min_empty_height) for row in empty_rows)
            if added_height > 0 and available_height > 0:
                fraction = min(1, added_height / available_height)
                for row in empty_rows:
                    row.height -= max(0, row.height - min_empty_height) * fraction

            section_titles = [5, 11, summary_row - 1, title_row_idx]
            if rtk_header_row:
                section_titles.append(rtk_header_row)
            for row in section_titles:
                dimension = sheet.row_dimensions[row]
                dimension.height = max(16, dimension.height or 0)

        visible_rows = [sheet.row_dimensions[r] for r in range(1, end_row + 1)
                        if not sheet.row_dimensions[r].hidden]
        total_height = sum(row.height or sheet.sheet_format.defaultRowHeight or 15
                           for row in visible_rows)
        body_height = 277 / 25.4 * 72
        # C 401-2 uses Excel's uniform fit-to-page scaling. Compressing only
        # the rows outside its tables clips section titles and the form footer.
        if not c401 and total_height > body_height:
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
