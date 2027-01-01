import openpyxl
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
import os


PRINTED_NDT_KEYS = (
    '업체', '검사방법', '구간', '라인번호', 'Joint No.',
    '관경', '두께', '용접사', '구간정보', '결과', '규격',
    'RT_OR', 'RT_RE', 'PAUT', 'MT', 'PT',
)


def _has_printed_ndt_content(row):
    if not isinstance(row, dict):
        return False
    if any(str(row.get(key, '') or '').strip() for key in PRINTED_NDT_KEYS):
        return True
    work_type = str(row.get('작업구분', '') or '').strip()
    if work_type == '핫태핑' or work_type.startswith('PAD'):
        return True
    shift_val = str(row.get('근무구분', '') or '').strip()
    if shift_val and shift_val != '주간':
        return True
    return False


def _wrapped_lines(value, width):
    # Excel does not auto-fit merged cells. Count wide characters as two units.
    count = 0
    for line in str(value or '').split('\n'):
        units = sum(2 if ord(c) > 127 else 1 for c in line)
        count += max(1, (units + width - 1) // width)
    return count

class DailyWorkLogExporter:
    def __init__(self):
        # Define basic styles
        self.font_title = Font(name='맑은 고딕', size=18, bold=True)
        self.font_normal = Font(name='맑은 고딕', size=10)
        self.font_bold = Font(name='맑은 고딕', size=10, bold=True)
        self.font_small = Font(name='맑은 고딕', size=9)
        self.font_section = Font(name='맑은 고딕', size=11, bold=True)
        
        self.align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        self.align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
        self.align_right = Alignment(horizontal='right', vertical='center', wrap_text=True)
        self.align_nowrap = Alignment(horizontal='center', vertical='center', wrap_text=False, shrink_to_fit=True)
        
        thin = Side(style='thin')
        self.border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
        
        self.fill_header = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    def generate_excel(self, data, output_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "작업감독일보"

        # 1. Set Column Widths (A to AA roughly)
        col_widths = {
            'A': 5, 'B': 12, 'C': 8, 'D': 12, 'E': 26, 'F': 8, 'G': 8, 'H': 8, 'I': 13, 'J': 10, 'K': 10, 'L': 10,
            'M': 10, 'N': 6, 'O': 10, 'P': 10, 'Q': 10, 'R': 7, 'S': 7, 'T': 7, 'U': 4, 'V': 4, 'W': 4, 'X': 4, 'Y': 4, 'Z': 4
        }
        merged_methods = {'PAUT', 'PT', 'MT'}
        section_width = sum(col_widths[c] for c in 'JKLM')
        for col, width in col_widths.items():
            ws.column_dimensions[col].width = width

        # Helper to set cell value and style
        def set_cell(coord, value, font=self.font_normal, align=self.align_center, border=self.border_thin, fill=None):
            cell = ws[coord]
            cell.value = value
            cell.font = font
            cell.alignment = align
            if border: cell.border = border
            if fill: cell.fill = fill
            return cell

        def merge_and_set(range_str, value, font=self.font_normal, align=self.align_center, border=self.border_thin, fill=None):
            ws.merge_cells(range_str)
            start_cell = range_str.split(':')[0]
            cell = set_cell(start_cell, value, font, align, None, fill)
            # Apply border to all cells in merged range to avoid missing lines
            for row in ws[range_str]:
                for c in row:
                    if border: c.border = border
            return cell

        # Explicit row heights across rows 1..31 keep Page 1 top height deterministic (504pt).
        ws.row_dimensions[1].height = 6
        ws.row_dimensions[2].height = 26
        ws.row_dimensions[3].height = 6
        ws.row_dimensions[4].height = 16.5
        ws.row_dimensions[6].height = 6
        for heading in (7, 29):
            ws.row_dimensions[heading].height = 17
        for std_row in (*range(8, 29), 30, 31):
            ws.row_dimensions[std_row].height = 16.5

        # =========================================================================
        # HEADER SECTION
        # =========================================================================
        merge_and_set('A2:R2', "비파괴검사 결과서 및 작업/감독일보", font=self.font_title, border=None)
        
        # Left Info
        merge_and_set('A4:F4', "용 역 명 : 2026년 중앙지사 열수송관 비파괴검사용역", font=self.font_normal, align=self.align_left, border=None)
        date_str = data.get('date')
        if not date_str:
            import re
            m = re.search(r'(\d{4})[-_]?(\d{2})[-_]?(\d{2})', str(output_path))
            if m:
                date_str = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
            else:
                date_str = '2026년   월   일'
        weather_str = data.get('weather', '')
        merge_and_set('A5:F5', f"검사일자 : {date_str}          날씨 : {weather_str}", font=self.font_normal, align=self.align_left, border=None)

        # Right Info (Signatures)
        
        set_cell('O4', '현장대리인', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('P4', '감독', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        merge_and_set('Q4:R4', '확인', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        
        set_cell('O5', '') # Signature space
        set_cell('P5', '')
        merge_and_set('Q5:R5', '')
        ws.row_dimensions[5].height = 30 # Make signature box taller
        
        # Add signature image
        try:
            from openpyxl.drawing.image import Image
            sign_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'signs', '주진철.png')
            if os.path.exists(sign_path):
                img = Image(sign_path)
                # Resize image to fit the cell (approx width 70, height 38)
                img.width = 50
                img.height = 35
                
                # Use OneCellAnchor to center the image in O5
                from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
                from openpyxl.drawing.xdr import XDRPositiveSize2D
                from openpyxl.utils.units import pixels_to_EMU
                
                # O is column index 14, row 5 is index 4
                marker = AnchorMarker(col=14, colOff=pixels_to_EMU(12), row=4, rowOff=pixels_to_EMU(3))
                size = XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height))
                img.anchor = OneCellAnchor(_from=marker, ext=size)
                
                ws.add_image(img)
        except Exception as e:
            print(f"Error adding signature: {e}")

        # =========================================================================
        # SECTION 1: 작업 물량 및 누계 현황 (A7:J22)
        # =========================================================================
        merge_and_set('A7:F7', "1. 작업 물량 및 누계 현황", font=self.font_section, align=self.align_left, border=None)
        
        headers_qty = ['방법', '규격', '예상량', '전일 누계', '금일 작업', '총 누계', '공정률(%)', '불량', '불량률(%)', '비고']
        for i, header in enumerate(headers_qty):
            col_letter = get_column_letter(i+1)
            set_cell(f'{col_letter}8', header, font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)

        qty_rows = [
            ('PAUT', '300A이상'), ('PAUT', '300A이상-야간'), ('PAUT', '250A'), ('PAUT', '250A-야간'), ('PAUT', '200A'), ('PAUT', '200A-야간'), 
            ('PAUT', '150A~125A'), ('PAUT', '150A~125A-야간'), ('PAUT', '100A이하'), ('PAUT', '100A이하-야간'), ('PAUT', '소계'),
            ('RT', '150A~100A'), ('RT', '150A~100A-야간'), ('RT', '80A이하'), ('RT', '80A이하-야간'), ('RT', '소계'),
            ('MT', '전체(주간)'), ('MT', '전체(야간)'),
            ('PT', '전체(주간)'), ('PT', '전체(야간)')
        ]
        
        row_idx = 9
        for method, spec in qty_rows:
            set_cell(f'A{row_idx}', method)
            qty_font = self.font_bold if spec == '소계' else self.font_normal
            set_cell(f'B{row_idx}', spec, font=qty_font, align=self.align_nowrap)
            
            # Fetch data from input dictionary
            row_data = data.get('qty_data', {}).get(f"{method}_{spec}", {})
            
            is_m_unit = method in ['PAUT', 'MT', 'PT']
            
            def set_qty_cell(coord, val_str, force_m_format=False, force_rate_format=False):
                if not val_str:
                    set_cell(coord, '')
                    return
                try:
                    fval = float(str(val_str).replace(',', ''))
                    cell = ws[coord]
                    cell.value = fval
                    if force_m_format:
                        cell.number_format = '0.0000'
                    elif force_rate_format or (fval % 1 != 0):
                        cell.number_format = '0.0'
                    else:
                        cell.number_format = '0'
                    cell.font = qty_font
                    cell.alignment = self.align_nowrap
                    cell.border = self.border_thin
                except ValueError:
                    set_cell(coord, val_str)

            set_qty_cell(f'C{row_idx}', row_data.get('예상량', ''), force_m_format=False)
            set_qty_cell(f'D{row_idx}', row_data.get('전일누계', ''), force_m_format=is_m_unit)
            set_qty_cell(f'E{row_idx}', row_data.get('금일작업', ''), force_m_format=is_m_unit)
            set_qty_cell(f'F{row_idx}', row_data.get('총누계', ''), force_m_format=is_m_unit)
            
            set_qty_cell(f'G{row_idx}', row_data.get('공정률', ''), force_rate_format=True)
            set_qty_cell(f'H{row_idx}', row_data.get('불량', ''), force_m_format=method == 'PAUT')
            set_qty_cell(f'I{row_idx}', row_data.get('불량률', ''), force_rate_format=True)
            set_cell(f'J{row_idx}', row_data.get('비고', ''))
            
            row_idx += 1
            
        ws.merge_cells('A9:A19') # PAUT
        ws.merge_cells('A20:A24') # RT
        ws.merge_cells('A25:A26') # MT
        ws.merge_cells('A27:A28') # PT

        # =========================================================================
        # RIGHT SIDE SECTION: Equipment and Personnel (L7:P23)
        # =========================================================================
        # Equipment
        merge_and_set('L8:N8', '장비투입 현황(대)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('L9', '장비명', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('M9', '금일', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('N9', '누계', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        
        equip_rows = ['PAUT장비', 'PAUT프로브', 'PAUT스캐너', 'RT장비', 'MT장비']
        for i, eq in enumerate(equip_rows):
            r = 10 + i
            set_cell(f'L{r}', eq, align=self.align_nowrap)
            eq_data = data.get('equip_data', {}).get(eq, {})
            set_cell(f'M{r}', eq_data.get('금일', ''))
            set_cell(f'N{r}', eq_data.get('누계', ''))

        # Personnel
        merge_and_set('O8:R8', '금일 투입인원(명)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('O9', '구분(관리/안전)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('P9', '검사원', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        merge_and_set('Q9:R9', '안전담당', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        
        personnel = data.get('personnel_data', {})
        set_cell('O10', '인원', align=self.align_nowrap)
        set_cell('P10', personnel.get('검사원_인원', ''), align=self.align_nowrap)
        merge_and_set('Q10:R10', personnel.get('안전_인원', ''), align=self.align_nowrap)
        
        set_cell('O11', '현장대리인', align=self.align_nowrap)
        set_cell('P11', personnel.get('검사원_현장대리인', ''), align=self.align_nowrap)
        merge_and_set('Q11:R11', personnel.get('안전_현장대리인', ''), align=self.align_nowrap)
        
        set_cell('O12', '누계', align=self.align_nowrap)
        set_cell('P12', personnel.get('검사원_누계', ''), align=self.align_nowrap)
        merge_and_set('Q12:R12', personnel.get('안전_누계', ''), align=self.align_nowrap)
        
        # Merge empty blocks under personnel to match equipment height
        merge_and_set('O13:R14', '', border=self.border_thin)

        # Remarks (특이사항 및 작업계획)
        merge_and_set('L15:R15', '특이사항 및 작업계획', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        merge_and_set('L16:R27', data.get('remarks', ''), align=Alignment(horizontal='left', vertical='top', wrap_text=True))

        # =========================================================================
        # SECTION 2: 비파괴검사결과서 (A29:Y...)
        # =========================================================================
        merge_and_set('A29:F29', "2. 비파괴검사결과서", font=self.font_section, align=self.align_left, border=None)
        
        # Main Headers
        headers_ndt = [
            ('A30:A31', '순번'), ('B30:B31', '업체'), ('C30:C31', '검사방법'), ('D30:D31', '구간(Sec.No)'), ('E30:E31', '라인번호'),
            ('F30:F31', 'Joint No.'), ('G30:G31', '관경'), ('H30:H31', '두께'), ('I30:I31', '용접사'), 
            ('N30:N31', '결과'), ('O30:O31', '규격')
        ]
        for rng, text in headers_ndt:
            merge_and_set(rng, text, font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
            
        merge_and_set('J30:M30', '구간정보(Start/Length)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('J31', '1', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('K31', '2', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('L31', '3', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('M31', '4', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
            
        merge_and_set('P30:Q30', 'RT매수', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('P31', 'OR', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        set_cell('Q31', 'RE', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        
        merge_and_set('R30:R31', 'PAUT(m)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        merge_and_set('S30:S31', 'MT(m)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        merge_and_set('T30:T31', 'PT(m)', font=self.font_bold, fill=self.fill_header, align=self.align_nowrap)
        
        # Populate NDT Results
        raw_ndt = data.get('ndt_results', [])
        ndt_results = [r for r in raw_ndt if _has_printed_ndt_content(r)] if raw_ndt else []
        start_row = 32
        active_rows = len(ndt_results) + 1  # real rows + '- 이 하 여 백 -'
        base_heights = []
        for i in range(active_rows):
            row_idx = start_row + i
            res = ndt_results[i] if i < len(ndt_results) else {}

            set_cell(f'A{row_idx}', i + 1)
            if i == len(ndt_results):
                for col_letter in 'BCDEFGHIJKLMNOPQRST':
                    set_cell(f'{col_letter}{row_idx}', '')
                merge_and_set(
                    f'B{row_idx}:T{row_idx}',
                    "- 이 하 여 백 -",
                    font=self.font_normal,
                    align=self.align_center,
                    border=self.border_thin,
                )
                base_heights.append(20.0)
                continue

            set_cell(f'B{row_idx}', res.get('업체', ''))
            set_cell(f'C{row_idx}', res.get('검사방법', ''))
            set_cell(f'D{row_idx}', res.get('구간', ''), align=self.align_nowrap)
            line_text = str(res.get('라인번호', '') or '')
            work_type = str(res.get('작업구분', '') or '').strip()
            if work_type == '핫태핑':
                hot_text = f"핫태핑 {res.get('핫태핑개소', '')} / {res.get('핫태핑차수', '')} / {res.get('핫태핑개소수', '1')}개소"
                line_text = f'{line_text}\n{hot_text}'.strip()
            elif work_type.startswith('PAD'):
                line_text = f'{line_text}\n{work_type}'.strip() if line_text else work_type

            line_str = line_text
            num_lines = line_str.count('\n') + 1
            if num_lines > 1:
                set_cell(f'E{row_idx}', line_text, font=self.font_small, align=self.align_center)
            else:
                line_display_w = sum(2 if ord(c) > 127 else 1 for c in line_str)
                if line_display_w >= 34:
                    font_line = Font(name='맑은 고딕', size=7.5)
                elif line_display_w >= 28:
                    font_line = Font(name='맑은 고딕', size=8.5)
                else:
                    font_line = self.font_normal
                set_cell(f'E{row_idx}', line_text, font=font_line, align=self.align_nowrap)
            set_cell(f'F{row_idx}', res.get('Joint No.', ''), align=self.align_nowrap)
            set_cell(f'G{row_idx}', res.get('관경', ''))
            set_cell(f'H{row_idx}', res.get('두께', ''))
            set_cell(f'I{row_idx}', res.get('용접사', ''))

            method = res.get('검사방법', '').upper().strip()
            sec_info_raw = res.get('구간정보', '').strip()
            if not sec_info_raw:
                sec_info_raw = "관련지시 없음"

            sec_info = sec_info_raw.split(',')
            sec_info += [''] * (4 - len(sec_info))  # Pad to 4

            if method in merged_methods or sec_info_raw == "관련지시 없음":
                # Keep single-line indications on one row down to 8pt; wrap only >66 units or explicit newlines.
                sec_display_w = sum(2 if ord(c) > 127 else 1 for c in sec_info_raw)
                single_line = ('\n' not in sec_info_raw) and (sec_display_w <= 66)
                if single_line:
                    if sec_display_w > 58:
                        sec_font = Font(name='맑은 고딕', size=8)
                    elif sec_display_w > 50:
                        sec_font = self.font_small
                    else:
                        sec_font = self.font_normal
                    sec_align = self.align_nowrap
                else:
                    sec_font = self.font_small if sec_display_w > 50 else self.font_normal
                    sec_align = self.align_center
                set_cell(f'J{row_idx}', sec_info_raw, font=sec_font, align=sec_align)
                set_cell(f'K{row_idx}', '')
                set_cell(f'L{row_idx}', '')
                set_cell(f'M{row_idx}', '')
                ws.merge_cells(f'J{row_idx}:M{row_idx}')
                if not single_line:
                    wrap_width = int(section_width * 1.15) if sec_font.size <= 9 else section_width
                    num_lines = max(num_lines, _wrapped_lines(sec_info_raw, wrap_width))
            else:
                set_cell(f'J{row_idx}', sec_info[0])
                set_cell(f'K{row_idx}', sec_info[1])
                set_cell(f'L{row_idx}', sec_info[2])
                set_cell(f'M{row_idx}', sec_info[3])
                for col, info in zip('JKLM', sec_info):
                    num_lines = max(num_lines, _wrapped_lines(info, col_widths[col]))

            spec_val = res.get('규격', '')
            shift_val = res.get('근무구분', '')
            if shift_val and shift_val != '주간':
                spec_val = f"{spec_val}({shift_val})" if spec_val else shift_val
            spec_display_w = sum(2 if ord(c) > 127 else 1 for c in str(spec_val or ''))
            spec_font = Font(name='맑은 고딕', size=8) if spec_display_w > 12 else self.font_normal

            result = res.get('결과', '')
            result_font = self.font_bold if str(result).strip().upper() in ('불합격', 'REJ') else self.font_normal
            set_cell(f'N{row_idx}', result, font=result_font,
                     align=self.align_nowrap if _wrapped_lines(result, col_widths['N']) == 1 else self.align_center)
            num_lines = max(num_lines, _wrapped_lines(res.get('결과'), col_widths['N']))
            set_cell(f'O{row_idx}', spec_val, font=spec_font, align=self.align_nowrap)
            if str(res.get('검사방법', '')).strip().upper() == 'RT':
                from site_apps.central.src.rt_quantities import rt_counts
                rt_total, rt_rejects = rt_counts(res)
                set_cell(f'P{row_idx}', rt_total)
                set_cell(f'Q{row_idx}', rt_rejects)
            else:
                set_cell(f'P{row_idx}', res.get('RT_OR', ''))
                set_cell(f'Q{row_idx}', res.get('RT_RE', ''))
            set_cell(f'R{row_idx}', res.get('PAUT', ''), align=self.align_nowrap)
            set_cell(f'S{row_idx}', res.get('MT', ''), align=self.align_nowrap)
            set_cell(f'T{row_idx}', res.get('PT', ''), align=self.align_nowrap)

            row_h = float(max(34, num_lines * 17) if (num_lines > 1 or work_type == '핫태핑') else 20)
            base_heights.append(row_h)

        # Height-aware pagination at fixed fitToWidth=1, fitToHeight=0 scale:
        # Page 1 body budget = 280pt (14 x 20pt); continuation page body budget = 740pt (37 x 20pt).
        page1_budget = 280.0
        cont_budget = 740.0
        budget = page1_budget
        used = 0.0
        page_rows = []
        break_after_offsets = []
        last_offset = len(base_heights) - 1
        for offset, row_h in enumerate(base_heights):
            if used > 0 and (used + row_h > budget):
                if offset == last_offset and used <= budget:
                    # Avoid spilling '- 이 하 여 백 -' alone onto an empty new page.
                    scale = (budget - 2.0) / (used + row_h)
                    for prev_idx in page_rows:
                        base_heights[prev_idx] = round(base_heights[prev_idx] * scale, 2)
                    base_heights[offset] = round(row_h * scale, 2)
                    used = sum(base_heights[idx] for idx in (*page_rows, offset))
                    page_rows.append(offset)
                    continue
                break_after_offsets.append(offset - 1)
                budget = cont_budget
                used = row_h
                page_rows = [offset]
            else:
                used += row_h
                page_rows.append(offset)

        remaining = max(0.0, budget - used)
        pad_count = int(remaining // 20.0)
        rem = remaining - pad_count * 20.0
        pad_height = round(20.0 + (max(0.0, rem - 2.0) / pad_count), 2) if (pad_count > 0 and rem > 2.0) else 20.0
        total_rows = active_rows + pad_count

        for offset, row_h in enumerate(base_heights):
            ws.row_dimensions[start_row + offset].height = row_h

        for pad_idx in range(pad_count):
            i = active_rows + pad_idx
            row_idx = start_row + i
            set_cell(f'A{row_idx}', i + 1)
            for col_letter in 'BCDEFGHIJKLMNOPQRST':
                set_cell(f'{col_letter}{row_idx}', '')
            ws.row_dimensions[row_idx].height = pad_height

        for offset in break_after_offsets:
            ws.row_breaks.append(Break(id=start_row + offset))

        # Fixed horizontal scale across all single-page and multi-page reports.
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = f'A1:T{start_row + total_rows - 1}'
        ws.print_title_rows = '30:31'
        ws.print_options.horizontalCentered = True
        # Keep continuation rows at the top of each printed page.  Vertical
        # centering pushes a short final page into the middle of the sheet.
        ws.print_options.verticalCentered = False
        
        # Header/Footer (Auto Page Numbering)
        ws.oddHeader.right.text = "Page &P of &N"
        ws.evenHeader.right.text = "Page &P of &N"
        
        # Margins
        ws.page_margins.left = ws.page_margins.right = 0.3
        # Leave enough room between the right header and the repeated table
        # header on continuation pages.
        ws.page_margins.top = 0.65
        ws.page_margins.bottom = 0.4
        ws.page_margins.header = 0.3

        wb.save(output_path)
        return output_path

if __name__ == "__main__":
    # Test generation
    exporter = DailyWorkLogExporter()
    test_data = {
        'date': '2026년 08월 05일',
        'weather': '맑음',
        'qty_data': {
            '300A이상': {'예상량': 129, '전일누계': 100, '금일작업': 10, '총누계': 110, '공정률': '85.2%'}
        },
        'remarks': '안전 작업 지시 이행\nPAUT 장비 점검 완료',
        'ndt_results': [
            {'검사방법': 'PAUT', '구간': 'S-1', '라인번호': 'L-1', 'Joint No.': 'J-1', '결과': '합격'}
        ]
    }
    # exporter.generate_excel(test_data, "test_daily_report.xlsx")
