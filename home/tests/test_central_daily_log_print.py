import sys
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import openpyxl

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'home/src'))
from site_apps.central.src.daily_work_log_exporter import DailyWorkLogExporter


class DailyLogPrintTests(unittest.TestCase):
    def test_many_inspections_continue_on_pages_without_squeezing_height(self):
        rows = [{'검사방법': 'RT', 'Joint No.': f'R{index:02}', '관경': '100A',
                 '구간정보': 'N/1,N/1,N/1', 'RT_OR': '3', 'RT_RE': '0'} for index in range(1, 76)]
        with TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            target = Path(directory) / 'daily.xlsx'
            DailyWorkLogExporter().generate_excel({'date': '2026-10-20', 'ndt_results': rows}, target)
            book = openpyxl.load_workbook(target)
            try:
                sheet = book.active
                self.assertEqual(sheet.page_setup.fitToWidth, 1)
                self.assertEqual(sheet.page_setup.fitToHeight, 0)
                self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
                self.assertTrue(sheet.print_options.horizontalCentered)
                self.assertFalse(sheet.print_options.verticalCentered)
                self.assertEqual(sheet.page_margins.top, 0.65)
                self.assertEqual(sheet.page_margins.header, 0.3)
                self.assertEqual(sheet.print_title_rows, '$30:$31')
                self.assertEqual(sheet['F106'].value, 'R75')
                self.assertEqual(sheet['B107'].value, '- 이 하 여 백 -')
                # Page 1: 14 rows (32..45), Page 2: 37 rows (46..82), Page 3: 37 rows (83..119)
                self.assertIn('$T$119', str(sheet.print_area))
                self.assertEqual([brk.id for brk in sheet.row_breaks.brk], [45, 82])
                self.assertEqual(sheet['P106'].value, 3)
            finally:
                book.close()

    def test_line_number_formatting_and_row_height(self):
        rows = [
            {'검사방법': 'PAUT', '라인번호': 'JA2026-017-007-0-1-350A', 'Joint No.': 'S01'},
            {'검사방법': 'PAUT', '라인번호': 'JA2026-017-007-0-1-300A(가배관)', 'Joint No.': 'S02'},
            {'검사방법': 'MT', '라인번호': '송경고등학교 내 주차장 300A(가배관)', 'Joint No.': 'S03'},
            {'검사방법': 'MT', '작업구분': '핫태핑', '라인번호': 'JA2026-017-007-0-1-300A', '핫태핑개소': 'A', '핫태핑차수': '1차', 'Joint No.': 'S04'},
        ]
        with TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            target = Path(directory) / 'daily_line_test.xlsx'
            DailyWorkLogExporter().generate_excel({'date': '2026-10-20', 'ndt_results': rows}, target)
            book = openpyxl.load_workbook(target)
            try:
                sheet = book.active
                # Column E widened to 26
                self.assertEqual(sheet.column_dimensions['E'].width, 26)
                
                # Normal short line: normal font, nowrap
                c32 = sheet['E32']
                self.assertFalse(c32.alignment.wrap_text)
                self.assertTrue(c32.alignment.shrink_to_fit)
                self.assertEqual(sheet.row_dimensions[32].height, 20)
                
                # Moderate line: scaled to 8.5pt, nowrap
                c33 = sheet['E33']
                self.assertFalse(c33.alignment.wrap_text)
                self.assertEqual(c33.font.size, 8.5)
                self.assertEqual(sheet.row_dimensions[33].height, 20)
                
                # Long line: scaled to 7.5pt, nowrap, height 20
                c34 = sheet['E34']
                self.assertFalse(c34.alignment.wrap_text)
                self.assertEqual(c34.font.size, 7.5)
                self.assertEqual(sheet.row_dimensions[34].height, 20)
                
                # Multiline (핫태핑): wrap_text=True, height >= 34
                c35 = sheet['E35']
                self.assertTrue(c35.alignment.wrap_text)
                self.assertGreaterEqual(sheet.row_dimensions[35].height, 34)
            finally:
                book.close()

    def test_auxiliary_only_rows_do_not_print_false_no_indication_rows(self):
        rows = [
            {
                '업체': 'GS네오텍', '공사구분': '건가-개선', '검사방법': 'PAUT',
                '구간': 'Sec.08', '라인번호': 'JA2026-013-08-0-1-300A',
                'Joint No.': f'S0{idx}', '관경': '300A', '두께': '6.4',
                '용접사': 'W-2026-A-05', '구간정보': '', '결과': '합격',
                '규격': '', '근무구분': '주간', 'PAUT': '1.0006',
            }
            for idx in range(1, 5)
        ] + [
            # Leftover auxiliary/default fields with no actual inspection values
            {'공사구분': '건가-개선', '근무구분': '주간', '작업구분': '일반', '핫태핑개소수': '1'},
            {'공사구분': '건가-개선', '근무구분': '주간'},
        ]
        with TemporaryDirectory() as directory:
            target = Path(directory) / 'daily_20260822.xlsx'
            DailyWorkLogExporter().generate_excel({'date': '2026-08-22', 'ndt_results': rows}, target)
            book = openpyxl.load_workbook(target)
            try:
                sheet = book.active
                # Rows 1..4 (Excel rows 32..35) have '관련지시 없음'
                for excel_row in range(32, 36):
                    self.assertEqual(sheet[f'J{excel_row}'].value, '관련지시 없음')
                # Row 5 (Excel row 36) is immediately '- 이 하 여 백 -'
                self.assertEqual(sheet['B36'].value, '- 이 하 여 백 -')
                # Rows 6..14 (Excel rows 37..45) have empty 구간정보
                for excel_row in range(37, 46):
                    self.assertIn(sheet[f'J{excel_row}'].value, ('', None))
            finally:
                book.close()

    def test_section_info_font_scaling_and_wrap_threshold(self):
        indication_55 = 'X:203.5-209.0,L:5.8,D:1.175~1.259,H:0.83,TCG30%,Surface'
        indication_64 = 'X:203.5-209.0,L:5.8,D:1.175~1.259,H:0.83,TCG30%,Surface,Accept'
        indication_74 = 'X:203.5-209.0,L:5.8,D:1.175~1.259,H:0.83,TCG30%,Surface / X:310.0-318.0'
        indication_multiline = 'X:100.0-105.0,L:5.0\nX:210.0-216.0,L:6.0'
        rows = [
            {'업체': '다림건설(주)', '검사방법': 'PAUT', 'Joint No.': 'S01', '구간정보': '', '결과': '합격'},
            {'업체': '다림건설(주)', '검사방법': 'PAUT', 'Joint No.': 'R01', '구간정보': indication_55, '결과': '합격'},
            {'업체': '다림건설(주)', '검사방법': 'PAUT', 'Joint No.': 'R02', '구간정보': indication_64, '결과': '합격'},
            {'업체': '다림건설(주)', '검사방법': 'PAUT', 'Joint No.': 'R03', '구간정보': indication_74, '결과': '합격'},
            {'업체': '다림건설(주)', '검사방법': 'PAUT', 'Joint No.': 'R04', '구간정보': indication_multiline, '결과': '합격'},
        ]
        with TemporaryDirectory() as directory:
            target = Path(directory) / 'daily_20261003.xlsx'
            DailyWorkLogExporter().generate_excel({'date': '2026-10-03', 'ndt_results': rows}, target)
            book = openpyxl.load_workbook(target)
            try:
                sheet = book.active
                # <=50 units: 10pt single line
                self.assertEqual(sheet['J32'].font.size, 10)
                self.assertFalse(sheet['J32'].alignment.wrap_text)
                self.assertEqual(sheet.row_dimensions[32].height, 20)

                # 51..58 units (55 chars): 9pt single line, height 20
                self.assertEqual(sheet['J33'].font.size, 9)
                self.assertFalse(sheet['J33'].alignment.wrap_text)
                self.assertEqual(sheet.row_dimensions[33].height, 20)

                # 59..66 units (62 chars): 8pt single line, height 20
                self.assertEqual(sheet['J34'].font.size, 8)
                self.assertFalse(sheet['J34'].alignment.wrap_text)
                self.assertEqual(sheet.row_dimensions[34].height, 20)

                # >66 units (71 chars): 9pt wrapped 2 lines, height >= 34
                self.assertEqual(sheet['J35'].font.size, 9)
                self.assertTrue(sheet['J35'].alignment.wrap_text)
                self.assertGreaterEqual(sheet.row_dimensions[35].height, 34)

                # Explicit newline: wrapped 2 lines, height >= 34
                self.assertTrue(sheet['J36'].alignment.wrap_text)
                self.assertGreaterEqual(sheet.row_dimensions[36].height, 34)
            finally:
                book.close()

    def test_uniform_scale_pagination_for_pad_hottap_14rows_and_formats(self):
        with TemporaryDirectory() as directory:
            # 1) 8 PAD rows (2026-11-23 case): stays 1 page, fitToHeight=0, no horizontal shrinking
            pad_target = Path(directory) / 'pad8.xlsx'
            pad_rows = [
                {'업체': '다림건설(주)', '검사방법': 'MT', '작업구분': 'PAD(L심)',
                 '라인번호': 'JA2026-017-009-0-1-800A', 'Joint No.': f'S0{idx}', 'MT': '1.0000'}
                for idx in range(1, 9)
            ]
            DailyWorkLogExporter().generate_excel({
                'date': '2026-11-23',
                'qty_data': {'PAUT_300A이상': {'공정률': '61', '불량률': '2'}},
                'ndt_results': pad_rows,
            }, pad_target)
            wb = openpyxl.load_workbook(pad_target)
            try:
                ws = wb.active
                self.assertEqual(ws.page_setup.fitToWidth, 1)
                self.assertEqual(ws.page_setup.fitToHeight, 0)
                self.assertEqual(len(ws.row_breaks.brk), 0)
                self.assertEqual(ws['B40'].value, '- 이 하 여 백 -')
                self.assertIn('$T$40', str(ws.print_area))
                total_body_h = sum(ws.row_dimensions[r].height for r in range(32, 41))
                self.assertLessEqual(total_body_h, 280.0)
                # Rate percentage formatting unified to 0.0
                self.assertEqual(ws['G9'].number_format, '0.0')
                self.assertEqual(ws['I9'].number_format, '0.0')
            finally:
                wb.close()

            # 2) 14 single-line rows (2026-10-21 case): stays 1 page without orphan '- 이 하 여 백 -' page
            rt14_target = Path(directory) / 'rt14.xlsx'
            rt14_rows = [
                {'업체': 'GS네오텍', '검사방법': 'RT', '라인번호': 'JA2026-013-011-0-2-700A(S)',
                 'Joint No.': f'S{idx:02}', '규격': '3 1/3 X 12"', '근무구분': '야간', 'RT_OR': '3', 'RT_RE': '0'}
                for idx in range(1, 15)
            ]
            DailyWorkLogExporter().generate_excel({'date': '2026-10-21', 'ndt_results': rt14_rows}, rt14_target)
            wb = openpyxl.load_workbook(rt14_target)
            try:
                ws = wb.active
                self.assertEqual(ws.page_setup.fitToHeight, 0)
                self.assertEqual(len(ws.row_breaks.brk), 0)
                self.assertEqual(ws['B46'].value, '- 이 하 여 백 -')
                self.assertIn('$T$46', str(ws.print_area))
                self.assertLessEqual(sum(ws.row_dimensions[r].height for r in range(32, 47)), 280.0)
                # 26-char '(S)' line number stays 10pt; '3 1/3 X 12"(야간)' uses 8pt
                self.assertEqual(ws['E32'].font.size, 10)
                self.assertEqual(ws['O32'].font.size, 8)
            finally:
                wb.close()


if __name__ == '__main__':
    unittest.main()
