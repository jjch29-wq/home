"""Daily reports distinguish inspection shifts and keep detail text readable."""
import contextlib
import datetime
import io
from pathlib import Path
import sys
import tempfile
import unittest

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'home/src'))
from site_apps.central.src.services.report_inspection import (
    collect_inspection_details, collect_method_totals, inspection_method_shift,
)
from site_apps.central.src.daily_work_report_manager import DailyWorkReportManager
from site_apps.central.src.vehicle_records import format_vehicle_numbers


def records():
    return pd.DataFrame([
        {'검사방법': 'PAUT', '작업형태': '일반', '관경(Inch)': '250A', '조인트수': 14,
         'Usage': 11.7614, 'Unit': 'M', '단가': 325451, '검사비': 3827759, '출장비': 0},
        {'검사방법': 'PAUT', '작업형태': '야간', '관경(Inch)': '250A', '조인트수': 8,
         'Usage': 6.7208, 'Unit': 'M', '단가': 229486, '검사비': 1542349, '출장비': 0},
    ])


class DailyReportShiftTests(unittest.TestCase):
    def test_vehicle_numbers_split_legacy_separators_and_remove_duplicates(self):
        self.assertEqual(format_vehicle_numbers([
            '90서8616 (스타렉스) || 95가0175 (스타렉스)',
            '90서8616 (스타렉스), 12가3456 (승합, 디젤)', None]),
            '90서8616 (스타렉스)\n95가0175 (스타렉스)\n12가3456 (승합, 디젤)')
        self.assertEqual(format_vehicle_numbers(float('nan')), '')

    def test_multiple_vehicles_are_centered_with_enough_row_height(self):
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        for count in (1, 2, 3):
            with self.subTest(count=count), tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
                vehicles = ['90서8616 (스타렉스)', '95가0175 (스타렉스)', '12가3456 (승합차)'][:count]
                data = {'date': datetime.date(2026, 10, 24), 'car_no': ' || '.join(vehicles)}
                output = Path(directory) / 'vehicles.xlsx'
                with contextlib.redirect_stdout(io.StringIO()):
                    DailyWorkReportManager(str(template)).generate_report(data, output)
                book = openpyxl.load_workbook(output)
                try:
                    sheet = book.active
                    self.assertEqual(sheet['N9'].value, '\n'.join(vehicles))
                    self.assertEqual(sheet['N9'].alignment.horizontal, 'center')
                    self.assertEqual(sheet['N9'].alignment.vertical, 'center')
                    self.assertTrue(sheet['N9'].alignment.wrap_text)
                    self.assertFalse(sheet['N9'].alignment.shrink_to_fit)
                    self.assertGreaterEqual(sheet.row_dimensions[9].height, count * 15 + 4)
                finally:
                    book.close()

    def test_long_equipment_names_expand_row_height_and_preserve_readable_font(self):
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        long_equipment = (
            'PAUT MX2(OMNI2-103085), JIREH Scanner, 5L16-A10 PAUT PROBE(A10) (S1873), '
            'SA10-N55S-IHC PAUT PROBE-WEDGE(SA10), SA2-N55S-IHC PAUT PROBE-WEDGE(SA2), '
            '5L64-A2 PAUT PROBE(A2) (S1599), 5L64-A2 PAUT PROBE(A2) (S1694)'
        )
        with tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            data = {'date': datetime.date(2026, 11, 19), 'equipment': long_equipment}
            output = Path(directory) / 'equipment.xlsx'
            with contextlib.redirect_stdout(io.StringIO()):
                DailyWorkReportManager(str(template)).generate_report(data, output)
            book = openpyxl.load_workbook(output)
            try:
                sheet = book.active
                self.assertEqual(sheet['E9'].value, long_equipment)
                self.assertTrue(sheet['E9'].alignment.wrap_text)
                self.assertLessEqual(sheet['E9'].font.size, 8.5)
                # Ensure row 9 height is substantially expanded to fit all equipment lines
                self.assertGreaterEqual(sheet.row_dimensions[9].height, 50)
                # Ensure whole sheet still fits within 1-page printable boundary
                visible_rows = [sheet.row_dimensions[r] for r in range(1, 53) if not sheet.row_dimensions[r].hidden]
                total_height = sum(r.height or 15 for r in visible_rows)
                self.assertLessEqual(total_height, 277 / 25.4 * 72 + 1)
            finally:
                book.close()

    def test_day_night_totals_preserve_saved_quantities_prices_and_amounts(self):
        result = collect_method_totals(records())
        self.assertEqual(list(result), ['PAUT(주간)', 'PAUT(야간)'])
        self.assertAlmostEqual(sum(v['qty'] for v in result.values()), 18.4822)
        self.assertEqual(result['PAUT(주간)']['price'], 325451)
        self.assertEqual(result['PAUT(야간)']['price'], 229486)
        self.assertEqual(sum(v['total'] for v in result.values()), 5370108)

    def test_distinct_rates_and_units_do_not_merge_under_maximum_price(self):
        frame = records()
        frame = pd.concat([frame, pd.DataFrame([
            dict(frame.iloc[0], 단가=100, Usage=1, 검사비=100),
            dict(frame.iloc[0], Unit='POINT', Usage=2, 검사비=200),
        ])], ignore_index=True)
        result = collect_method_totals(frame)
        self.assertEqual(len(result), 4)
        self.assertEqual(sum(v['total'] for v in result.values()), frame['검사비'].sum())

    def test_saved_work_type_takes_precedence_over_worker_hours(self):
        self.assertEqual(inspection_method_shift({'검사방법': 'PAUT', '작업형태': '일반',
            'WorkTime': '(야간) 22:00~익일08:00'}), ('PAUT', '주간'))
        self.assertEqual(inspection_method_shift({'검사방법': 'RT', 'WorkTime': '(야간) 22:00~익일08:00'}),
                         ('RT', '야간'))
        self.assertEqual(inspection_method_shift({'검사방법': 'RT'}), ('RT', '미구분'))

    def test_mixed_worker_shifts_do_not_duplicate_or_split_the_quantity(self):
        frame = pd.DataFrame([{'검사방법': 'UT', 'Usage': 10, '단가': 100, '검사비': 1000,
                               'WorkTime': '(주간) 09:00~18:00', 'WorkTime2': '(야간) 22:00~익일08:00'}])
        result = collect_method_totals(frame)
        self.assertEqual(list(result), ['UT(주야간)'])
        self.assertEqual(result['UT(주야간)']['qty'], 10)

    def test_details_use_same_shift_groups_and_keep_point_counts(self):
        details = collect_inspection_details(records(), {'250A': .8401})
        self.assertEqual([(d['shift'], d['points']) for d in details], [('주간', 14), ('야간', 8)])
        self.assertAlmostEqual(sum(d['quantity'] for d in details), 18.4822)

    def test_native_workbook_has_both_rows_and_ten_point_details(self):
        frame = records()
        data = {'date': datetime.date(2026, 10, 24), 'methods': collect_method_totals(frame),
                'inspection_details': collect_inspection_details(frame, {'250A': .8401})}
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        with tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            output = Path(directory) / 'daily.xlsx'
            with contextlib.redirect_stdout(io.StringIO()):
                DailyWorkReportManager(str(template)).generate_report(data, output)
            book = openpyxl.load_workbook(output)
            try:
                sheet = book.active
                self.assertEqual(sheet['B13'].value, 'PAUT(주간)')
                self.assertEqual(sheet['B14'].value, 'PAUT(야간)')
                self.assertAlmostEqual(sheet['H13'].value + sheet['H14'].value, 18.4822)
                self.assertEqual(sheet['Q13'].value + sheet['Q14'].value, 5370108)
                self.assertEqual(sheet['B18'].font.sz, 10)
                self.assertTrue(sheet['B18'].alignment.wrap_text)
                self.assertIn('PAUT(주간) 250A: 14 POINT', sheet['B18'].value)
                self.assertIn('PAUT(야간) 250A: 8 POINT', sheet['B18'].value)
                self.assertGreaterEqual(sum(sheet.row_dimensions[r].height for r in range(18, 26)), 53)
            finally:
                book.close()

    def test_c401_inspection_rows_follow_ut_and_paut_activity(self):
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        for active, expected in [
            (['UT'], ['RT', 'UT', 'MT', 'PT']),
            (['PAUT'], ['RT', 'PAUT', 'MT', 'PT']),
            (['UT', 'PAUT'], ['RT', 'UT', 'PAUT', 'MT', 'PT']),
        ]:
            with self.subTest(active=active), tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
                frame = pd.DataFrame([
                    {'검사방법': method, '작업형태': '주간', 'Usage': 1.25, 'Unit': 'M',
                    '규격': '250A', 'User': '홍길동', 'User2': '김검사', '단가': i * 800, '검사비': i * 1000}
                    for i, method in enumerate(active, 1)
                ])
                output = Path(directory) / 'c401.xlsx'
                data = {'c401_inspection_section': True, 'date': datetime.date(2026, 12, 7), 'site': '중앙지사',
                        'methods': collect_method_totals(frame, include_report_fields=True),
                        'rtk': {'코드적용 부적합': 2, '기타': 1}, 'rtk_total': 3,
                        'ot_status': [
                            {'names': '홍길동', 'company': '다림건설(주)', 'client': '',
                             'method': 'MT', 'worktime': '09:00~20:00'},
                            {'names': '김검사', 'company': '다림건설(주)', 'client': '한국지역난방공사', 'method': 'MT',
                             'worktime': '09:00~19:00' if len(active) == 2 else '09:00~18:00'},
                            {'names': '홍길동', 'company': '검사업체', 'method': 'PT', 'worktime': '09:00~20:00'},
                        ]}
                with contextlib.redirect_stdout(io.StringIO()):
                    DailyWorkReportManager(str(template)).generate_report(data, output)
                book = openpyxl.load_workbook(output)
                try:
                    sheet = book.active
                    self.assertEqual(sheet.title, '중앙지사')
                    self.assertEqual(sheet['B1'].value, '작 업 내 역 서')
                    self.assertIn('월요일', sheet['B3'].value)
                    self.assertEqual([sheet[f'{col}2'].value for col in 'NPR'], ['담 당', '검 토', '승 인'])
                    self.assertIn('R3:S5', sheet.merged_cells)
                    self.assertEqual([sheet[f'B{r}'].value for r in range(13, 13 + len(expected))], expected)
                    self.assertEqual([sheet[f'{col}12'].value for col in 'BEHJNQ'],
                                     ['검사방법', '규격', '단위', '검사량', '금액', '비고'])
                    self.assertIn('H12:I12', sheet.merged_cells)
                    self.assertIn('J12:M12', sheet.merged_cells)
                    for i, method in enumerate(active, 1):
                        row = 13 + expected.index(method)
                        self.assertEqual([sheet[f'{col}{row}'].value for col in 'EHJNQ'],
                                         ['250A', 'M', 1.25, f'{i * 1000:,}원', f'단가 {i * 800:,}원'])
                    self.assertIsNone(sheet[f'K{13 + expected.index("MT")}'].value)
                    rtk_row = next(cell.row for row in sheet.iter_rows() for cell in row
                                   if cell.value == '코드적용\n부적합')
                    self.assertEqual([sheet[f'{col}{rtk_row + 1}'].value for col in 'PRS'],
                                     ['2매', '1매', '3매'])
                    offset = len(expected) - 4
                    self.assertEqual([sheet[f'{col}{37 + offset}'].value for col in 'BDLNPR'],
                                     ['총인원\n(이름)', '홍길동, 김검사', '결원', '현재원', '소계', '비고'])
                    self.assertEqual(sheet[f'N{38 + offset}'].value, '2명')
                    self.assertEqual([sheet.column_dimensions[c].width for c in 'BCDEFGHIJ'],
                                     [sheet.column_dimensions[c].width for c in 'KLMNOPQRS'])
                    table_rows = [*range(6, 10), *range(12, 17 + offset),
                                  rtk_row, rtk_row + 1, *range(37 + offset, 43 + offset)]
                    if offset:
                        self.assertTrue(all(18 <= sheet.row_dimensions[r].height <= 32 for r in table_rows))
                    else:
                        self.assertEqual({sheet.row_dimensions[r].height for r in table_rows}, {32})
                    row = 40 + offset
                    self.assertEqual([sheet[f'{col}{row}'].value for col in 'BDFGI'],
                                     ['한국지역난방공사\n중앙지사', '홍길동', 'MT, PT', 8000, '09:00~20:00'])
                    self.assertTrue(sheet[f'B{row}'].alignment.wrap_text)
                    if len(active) == 2:
                        self.assertEqual([sheet[f'{col}{row}'].value for col in 'KMOPR'],
                                         ['한국지역난방공사', '김검사', 'MT', 4000, '09:00~19:00'])
                    else:
                        self.assertIsNone(sheet[f'M{row}'].value)
                finally:
                    book.close()

    def test_c401_keeps_paut_shifts_in_one_row_and_ut_separate(self):
        frame = pd.DataFrame([
            {'검사방법': 'UT', 'Unit': 'POINT', 'Usage': 3},
            {'검사방법': 'PAUT', '작업형태': '주간', 'Unit': 'M', 'Usage': 6.7208,
             '조인트수': 8, '규격': '250A', 'User': '부장 홍길동', 'User2': '홍길동 (부장)',
             '단가': 229486, '검사비': 1542349},
            {'검사방법': 'PAUT', '작업형태': '야간', 'Unit': 'M', 'Usage': 11.7614,
             '조인트수': 14, '규격': '250A', 'User': '[차장] 홍길동', '단가': 325450, '검사비': 3827759},
        ])
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        with tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            output = Path(directory) / 'paut.xlsx'
            with contextlib.redirect_stdout(io.StringIO()):
                DailyWorkReportManager(str(template)).generate_report(
                    {'c401_inspection_section': True, 'company': '한국지역난방공사', 'site': '중앙지사',
                     'project_name': '2026년 중앙지사 열수송관 비파괴검사 단가계약',
                     'equipment': '\n'.join(['MY-2 YOKE AC (NW4413)'] * 5),
                     'methods': collect_method_totals(frame, include_report_fields=True)}, output)
            book = openpyxl.load_workbook(output)
            try:
                sheet = book.active
                self.assertEqual(sheet['E6'].value, '한국지역난방공사 중앙지사')
                self.assertEqual(sheet['E7'].value, '2026년 중앙지사 열수송관\n비파괴검사 단가계약')
                self.assertTrue(sheet['E7'].alignment.wrap_text)
                self.assertEqual([sheet[f'B{row}'].value for row in range(13, 18)],
                                 ['RT', 'UT', 'PAUT', 'MT', 'PT'])
                self.assertGreater(max(sheet.row_dimensions[r].height for r in (8, 9)), 32)
                self.assertEqual([sheet.row_dimensions[r].height for r in (6, 7, 14, 15)], [32] * 4)
                self.assertTrue(all(18 <= sheet.row_dimensions[r].height < 32 for r in (13, 16, 17)))
                self.assertEqual([sheet[f'{col}15'].value for col in 'EHJNQ'], [
                    '250A', 'M', '8 POINT / 6.7208 M\n14 POINT / 11.7614 M',
                    '1,542,349원\n3,827,759원', '단가 229,486원\n단가 325,450원',
                ])
            finally:
                book.close()

    def test_c401_1_filters_dates_and_site_and_deduplicates_split_rt_rows(self):
        from site_apps.central.src.services.rt_quality_report import build_rt_quality_workbook, collect_rt_quality

        first = datetime.date(2026, 12, 1)
        last = datetime.date(2026, 12, 15)
        base = {'Date': first, 'Site': '중앙지사', '검사방법': 'RT', 'MaterialID': 'film',
                'EntryTime': '2026-12-01 08:00:00.015', '검사구분': 'ORI', '원본매수': 120,
                'RTK_센터미스': 2, 'RTK_코드적용 부적합': 1, 'RTK_재검사': 3}
        rep = dict(base, 검사구분='REP', 원본매수=0, 재검사매수=5, RTK_재검사=0,
                   RTK_센터미스=0, **{'RTK_코드적용 부적합': 0})
        records = pd.DataFrame([
            base, dict(base, 회사코드='split'), rep, dict(rep, 회사코드='split'),
            dict(base, Site='다른 현장'), dict(base, 검사방법='PAUT'),
            dict(base, Date=datetime.date(2026, 11, 30)),
            *(dict(base, Date=datetime.date(2026, 12, day)) for day in range(2, 15)),
            dict({key: value for key, value in base.items() if key != 'RTK_재검사'}, Date=last),
            dict(rep, Date=last),
        ])
        days = collect_rt_quality(records, '중앙지사', first, last)
        self.assertEqual(len(days), 15)
        self.assertEqual(days[0][1], [120, 3, 2, 0, 0, 0, 0, 0, 1, 0])
        with tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            output = Path(directory) / 'quality.xlsx'
            book = build_rt_quality_workbook(days)
            book.save(output)
            book.close()
            book = openpyxl.load_workbook(output)
            try:
                self.assertEqual(len(book.worksheets), 2)
                self.assertEqual([book.active[f'{col}6'].value for col in 'BCD'], [120, 3, 123])
                self.assertEqual(book.worksheets[1]['A6'].value.date(), last)
                self.assertEqual([book.worksheets[1][f'{col}6'].value for col in 'BCD'], [120, 0, 120])
                self.assertEqual(book.worksheets[1]['A2'].value, '기술용역 품질불량 기록표')
                self.assertEqual(book.active['A19'].value.day, 14)
                self.assertEqual(book.active['A20'].value, '양식 C 401-1')
                self.assertIn('$A$1:$M$20', book.active.print_area)
                self.assertEqual((book.active.page_setup.fitToWidth, book.active.page_setup.fitToHeight), (1, 1))
            finally:
                book.close()

    def test_pad_breakdown_renders_in_inspection_details(self):
        pad_details = [
            {'work_type': 'PAD(C심)', 'pipe_size': '800A', 'method': 'MT', 'points': 3, 'quantity': 7.6605, 'joints': ['S01', 'S02', 'S03']},
            {'work_type': 'PAD(L심)', 'pipe_size': '1000mm', 'method': 'MT', 'points': 4, 'quantity': 4.0, 'joints': ['S04', 'S05', 'S06', 'S07']},
            {'work_type': 'PAD(CAP)', 'pipe_size': '100A', 'method': 'MT', 'points': 1, 'quantity': 0.3591, 'joints': ['S08']},
        ]
        data = {
            'date': datetime.date(2026, 11, 23),
            'inspection_item': 'PAD',
            'methods': {'MT(주간)': {'unit': 'M', 'qty': 12.0196, 'price': 75433, 'travel': 0, 'total': 906675}},
            'pad_details': pad_details,
            'note': '[PAD 세부내역] PAD(C심) 800A: 3개소(7.6605m) / PAD(L심): 4개소(4.0000m) / PAD(CAP) 100A: 1개소(0.3591m)'
        }
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        with tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            output = Path(directory) / 'pad_report.xlsx'
            with contextlib.redirect_stdout(io.StringIO()):
                DailyWorkReportManager(str(template)).generate_report(data, output)
            book = openpyxl.load_workbook(output)
            try:
                sheet = book.active
                self.assertEqual(sheet['B13'].value, 'MT(주간)')
                self.assertAlmostEqual(sheet['H13'].value, 12.0196)
                b18_val = sheet['B18'].value
                self.assertIn('PAD(C심) 800A : 3 POINT / 검사길이 7.6605 M', b18_val)
                self.assertIn('PAD(L심) 1000mm : 4 POINT / 검사길이 4.0000 M', b18_val)
                self.assertIn('PAD(CAP) 100A : 1 POINT / 검사길이 0.3591 M', b18_val)
                self.assertIn('PAD 소계', b18_val)
                self.assertIn('총 검사길이 12.0196 M', b18_val)
                self.assertIn('Joint: S01, S02, S03', b18_val)
            finally:
                book.close()

    def test_c401_material_rows_follow_actual_usage_and_lot(self):
        from site_apps.central.src.services.report_materials import collect_chemical_usage

        chemicals = collect_chemical_usage(pd.DataFrame([
            {'NDT_침투제': 1, 'Lot No.': 'P1'},
            {'NDT_침투제': 2, 'Lot No.': 'P2'},
            {'NDT_세척제': 1, 'Lot No.': 'C1'},
            {'NDT_백색페인트': 1, '회사코드': 'NAWOO'},
            {'NDT_흑색자분': 1, '회사코드': 'NAWOO'},
        ]), split_by_lot=True)
        materials = {'RT Other': {'name': 'Carestream MX125', 'spec': '3⅓*12"', 'used': 8, 'lot': 'F1'},
                     **chemicals}
        methods = collect_method_totals(pd.DataFrame([
            {'검사방법': 'MT', '작업형태': '주간', 'Unit': 'M', 'Usage': 0.8784, '관경(Inch)': '125A'},
        ]), include_report_fields=True, size_lengths={'125A': 0.4392})
        template = ROOT / 'home/src/site_apps/central/resources/Template_DailyWorkReport.xlsx'
        with tempfile.TemporaryDirectory(dir=ROOT / 'tmp') as directory:
            output = Path(directory) / 'materials.xlsx'
            with contextlib.redirect_stdout(io.StringIO()):
                DailyWorkReportManager(str(template)).generate_report(
                    {'c401_inspection_section': True, 'materials': materials,
                     'note': '(재검사 기록) ',
                     'methods': methods,
                     'inspection_details': [{'method': 'MT', 'shift': '주간', 'pipe_size': '125A',
                                             'points': 2, 'quantity': 0.8784}]}, output)
            book = openpyxl.load_workbook(output)
            try:
                sheet = book.active
                self.assertEqual((sheet['H15'].value, sheet['J15'].value), ('M', '2 POINT / 0.8784 M'))
                self.assertEqual(sheet['J15'].number_format, 'General')
                complaint = next(cell for cell in sheet['N'] if cell.value == '고객불만')
                center = sheet['D33']
                self.assertEqual(center.value, '센터\n미스')
                self.assertFalse(center.alignment.shrink_to_fit)
                self.assertTrue(center.alignment.wrap_text)
                self.assertEqual((center.alignment.horizontal, center.alignment.vertical), ('center', 'center'))
                self.assertEqual(center.font.size, complaint.font.size)
                self.assertEqual(sheet.row_dimensions[33].height, 32)
                self.assertTrue(complaint.alignment.shrink_to_fit)
                self.assertFalse(complaint.alignment.wrap_text)
                self.assertTrue(all(sheet.row_dimensions[row].hidden for row in range(18, 26)))
                self.assertIsNone(sheet['B18'].value)
                self.assertTrue(all(sheet.row_dimensions[row].hidden for row in range(26, 32)))
                self.assertFalse(any(cell.value for row in sheet.iter_rows(min_row=26, max_row=31)
                                     for cell in row))
                self.assertEqual([sheet[f'A{row}'].value for row in (32, 36, 43)],
                                 ['3. 품질불량율(RTK)', '4. 근태 및 O/T현황', '5. 자재수불현황'])
                self.assertEqual(sheet['F33'].value, '농도\n(현상불량)')
                self.assertEqual([sheet[f'{col}34'].value for col in 'DFHJL NPRS'.replace(' ', '')],
                                 ['매'] * 9)
                rows = [[sheet[f'{col}{row}'].value for col in 'BDHKNQ'] for row in range(44, 48)]
                self.assertAlmostEqual(sum(sheet.row_dimensions[row].height for row in range(44, 48)),
                                       7 * (sheet.row_dimensions[12].height + 3))
                self.assertEqual(rows, [
                    ['품명', '규격', '단위', 'Lot No.', '일일사용량', '비고'],
                    ['RT', 'MX125-3⅓*12"', '매', 'F1', 8, None],
                    ['MT', '백색페인트\n흑색자분', 'CAN\nCAN', None, '1\n1', 'NAWOO\nNAWOO'],
                    ['PT', '침투액\n침투액\n세척액', 'CAN\nCAN\nCAN', 'P1\nP2\nC1', '1\n2\n1', None],
                ])
                self.assertTrue(all(sheet[f'{col}46'].alignment.wrap_text for col in 'DHNQ'))
                self.assertEqual([sheet[f'{col}48'].value for col in 'BHN'],
                                 ['양식 C 401-2', '서울검사(주)', 'A4(210X297)'])
                self.assertIn('$A$1:$S$48', sheet.print_area)
                self.assertTrue(all(sheet.row_dimensions[row].height >= 16
                                    for row in (5, 11, 32, 36, 43, 48)))
                self.assertEqual((sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight), (1, 1))
            finally:
                book.close()


if __name__ == '__main__':
    unittest.main()
