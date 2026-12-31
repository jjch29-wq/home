"""Read-only quantity comparison. Never use draft quantities as paid amounts."""
from collections import defaultdict
from site_apps.central.src.services.billing_claim_history import claim_balances

HEADERS = ('상태', '작업일', '검사', '단위', '일보', '전회 누계', '금회 작성', '예상 누계', '잔량',
           '업체', '구간', '라인번호', '규격', '근무', '공사구분', '완료 회차', '확인 내용')


def reconcile(history, claims, records, current, month, cumulative):
    if not 1 <= current <= 9999:
        raise ValueError('현재 기성 청구 회차를 확인해 주세요.')
    prior = {}
    for number, items in claims.items():
        n = int(number)
        if not 1 <= n < current or n in prior:
            raise ValueError(f'현재 제{current}회와 등록된 제{number}회 이력을 확인해 주세요.')
        prior[n] = items
    missing = [str(n) for n in range(1, current) if not prior.get(n)]
    config = {'BILLING_STATE': {'claims': prior}, 'BILLING_RECORDS': records}
    return claim_balances(history, config, month, cumulative), missing


def status(row, incomplete):
    if incomplete:
        return '이력 확인'
    if row.remaining < 0:
        return '초과'
    if any('확인' in reason for reason in row.flags):
        return '중복·구분 확인'
    if row.remaining > 0:
        return '미청구 후보'
    return '작성 중' if row.draft else '청구 완료'


def values(row, incomplete):
    day, company, section, line, category, method, material, shift = row.key
    return (status(row, incomplete), day, method.upper(), row.unit, row.logged, row.previous,
            row.draft, row.total, row.remaining, company.upper(), section.replace('sec.', 'Sec.'),
            line.upper(), material.upper(), shift, category, ', '.join(row.rounds), ', '.join(row.flags))


def summary(rows, incomplete):
    totals = defaultdict(int)
    for row in rows:
        if status(row, incomplete) == '미청구 후보':
            totals[row.unit] += row.remaining
    if incomplete:
        return '누락 회차 등록 후 미청구 물량을 확인하세요.'
    return f"미청구 후보   {totals['매']:,.0f}매   /   {totals['m']:,.4f} m"


def write_balance(path, title, rows, missing):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = '기성 수량 대조'
    ws.append([title])
    ws.append(['미등록 회차 ' + ', '.join(missing) if missing else summary(rows, missing)])
    ws.append(['잔량 = 일보 − 전회 누계 − 금회 작성. 금회 작성분은 확정 전입니다.'])
    ws.append(HEADERS)
    for cell in ws[4]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='18568B')
    for row in rows:
        ws.append(values(row, missing))
        for cell in ws[ws.max_row]:
            if cell.data_type == 'f':
                cell.data_type = 's'
            if 5 <= cell.column <= 9:
                cell.number_format = '#,##0.####' if row.unit == '매' else '#,##0.0000'
    for i, width in enumerate((19, 15, 10, 8, 15, 15, 15, 15, 15, 22, 14, 38, 19, 10, 20, 17, 52), 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = 'E5'
    ws.auto_filter.ref = f'A4:Q{ws.max_row}'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = '1:4'
    wb.save(path)
