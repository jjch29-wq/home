"""Per-user template selection and layout checks for Central monthly reports."""
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

from site_apps.central.src.runtime_profile import is_development, is_personal_build


def _preference():
    profile = 'personal' if is_personal_build() else 'development' if is_development() else 'production'
    base = Path(os.environ.get('LOCALAPPDATA') or Path.home() / 'AppData' / 'Local')
    return base / 'PMI' / 'Central' / profile / 'monthly-template.txt'


def last_template():
    try:
        path = Path(_preference().read_text(encoding='utf-8').strip())
        if path.is_file():
            return str(path)
    except (OSError, ValueError):
        pass
    default = Path.home() / 'Desktop' / '템플릿_최종완성본_V70.xlsx'
    return str(default) if default.is_file() else ''


def remember_template(path):
    _write_path(_preference(), path)


def remember_monthly_output(month, path):
    from datetime import datetime
    key = datetime.strptime(month, '%Y-%m').strftime('%Y-%m')
    _write_path(_preference().with_name(f'monthly-output-{key}.txt'), path)


def monthly_output(month):
    from datetime import datetime
    key = datetime.strptime(month, '%Y-%m').strftime('%Y-%m')
    try:
        return Path(_preference().with_name(f'monthly-output-{key}.txt').read_text(encoding='utf-8'))
    except FileNotFoundError:
        return None


def _write_path(target, path):
    target.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=target.parent, mode='w', encoding='utf-8', delete=False) as stream:
        stream.write(str(Path(path).absolute()))
    try:
        os.replace(stream.name, target)
    finally:
        Path(stream.name).unlink(missing_ok=True)


def validate_layout(sheet, markers):
    if sheet is None or not hasattr(sheet, 'cell'):
        raise ValueError('양식의 월간보고서 시트를 활성화한 후 다시 저장해 주세요.')
    for key, row in markers.items():
        expected = {2: '업체', 4: 'Section'}
        if key == 'qty':
            expected = {2: '방법', 4: '규격', 7: '예상량', 13: '총누계', 17: '불량', 19: '불량률'}
        for col, label in expected.items():
            cell = sheet.cell(row, col)
            value = ''.join(str(cell.value or '').split()).replace('(%)', '')
            if value.casefold() != label.casefold():
                raise ValueError(
                    f'양식의 활성 시트 [{sheet.title}] {cell.coordinate}에서 ‘{label}’ 항목을 찾지 못했습니다.\n'
                    '월간진도보고서 V70 양식과 선택한 시트를 확인해 주세요.'
                )
