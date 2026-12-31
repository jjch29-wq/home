"""Write complete outputs before replacing the file chosen by the user."""
from contextlib import contextmanager
import errno
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
from zipfile import is_zipfile


def error_detail(error, stage, path):
    if isinstance(error, PermissionError):
        hint = '열려 있는 대상 파일을 닫고 저장 폴더의 쓰기 권한을 확인해 주세요.'
    elif getattr(error, 'errno', None) == errno.ENOSPC:
        hint = '저장 공간을 확보하거나 다른 드라이브를 선택해 주세요.'
    elif isinstance(error, FileNotFoundError):
        hint = '원본 파일과 저장 폴더가 있는지, 공유 드라이브에 연결되어 있는지 확인해 주세요.'
    elif 'PDF' in stage:
        hint = 'Microsoft Excel을 실행할 수 있는지 확인해 주세요. 엑셀로 저장한 뒤 PDF로 내보낼 수도 있습니다.'
    elif isinstance(error, ImportError):
        hint = '출력에 필요한 모듈을 불러오지 못했습니다. 앱 설치 상태를 확인해 주세요.'
    else:
        hint = '출력 자료와 저장 위치를 확인해 주세요. 문제가 반복되면 아래 오류 내용을 전달해 주세요.'
    return f'{stage} 단계에서 중단되었습니다.\n{hint}\n\n저장 위치  {path}\n오류 내용  {error}'


def _convert_pdf_powershell(source, output):
    helper = Path(__file__).resolve().parents[1] / 'export_pdf_helper.ps1'
    result = subprocess.run(
        ['powershell', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
         '-File', str(helper), '-xlsxPath', str(source), '-pdfPath', str(output)],
        capture_output=True, encoding='utf-8', errors='replace',
        creationflags=subprocess.CREATE_NO_WINDOW)
    if result.returncode:
        raise RuntimeError(result.stderr or result.stdout or 'Excel PDF 변환에 실패했습니다.')


def convert_pdf(source, output):
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        _convert_pdf_powershell(source, output)
        return

    pythoncom.CoInitialize()
    try:
        excel = win32com.client.DispatchEx('Excel.Application')
        try:
            excel.Visible = False
            excel.DisplayAlerts = False
            book = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)
            try:
                book.ExportAsFixedFormat(0, str(output))
            finally:
                book.Close(False)
                del book
        finally:
            excel.Quit()
            del excel
    finally:
        pythoncom.CoUninitialize()


@contextmanager
def pdf_session():
    """Reuse one background Excel COM instance across a batch of PDF conversions."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        yield _convert_pdf_powershell
        return

    pythoncom.CoInitialize()
    excel = None

    def close_excel():
        nonlocal excel
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
            excel = None

    def convert(source, output):
        nonlocal excel
        if excel is None:
            excel = win32com.client.DispatchEx('Excel.Application')
            excel.Visible = False
            excel.DisplayAlerts = False
        try:
            book = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)
            try:
                book.ExportAsFixedFormat(0, str(output))
            finally:
                book.Close(False)
                del book
        except Exception:
            close_excel()
            raise

    try:
        yield convert
    finally:
        close_excel()
        pythoncom.CoUninitialize()


def publish(path, writer, notify, *, pdf=False):
    target = Path(path).absolute()
    with TemporaryDirectory(dir=target.parent, prefix='.pmi-', ignore_cleanup_errors=True) as folder:
        workbook = Path(folder) / 'report.xlsx'
        writer(str(workbook), notify)
        if not is_zipfile(workbook):
            raise ValueError('올바른 엑셀 파일이 생성되지 않았습니다.')
        ready = workbook
        if pdf:
            notify('PDF 변환')
            ready = Path(folder) / 'report.pdf'
            convert_pdf(workbook, ready)
            with ready.open('rb') as stream:
                if stream.read(5) != b'%PDF-':
                    raise ValueError('PDF 변환 결과가 올바르지 않습니다.')
        notify('파일 저장')
        os.replace(ready, target)
