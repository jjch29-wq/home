@echo off
chcp 65001 >nul
setlocal
set "ROOT_DIR=%~dp0..\.."
set "PYTHONPATH=%ROOT_DIR%"

if exist "%ROOT_DIR%\..\.venv\Scripts\python.exe" (
    set "PY=%ROOT_DIR%\..\.venv\Scripts\python.exe"
) else (
    set "PY=python"
)

"%PY%" -m site_apps.central.src.services.env_diagnostics
echo.
pause

