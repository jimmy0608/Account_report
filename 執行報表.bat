@echo off
setlocal
chcp 65001 >nul
echo ============================================================
echo   小企業簡易帳務報表工具  v1.0
echo ============================================================
echo.

cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    .venv\Scripts\python.exe -m src.main "%~1"
) else (
    python -m src.main "%~1"
)

set "RC=%errorlevel%"

if /I "%~2"=="--no-pause" goto :end

echo.
echo 按任意鍵關閉...
pause >nul

:end
exit /b %RC%
