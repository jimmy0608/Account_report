@echo off
setlocal
chcp 65001 >nul

echo ============================================================
echo   小企業簡易帳務報表工具 - 自動安裝程式
echo ============================================================
echo.

cd /d "%~dp0"

set "BASE_PY="
if exist ".venv\Scripts\python.exe" (
    echo [1/5] 已找到既有虛擬環境 .venv
    goto :set_venv_python
)

echo [1/5] 檢查 Python 3.12+
where py >nul 2>nul
if %errorlevel%==0 (
    py -3.12 -c "import sys" >nul 2>nul
    if %errorlevel%==0 (
        set "BASE_PY=py -3.12"
    ) else (
        py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3,12) else 1)" >nul 2>nul
        if %errorlevel%==0 set "BASE_PY=py -3"
    )
)

if not defined BASE_PY (
    where python >nul 2>nul
    if %errorlevel%==0 (
        python -c "import sys; raise SystemExit(0 if sys.version_info >= (3,12) else 1)" >nul 2>nul
        if %errorlevel%==0 set "BASE_PY=python"
    )
)

if not defined BASE_PY (
    echo.
    echo [錯誤] 找不到 Python 3.12 以上版本。
    echo 請先安裝 Python 3.12+，並勾選 Add Python to PATH。
    goto :fail
)

echo [2/5] 建立虛擬環境 .venv
%BASE_PY% -m venv .venv
if errorlevel 1 goto :fail

:set_venv_python
set "VENV_PY=.venv\Scripts\python.exe"
if not exist "%VENV_PY%" (
    echo [錯誤] 找不到虛擬環境 Python：%VENV_PY%
    goto :fail
)

echo [3/5] 升級 pip
"%VENV_PY%" -m pip install --upgrade pip
if errorlevel 1 goto :fail

echo [4/5] 安裝相依套件
if exist "requirements.txt" (
    "%VENV_PY%" -m pip install -r requirements.txt
) else (
    "%VENV_PY%" -m pip install openpyxl pytest pyinstaller pywin32
)
if errorlevel 1 goto :fail

echo [5/5] 初始化預設設定檔
if exist "系統設定檔.xlsx" (
    echo - 已存在 系統設定檔.xlsx，略過建立
) else (
    "%VENV_PY%" scripts\create_config_template.py
    if errorlevel 1 goto :fail
)

echo.
echo [DONE] Installation completed successfully.
echo [NEXT] Run "執行報表.bat" or ".venv\Scripts\python.exe -m src.main"
exit /b 0

:fail
echo.
echo [FAIL] Installation failed. Please review messages above.
exit /b 1