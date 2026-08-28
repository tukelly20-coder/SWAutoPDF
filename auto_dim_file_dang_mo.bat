@echo off
setlocal

cd /d "%~dp0"

powershell -NoProfile -ExecutionPolicy Bypass -Command "$me=(Get-CimInstance Win32_Process -Filter ('ProcessId=' + $PID)).ParentProcessId; Get-CimInstance Win32_Process -Filter 'Name = ''cmd.exe''' | Where-Object { $_.ProcessId -ne $me -and $_.CommandLine -like '*auto_dim_file_dang_mo.bat*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }" >nul 2>nul
title AutoDimSolidWorksMacro

echo ==========================================
echo  Auto Dim File Dang Mo Trong SolidWorks
echo ==========================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Khong tim thay Python.
    echo Hay cai Python 3.10+ roi chay lai file nay.
    echo.
    pause
    exit /b 1
)

set NEED_INSTALL=0

if not exist ".venv\Scripts\python.exe" (
    echo [INFO] Dang tao moi truong ao .venv...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Tao .venv that bai.
        echo.
        pause
        exit /b 1
    )
    set NEED_INSTALL=1
)

if not exist ".venv\Scripts\pip.exe" (
    echo [ERROR] Khong tim thay pip trong .venv.
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" -c "from mcp.server.fastmcp import FastMCP; import win32com.client, PIL, dotenv" >nul 2>nul
if errorlevel 1 (
    set NEED_INSTALL=1
)

if "%NEED_INSTALL%"=="1" (
    echo [INFO] Dang cai thu vien Python lan dau...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\pip.exe" install --upgrade -r requirements.txt
    if errorlevel 1 (
        echo [ERROR] Cai thu vien that bai.
        echo.
        pause
        exit /b 1
    )
) else (
    echo [INFO] Thu vien Python da san sang.
)

if not exist ".env" (
    if exist ".env.example" (
        echo [INFO] Chua co .env, dang tao tu .env.example...
        copy ".env.example" ".env" >nul
    )
)

echo.
echo [INFO] Hay mo san part/assembly trong SolidWorks, roi de file do la active.
echo [INFO] Ket qua se duoc luu cung thu muc voi file Part/Assembly dang mo.
echo.

".venv\Scripts\python.exe" scripts\auto_dim_active_document.py %*
set EXIT_CODE=%ERRORLEVEL%

echo.
if not "%EXIT_CODE%"=="0" (
    echo [ERROR] Auto dim bi loi. Cua so nay duoc giu lai de xem log.
    pause
    exit /b %EXIT_CODE%
)

echo [INFO] Hoan tat, cua so se tu dong dong sau 2 giay.
powershell -NoProfile -Command "Start-Sleep -Seconds 2" >nul 2>nul
exit /b 0
