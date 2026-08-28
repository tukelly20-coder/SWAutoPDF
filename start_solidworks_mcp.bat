@echo off
setlocal

cd /d "%~dp0"

echo ==========================================
echo  SolidWorks MCP Server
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
        echo Hay kiem tra mang internet hoac loi Python/pip.
        echo.
        pause
        exit /b 1
    )
) else (
    echo [INFO] Thu vien Python da san sang, bo qua buoc cai dat.
)

if not exist ".env" (
    if exist ".env.example" (
        echo [INFO] Chua co .env, dang tao tu .env.example...
        copy ".env.example" ".env" >nul
        echo.
        echo [CAN SUA] File .env vua duoc tao.
        echo Ban nen mo .env de sua SW_MCP_TEMPLATE thanh duong dan file .drwdot cua ban.
        echo.
    )
)

if not exist "C:\mcp-share" (
    echo [INFO] Dang tao thu muc C:\mcp-share...
    mkdir "C:\mcp-share" >nul 2>nul
)

echo.
echo [INFO] Hay dam bao SolidWorks da duoc mo truoc khi server khoi dong.
echo [INFO] MCP URL: http://127.0.0.1:8080/mcp
echo.

".venv\Scripts\python.exe" src\server.py

echo.
echo [INFO] Server da dung.
pause
