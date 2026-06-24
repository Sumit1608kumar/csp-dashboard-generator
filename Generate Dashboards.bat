@echo off
title CSP Dashboard Generator — Circle 1A85
color 1F

:: Always run from the folder where this .bat lives
cd /d "%~dp0"

echo.
echo  ============================================
echo    CSP Dashboard Generator — Circle 1A85
echo    Eko Bharat Ventures / SBI BC Network
echo  ============================================
echo.
echo  Started at: %date% %time%
echo.

:: ── Step 1: Load .env if present ──────────────────────────────────────────
if exist ".env" (
    for /f "usebackq tokens=1,* delims==" %%A in (".env") do (
        if not "%%A"=="" if not "%%A:~0,1%"=="#" set %%A=%%B
    )
    echo  Loaded .env config.
) else (
    echo  WARNING: .env not found. Copy .env.example to .env and fill in values.
)

:: ── Step 2: Detect Python ─────────────────────────────────────────────────
echo  [1/3] Detecting Python...
set PYTHON=

python --version >nul 2>&1
if not errorlevel 1 (
    set PYTHON=python
    goto :python_found
)

for %%P in (
    "C:\Python313\python.exe"
    "C:\Python312\python.exe"
    "C:\Python311\python.exe"
    "C:\Python310\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%USERPROFILE%\AppData\Local\Programs\Python\Python313\python.exe"
    "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
) do (
    if exist %%P (
        set PYTHON=%%P
        goto :python_found
    )
)

echo  ERROR: Python not found. Install from https://python.org/downloads
pause
exit /b 1

:python_found
echo  Python: %PYTHON%
echo.

:: ── Step 3: Check required files ──────────────────────────────────────────
echo  [2/3] Checking files...
if not exist "Calling Sheet.xlsx" (
    echo  ERROR: "Calling Sheet.xlsx" not found!
    pause
    exit /b 1
)
if not exist "config.json" (
    echo  INFO: config.json not found - will use config.json.example defaults.
    echo  Copy config.json.example to config.json and edit for your organization.
)
if not exist "Transaction Jun'26.xlsx" if not exist "Transaction Jun'26'.xlsx" (
    echo  WARNING: Transaction Jun file not found - transactions will be skipped.
)
echo  Files OK.
echo.

:: ── Step 4: Generate dashboards ───────────────────────────────────────────
echo  [3/3] Generating dashboards (please wait 5-10 minutes)...
echo  Do NOT close this window.
echo.

if exist "dashboards\circle_dashboard.html" del /f /q "dashboards\circle_dashboard.html"
if exist "dashboards\dc_*.html" del /f /q "dashboards\dc_*.html"

%PYTHON% generate_dashboards.py
set GEN_ERR=%ERRORLEVEL%
echo.

if %GEN_ERR% neq 0 (
    echo  ============================================
    echo   GENERATION FAILED. Check errors above.
    echo  ============================================
    pause
    exit /b 1
)

echo  ============================================
echo   Dashboards generated successfully!
echo   Finished at: %time%
echo  ============================================
echo.

:: ── Step 5: Upload to server ──────────────────────────────────────────────
:: Reads SERVER_HOST, SERVER_PORT, SERVER_USER, SERVER_PATH from .env
if "%SERVER_HOST%"=="" (
    echo  NOTE: SERVER_HOST not set in .env — skipping upload.
    echo  Fill in server details in .env to enable auto-upload.
    echo.
    pause
    exit /b 0
)

set PSCP="C:\Program Files\PuTTY\pscp.exe"

if not exist %PSCP% (
    echo  NOTE: pscp.exe not found. Install PuTTY or upload manually via WinSCP.
    echo  Server: %SERVER_HOST%:%SERVER_PORT%
    echo.
    pause
    exit /b 0
)

echo  [4/4] Uploading to server (%SERVER_HOST%)...
echo.

echo y | %PSCP% -pw "%SERVER_PASS%" -P %SERVER_PORT% ^
    -r "dashboards" ^
    "%SERVER_USER%@%SERVER_HOST%:%SERVER_PATH%"

if errorlevel 1 (
    echo  UPLOAD FAILED. Check server details in .env and try again.
) else (
    echo  ============================================
    echo   ALL DONE! Dashboards live on server.
    echo   http://%SERVER_HOST%/dashboards/
    echo   Completed at: %time%
    echo  ============================================
)
echo.
pause
