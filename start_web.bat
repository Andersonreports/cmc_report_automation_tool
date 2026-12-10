@echo off
REM Start CMC Report Automation web server.
REM Double-click this file or run it from the terminal.
setlocal enabledelayedexpansion
cd /d "%~dp0"
if "%PORT%"=="" set PORT=5000

REM ── virtual environment ──────────────────────────────────────────────────────
if not exist .venv\Scripts\activate.bat (
  echo Creating Python virtual environment...
  if exist .venv rmdir /s /q .venv
  python -m venv .venv
  if errorlevel 1 (
    echo.
    echo ERROR: Could not create virtual environment.
    echo Make sure Python is installed and on your PATH.
    pause
    exit /b 1
  )
)
call .venv\Scripts\activate.bat
echo Checking dependencies (first run may take a few minutes)...
python -m pip install --upgrade pip >nul 2>&1
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo ERROR: pip install failed. See messages above.
  pause
  exit /b 1
)

REM ── clear Python bytecode cache ──────────────────────────────────────────────
for /d /r . %%d in (__pycache__) do (
  if exist "%%d" rmdir /s /q "%%d" 2>nul
)

REM ── find all LAN IPs ─────────────────────────────────────────────────────────
echo.
echo   CMC Report Automation is starting...
echo   On this machine  :  http://localhost:%PORT%
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| findstr /c:"IPv4"') do (
  set _IP=%%a
  set _IP=!_IP: =!
  echo   For everyone on LAN:  http://!_IP!:%PORT%
)
echo.
echo   Changes to .py files  -^> server restarts automatically
echo   Changes to index.html -^> visible on next browser refresh
echo   Press Ctrl+C to stop.
echo.

python run_web.py --dev

REM If the server exits (Ctrl+C or crash), keep the window open.
echo.
echo Server stopped. Press any key to close.
pause >nul
