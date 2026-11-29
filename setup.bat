@echo off
rem One-time setup on Windows: a private Python environment with Playwright and its Chromium.
cd /d "%~dp0"
where python >nul 2>nul || (echo Install Python 3.10 or newer first: https://www.python.org/downloads/ & exit /b 1)
python -m venv .venv || exit /b 1
.venv\Scripts\python -m pip install -q --upgrade pip
.venv\Scripts\python -m pip install -q -r requirements.txt || exit /b 1
.venv\Scripts\python -m playwright install chromium || exit /b 1
if not exist campaigns mkdir campaigns
echo.
echo Done. Next:
echo   outreach crm login      connect the club CRM (once)
echo   outreach --help         everything else
