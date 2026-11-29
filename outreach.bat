@echo off
rem Runs outreach.py with the private Python environment that setup.bat created.
if not exist "%~dp0.venv\Scripts\python.exe" (
  echo Run setup.bat first ^(one time^).
  exit /b 1
)
"%~dp0.venv\Scripts\python.exe" -u "%~dp0outreach.py" %*
