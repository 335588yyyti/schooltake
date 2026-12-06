@echo off
rem Double-click to collect each student's past comments (read only).
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
%PY% -c "import playwright, keyring, openpyxl" 2>nul || (
  %PY% -m pip install -r requirements.txt
  %PY% -m playwright install chromium
)
%PY% history.py
echo.
pause
