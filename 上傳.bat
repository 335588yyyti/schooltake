@echo off
rem Double-click to upload counseling records.
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
%PY% -c "import playwright, keyring" 2>nul || (
  echo Installing required components, please wait...
  %PY% -m pip install -r requirements.txt
  %PY% -m playwright install chromium
)
%PY% autofill.py upload
echo.
pause
