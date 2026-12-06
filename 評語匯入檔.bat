@echo off
rem Double-click to build the comment import file (xls) for the school system.
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
%PY% -c "import xlrd, xlwt, xlutils, openpyxl" 2>nul || %PY% -m pip install -r requirements.txt
%PY% comments.py %*
echo.
pause
