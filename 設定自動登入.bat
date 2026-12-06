@echo off
rem Double-click to save the school-system login for auto sign-in.
cd /d "%~dp0"
set PY=python
where python >/dev/null 2>/dev/null || set PY=py
%PY% -c "import keyring" 2>/dev/null || %PY% -m pip install -r requirements.txt
%PY% autofill.py setlogin
echo.
pause
