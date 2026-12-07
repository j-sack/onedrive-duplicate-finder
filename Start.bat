@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=
where py >NUL 2>NUL && set PY=py
if not defined PY (where python >NUL 2>NUL && set PY=python)
if not defined PY (
  echo Python was not found.
  echo Install Python first with:  winget install Python.Python.3.12
  echo or from the Microsoft Store ^(search for "Python 3.12"^). Then run this file again.
  pause
  exit /b 1
)
echo Checking required packages...
%PY% -m pip install --quiet --disable-pip-version-check -r requirements.txt
%PY% onedrive_duplicates.py %*
pause
