@echo off
rem Builds dist\OneDriveDuplicateFinder.exe (a single file, no Python needed to run it)
chcp 65001 >nul
cd /d "%~dp0"
echo Installing build tools...
py -m pip install --quiet --disable-pip-version-check pyinstaller -r requirements.txt || goto :err
echo Building the .exe (takes a minute or two)...
py -m PyInstaller --noconfirm --onefile --name OneDriveDuplicateFinder --collect-all pillow_heif onedrive_duplicates.py || goto :err
echo.
echo Done: %~dp0dist\OneDriveDuplicateFinder.exe
explorer "%~dp0dist"
pause
exit /b 0
:err
echo.
echo Building failed. See the messages above.
pause
exit /b 1
