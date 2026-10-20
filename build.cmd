@echo off
setlocal
cd /d "%~dp0"
py -3 -m venv .venv
if errorlevel 1 goto :failed
".venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller==6.22.3
if errorlevel 1 goto :failed
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean PPT_Compressor_Glass.spec
if errorlevel 1 goto :failed
echo Complete. See dist for the single EXE and fast-start folder.
pause
exit /b
:failed
echo Build failed. Check the error above.
pause
exit /b 1
