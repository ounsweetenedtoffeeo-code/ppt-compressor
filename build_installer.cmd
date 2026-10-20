@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
if not exist "dist\PPT-Compressor-Glass-Fast\PPT-Compressor.exe" (
  echo Build the app with build.cmd first.
  exit /b 1
)
if not defined ISCC set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not exist "%ISCC%" (
  echo Install Inno Setup 6, or set ISCC to the compiler path.
  exit /b 1
)
"%ISCC%" /Q "安装包.iss"
if errorlevel 1 exit /b 1
echo Installer created in dist.
