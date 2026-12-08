@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title YEOSIN Sizer Automation Pro - installer builder
echo === YEOSIN Sizer Automation Pro v1.1 (2026) - installer builder ===

rem ---- pick Python: 3.8 first (the result runs on Windows 7 SP1 and newer), otherwise the newest one installed
set "PY="
rem only stable Pythons that really work (tkinter + venv + ssl) are accepted; pre-release / broken ones (e.g. 3.15) are skipped
for %%v in (3.8 3.12 3.11 3.10 3.13 3.14 3.9) do if not defined PY (
  py -%%v -c "import tkinter,venv,ssl" >nul 2>&1 && set "PY=py -%%v"
)
if not defined PY python -c "import tkinter,venv,ssl" >nul 2>&1 && set "PY=python"
echo %CD% | find /i "OneDrive" >nul && echo WARNING: this folder is inside OneDrive. Copy it to C:\YEOSIN_build first - OneDrive sync can break the build.
if not defined PY (
  echo A working Python 3.8 - 3.14 was not found ^(3.15 and other pre-releases are skipped^). Install it from python.org ^(tick "Add to PATH"^) and run this file again.
  pause & exit /b 1
)
%PY% -c "import sys,struct; print(sys.version_info[1], struct.calcsize('P')*8)" > "%TEMP%\yeosin_py.txt"
for /f "usebackq tokens=1,2" %%a in ("%TEMP%\yeosin_py.txt") do (set "PYMIN=%%a" & set "PYBITS=%%b")
echo Using Python 3.%PYMIN% (%PYBITS%-bit)

set "ISDEFS="
if "%PYBITS%"=="64" set "ISDEFS=%ISDEFS% /DX64"
if "%PYMIN%"=="8" (set "ISDEFS=%ISDEFS% /DWIN7") else if %PYMIN% GEQ 13 set "ISDEFS=%ISDEFS% /DWIN10"
if not "%PYMIN%"=="8" echo NOTE: Python 3.%PYMIN% builds need Windows 8.1 or newer. Use Python 3.8 to support Windows 7.
if "%PYBITS%"=="64" echo NOTE: a 64-bit build needs 64-bit Windows. Use 32-bit Python 3.8 to support 32-bit Windows too.

rem ---- clean build environment (only what the app needs = smaller, faster app). Delete .buildenv to rebuild it.
set "VPY=%~dp0.buildenv\Scripts\python.exe"
if not exist "%VPY%" (
  echo [1/4] Creating build environment...
  %PY% -m venv .buildenv || (pause & exit /b 1)
)
echo [1/4] Installing build dependencies...
"%VPY%" -m pip install --upgrade pip >nul 2>&1
"%VPY%" -m pip install --upgrade pyinstaller pywin32 pillow tkinterdnd2 || (pause & exit /b 1)

echo [2/4] Building YEOSINSizerAutomationPro (folder build = fast start-up)...
"%VPY%" -m PyInstaller --noconfirm YEOSINSizerAutomationPro.spec || (pause & exit /b 1)

echo [3/4] Looking for Inno Setup...
set "ISCC="
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined ISCC goto :noinno

echo [4/4] Creating Setup installer...
"%ISCC%" %ISDEFS% installer.iss || (pause & exit /b 1)
echo.
echo DONE: Output\YEOSINSizerAutomationPro_Setup.exe
echo       (portable copy: dist\YEOSINSizerAutomationPro\YEOSINSizerAutomationPro.exe)
pause
exit /b 0

:noinno
echo.
echo Inno Setup 6 not found. Install it free from https://jrsoftware.org/isdl.php and run this file again.
echo Meanwhile the app is ready (copy the whole folder): dist\YEOSINSizerAutomationPro\YEOSINSizerAutomationPro.exe
pause
