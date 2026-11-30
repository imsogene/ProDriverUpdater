@echo off
setlocal
cd /d "%~dp0"
title Build DriverUpdater.exe

echo ============================================
echo   Building DriverUpdater.exe
echo ============================================
echo.

if not exist "driver_updater.py" (
    echo ERROR: driver_updater.py must be in the same folder as this file.
    goto :fail
)

set "PY="
rem Prefer Python 3.14: it ships Tk 8.6. The Tk 9.0 in Python 3.15 leaks memory every time the
rem app redraws its graphs and lists.
py -3.14 -c "import tkinter" >nul 2>nul && set "PY=py -3.14"
if not defined PY where py >nul 2>nul && set "PY=py"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY (
    echo ERROR: Python was not found.
    echo Install it from https://www.python.org/downloads/ and tick
    echo "Add python.exe to PATH" in the installer, then run this again.
    goto :fail
)

echo Using: %PY%
%PY% --version
%PY% -c "import tkinter,sys; sys.exit(0 if tkinter.TkVersion < 9 else 1)" >nul 2>nul
if errorlevel 1 (
    echo.
    echo WARNING: this Python uses Tk 9, which leaks memory while the app is open.
    echo For a stable build, install Python 3.14 from python.org and run this again.
)
echo.
echo [1/3] Installing build tools (PyInstaller, pywin32)...
%PY% -m pip install --upgrade pyinstaller pywin32
if errorlevel 1 goto :fail

echo.
echo [2/3] Building the program (this takes a minute or two)...
set "ICON="
if exist "app_icon.ico" set "ICON=--icon app_icon.ico"
rem This PC's CPU has an unstable core (logical CPUs 4-5) that makes Python crash at random
rem with impossible errors. On this 32-thread CPU the build is kept off those two CPUs, and a
rem failed build is retried up to 3 times.
set "AFF="
if "%NUMBER_OF_PROCESSORS%"=="32" set "AFF=start "" /b /wait /affinity FFFFFFCF"
set "TRIES=0"
:build
set /a TRIES+=1
%AFF% %PY% -m PyInstaller --noconfirm --clean --onefile --windowed --uac-admin ^
    --name DriverUpdater %ICON% ^
    --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32timezone ^
    driver_updater.py
if errorlevel 1 (
    if %TRIES% LSS 3 (
        echo.
        echo The build failed - trying again ^(attempt %TRIES% of 3^)...
        goto :build
    )
    goto :fail
)

echo.
echo [3/3] Finishing up...
copy /y "dist\DriverUpdater.exe" "DriverUpdater.exe" >nul
if errorlevel 1 goto :fail
rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul
del /q DriverUpdater.spec 2>nul

echo.
echo ============================================
echo   Done!  DriverUpdater.exe is in this folder:
echo   %~dp0
echo ============================================
echo.
echo Double-click it. Windows will ask for Administrator permission.
echo.
if not defined NOPAUSE pause
exit /b 0

:fail
echo.
echo ****  The build did not finish. Read the messages above.  ****
echo If you saw "Python was not found; run without arguments to install from
echo the Microsoft Store", install Python from python.org instead.
echo.
if not defined NOPAUSE pause
exit /b 1
