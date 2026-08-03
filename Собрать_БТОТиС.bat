@echo off
setlocal
cd /d "%~dp0"
title BTOTiS Assets Build

echo ==================================================
echo              BTOTiS ASSETS BUILD
echo ==================================================
echo.

if not exist "main.py" goto missing_main
if not exist "requirements.txt" goto missing_requirements

set "SPEC_FILE="
for %%F in (*.spec) do set "SPEC_FILE=%%F"
if not defined SPEC_FILE goto missing_spec

echo [1/4] Checking Python...
py --version
if errorlevel 1 goto missing_python

echo [2/4] Creating build environment...
if not exist ".venv\Scripts\python.exe" py -m venv .venv
if errorlevel 1 goto build_error

echo [3/4] Installing required packages...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto build_error
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto build_error

echo [4/4] Building EXE from "%SPEC_FILE%"...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean "%SPEC_FILE%"
if errorlevel 1 goto build_error

set "EXE_FILE="
for %%F in (dist\*.exe) do set "EXE_FILE=%%F"
if not defined EXE_FILE goto exe_missing

echo.
echo ==================================================
echo BUILD COMPLETED SUCCESSFULLY
echo Output: %CD%\%EXE_FILE%
echo ==================================================
echo.
explorer "%CD%\dist"
pause
exit /b 0

:missing_main
echo ERROR: main.py was not found in this folder.
goto failed

:missing_requirements
echo ERROR: requirements.txt was not found in this folder.
goto failed

:missing_spec
echo ERROR: no .spec file was found in this folder.
goto failed

:missing_python
echo ERROR: Python launcher was not found.
echo Install Python and enable Add Python to PATH.
goto failed

:exe_missing
echo ERROR: build finished but no EXE was found in the dist folder.
goto failed

:build_error
echo ERROR: the build command failed. See the messages above.

:failed
echo.
echo ==================================================
echo BUILD WAS NOT COMPLETED
echo Send a screenshot of this window to the chat.
echo ==================================================
pause
exit /b 1
