@echo off
cd /d "%~dp0"
setlocal
set PYCMD=
where py >nul 2>nul && set PYCMD=py -3
if "%PYCMD%"=="" (where python >nul 2>nul && set PYCMD=python)
if "%PYCMD%"=="" (
  echo Python 3.9 or newer was not found. Install it from https://www.python.org/downloads/
  echo and tick "Add python.exe to PATH" during installation, then run this file again.
  pause
  exit /b 1
)
%PYCMD% -c "import openpyxl, cryptography" >nul 2>nul
if errorlevel 1 (
  echo First run: installing the required packages ^(openpyxl, cryptography^) ...
  %PYCMD% -m pip install --user -r requirements.txt
  if errorlevel 1 (
    echo.
    echo Package installation failed. Check your internet connection, then run:
    echo     %PYCMD% -m pip install openpyxl cryptography
    pause
    exit /b 1
  )
)
%PYCMD% genovault.py %*
pause
