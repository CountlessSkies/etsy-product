@echo off
setlocal
set "ROOT=%~dp0"
set "PYTHON=%ROOT%.venv\Scripts\python.exe"
set "SCRIPT=%ROOT%data\convert.py"

if not exist "%PYTHON%" (
  echo Python 3.12 virtual environment was not found at .venv.
  echo Create it with: py -3.12 -m venv .venv
  pause
  exit /b 1
)

if not exist "%SCRIPT%" (
  echo Converter script was not found at data\convert.py.
  pause
  exit /b 1
)

set "INPUT=%~1"
if "%INPUT%"=="" (
  for /f "usebackq delims=" %%I in (`powershell -NoProfile -Command "Add-Type -AssemblyName System.Windows.Forms; $dialog = New-Object System.Windows.Forms.OpenFileDialog; $dialog.Filter = 'Data files (*.csv;*.xlsx)|*.csv;*.xlsx|All files (*.*)|*.*'; if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { [Console]::Write($dialog.FileName) }"`) do set "INPUT=%%I"
)
if "%INPUT%"=="" exit /b 0

"%PYTHON%" "%SCRIPT%" "%INPUT%" --open
if errorlevel 1 pause
