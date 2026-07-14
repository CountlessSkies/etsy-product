@echo off
setlocal
set "ROOT=%~dp0"
set "PYTHON=%ROOT%.venv\Scripts\python.exe"

if not exist "%PYTHON%" (
  echo Python virtual environment was not found at .venv.
  echo Create it with: py -3.12 -m venv .venv
  pause
  exit /b 1
)

"%PYTHON%" -c "import tkinterdnd2" >nul 2>&1
if errorlevel 1 (
  echo Installing the lightweight drag-and-drop dependency...
  "%PYTHON%" -m pip install -r "%ROOT%requirements.txt"
  if errorlevel 1 (
    echo Could not install tkinterdnd2. You can still use the Choose file button.
  )
)

"%PYTHON%" "%ROOT%convert_gui.py"
