@echo off
title PDF to Excel Pro - Setup
cd /d "%~dp0"

set "VENV_DIR=.venv"
set "MARKER=%VENV_DIR%\.installed"

if "%~1"=="--reinstall" (
  if exist "%MARKER%" del "%MARKER%"
)

where python >nul 2>nul
if errorlevel 1 (
  echo Python was not found.
  echo Install Python 3.10 or newer from python.org and tick "Add Python to PATH".
  pause
  exit /b 1
)

if not exist "%VENV_DIR%\Scripts\python.exe" (
  echo Creating virtual environment...
  python -m venv "%VENV_DIR%"
  if errorlevel 1 (
    echo Failed to create virtual environment.
    pause
    exit /b 1
  )
)

if not exist "%MARKER%" (
  echo Installing required packages. This is needed only the first time...
  "%VENV_DIR%\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 (
    echo.
    echo Installation failed. Check your internet connection and try again.
    pause
    exit /b 1
  )
  echo ok>"%MARKER%"
)

echo Starting PDF to Excel Pro...
"%VENV_DIR%\Scripts\python.exe" pro_gui.py
if errorlevel 1 pause
