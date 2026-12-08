@echo off
title Lemlist Report
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
  echo Python isn't installed on this computer.
  echo Install it from https://www.python.org/downloads/  ^(tick "Add python.exe to PATH"^), then try again.
  pause
  exit /b
)

python -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
  echo First run on this computer: installing the Excel add-on...
  python -m pip install --user openpyxl
)

python lemlist_report.py
if errorlevel 1 pause
