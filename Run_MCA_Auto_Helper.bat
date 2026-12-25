@echo off
title MCA AOC-4 Auto-Helper (Free - Type CAPTCHA Only)
cd /d "%~dp0"
echo Starting MCA AOC-4 Desktop Auto-Helper...
echo.
if exist "%LOCALAPPDATA%\Python\pythoncore-3.15-64\python.exe" (
    "%LOCALAPPDATA%\Python\pythoncore-3.15-64\python.exe" mca_auto_helper.py
) else (
    python mca_auto_helper.py
)
echo.
pause
