@echo off
title EDF Word Form Generator
cd /d "%~dp0"
python generate_edf.py
if errorlevel 1 (
    echo.
    echo If 'python' was not found, trying 'py' launcher...
    py generate_edf.py
    if errorlevel 1 pause
)
