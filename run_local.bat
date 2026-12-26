@echo off
title SheetFlow — Excel & Business Data Automation
cd /d "%~dp0"

if exist "venv\Scripts\python.exe" (
    echo Starting SheetFlow using local virtual environment...
    venv\Scripts\python.exe -m streamlit run app.py
) else (
    echo Virtual environment not found. Trying system Python...
    python -m streamlit run app.py
)
pause
