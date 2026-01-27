@echo off
chcp 65001 >nul
REM ============================================================
REM docx-convert One-Click Launch Script (Windows)
REM ============================================================
REM
REM Before using, please complete the following configuration:
REM
REM 1. Change the path in the "cd" command below to your project folder path
REM 2. Double-click this file to run
REM
REM ============================================================

REM Change the path below to your project folder path
cd /d "C:\YOUR\PROJECT\PATH\HERE"

REM Check if virtual environment exists
if not exist "venv\Scripts\activate.bat" (
    echo Virtual environment not found!
    echo Please create it first with: python -m venv venv
    echo Then install dependencies: pip install -r requirements.txt
    pause
    exit /b 1
)

REM Activate virtual environment
call venv\Scripts\activate.bat

REM Run the application
echo Starting Docx Conversion Toolkit...
streamlit run app.py

REM Keep window open if there's an error
pause
