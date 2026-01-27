# ============================================================
# docx-convert One-Click Launch Script (Windows PowerShell)
# ============================================================
#
# Before using, please complete the following configuration:
#
# 1. Change the $ProjectPath variable below to your project folder path
# 2. Right-click this file and select "Run with PowerShell"
#    Or run in PowerShell: .\ClickMe.ps1
#
# Note: If you get an execution policy error, run this first (as Admin):
#   Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
#
# ============================================================

# Change this to your project folder path
$ProjectPath = "C:\YOUR\PROJECT\PATH\HERE"

# Navigate to project directory
Set-Location -Path $ProjectPath

# Check if virtual environment exists
if (-not (Test-Path "venv\Scripts\Activate.ps1")) {
    Write-Host "Virtual environment not found!" -ForegroundColor Red
    Write-Host "Please create it first with:" -ForegroundColor Yellow
    Write-Host "  python -m venv venv" -ForegroundColor Cyan
    Write-Host "  .\venv\Scripts\Activate.ps1" -ForegroundColor Cyan
    Write-Host "  pip install -r requirements.txt" -ForegroundColor Cyan
    Read-Host "Press Enter to exit"
    exit 1
}

# Activate virtual environment
& ".\venv\Scripts\Activate.ps1"

# Run the application
Write-Host "Starting Docx Conversion Toolkit..." -ForegroundColor Green
streamlit run app.py

# Keep window open if there's an error
Read-Host "Press Enter to exit"
