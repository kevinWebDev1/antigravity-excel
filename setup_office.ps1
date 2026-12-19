Write-Host "=== Antigravity Excel Mastery — Office PC Setup ===" -ForegroundColor Cyan

if (-not (Test-Path ".\venv")) {
    Write-Host "Creating Python virtual environment..."
    python -m venv venv
}

Write-Host "Installing dependencies..."
.\venv\Scripts\python.exe -m pip install --upgrade pip --quiet
.\venv\Scripts\pip.exe install -r requirements.txt

Write-Host "Verifying openpyxl..."
.\venv\Scripts\python.exe -c "import openpyxl; print('openpyxl version:', openpyxl.__version__)"

Write-Host "`nSetup complete! Open this folder in Antigravity and tell it:" -ForegroundColor Green
Write-Host '  "Read AGENTS.md and Excel_Mastery_Tests/PROGRESS_TRACKER.md and resume my training."' -ForegroundColor Yellow

