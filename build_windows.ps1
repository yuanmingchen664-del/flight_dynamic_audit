$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

Write-Host "Step 1 of 4: Creating virtual environment..."
if (Test-Path ".venv") {
    Remove-Item ".venv" -Recurse -Force
}
py -3.8 --version
if ($LASTEXITCODE -ne 0) {
    throw "Python 3.8 is required. Please install Python 3.8.10 64-bit, then run this script again."
}
py -3.8 -m venv .venv

Write-Host "Step 2 of 4: Installing dependencies..."
& ".\.venv\Scripts\python.exe" -m pip install --upgrade pip
& ".\.venv\Scripts\python.exe" -m pip install -r requirements-build.txt

Write-Host "Step 3 of 4: Building Windows executable..."
& ".\.venv\Scripts\python.exe" -m PyInstaller --clean --noconfirm flight_audit_web.spec

Write-Host "Step 4 of 4: Done."
Write-Host ""
Write-Host "EXE path:"
Write-Host "$PWD\dist\flight_dynamic_audit.exe"
Read-Host "Press Enter to exit"
