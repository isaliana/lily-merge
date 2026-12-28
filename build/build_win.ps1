# Local Windows build — the fallback when GitHub Actions is not available.
#   powershell -ExecutionPolicy Bypass -File build\build_win.ps1
$ErrorActionPreference = "Stop"
Set-Location (Split-Path $PSScriptRoot -Parent)

python -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\pip.exe install -r requirements.txt PySide6 pyinstaller pytest pillow

.\.venv\Scripts\python.exe tools\prepare_assets.py

$env:QT_QPA_PLATFORM = "offscreen"
.\.venv\Scripts\python.exe -m pytest tests\ -q
Remove-Item Env:\QT_QPA_PLATFORM

.\.venv\Scripts\pyinstaller.exe build\sijia_merge.spec --distpath dist --workpath build\_work --noconfirm

Write-Host ""
Write-Host "Built dist\SijiaMerge\SijiaMerge.exe"
Write-Host "For the installer, install Inno Setup 6 and run:"
Write-Host '  & "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" build\installer.iss'
