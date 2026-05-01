# YouTube Playlist Exporter — Windows launcher
# Double-click this file or run from PowerShell.
# On first run, creates a virtualenv and installs dependencies.

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$venv = Join-Path $PSScriptRoot ".venv"
$py = Join-Path $venv "Scripts\python.exe"

if (-not (Test-Path $py)) {
    Write-Host "First-time setup: creating virtual environment..."
    python -m venv $venv
    & $py -m pip install --upgrade pip | Out-Null
    & $py -m pip install -r requirements.txt
}

& $py playlist_export.py @args

if ($args.Count -eq 0) {
    Write-Host ""
    Read-Host "Press Enter to close"
}
