# Rebuild the dashboard from the OneDrive data folder and publish it.
#   Double-click refresh.bat, or run:  powershell -ExecutionPolicy Bypass -File refresh.ps1 [-NoPush]
param([switch]$NoPush)
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$py = "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe"
if (-not (Test-Path $py)) { $py = (Get-Command python -ErrorAction SilentlyContinue).Source }
if (-not $py) { throw 'Python not found. Install Python 3.12 (winget install Python.Python.3.12).' }

Write-Host "`n== Building dashboard data ==" -ForegroundColor Cyan
& $py -I scripts/build_data.py
if ($LASTEXITCODE -ne 0) { throw 'Build failed - see messages above. Nothing was published.' }

if ($NoPush) { Write-Host "`nBuilt site\data.js (not published: -NoPush)." -ForegroundColor Yellow; exit 0 }

Write-Host "`n== Publishing ==" -ForegroundColor Cyan
git add site/data.js config.json
if ($LASTEXITCODE -ne 0) { throw 'git add failed - see the message above. Nothing was published.' }
git diff --cached --quiet
if ($LASTEXITCODE -eq 0) { Write-Host 'No data changes since the last refresh - nothing to publish.' -ForegroundColor Yellow; exit 0 }
git commit -m "Data refresh $(Get-Date -Format 'yyyy-MM-dd HH:mm')" | Out-Null
git push
if ($LASTEXITCODE -ne 0) { throw 'git push failed - check your GitHub sign-in.' }
Write-Host "`nPublished. Cloudflare redeploys in about a minute." -ForegroundColor Green
