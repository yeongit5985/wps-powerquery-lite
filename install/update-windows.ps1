# One-click update: get the latest code with git, close WPS (asks first), install.
# Needs Git for Windows and a folder made with "git clone".
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo

if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    Write-Host "Git is not installed. Install 'Git for Windows' from https://git-scm.com/download/win and try again." -ForegroundColor Red
    exit 1
}
if (-not (Test-Path (Join-Path $repo '.git'))) {
    Write-Host "This folder was not made with 'git clone', so it cannot update itself." -ForegroundColor Red
    Write-Host "Make it once with:  git clone https://github.com/yeongit5985/wps-powerquery-lite.git"
    exit 1
}

function Get-Version {
    $m = Select-String -Path (Join-Path $repo 'js\util.js') -Pattern "PQ_VERSION = '([^']+)'" | Select-Object -First 1
    if ($m) { return $m.Matches[0].Groups[1].Value } else { return '?' }
}

$before = Get-Version
Write-Host "Getting the latest version from GitHub..."
git pull --ff-only
if ($LASTEXITCODE -ne 0) {
    Write-Host "git pull failed (see above). If you changed files in this folder, undo them with:  git checkout -- ." -ForegroundColor Red
    exit 1
}
$after = Get-Version
if ($before -eq $after) { Write-Host "Version: $after (no new version, installing again anyway)" }
else { Write-Host "Version: $before -> $after" -ForegroundColor Green }

# WPS must be fully closed, or it keeps the old add-in loaded
$names = 'wps', 'et', 'wpp', 'wpspdf', 'wpscloudsvr', 'wpscenter', 'wpsoffice'
$running = @(Get-Process -Name $names -ErrorAction SilentlyContinue)
if ($running.Count -gt 0) {
    Write-Host ""
    Write-Host "WPS is running ($(($running | Select-Object -ExpandProperty ProcessName -Unique) -join ', '))." -ForegroundColor Yellow
    $ans = Read-Host "Close all WPS windows now? SAVE YOUR WORK FIRST. Unsaved changes will be lost. (Y/N)"
    if ($ans -notmatch '^[Yy]') {
        Write-Host "Stopped. Close WPS yourself, then run this again."
        exit 1
    }
    $running | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
}

& (Join-Path $PSScriptRoot 'install-windows.ps1')
