# SPDX-License-Identifier: LicenseRef-GPL-3.0NA-1.3
# bootstrap.ps1 - PowerShell entry point for wps-unhijack.
# Clones (or updates) the repo with git into %LOCALAPPDATA%\wps-unhijack when run remotely,
# and executes the selected action in the current console window via a child PowerShell process
# so that 'exit' codes from scripts never close the user's interactive PowerShell window.
# Pure ASCII on purpose for Windows PowerShell 5.1 compatibility.
[CmdletBinding()]
param(
    [ValidateSet('Check', 'DryRun', 'Repair', 'RepairAdmin', 'Menu')]
    [string]$Action = 'Menu',
    [string]$RepoDir = ''
)

$ErrorActionPreference = 'Stop'
$repoUrl = 'https://github.com/zrQ3/wps-unhijack.git'

if ([string]::IsNullOrWhiteSpace($RepoDir)) {
    $RepoDir = Join-Path $env:LOCALAPPDATA 'wps-unhijack'
}

# 1. Find or fetch the code
$runDir = $null
$fromRemote = $true
if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    if ((Test-Path (Join-Path $PSScriptRoot 'Check-WpsHijack.ps1')) -and (Test-Path (Join-Path $PSScriptRoot 'src\WpsUnhijack.Core.psm1'))) {
        $runDir = $PSScriptRoot
        $fromRemote = $false
    }
}

$hasGit = [bool](Get-Command git -ErrorAction SilentlyContinue)
# Native git commands write progress to stderr; keep ErrorActionPreference from turning stderr lines into fatal errors
$ErrorActionPreference = 'Continue'

if ($fromRemote) {
    Write-Host "Fetching latest wps-unhijack from GitHub (via git)..." -ForegroundColor Cyan
    if ($hasGit) {
        if (Test-Path (Join-Path $RepoDir '.git')) {
            git -C $RepoDir remote set-url origin $repoUrl 2>$null
            git -C $RepoDir fetch origin main --quiet
            if ($LASTEXITCODE -ne 0) { throw 'git fetch failed (check your network connection to GitHub).' }
            git -C $RepoDir reset --hard origin/main --quiet
        } else {
            git clone --depth 1 $repoUrl $RepoDir
            if ($LASTEXITCODE -ne 0) { throw 'git clone failed (check your network connection to GitHub).' }
        }
    } else {
        Write-Host "git not found on PATH; falling back to GitHub zip archive download..." -ForegroundColor Yellow
        $tmpZip = Join-Path $env:TEMP ('wps-unhijack-' + [guid]::NewGuid().ToString('N') + '.zip')
        $tmpExpand = Join-Path $env:TEMP ('wps-unhijack-extract-' + [guid]::NewGuid().ToString('N'))
        try {
            Invoke-WebRequest -Uri 'https://github.com/zrQ3/wps-unhijack/archive/refs/heads/main.zip' -OutFile $tmpZip -UseBasicParsing
            Expand-Archive -Path $tmpZip -DestinationPath $tmpExpand -Force
            $inner = Join-Path $tmpExpand 'wps-unhijack-main'
            if (Test-Path $RepoDir) { Remove-Item $RepoDir -Recurse -Force }
            Move-Item $inner $RepoDir
        } finally {
            Remove-Item $tmpZip, $tmpExpand -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
    $runDir = $RepoDir
} else {
    # Already running inside a repo checkout: pull latest main if remote matches and git is available
    if ($hasGit -and (Test-Path (Join-Path $runDir '.git'))) {
        $originUrl = git -C $runDir remote get-url origin 2>$null
        if ("$originUrl" -match 'zrQ3/wps-unhijack(\.git)?$') {
            Write-Host "Updating local checkout (git pull)..." -ForegroundColor DarkCyan
            git -C $runDir pull --ff-only --quiet 2>$null
        }
    }
}

# 2. Choose action if Menu
if ($Action -eq 'Menu') {
    while ($true) {
        Write-Host ''
        Write-Host '=== WPS Unhijack ==='
        Write-Host '  1) Check (read-only report, no admin needed)'
        Write-Host '  2) DryRun repair (preview only, zero changes)'
        Write-Host '  3) Repair (current user + broken Office associations)'
        Write-Host '  4) Repair as Administrator (UAC prompt, cleans HKLM hooks and tasks)'
        Write-Host '  0) Quit'
        $sel = Read-Host 'Enter choice (1-4, 0)'
        switch ($sel) {
            '1' { $Action = 'Check'; break }
            '2' { $Action = 'DryRun'; break }
            '3' { $Action = 'Repair'; break }
            '4' { $Action = 'RepairAdmin'; break }
            '0' { return }
            default { Write-Host 'Please type 1, 2, 3, 4 or 0.' }
        }
        if ($sel -in @('1', '2', '3', '4')) { break }
    }
}

# 3. Execute in the CURRENT console window (child process keeps exit codes and 'exit' statements isolated)
$psExe = Join-Path $PSHOME 'powershell.exe'
if (-not (Test-Path $psExe)) { $psExe = 'powershell.exe' }

switch ($Action) {
    'Check' {
        & $psExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $runDir 'Check-WpsHijack.ps1')
        Write-Host ("(Check exit code: {0})" -f $LASTEXITCODE) -ForegroundColor DarkGray
    }
    'DryRun' {
        & $psExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $runDir 'Repair-WpsHijack.ps1') -DryRun
        Write-Host ("(DryRun exit code: {0})" -f $LASTEXITCODE) -ForegroundColor DarkGray
    }
    'Repair' {
        Write-Host "Tip: if Settings opens to fix Office associations, please do not move the mouse." -ForegroundColor Yellow
        & $psExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $runDir 'Repair-WpsHijack.ps1')
        Write-Host ("(Repair exit code: {0})" -f $LASTEXITCODE) -ForegroundColor DarkGray
    }
    'RepairAdmin' {
        & $psExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $runDir 'Repair-WpsHijack.ps1') -Elevate -RestartExplorer
        Write-Host ("(Elevated repair exit code: {0})" -f $LASTEXITCODE) -ForegroundColor DarkGray
    }
}
