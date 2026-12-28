# SPDX-License-Identifier: LicenseRef-GPL-3.0NA-1.3
<#
.SYNOPSIS
    Repair WPS Office hijacking of Office file associations, preview handlers, sidebar, and startup items.
.DESCRIPTION
    - Registry keys deleted are exported to backup_<timestamp> first (restore by double-clicking the .reg files).
    - Without -Elevate it only touches per-user (HKCU) settings and per-user startup controls; HKLM leftovers are reported.
    - Add -Elevate to relaunch itself via UAC (Windows admin prompt) to clean HKLM preview hooks / Run values / tasks.
    - Add -DryRun to see what would change without writing anything.
    - Office default apps on Windows 10/11 are protected by UserChoice hashes; this script repairs them through
      the official Settings "Default apps" UI via UI Automation, ONLY for extensions that are currently broken.
    - Domestic WPS-only formats (.wps, .wpt, .et, .dps) are intentionally left alone.
#>
[CmdletBinding()]
param(
    [switch]$DryRun,
    [switch]$Elevate,
    [switch]$SkipOfficeAssoc,
    [switch]$RestartExplorer,
    [switch]$AllExtensions
)

$ErrorActionPreference = 'Stop'
$modulePath = Join-Path $PSScriptRoot 'src\WpsUnhijack.Core.psm1'
Import-Module $modulePath -Force

if ($Elevate -and -not (Test-IsAdmin)) {
    if ($DryRun) {
        Write-Host "[DryRun] Would relaunch elevated via UAC to perform HKLM cleanup."
    } else {
        Write-Host "Relaunching as Administrator via UAC prompt (please approve the Windows security dialog)..." -ForegroundColor Cyan
        # -NoExit keeps the elevated console open so users can read the AFTER summary before closing it
        $argList = @('-NoExit', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
        foreach ($k in $PSBoundParameters.Keys) {
            if ($k -eq 'Elevate') { continue }
            $v = $PSBoundParameters[$k]
            if ($v -is [switch]) {
                if ($v.IsPresent) { $argList += "-$k" }
            } else {
                $argList += "-$k"; $argList += "$v"
            }
        }
        $p = Start-Process -FilePath 'powershell.exe' -ArgumentList $argList -Verb RunAs -Wait -PassThru
        Write-Host ("Elevated run exited with code {0}." -f $p.ExitCode)
        exit $p.ExitCode
    }
}

$isAdmin = Test-IsAdmin
Write-Host "WPS Unhijack - Repair" -ForegroundColor Green
Write-Host ("DryRun    : {0}" -f $DryRun)
Write-Host ("Elevated  : {0}" -f $isAdmin)
if (-not $isAdmin) {
    Write-Host "Running without administrator rights. HKCU items can be fixed; HKLM leftovers will be skipped or disabled per-user." -ForegroundColor Yellow
    Write-Host "To clean everything (HKLM preview hooks, Run keys, scheduled tasks), re-run with -Elevate or from an admin PowerShell window."
}

$backupRoot = Join-Path $PSScriptRoot ('backup_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))

function Show-Summary([string]$Tag, $r) {
    $badOffice = @($r.Office | Where-Object { $_.Status -eq 'HIJACKED_BY_WPS' -or $_.Status -eq 'OPEN_WITH_FALLBACK' }).Count
    $badImg = @($r.Images | Where-Object { $_.Status -eq 'HIJACKED_BY_WPS' }).Count
    $activeTasks = @($r.Tasks | Where-Object { $_.State -eq 'Ready' -or $_.State -eq 'Running' }).Count
    Write-Host ("[{0}] Broken/OpenWith Office exts: {1} | WPS image ProgIDs: {2} | Preview hooks: {3} | Sidebar entries: {4} | Run entries: {5} | Active tasks: {6}" -f `
        $Tag, $badOffice, $badImg, $r.PreviewHooks.Count, $r.Sidebar.Count, $r.RunEntries.Count, $activeTasks)
}

$before = Get-WpsHijackReport -AllExtensions:$AllExtensions
Show-Summary 'BEFORE' $before

if ($DryRun) {
    Write-Host ''
    Write-Host "[DryRun] No changes will be made. Planned actions:" -ForegroundColor Cyan
    Write-Host "  1. Remove $($before.PreviewHooks.Count) WPS preview handler hooks (HKLM requires admin) and back them up to .reg files"
    Write-Host "  2. Remove $($before.Sidebar.Count) WPS Explorer sidebar NameSpace entries and block their CLSIDs in HKCU Shell Extensions\Blocked"
    Write-Host "  3. Disable WPS scheduled tasks, remove WPS Run startup entries, and disable them in StartupApproved"
    if (-not $SkipOfficeAssoc) {
        Write-Host "  4. For Word / Excel / PowerPoint, open Settings > Apps > Default apps via UI Automation ONLY if broken associations exist"
    } else {
        Write-Host "  4. Office association repair skipped (-SkipOfficeAssoc)"
    }
    exit 0
}

New-Item -ItemType Directory -Path $backupRoot -Force | Out-Null
Write-Host ''
Write-Host "Registry backups (if anything is deleted) will be stored in: $backupRoot" -ForegroundColor Cyan

Write-Host ''
Write-Host "Step 1/4: Removing WPS preview hooks..." -ForegroundColor Cyan
$pv = Remove-WpsPreviewHooks -BackupDir $backupRoot -AllExtensions:$AllExtensions
Write-Host ("  Removed {0} preview hook(s)." -f $pv.Removed)

Write-Host "Step 2/4: Removing WPS Explorer sidebar entries and blocking CLSIDs..." -ForegroundColor Cyan
$sb = Remove-WpsSidebar -BackupDir $backupRoot -RestartExplorer:$RestartExplorer
Write-Host ("  Removed {0} sidebar entry(ies); Blocked list updated (total blocked target CLSIDs this run: {1}); Explorer restarted: {2}" -f $sb.Removed, $sb.BlockedClsid, $sb.Restarted)

Write-Host "Step 3/4: Disabling WPS scheduled tasks and startup Run entries..." -ForegroundColor Cyan
$st = Disable-WpsStartup -BackupDir $backupRoot
Write-Host ("  Tasks disabled: {0} | HKLM Run removed: {1} | HKCU Run removed: {2} | StartupApproved disabled flags set: {3}" -f `
    $st.TasksDisabled, $st.HklmRunRemoved, $st.HkcuRunRemoved, $st.StartupApprovedSet)

Write-Host "Step 4/4: Checking Office associations (Word / Excel / PowerPoint)..." -ForegroundColor Cyan
$osBuild = [int][Environment]::OSVersion.Version.Build
if (-not $SkipOfficeAssoc -and $osBuild -lt 10240) {
    # Windows 8 / 8.1 (and earlier): Settings is a different app (no ApplicationFrameHost, no ms-settings:defaultapps page).
    # Do NOT run Win10/11 UI Automation blind; guide the user through built-in Default Programs instead.
    $badOffice = @($before.Office | Where-Object { $_.Status -eq 'HIJACKED_BY_WPS' -or $_.Status -eq 'OPEN_WITH_FALLBACK' })
    Write-Host ("  Windows 8/8.1 detected (OS build {0}, PowerShell {1}). Automatic Settings UIA repair is only enabled on Windows 10/11." -f $osBuild, $PSVersionTable.PSVersion) -ForegroundColor Yellow
    if ($badOffice.Count -eq 0) {
        Write-Host "  Office associations currently point to Office (or non-WPS apps by choice). No action needed." -ForegroundColor DarkGreen
    } else {
        Write-Host ("  {0} Office extension(s) are hijacked by WPS or stuck on Open With:" -f $badOffice.Count)
        $badOffice | ForEach-Object { Write-Host ("    {0}: {1} -> {2}" -f $_.Extension, $_.Status, $_.Exe) }
        Write-Host "  Manual 2-minute fix on Windows 8/8.1:"
        Write-Host "    1. Open Control Panel 'Default Programs' with this command:  control /name Microsoft.DefaultPrograms"
        Write-Host "    2. Click 'Set Default Programs' -> select Word / Excel / PowerPoint -> click 'Set this program as default'."
        Write-Host "    3. Or right-click a hijacked file -> Open with -> Choose default program -> pick Word/Excel/PowerPoint (uncheck WPS)."
    }
} elseif (-not $SkipOfficeAssoc) {
    Import-Module (Join-Path $PSScriptRoot 'src\WpsUnhijack.OfficeUIA.psm1') -Force
    foreach ($app in @('Word', 'Excel', 'PowerPoint')) {
        Write-Host ("  Checking $app (only broken associations will be touched; do not move the mouse if Settings opens)...")
        try {
            $res = @(Set-OfficeDefaultApps -App $app -OnlyBroken)
            if ($res.Count -eq 0) {
                Write-Host "    All $app associations already point to Office. Skipped." -ForegroundColor DarkGreen
            } else {
                $res | ForEach-Object { Write-Host ("    {0}: {1}" -f $_.Extension, $_.Status) }
            }
        } catch {
            Write-Warning ("  UI Automation repair for {0} failed: {1}" -f $app, $_.Exception.Message)
        }
    }
} else {
    Write-Host "  Skipped (-SkipOfficeAssoc)."
}

$after = Get-WpsHijackReport -AllExtensions:$AllExtensions
Write-Host ''
Show-Summary 'AFTER' $after

$remainHklmPv = @($after.PreviewHooks | Where-Object { $_.Hive -eq 'HKLM' }).Count
if ($remainHklmPv -gt 0 -and -not $isAdmin) {
    Write-Host ("Tip: {0} HKLM preview hook(s) still remain. Re-run this script with -Elevate (UAC prompt) to remove them." -f $remainHklmPv) -ForegroundColor Yellow
}
$leftTasks = @($after.Tasks | Where-Object { $_.State -eq 'Ready' -or $_.State -eq 'Running' }).Count
if ($leftTasks -gt 0 -and -not $isAdmin) {
    Write-Host ("Tip: {0} WPS scheduled task(s) are still enabled and could not be disabled without admin. Re-run with -Elevate." -f $leftTasks) -ForegroundColor Yellow
}

if (-not $RestartExplorer) {
    Write-Host ''
    Write-Host "Tip: Re-open Explorer windows (or press Alt+P to toggle the preview pane off/on) to refresh cached preview handlers. Use -RestartExplorer next time to restart Explorer automatically." -ForegroundColor DarkYellow
}
if ((Get-ChildItem -Path $backupRoot -Filter '*.reg' -ErrorAction SilentlyContinue).Count -eq 0) {
    Remove-Item -Path $backupRoot -Force -ErrorAction SilentlyContinue
}
