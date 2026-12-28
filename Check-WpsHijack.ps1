# SPDX-License-Identifier: LicenseRef-GPL-3.0NA-1.3
<#
.SYNOPSIS
    Read-only audit of WPS Office shell / file-association / startup hijacking on Windows 10/11.
.DESCRIPTION
    Never modifies the registry, scheduled tasks, services, or running processes.
    Requires NO administrator privileges. Exit code is 0 when clean, 1 when WPS interference is detected.
#>
[CmdletBinding()]
param(
    [switch]$AllExtensions,
    [switch]$Json
)

$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'src\WpsUnhijack.Core.psm1') -Force

$r = Get-WpsHijackReport -AllExtensions:$AllExtensions

$officeWps = @($r.Office | Where-Object { $_.Status -eq 'HIJACKED_BY_WPS' })
$officeFallback = @($r.Office | Where-Object { $_.Status -eq 'OPEN_WITH_FALLBACK' })
$officeOther = @($r.Office | Where-Object { $_.Status -eq 'OTHER_APP' })
$imgWps = @($r.Images | Where-Object { $_.Status -eq 'HIJACKED_BY_WPS' })
$activeTasks = @($r.Tasks | Where-Object { $_.State -eq 'Ready' -or $_.State -eq 'Running' })
$issueCount = $officeWps.Count + $officeFallback.Count + $imgWps.Count + $r.PreviewHooks.Count + $r.Sidebar.Count + $r.RunEntries.Count + $activeTasks.Count

if ($Json) {
    $r | ConvertTo-Json -Depth 6
    if ($issueCount -gt 0) { exit 1 } else { exit 0 }
}

function Write-Section([string]$Title) {
    Write-Host ''
    Write-Host ("=== {0} ===" -f $Title) -ForegroundColor Cyan
}

Write-Host "WPS Unhijack - Read-only Report" -ForegroundColor Green
Write-Host ("Timestamp : {0}" -f $r.Timestamp)
Write-Host ("Elevated  : {0}" -f $r.IsAdmin)
if ($r.PSObject.Properties.Name -contains 'OsBuild') {
    Write-Host ("OS Build  : {0} (PowerShell {1})" -f $r.OsBuild, $r.PowerShellVersion)
}

Write-Section "Office associations ($($r.Office.Count) checked)"
$r.Office | Format-Table Extension, Expected, Status, @{N='Exe';E={ if ($_.Exe.Length -gt 72) { $_.Exe.Substring(0,72) + '...' } else { $_.Exe } }} -AutoSize | Out-String | Write-Host
if ($officeOther.Count -gt 0) {
    Write-Host ("Note: {0} extension(s) open with a non-Office app by your own choice (Status=OTHER_APP); not counted as hijacking." -f $officeOther.Count) -ForegroundColor DarkYellow
}

Write-Section "Image / RAW file ProgIDs ($($r.Images.Count) checked)"
$r.Images | Format-Table Extension, Status, ProgId -AutoSize | Out-String | Write-Host

Write-Section "Preview handler hooks (WPS: $($r.PreviewHooks.Count))"
if ($r.PreviewHooks.Count -gt 0) {
    $r.PreviewHooks | Format-Table Source, Hive, Clsid, Dll -AutoSize | Out-String | Write-Host
} else {
    Write-Host "None. Preview pane handlers are clean of WPS (pdfwspv.dll etc.)."
}

Write-Section "Explorer sidebar NameSpace entries (WPS: $($r.Sidebar.Count))"
if ($r.Sidebar.Count -gt 0) {
    $r.Sidebar | Format-Table Hive, Clsid, Label -AutoSize | Out-String | Write-Host
} else {
    Write-Host "None."
}

Write-Section "Startup Run entries (WPS: $($r.RunEntries.Count))"
if ($r.RunEntries.Count -gt 0) {
    $r.RunEntries | Format-Table Hive, Name, Value -AutoSize | Out-String | Write-Host
} else {
    Write-Host "None."
}

Write-Section "Scheduled tasks (WPS-related: $($r.Tasks.Count), active: $($activeTasks.Count))"
if ($r.Tasks.Count -gt 0) {
    $r.Tasks | Format-Table State, TaskPath, TaskName -AutoSize | Out-String | Write-Host
} else {
    Write-Host "None found."
}

Write-Section "Services (WPS-related: $($r.Services.Count))"
if ($r.Services.Count -gt 0) {
    $r.Services | Format-Table Name, State, StartMode -AutoSize | Out-String | Write-Host
} else {
    Write-Host "None found."
}
Write-Host ("Kingsoft photo assoProtectSwitch registry value: {0}" -f $(if ($null -eq $r.PhotoAssoGuard) { '(not set)' } else { $r.PhotoAssoGuard }))

Write-Section "Summary"
if ($issueCount -gt 0) {
    Write-Host ("Issues detected: {0}" -f $issueCount) -ForegroundColor Yellow
    Write-Host "Run .\Repair-WpsHijack.ps1 (add -DryRun to preview, or -Elevate to fix HKLM items) to clean them up."
    exit 1
} else {
    Write-Host "Clean: no WPS association hijack, preview hooks, sidebar entries, or active startup entries found." -ForegroundColor Green
    exit 0
}
