# Pure-ASCII smoke test: loads both modules and verifies read-only report structure.
# Runs on any Windows machine with PowerShell 5.1+, with or without Office installed.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $root 'src\WpsUnhijack.Core.psm1') -Force
Import-Module (Join-Path $root 'src\WpsUnhijack.OfficeUIA.psm1') -Force

$r = Get-WpsHijackReport
if ($null -eq $r) { throw 'Get-WpsHijackReport returned null' }
if (@($r.Office).Count -lt 10) { throw 'Office extension list unexpectedly small' }
foreach ($field in @('Timestamp', 'IsAdmin', 'Office', 'Images', 'PreviewHooks', 'Sidebar', 'RunEntries', 'Tasks', 'Services', 'PhotoAssoGuard')) {
    if (-not ($r.PSObject.Properties.Name -contains $field)) { throw "Missing report field: $field" }
}
$assoc = Get-WpsAssocExe '.docx'
if (-not ($assoc -is [string])) { throw 'Get-WpsAssocExe did not return a string' }

if (-not (Get-Command Set-OfficeDefaultApps -ErrorAction SilentlyContinue)) {
    throw 'Set-OfficeDefaultApps was not exported'
}

Write-Host "SMOKE TEST PASSED"
