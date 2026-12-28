# SPDX-License-Identifier: LicenseRef-GPL-3.0NA-1.3
# build-launcher.ps1 - compiles WpsUnhijack.exe using the built-in .NET Framework csc.exe (no Visual Studio needed)
[CmdletBinding()]
param(
    [string]$OutDir = ''
)
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path $PSScriptRoot 'dist' }

$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (-not (Test-Path $csc)) { throw 'Built-in .NET Framework csc.exe was not found on this machine.' }

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
$exe = Join-Path $OutDir 'WpsUnhijack.exe'
$csFile = Join-Path $PSScriptRoot 'src\WpsUnhijack.Launcher.cs'

$resources = @(
    @{ Path = (Join-Path $PSScriptRoot 'Check-WpsHijack.ps1'); Name = 'Check-WpsHijack.ps1' },
    @{ Path = (Join-Path $PSScriptRoot 'Repair-WpsHijack.ps1'); Name = 'Repair-WpsHijack.ps1' },
    @{ Path = (Join-Path $PSScriptRoot 'src\WpsUnhijack.Core.psm1'); Name = 'WpsUnhijack.Core.psm1' },
    @{ Path = (Join-Path $PSScriptRoot 'src\WpsUnhijack.OfficeUIA.psm1'); Name = 'WpsUnhijack.OfficeUIA.psm1' }
)

$cscArgs = @('/nologo', '/target:exe', '/optimize+', '/codepage:65001', ("/out:{0}" -f $exe))
foreach ($r in $resources) {
    if (-not (Test-Path $r.Path)) { throw ("Missing resource file: " + $r.Path) }
    $cscArgs += ("/resource:{0},{1}" -f $r.Path, $r.Name)
}
$cscArgs += $csFile

& $csc @cscArgs
if ($LASTEXITCODE -ne 0 -or -not (Test-Path $exe)) { throw "csc.exe failed with exit code $LASTEXITCODE" }

Write-Host ("Built: {0} ({1} bytes)" -f $exe, (Get-Item $exe).Length)
