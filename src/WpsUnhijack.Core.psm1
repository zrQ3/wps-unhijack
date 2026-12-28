# SPDX-License-Identifier: LicenseRef-GPL-3.0NA-1.3
# WpsUnhijack.Core.psm1
# Core detection and cleanup functions for WPS Office shell / association hijacking on Windows 10/11.
# Code and messages are ASCII-only so Windows PowerShell 5.1 parses this file without BOM issues.

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class WpsUnhijackAssoc {
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    public static extern int AssocQueryString(uint flags, uint str, string assoc, IntPtr element, StringBuilder outStr, ref uint size);
}
"@ -ErrorAction SilentlyContinue

$script:PreviewHandlerGuid = '{8895b1c6-b41f-4c1c-a5f0-9b4240c75262}'
$script:WpsDllPattern = '(?i)pdfwspv\.dll|kingsoft|wps office[\\/]'
$script:WpsRunValueNames = @('preinsassoguard', 'WPSPhotoPreInstallSetApp')
$script:WpsCloudSidebarClsid = '{EEEEFCF7-867B-4FA2-9ABD-884CF531B602}'

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $p = New-Object Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-WpsAssocExe {
    param([string]$Extension)
    $sb = New-Object System.Text.StringBuilder 1024
    $n = [uint32]1024
    [void][WpsUnhijackAssoc]::AssocQueryString(0, 1, $Extension, [IntPtr]::Zero, $sb, [ref]$n)
    return $sb.ToString()
}

function ConvertTo-RegExePath {
    param([string]$PsPath)
    $p = $PsPath -replace '^Registry::', ''
    $p = $p -replace '^HKEY_CURRENT_USER\\', 'HKCU\'
    $p = $p -replace '^HKEY_LOCAL_MACHINE\\', 'HKLM\'
    $p = $p -replace '^HKEY_CLASSES_ROOT\\', 'HKCR\'
    $p = $p -replace '^HKCU:\\', 'HKCU\'
    $p = $p -replace '^HKLM:\\', 'HKLM\'
    return $p
}

function Backup-RegKeys {
    param(
        [Parameter(Mandatory = $true)][string[]]$KeyPaths,
        [Parameter(Mandatory = $true)][string]$BackupDir
    )
    if (-not (Test-Path $BackupDir)) { New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null }
    $i = 0
    $saved = @()
    foreach ($k in $KeyPaths) {
        if ([string]::IsNullOrWhiteSpace($k)) { continue }
        $regPath = ConvertTo-RegExePath $k
        # Verify key exists via .NET
        try {
            $hiveName = $regPath.Split('\')[0]
            $sub = $regPath.Substring($hiveName.Length + 1)
            $hive = switch ($hiveName) {
                'HKCU' { [Microsoft.Win32.Registry]::CurrentUser }
                'HKLM' { [Microsoft.Win32.Registry]::LocalMachine }
                default { $null }
            }
            if ($hiveName -eq 'HKCR') { continue }
            if ($null -eq $hive) { continue }
            $probe = $hive.OpenSubKey($sub, $false)
            if ($null -eq $probe) { continue }
            $probe.Close()
        } catch { continue }

        $i++
        $safeName = ($regPath -replace '[\\/:*?"<>|]', '_')
        if ($safeName.Length -gt 120) { $safeName = $safeName.Substring(0, 120) }
        $outFile = Join-Path $BackupDir ("{0:D3}_{1}.reg" -f $i, $safeName)
        $proc = Start-Process -FilePath 'reg.exe' -ArgumentList @('export', $regPath, $outFile, '/y') -NoNewWindow -Wait -PassThru -RedirectStandardOutput (Join-Path $BackupDir 'last_reg_stdout.log') -RedirectStandardError (Join-Path $BackupDir 'last_reg_stderr.log')
        if ($proc.ExitCode -eq 0 -and (Test-Path $outFile)) { $saved += $outFile }
    }
    Remove-Item (Join-Path $BackupDir 'last_reg_stdout.log'), (Join-Path $BackupDir 'last_reg_stderr.log') -Force -ErrorAction SilentlyContinue
    return $saved
}

function Get-WpsDefaultExtMap {
    $wordExts = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.dotm', '.rtf', '.odt')
    $excelExts = @('.xls', '.xlsx', '.xlsm', '.xlsb', '.xlt', '.xltx', '.xltm', '.csv', '.ods')
    $pptExts = @('.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.pot', '.potx', '.potm', '.odp')
    $map = [ordered]@{}
    foreach ($e in $wordExts) { $map[$e] = 'WINWORD.EXE' }
    foreach ($e in $excelExts) { $map[$e] = 'EXCEL.EXE' }
    foreach ($e in $pptExts) { $map[$e] = 'POWERPNT.EXE' }
    return $map
}

function Get-PreviewExtensions {
    param([switch]$AllExtensions)
    if (-not $AllExtensions) {
        return @('.doc', '.docx', '.docm', '.dot', '.dotx', '.rtf', '.odt',
            '.xls', '.xlsx', '.xlsm', '.xlsb', '.xlt', '.xltx', '.csv', '.ods',
            '.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.pot', '.potx', '.odp',
            '.pdf', '.txt', '.xml', '.html', '.htm', '.md', '.log',
            '.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.tif', '.tiff', '.svg', '.ico',
            '.heic', '.avif', '.raw', '.nef', '.cr2', '.cr3', '.arw', '.dng', '.orf', '.rw2',
            '.mp4', '.mkv', '.avi', '.mov', '.wmv', '.mp3', '.wav', '.flac')
    }
    $exts = New-Object System.Collections.Generic.List[string]
    $base = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey('SOFTWARE\Classes', $false)
    if ($base) {
        foreach ($name in $base.GetSubKeyNames()) {
            if ($name.StartsWith('.')) { $exts.Add($name.ToLowerInvariant()) }
        }
        $base.Close()
    }
    return ($exts | Sort-Object -Unique)
}

function Find-WpsPreviewHooks {
    param([switch]$AllExtensions)
    $hits = @()
    # 1. Registered PreviewHandlers lists (HKLM 64-bit and 32-bit)
    foreach ($phPath in @('SOFTWARE\Microsoft\Windows\CurrentVersion\PreviewHandlers', 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\PreviewHandlers')) {
        $key = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($phPath, $false)
        if (-not $key) { continue }
        foreach ($vn in $key.GetValueNames()) {
            if ([string]::IsNullOrEmpty($vn)) { continue }
            $clsid = [string]$key.GetValue($vn)
            if (-not $clsid.StartsWith('{')) { continue }
            $dll = Get-ClsidServerPath $clsid
            if ($dll -and ($dll -match $script:WpsDllPattern)) {
                $hits += [pscustomobject]@{
                    Source = 'PreviewHandlers'
                    Hive   = 'HKLM'
                    RegSub = $phPath
                    Path   = "HKLM:\$phPath"
                    Clsid  = $clsid
                    Dll    = $dll
                }
            }
        }
        $key.Close()
    }

    # 2. Per-extension and SystemFileAssociations ShellEx preview handler bindings
    $subkeyList = New-Object System.Collections.Generic.List[object]
    foreach ($ext in (Get-PreviewExtensions -AllExtensions:$AllExtensions)) {
        $subkeyList.Add(@{ Hive = 'HKCU'; Sub = "Software\Classes\$ext\ShellEx\$script:PreviewHandlerGuid" })
        $subkeyList.Add(@{ Hive = 'HKLM'; Sub = "SOFTWARE\Classes\$ext\ShellEx\$script:PreviewHandlerGuid" })
    }
    $sfaBase = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey('SOFTWARE\Classes\SystemFileAssociations', $false)
    if ($sfaBase) {
        foreach ($n in $sfaBase.GetSubKeyNames()) {
            $subkeyList.Add(@{ Hive = 'HKLM'; Sub = "SOFTWARE\Classes\SystemFileAssociations\$n\ShellEx\$script:PreviewHandlerGuid" })
        }
        $sfaBase.Close()
    }

    foreach ($item in $subkeyList) {
        $root = if ($item.Hive -eq 'HKCU') { [Microsoft.Win32.Registry]::CurrentUser } else { [Microsoft.Win32.Registry]::LocalMachine }
        $k = $root.OpenSubKey($item.Sub, $false)
        if (-not $k) { continue }
        $clsid = [string]$k.GetValue('')
        $k.Close()
        if ([string]::IsNullOrEmpty($clsid) -or -not $clsid.StartsWith('{')) { continue }
        $dll = Get-ClsidServerPath $clsid
        if ($dll -and $dll -match $script:WpsDllPattern) {
            $hPrefix = if ($item.Hive -eq 'HKCU') { 'HKCU' } else { 'HKLM' }
            $hits += [pscustomobject]@{
                Source = 'ShellEx'
                Hive   = $item.Hive
                RegSub = $item.Sub
                Path   = "${hPrefix}:\" + $item.Sub
                Clsid  = $clsid
                Dll    = $dll
            }
        }
    }
    return $hits
}

function Get-ClsidServerPath {
    param([string]$Clsid)
    $k = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey("CLSID\$Clsid\InprocServer32", $false)
    if (-not $k) { $k = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey("CLSID\$Clsid\LocalServer32", $false) }
    if ($k) {
        $v = [string]$k.GetValue('')
        $k.Close()
        if ($v) { return [Environment]::ExpandEnvironmentVariables($v) }
    }
    return ''
}

function Get-WpsSidebarEntries {
    $found = @()
    $roots = @(
        @{ Hive = 'HKCU'; Root = [Microsoft.Win32.Registry]::CurrentUser; Sub = 'Software\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace' },
        @{ Hive = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine; Sub = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace' },
        @{ Hive = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine; Sub = 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace' }
    )
    foreach ($r in $roots) {
        $ns = $r.Root.OpenSubKey($r.Sub, $false)
        if (-not $ns) { continue }
        foreach ($sub in $ns.GetSubKeyNames()) {
            $sk = $ns.OpenSubKey($sub, $false)
            $val = if ($sk) { [string]$sk.GetValue('') } else { '' }
            if ($sk) { $sk.Close() }
            $clsid = $sub.Trim('{}')
            $fullClsid = if ($sub.StartsWith('{')) { $sub } else { "{$clsid}" }
            $clsName = ''
            $ck = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey("CLSID\$fullClsid", $false)
            if ($ck) { $clsName = [string]$ck.GetValue(''); $ck.Close() }
            $dll = Get-ClsidServerPath $fullClsid
            $blob = "$val $clsName $dll"
            if ($blob -match '(?i)wps|kingsoft') {
                $hiveShort = if ($r.Hive -eq 'HKCU') { 'HKCU' } else { 'HKLM' }
                $found += [pscustomobject]@{
                    Hive   = $r.Hive
                    RegSub = $r.Sub + "\$sub"
                    Path   = "${hiveShort}:\" + $r.Sub + "\$sub"
                    Clsid  = $fullClsid
                    Label  = if ($val) { $val } else { $clsName }
                    Dll    = $dll
                }
            }
        }
        $ns.Close()
    }
    return $found
}

function Get-WpsRunEntries {
    $paths = @(
        @{ Hive = 'HKCU'; Root = [Microsoft.Win32.Registry]::CurrentUser; Sub = 'Software\Microsoft\Windows\CurrentVersion\Run' },
        @{ Hive = 'HKCU'; Root = [Microsoft.Win32.Registry]::CurrentUser; Sub = 'Software\Microsoft\Windows\CurrentVersion\RunOnce' },
        @{ Hive = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine; Sub = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Run' },
        @{ Hive = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine; Sub = 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run' },
        @{ Hive = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine; Sub = 'SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce' },
        @{ Hive = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine; Sub = 'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\RunOnce' }
    )
    $out = @()
    foreach ($p in $paths) {
        $k = $p.Root.OpenSubKey($p.Sub, $false)
        if (-not $k) { continue }
        foreach ($vn in $k.GetValueNames()) {
            $vv = [string]$k.GetValue($vn)
            if ($script:WpsRunValueNames -contains $vn -or $vn -match '(?i)wps|kingsoft' -or $vv -match '(?i)wps|kingsoft') {
                $hiveShort = if ($p.Hive -eq 'HKCU') { 'HKCU' } else { 'HKLM' }
                $out += [pscustomobject]@{
                    Hive  = $p.Hive
                    Name  = $vn
                    Value = $vv
                    Path  = "${hiveShort}:\$($p.Sub)"
                }
            }
        }
        $k.Close()
    }
    return $out
}

function Get-WpsComTaskList {
    param($Folder, [int]$Depth)
    $items = @()
    if ($Depth -gt 4) { return $items }
    try {
        foreach ($t in @($Folder.GetTasks(1))) {
            $cmd = ''
            try {
                for ($i = 1; $i -le $t.Definition.Actions.Count; $i++) {
                    $a = $t.Definition.Actions.Item($i)
                    $cmd += ' ' + "$($a.Path) $($a.Arguments)"
                }
            } catch {}
            if ($cmd -match '(?i)wps|kingsoft') {
                $tp = $t.Path
                $name = $t.Name
                $tpath = $tp.Substring(0, $tp.Length - $name.Length)
                $st = 'Disabled'
                if ([int]$t.State -ne 1) { $st = 'Ready' }
                $items += [pscustomobject]@{ TaskPath = $tpath; TaskName = $name; State = $st; Command = $cmd.Trim() }
            }
        }
        foreach ($sub in @($Folder.GetFolders(0))) {
            $items += @(Get-WpsComTaskList -Folder $sub -Depth ($Depth + 1))
        }
    } catch {}
    return $items
}

function Get-WpsScheduledTasks {
    $res = @()
    if (Get-Command Get-ScheduledTask -ErrorAction SilentlyContinue) {
        try {
            $tasks = Get-ScheduledTask -ErrorAction SilentlyContinue
            foreach ($t in $tasks) {
                foreach ($a in $t.Actions) {
                    $cmd = "$($a.Execute) $($a.Arguments)"
                    if ($cmd -match '(?i)wps|kingsoft') {
                        $res += [pscustomobject]@{
                            TaskPath = $t.TaskPath
                            TaskName = $t.TaskName
                            State    = "$($t.State)"
                            Command  = $cmd.Trim()
                        }
                        break
                    }
                }
            }
            return $res
        } catch {}
    }
    # Fallback via Task Scheduler COM (PowerShell 3.0+ / Windows 8+)
    try {
        $svc = New-Object -ComObject Schedule.Service
        $svc.Connect()
        $res = @(Get-WpsComTaskList -Folder ($svc.GetFolder('')) -Depth 0)
    } catch {}
    return $res
}

function Get-WpsServices {
    $res = @()
    try {
        $allSvcs = if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) { Get-CimInstance Win32_Service -ErrorAction SilentlyContinue } else { Get-WmiObject Win32_Service -ErrorAction SilentlyContinue }
        $svcs = $allSvcs | Where-Object { $_.PathName -match '(?i)wps|kingsoft' }
        foreach ($s in $svcs) {
            $res += [pscustomobject]@{
                Name      = $s.Name
                State     = $s.State
                StartMode = $s.StartMode
                PathName  = $s.PathName
            }
        }
    } catch {}
    return $res
}

function Get-WpsHijackReport {
    param([switch]$AllExtensions)
    $extMap = Get-WpsDefaultExtMap
    $office = @()
    foreach ($k in $extMap.Keys) {
        $exe = Get-WpsAssocExe $k
        $isWps = $exe -match '(?i)wps\.exe|kingsoft|WPS Office[\\/]|pdfwspv'
        $isOpenWith = $exe -match '(?i)OpenWith\.exe'
        $ok = $exe -match "(?i)$([regex]::Escape($extMap[$k]))"
        $status = if ($ok) { 'OK' } elseif ($isWps) { 'HIJACKED_BY_WPS' } elseif ($isOpenWith) { 'OPEN_WITH_FALLBACK' } else { 'OTHER_APP' }
        $office += [pscustomobject]@{ Extension = $k; Expected = $extMap[$k]; Status = $status; Exe = $exe }
    }

    $images = @()
    foreach ($e in @('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.nef')) {
        $fe = "Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$e"
        $prog = ''
        foreach ($sub in @('UserChoiceLatest\ProgId', 'UserChoice')) {
            $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$fe\$sub", $false)
            if ($k) {
                $prog = [string]$k.GetValue('ProgId')
                $k.Close()
                if ($prog) { break }
            }
        }
        $isWps = $prog -match '(?i)wps|kingsoft'
        $images += [pscustomobject]@{ Extension = $e; ProgId = $prog; Status = $(if ($isWps) { 'HIJACKED_BY_WPS' } elseif ($prog) { 'OK' } else { 'SYSTEM_DEFAULT' }) }
    }

    $hkcuNative = [Microsoft.Win32.Registry]::CurrentUser
    $assocSwitch = $null
    $ak = $hkcuNative.OpenSubKey('Software\Kingsoft\Office\6.0\plugins\photo\asso', $false)
    if ($ak) { $assocSwitch = $ak.GetValue('assoProtectSwitch'); $ak.Close() }

    return [pscustomobject]@{
        Timestamp      = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        IsAdmin        = (Test-IsAdmin)
        OsBuild        = ([int][Environment]::OSVersion.Version.Build)
        PowerShellVersion = ($PSVersionTable.PSVersion.ToString())
        Office         = $office
        Images         = $images
        PreviewHooks   = @(Find-WpsPreviewHooks -AllExtensions:$AllExtensions)
        Sidebar        = @(Get-WpsSidebarEntries)
        RunEntries     = @(Get-WpsRunEntries)
        Tasks          = @(Get-WpsScheduledTasks)
        Services       = @(Get-WpsServices)
        PhotoAssoGuard = $assocSwitch
    }
}

function Disable-WpsStartup {
    param([string]$BackupDir = (Join-Path $env:TEMP ('wps-unhijack-' + (Get-Date -Format 'yyyyMMddHHmmss'))))

    $summary = [ordered]@{ TasksDisabled = 0; HklmRunRemoved = 0; HkcuRunRemoved = 0; StartupApprovedSet = 0 }

    # 1. Scheduled tasks (requires admin to disable most WPS tasks)
    $tasks = @(Get-WpsScheduledTasks)
    foreach ($t in $tasks) {
        $fullName = ($t.TaskPath.TrimEnd('') + '' + $t.TaskName)
        if (Get-Command Disable-ScheduledTask -ErrorAction SilentlyContinue) {
            try {
                Disable-ScheduledTask -TaskName $t.TaskName -TaskPath $t.TaskPath -ErrorAction Stop | Out-Null
                $summary.TasksDisabled++
                continue
            } catch {}
        }
        # Fallback via schtasks.exe (locale-independent flags, works on PS 3.0 / Windows 8)
        try {
            $p = Start-Process -FilePath 'schtasks.exe' -ArgumentList @('/Change', '/TN', $fullName, '/Disable') -WindowStyle Hidden -Wait -PassThru -ErrorAction Stop
            if ($p.ExitCode -eq 0) { $summary.TasksDisabled++ }
        } catch {}
    }

    # 2. Run entries: per-user StartupApproved disable works without admin even for HKLM items
    $saRun = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run'
    $saRun32 = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run32'
    foreach ($p in @($saRun, $saRun32)) {
        if (-not (Test-Path $p)) { New-Item -Path $p -Force -ErrorAction SilentlyContinue | Out-Null }
    }
    $dis = [byte[]](3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
    $runEntries = @(Get-WpsRunEntries)
    $hklmPaths = @()
    foreach ($re in $runEntries) {
        Set-ItemProperty -Path $saRun -Name $re.Name -Value $dis -Type Binary -ErrorAction SilentlyContinue
        Set-ItemProperty -Path $saRun32 -Name $re.Name -Value $dis -Type Binary -ErrorAction SilentlyContinue
        $summary.StartupApprovedSet++
        if ($re.Hive -eq 'HKCU') {
            try {
                Remove-ItemProperty -Path $re.Path -Name $re.Name -Force -ErrorAction Stop
                $summary.HkcuRunRemoved++
            } catch {}
        } else {
            $hklmPaths += $re.Path
        }
    }

    # 3. Remove HKLM Run values if elevated
    if (Test-IsAdmin -and $hklmPaths.Count -gt 0) {
        Backup-RegKeys -KeyPaths ($hklmPaths | Sort-Object -Unique) -BackupDir $BackupDir | Out-Null
        foreach ($rp in ($hklmPaths | Sort-Object -Unique)) {
            foreach ($re in $runEntries) {
                if ($re.Path -eq $rp -and $re.Hive -eq 'HKLM') {
                    try {
                        Remove-ItemProperty -Path $rp -Name $re.Name -Force -ErrorAction Stop
                        $summary.HklmRunRemoved++
                    } catch {}
                }
            }
        }
    }

    # Also explicitly disable known guard value names even if scan matched nothing
    foreach ($name in $script:WpsRunValueNames) {
        Set-ItemProperty -Path $saRun -Name $name -Value $dis -Type Binary -ErrorAction SilentlyContinue
        Set-ItemProperty -Path $saRun32 -Name $name -Value $dis -Type Binary -ErrorAction SilentlyContinue
    }

    return [pscustomobject]$summary
}

function Remove-WpsSidebar {
    param(
        [string]$BackupDir = (Join-Path $env:TEMP ('wps-unhijack-sb-' + (Get-Date -Format 'yyyyMMddHHmmss'))),
        [switch]$RestartExplorer
    )
    $entries = @(Get-WpsSidebarEntries)
    $removed = 0
    $blocked = @{}
    $blkPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked'

    if ($entries.Count -gt 0) {
        $pathsToBackup = $entries | ForEach-Object { $_.Path }
        Backup-RegKeys -KeyPaths ($pathsToBackup | Sort-Object -Unique) -BackupDir $BackupDir | Out-Null
    }
    if (-not (Test-Path $blkPath)) { New-Item -Path $blkPath -Force | Out-Null }

    # Always block the well-known WPS Cloud namespace CLSID so WPS cannot re-pin it silently
    Set-ItemProperty -Path $blkPath -Name $script:WpsCloudSidebarClsid -Value 1 -Type DWord -ErrorAction SilentlyContinue
    $blocked[$script:WpsCloudSidebarClsid] = $true

    foreach ($e in $entries) {
        $root = if ($e.Hive -eq 'HKCU') { [Microsoft.Win32.Registry]::CurrentUser } else { [Microsoft.Win32.Registry]::LocalMachine }
        try {
            $root.DeleteSubKeyTree($e.RegSub, $false)
            $removed++
        } catch {}
        if ($e.Clsid -match '^\{[0-9A-Fa-f\-]+\}$') {
            Set-ItemProperty -Path $blkPath -Name $e.Clsid -Value 1 -Type DWord -ErrorAction SilentlyContinue
            $blocked[$e.Clsid] = $true
        }
    }

    $restarted = $false
    if ($RestartExplorer) {
        Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2
        if (-not (Get-Process explorer -ErrorAction SilentlyContinue)) { Start-Process explorer.exe }
        $restarted = $true
    }

    return [pscustomobject]@{ Removed = $removed; BlockedClsid = $blocked.Count; Restarted = $restarted }
}

function Remove-WpsPreviewHooks {
    param(
        [string]$BackupDir = (Join-Path $env:TEMP ('wps-unhijack-pv-' + (Get-Date -Format 'yyyyMMddHHmmss'))),
        [switch]$AllExtensions
    )
    $hooks = @(Find-WpsPreviewHooks -AllExtensions:$AllExtensions)
    if ($hooks.Count -eq 0) { return [pscustomobject]@{ Removed = 0; BackupDir = $BackupDir } }

    $toBackup = @($hooks | ForEach-Object { $_.Path })
    Backup-RegKeys -KeyPaths ($toBackup | Sort-Object -Unique) -BackupDir $BackupDir | Out-Null

    $removed = 0
    foreach ($h in $hooks) {
        try {
            $root = if ($h.Hive -eq 'HKCU') { [Microsoft.Win32.Registry]::CurrentUser } else { [Microsoft.Win32.Registry]::LocalMachine }
            if ($h.Source -eq 'PreviewHandlers') {
                # Remove value from PreviewHandlers key
                $k = $root.OpenSubKey($h.RegSub, $true)
                if ($k) {
                    foreach ($vn in $k.GetValueNames()) {
                        if ($k.GetValue($vn) -eq $h.Clsid) { $k.DeleteValue($vn, $false) }
                    }
                    $k.Close()
                    $removed++
                }
            } else {
                # Delete the ShellEx preview subkey itself
                $root.DeleteSubKeyTree($h.RegSub, $false)
                $removed++
            }
        } catch {}
    }
    return [pscustomobject]@{ Removed = $removed; BackupDir = $BackupDir }
}

Export-ModuleMember -Function Test-IsAdmin, Get-WpsAssocExe, Backup-RegKeys, Get-WpsHijackReport, Disable-WpsStartup, Remove-WpsSidebar, Remove-WpsPreviewHooks
