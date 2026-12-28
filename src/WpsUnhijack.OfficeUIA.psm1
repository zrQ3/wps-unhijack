# SPDX-License-Identifier: LicenseRef-GPL-3.0NA-1.3
# WpsUnhijack.OfficeUIA.psm1
# Repairs Office file associations through the official Windows 11 Settings UI using UI Automation.
#
# Why UI Automation instead of registry writes?
# On Windows 11 22H2+/24H2, UserChoice is protected by a hash and ACLs (and sometimes third-party
# security software). Direct registry edits fail with AccessDenied or trigger "App default was reset".
# Driving Settings -> Apps -> Default apps -> <Office app> -> <extension> -> Open With dialog makes
# Windows itself compute a valid UserChoice / UserChoiceLatest hash. No admin rights are required
# because UserChoice lives in HKCU.
#
# Hard-earned implementation notes:
# - Never use infinite loops: every popup-close and retry loop below has a hard upper bound.
# - Never rely on PowerShell ScriptBlock delegates for EnumWindows; use compiled C# callbacks.
# - The Win11 Open With flyout is a top-level window of class "Open With" whose UIA root lives on a
#   grandchild HWND of class "InputSiteWindowClass" (beneath Microsoft.UI.Content.DesktopChildSiteBridge).
# - Locate popups via a DPI-aware WindowFromPoint grid over the Settings window + EnumChildWindows.

Add-Type -AssemblyName UIAutomationClient -ErrorAction Stop
Add-Type -AssemblyName UIAutomationTypes -ErrorAction Stop

if (-not ('WpsUnhijackUi.Native' -as [type])) {
    Add-Type @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace WpsUnhijackUi {
    public static class Native {
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)]
        public struct POINT { public int X, Y; }

        private delegate bool EnumProc(IntPtr h, IntPtr l);

        [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(POINT p);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr h, uint f);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int n);
        [DllImport("user32.dll")] public static extern bool SetCursorPos(int X, int Y);
        [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
        [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
        [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int X, int Y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)] public static extern int AssocQueryString(uint flags, uint str, string a, IntPtr e, StringBuilder o, ref uint n);

        static Native() { SetProcessDPIAware(); }

        public static string Cls(IntPtr h) {
            var sb = new StringBuilder(256);
            GetClassName(h, sb, 256);
            return sb.ToString();
        }

        public static IntPtr[] FindOpenWithInputSites(IntPtr settingsHwnd) {
            var res = new List<IntPtr>();
            var roots = new HashSet<IntPtr>();
            RECT r;
            if (!GetWindowRect(settingsHwnd, out r)) return res.ToArray();
            for (int x = r.Left + 60; x < r.Right - 40; x += 120) {
                for (int y = r.Top + 60; y < r.Bottom - 40; y += 120) {
                    var p = new POINT { X = x, Y = y };
                    IntPtr h = WindowFromPoint(p);
                    if (h == IntPtr.Zero) continue;
                    IntPtr root = GetAncestor(h, 2);
                    if (Cls(root) == "Open With") roots.Add(root);
                }
            }
            foreach (var root in roots) {
                EnumChildWindows(root, delegate(IntPtr ch, IntPtr l) {
                    if (Cls(ch) == "InputSiteWindowClass") res.Add(ch);
                    return true;
                }, IntPtr.Zero);
            }
            return res.ToArray();
        }
    }
}
"@ -ErrorAction Stop
}

$script:UiCondAll = [System.Windows.Automation.Condition]::TrueCondition

function Invoke-UiaClick {
    param([double]$X, [double]$Y)
    [void][WpsUnhijackUi.Native]::SetCursorPos([int]$X, [int]$Y)
    Start-Sleep -Milliseconds 120
    [WpsUnhijackUi.Native]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 40
    [WpsUnhijackUi.Native]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero)
}

function Send-UiEsc {
    [WpsUnhijackUi.Native]::keybd_event(0x1B, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 50
    [WpsUnhijackUi.Native]::keybd_event(0x1B, 0, 2, [UIntPtr]::Zero)
}

function Get-AssocExePath {
    param([string]$Ext)
    $sb = New-Object System.Text.StringBuilder 1024
    $n = [uint32]1024
    [void][WpsUnhijackUi.Native]::AssocQueryString(0, 1, $Ext, [IntPtr]::Zero, $sb, [ref]$n)
    return $sb.ToString()
}

function Find-SettingsOpenWith {
    param([IntPtr]$SettingsHwnd, [string]$ExpectedExt)
    $sites = [WpsUnhijackUi.Native]::FindOpenWithInputSites($SettingsHwnd)
    foreach ($h in $sites) {
        try {
            $el = [System.Windows.Automation.AutomationElement]::FromHandle($h)
            $kids = $el.FindAll([System.Windows.Automation.TreeScope]::Descendants, $script:UiCondAll)
            $hasBtn = $false
            $hdr = ''
            for ($i = 0; $i -lt $kids.Count; $i++) {
                $aid = $kids.Item($i).Current.AutomationId
                if ($aid -eq 'OpenWith_SingleButton') { $hasBtn = $true }
                if ($aid -eq 'HeaderTextBlock') { $hdr = $kids.Item($i).Current.Name }
            }
            if ($hasBtn) {
                if (-not $ExpectedExt -or ($hdr -match ([regex]::Escape($ExpectedExt) + '(?![a-zA-Z0-9])'))) {
                    return $el
                }
            }
        } catch {}
    }
    return $null
}

function Close-OpenWithBounded {
    param([IntPtr]$SettingsHwnd, [int]$MaxTries = 5)
    for ($k = 0; $k -lt $MaxTries; $k++) {
        if ($null -eq (Find-SettingsOpenWith -SettingsHwnd $SettingsHwnd)) { return }
        Send-UiEsc
        Start-Sleep -Milliseconds 400
    }
}

function Find-OpenWithAppItem {
    param($OwRoot, [string]$AppName)
    $all = $OwRoot.FindAll([System.Windows.Automation.TreeScope]::Descendants, $script:UiCondAll)
    for ($i = 0; $i -lt $all.Count; $i++) {
        $it = $all.Item($i)
        if ($it.Current.ControlType.ProgrammaticName -eq 'ControlType.ListItem' -and $it.Current.Name.StartsWith($AppName)) {
            if ($it.Current.Name -eq $AppName) { return $it }
            $sub = $it.FindAll([System.Windows.Automation.TreeScope]::Descendants, $script:UiCondAll)
            for ($j = 0; $j -lt $sub.Count; $j++) {
                if ($sub.Item($j).Current.ControlType.ProgrammaticName -eq 'ControlType.Text' -and $sub.Item($j).Current.Name -eq $AppName) {
                    return $it
                }
            }
        }
    }
    return $null
}

function Find-EntityRow {
    param([IntPtr]$SettingsHwnd, [string]$Ext, [int]$MaxScrollSteps = 12)
    $rootEl = [System.Windows.Automation.AutomationElement]::FromHandle($SettingsHwnd)
    $target = $null
    for ($s = 0; $s -le $MaxScrollSteps -and $null -eq $target; $s++) {
        $all = $rootEl.FindAll([System.Windows.Automation.TreeScope]::Descendants, $script:UiCondAll)
        $lastBtn = $null
        for ($i = 0; $i -lt $all.Count; $i++) {
            $el = $all.Item($i)
            if ($el.Current.AutomationId -eq 'EntityItemButton') {
                $lastBtn = $el
                if ($el.Current.Name.StartsWith("$Ext,")) { $target = $el }
            }
        }
        if ($null -ne $target) { break }
        if ($null -ne $lastBtn -and $s -lt $MaxScrollSteps) {
            try { $lastBtn.GetCurrentPattern([System.Windows.Automation.ScrollItemPattern]::Pattern).ScrollIntoView() } catch {}
            Start-Sleep -Milliseconds 500
            $rootEl = [System.Windows.Automation.AutomationElement]::FromHandle($SettingsHwnd)
        } else {
            break
        }
    }
    if ($null -eq $target) { return $null }
    try { $target.GetCurrentPattern([System.Windows.Automation.ScrollItemPattern]::Pattern).ScrollIntoView(); Start-Sleep -Milliseconds 500 } catch {}
    # Re-query after scrolling to avoid stale element references
    $rootEl = [System.Windows.Automation.AutomationElement]::FromHandle($SettingsHwnd)
    $all2 = $rootEl.FindAll([System.Windows.Automation.TreeScope]::Descendants, $script:UiCondAll)
    for ($i = 0; $i -lt $all2.Count; $i++) {
        if ($all2.Item($i).Current.AutomationId -eq 'EntityItemButton' -and $all2.Item($i).Current.Name.StartsWith("$Ext,")) {
            return $all2.Item($i)
        }
    }
    return $target
}

function Get-OfficeAppProfile {
    param([ValidateSet('Word', 'Excel', 'PowerPoint')][string]$App)
    switch ($App) {
        'Word'       { return @{ AppName = 'Word'; Exe = 'WINWORD.EXE'; RegApp = 'Word.Application.16'; DefaultExts = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.dotm', '.rtf', '.odt') } }
        'Excel'      { return @{ AppName = 'Excel'; Exe = 'EXCEL.EXE'; RegApp = 'Excel.Application.16'; DefaultExts = @('.xls', '.xlsx', '.xlsm', '.xlsb', '.xlt', '.xltx', '.xltm', '.csv', '.ods') } }
        'PowerPoint' { return @{ AppName = 'PowerPoint'; Exe = 'POWERPNT.EXE'; RegApp = 'PowerPoint.Application.16'; DefaultExts = @('.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.pot', '.potx', '.potm', '.odp') } }
    }
}

function Set-OfficeDefaultApps {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('Word', 'Excel', 'PowerPoint')][string]$App,
        [string[]]$Extensions,
        [switch]$OnlyBroken,
        [switch]$LeaveWindowOpen
    )
    $prof = Get-OfficeAppProfile -App $App
    $targetExts = if ($Extensions -and $Extensions.Count -gt 0) { $Extensions } else { $prof.DefaultExts }
    $targetExe = $prof.Exe

    if ($OnlyBroken) {
        $targetExts = @($targetExts | Where-Object { (Get-AssocExePath $_) -notlike "*$targetExe*" })
    }

    $results = @()
    if ($targetExts.Count -eq 0) { return $results }

    # Close stray Open With flyouts on currently visible Settings windows before navigating
    $existing = Get-Process ApplicationFrameHost -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 -and [WpsUnhijackUi.Native]::IsWindowVisible($_.MainWindowHandle) } | Select-Object -First 1
    if ($existing) { Close-OpenWithBounded -SettingsHwnd $existing.MainWindowHandle }

    Start-Process "ms-settings:defaultapps?registeredAppMachine=$($prof.RegApp)"
    Start-Sleep -Seconds 4
    $afh = Get-Process ApplicationFrameHost -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 -and [WpsUnhijackUi.Native]::IsWindowVisible($_.MainWindowHandle) } | Select-Object -First 1
    if (-not $afh) {
        Write-Warning "Settings window was not found after navigation."
        return $results
    }
    $hwnd = $afh.MainWindowHandle
    [void][WpsUnhijackUi.Native]::SetWindowPos($hwnd, (New-Object System.IntPtr -ArgumentList -1), 0, 0, 0, 0, 0x0053)

    try {
        foreach ($ext in $targetExts) {
            $curExe = Get-AssocExePath $ext
            if ($curExe -like "*$targetExe*") {
                $results += [pscustomobject]@{ Extension = $ext; App = $App; Status = 'AlreadyOK'; Exe = $curExe }
                continue
            }

            $ok = $false
            $lastNote = ''
            for ($attempt = 1; $attempt -le 3 -and -not $ok; $attempt++) {
                Close-OpenWithBounded -SettingsHwnd $hwnd
                [void][WpsUnhijackUi.Native]::ShowWindow($hwnd, 9)
                [void][WpsUnhijackUi.Native]::SetForegroundWindow($hwnd)
                Start-Sleep -Milliseconds 400

                $row = Find-EntityRow -SettingsHwnd $hwnd -Ext $ext
                if ($null -eq $row) { $lastNote = 'RowNotFound'; continue }
                $r = $row.Current.BoundingRectangle
                if ($r.IsEmpty -or $r.Width -le 0) { $lastNote = 'EmptyRect'; continue }
                Invoke-UiaClick ($r.X + 300) ($r.Y + $r.Height / 2)

                $ow = $null
                for ($w = 0; $w -lt 14; $w++) {
                    Start-Sleep -Milliseconds 350
                    $cand = Find-SettingsOpenWith -SettingsHwnd $hwnd -ExpectedExt $ext
                    if ($null -ne $cand) { $ow = $cand; break }
                }
                if ($null -eq $ow) { $lastNote = 'PopupNotFound'; continue }

                $appItem = Find-OpenWithAppItem -OwRoot $ow -AppName $prof.AppName
                if ($null -eq $appItem) { $lastNote = 'AppNotInPopup'; Close-OpenWithBounded -SettingsHwnd $hwnd; continue }
                try { $appItem.GetCurrentPattern([System.Windows.Automation.ScrollItemPattern]::Pattern).ScrollIntoView(); Start-Sleep -Milliseconds 300 } catch {}
                $appItem = Find-OpenWithAppItem -OwRoot $ow -AppName $prof.AppName

                $ar = $appItem.Current.BoundingRectangle
                if (-not $ar.IsEmpty -and $ar.Height -gt 0) {
                    Invoke-UiaClick ($ar.X + 150) ($ar.Y + $ar.Height / 2)
                } else {
                    try { $appItem.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select() } catch {}
                }
                Start-Sleep -Milliseconds 500

                $allF = $ow.FindAll([System.Windows.Automation.TreeScope]::Descendants, $script:UiCondAll)
                $btn = $null
                for ($i = 0; $i -lt $allF.Count; $i++) {
                    if ($allF.Item($i).Current.AutomationId -eq 'OpenWith_SingleButton') { $btn = $allF.Item($i); break }
                }
                if ($null -eq $btn) { $lastNote = 'ConfirmButtonMissing'; Close-OpenWithBounded -SettingsHwnd $hwnd; continue }
                $br = $btn.Current.BoundingRectangle
                if (-not $br.IsEmpty -and $br.Width -gt 0) {
                    Invoke-UiaClick ($br.X + $br.Width / 2) ($br.Y + $br.Height / 2)
                } else {
                    try { $btn.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch {}
                }

                for ($w = 0; $w -lt 8; $w++) {
                    Start-Sleep -Milliseconds 300
                    if ($null -eq (Find-SettingsOpenWith -SettingsHwnd $hwnd)) { break }
                }
                $newExe = Get-AssocExePath $ext
                if ($newExe -like "*$targetExe*") {
                    $ok = $true
                    $results += [pscustomobject]@{ Extension = $ext; App = $App; Status = 'Fixed'; Exe = $newExe }
                } else {
                    $lastNote = "StillOther($newExe)"
                }
            }
            if (-not $ok) {
                $results += [pscustomobject]@{ Extension = $ext; App = $App; Status = "Failed:$lastNote"; Exe = (Get-AssocExePath $ext) }
            }
        }
        Close-OpenWithBounded -SettingsHwnd $hwnd
    } finally {
        [void][WpsUnhijackUi.Native]::SetWindowPos($hwnd, (New-Object System.IntPtr -ArgumentList -2), 0, 0, 0, 0, 0x0053)
        if (-not $LeaveWindowOpen) {
            try {
                $p = Get-Process -Id $afh.Id -ErrorAction Stop
                if ($p.MainWindowHandle -eq $hwnd) { [void]$p.CloseMainWindow() }
            } catch {}
        }
    }
    return $results
}

Export-ModuleMember -Function Set-OfficeDefaultApps
