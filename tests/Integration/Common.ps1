# Shared helpers for the integration tests.
Add-Type -AssemblyName System.Drawing, System.Windows.Forms

function Test-Elevated {
    $p = New-Object Security.Principal.WindowsPrincipal ([Security.Principal.WindowsIdentity]::GetCurrent())
    return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Connect-PowerPointWithAddIn {
    if (Test-Elevated) { throw "Run the integration tests unelevated: PowerPoint ignores per-user add-ins when elevated." }
    if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw "Close PowerPoint before running the tests (they must not touch your open presentations)." }
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = -1
    $ppt.COMAddIns.Update()
    $ai = $ppt.COMAddIns.Item("LiveWebPresenter.Connect")
    if (-not $ai.Connect) { $ai.Connect = $true }
    $api = $ai.Object
    if (-not $api) { throw "Add-in loaded but its automation object is missing (see scripts\show-diagnostics.ps1)." }
    return $ppt, $api
}

Add-Type @"
using System; using System.Runtime.InteropServices;
public static class LwpWin { [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r); }
"@

# Captures only the given PowerPoint window (never the rest of the desktop).
function Save-WindowScreenshot([long]$hwnd, [string]$path) {
    $r = New-Object LwpWin+RECT
    if (-not [LwpWin]::GetWindowRect([IntPtr]$hwnd, [ref]$r)) { return }
    $w = $r.R - $r.L; $h = $r.B - $r.T
    if ($w -le 0 -or $h -le 0) { return }
    $bmp = New-Object System.Drawing.Bitmap $w, $h
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($r.L, $r.T, 0, 0, (New-Object System.Drawing.Size $w, $h))
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose()
}

function Invoke-PageScript($api, [string]$objectId, [string]$script, [int]$timeoutSeconds = 15) {
    $token = $api.StartEvaluate($objectId, $script)
    $deadline = (Get-Date).AddSeconds($timeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $r = $api.GetResult($token)
        if ($r) { return $r }
        Start-Sleep -Milliseconds 250
    }
    return "TIMEOUT"
}

# Presentations created by a test run; only these are ever closed by the tests.
$script:TestPresentations = New-Object System.Collections.Generic.List[object]
function Register-TestPresentation($p) { $script:TestPresentations.Add($p); return $p }
function Close-TestPresentations($ppt) {
    foreach ($p in $script:TestPresentations) { try { $p.Saved = -1; $p.Close() } catch { } }
    try { if ($ppt.Presentations.Count -eq 0) { $ppt.Quit() } } catch { }
}
