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
    try {
        $ppt.Visible = -1
        $ppt.COMAddIns.Update()
        $ai = $ppt.COMAddIns.Item("LiveWebPresenter.Connect")
        if (-not $ai.Connect) { $ai.Connect = $true }
        $api = $ai.Object
        if (-not $api) { throw "Add-in loaded but its automation object is missing (see scripts\show-diagnostics.ps1)." }
    } catch {
        # Never leave a PowerPoint we started running.
        try { if ($ppt.Presentations.Count -eq 0) { $ppt.Quit() } } catch { }
        throw
    }
    return $ppt, $api
}

Add-Type @"
using System; using System.Runtime.InteropServices;
public static class LwpWin { [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);
  public static string ClassOf(IntPtr h) { var sb = new System.Text.StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
  [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr ctx);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }
"@

# Per-monitor DPI aware, so window rectangles and captures use real device pixels at any scaling.
try { [void][LwpWin]::SetProcessDpiAwarenessContext([IntPtr](-4)) } catch { }

# Captures only PowerPoint's own window, rendered by the window itself (PrintWindow with
# PW_RENDERFULLCONTENT), then cropped to the given window. Nothing else on the screen - other apps,
# overlapping windows - can appear in the image.
function Save-WindowScreenshot([long]$hwnd, [string]$path) {
    $h = [IntPtr]$hwnd
    $r = New-Object LwpWin+RECT
    if ($hwnd -eq 0 -or -not [LwpWin]::GetWindowRect($h, [ref]$r)) { Write-Host "screenshot skipped: no window $hwnd"; return }
    $root = [LwpWin]::GetAncestor($h, 2)
    $rr = New-Object LwpWin+RECT
    [void][LwpWin]::GetWindowRect($root, [ref]$rr)
    $rw = $rr.R - $rr.L; $rh = $rr.B - $rr.T
    if ($rw -le 0 -or $rh -le 0) { Write-Host "screenshot skipped: empty window"; return }
    $full = New-Object System.Drawing.Bitmap $rw, $rh
    $g = [System.Drawing.Graphics]::FromImage($full)
    $hdc = $g.GetHdc()
    $ok = [LwpWin]::PrintWindow($root, $hdc, 2)
    $g.ReleaseHdc($hdc); $g.Dispose()
    if (-not $ok) { $full.Dispose(); Write-Host "screenshot skipped: PrintWindow failed"; return }
    $crop = New-Object System.Drawing.Rectangle ($r.L - $rr.L), ($r.T - $rr.T), ($r.R - $r.L), ($r.B - $r.T)
    $part = $full.Clone($crop, $full.PixelFormat)
    $part.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $part.Dispose(); $full.Dispose()
    Write-Host "screenshot saved: $path ($($crop.Width) x $($crop.Height))"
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
    foreach ($p in $script:TestPresentations) {
        try { $p.Saved = -1; $p.Close() } catch { Write-Host "close: $($_.Exception.Message)" }
    }
    $script:TestPresentations.Clear()
    try {
        $left = $ppt.Presentations.Count
        if ($left -eq 0) { $ppt.Quit(); Write-Host "PowerPoint quit requested" }
        else { Write-Host "PowerPoint left open: $left presentation(s) not created by the tests" }
    } catch { Write-Host "quit: $($_.Exception.Message)" }
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ppt)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# The slide show window that hosts the add-in's surfaces (SlideShowWindow.HWND reads as 0 through
# PowerShell's COM binder, so it is taken from the add-in's own state).
function Get-ShowHwnd($api) {
    $s = @(($api.GetState() | ConvertFrom-Json).Surfaces | Where-Object { $_.Mode -eq "slideshow" -and $_.Parent }) | Select-Object -First 1
    if ($s) { return [long]$s.Parent } else { return 0 }
}

function Wait-Until([scriptblock]$cond, [int]$seconds = 20) {
    $deadline = (Get-Date).AddSeconds($seconds)
    while ((Get-Date) -lt $deadline) { if (& $cond) { return $true }; Start-Sleep -Milliseconds 300 }
    return $false
}


# Real keystrokes (like a keyboard or presentation clicker), sent ONLY when the focused window
# belongs to PowerPoint, so nothing can be typed into another application.
function Test-PowerPointFocused {
    $pid2 = 0
    [void][LwpWin]::GetWindowThreadProcessId([LwpWin]::GetForegroundWindow(), [ref]$pid2)
    $p = Get-Process -Id $pid2 -ErrorAction SilentlyContinue
    return [bool]($p -and $p.ProcessName -eq "POWERPNT")
}

function Send-KeyToPowerPoint([string]$keys) {
    $pid2 = 0
    [void][LwpWin]::GetWindowThreadProcessId([LwpWin]::GetForegroundWindow(), [ref]$pid2)
    $p = Get-Process -Id $pid2 -ErrorAction SilentlyContinue
    if (-not $p -or $p.ProcessName -ne "POWERPNT") { throw "Not sending keys: the focused window is not PowerPoint ($($p.ProcessName))." }
    [System.Windows.Forms.SendKeys]::SendWait($keys)
}

# PowerPoint rejects COM calls while it is busy (RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER): retry.
function Invoke-Com([scriptblock]$call, [int]$attempts = 20) {
    for ($i = 1; ; $i++) {
        try { return & $call }
        catch {
            $hr = $_.Exception.HResult
            if ($i -ge $attempts -or ($hr -ne -2147418111 -and $hr -ne -2147417846)) { throw }
            Start-Sleep -Milliseconds 300
        }
    }
}
