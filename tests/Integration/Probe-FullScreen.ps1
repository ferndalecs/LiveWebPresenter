<#
.SYNOPSIS
  Full-screen visual check: shows the local test site in a full-screen slide show and captures the
  audience monitor. The screen capture is taken ONLY when PowerPoint's slide show window covers that
  whole monitor (so nothing else can be in the picture); otherwise it is skipped.
#>
$ErrorActionPreference = "Stop"
$out = Join-Path $PSScriptRoot "results"
New-Item -ItemType Directory -Force $out | Out-Null
Start-Transcript -Path (Join-Path $out "probe-fullscreen.log") -Force | Out-Null
. (Join-Path $PSScriptRoot "Common.ps1")
try {
    $ppt, $api = Connect-PowerPointWithAddIn
    $pres = Register-TestPresentation $ppt.Presentations.Add(-1)
    $null = $pres.Slides.Add(1, 12)
    $id = $api.InsertLocalWebsite($pres, 1, (Resolve-Path (Join-Path $PSScriptRoot "..\..\TestWebsite")).Path, $false, "")
    $s = $pres.SlideShowSettings
    $s.ShowType = 1
    $s.ShowPresenterView = 0
    foreach ($mode in 0) {
        if (-not (Test-Path "HKCU:\Software\LiveWebPresenter")) { New-Item -Path "HKCU:\Software\LiveWebPresenter" | Out-Null }
        Set-ItemProperty "HKCU:\Software\LiveWebPresenter" -Name "DpiMode" -Value $mode -Type DWord
        $show = $s.Run()
        $null = Wait-Until { $st = ($api.GetState() | ConvertFrom-Json).Surfaces | Where-Object { $_.Id -eq $id }; $st -and $st.Loaded } 25
        Start-Sleep 4
        $st = ($api.GetState() | ConvertFrom-Json).Surfaces | Where-Object { $_.Id -eq $id }
        "MODE $mode surface: " + ($st | Select-Object X, Y, Width, Height, Zoom, Raster, WindowDpi | ConvertTo-Json -Compress)
        "MODE $mode windows: " + $st.Windows
        "MODE $mode page: " + (Invoke-PageScript $api $id "JSON.stringify({w: innerWidth, h: innerHeight, dpr: devicePixelRatio})")
        $parent = [IntPtr][long]$st.Parent
        $root = [LwpWin]::GetAncestor($parent, 2)
        $r = New-Object LwpWin+RECT
        [void][LwpWin]::GetWindowRect($root, [ref]$r)
        $mon = [System.Windows.Forms.Screen]::AllScreens | Where-Object { $_.Bounds.Left -eq $r.L -and $_.Bounds.Top -eq $r.T -and $_.Bounds.Width -eq ($r.R - $r.L) -and $_.Bounds.Height -eq ($r.B - $r.T) }
        if ($mon) {
            $b = $mon.Bounds
            $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size)
            $bmp.Save((Join-Path $out "probe-mode$mode-screen.png")); $g.Dispose()
            # Where does the page's grey (#F3F3F3) body end horizontally on row 500? (expected right edge: 1728 for 80% shape)
            $right = 0; for ($x = $b.Width - 1; $x -ge 0; $x--) { $c = $bmp.GetPixel($x, 500); if ($c.R -eq 0xF3 -and $c.G -eq 0xF3 -and $c.B -eq 0xF3) { $right = $x; break } }
            $bmp.Dispose()
            "MODE $mode screen: monitor $($mon.DeviceName) $($b.Width)x$($b.Height); page grey ends at x=$right (shape right edge expected near $([int]($b.Width * 0.9)))"
        } else { "MODE $mode screen capture skipped: slide show does not exactly cover a monitor" }
        $show.View.Exit()
        Start-Sleep 2
    }
    Remove-ItemProperty "HKCU:\Software\LiveWebPresenter" -Name "DpiMode" -ErrorAction SilentlyContinue
} catch { "PROBE ERROR: $($_.Exception.Message)" }
finally {
    try { foreach ($w in @($ppt.SlideShowWindows)) { $w.View.Exit() } } catch { }
    if ($ppt) { Close-TestPresentations $ppt }
    "PROBE DONE"
    Stop-Transcript | Out-Null
}
