<#
.SYNOPSIS
  Checks that PowerPoint with LiveWeb Presenter loaded exits after Quit (no invisible leftover process).
  -WithShow also runs a short slide show with a live page first.
#>
param([switch]$WithShow)
$ErrorActionPreference = "Stop"
$out = Join-Path $PSScriptRoot "results"
New-Item -ItemType Directory -Force $out | Out-Null
Start-Transcript -Path (Join-Path $out "shutdown.log") -Force | Out-Null
. (Join-Path $PSScriptRoot "Common.ps1")
try {
    $ppt, $api = Connect-PowerPointWithAddIn
    $procId = (Get-Process POWERPNT | Sort-Object StartTime -Descending | Select-Object -First 1).Id
    $pres = Register-TestPresentation $ppt.Presentations.Add(-1)
    $null = $pres.Slides.Add(1, 12)
    if ($WithShow) {
        $null = $api.InsertWebPage($pres, 1, "https://example.com/", "")
        $pres.SlideShowSettings.ShowType = 2
        $show = $pres.SlideShowSettings.Run()
        Start-Sleep 5
        $show.View.Exit()
        Start-Sleep 1
    }
    $api = $null
    Close-TestPresentations $ppt
    $ppt = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $exited = $false
    foreach ($i in 1..20) { if (-not (Get-Process -Id $procId -ErrorAction SilentlyContinue)) { $exited = $true; break }; Start-Sleep -Milliseconds 500 }
    "SHUTDOWN RESULT: pid $procId exited=$exited (withShow=$WithShow)"
} catch {
    "SHUTDOWN ERROR: $($_.Exception.Message)"
} finally { Stop-Transcript | Out-Null }
