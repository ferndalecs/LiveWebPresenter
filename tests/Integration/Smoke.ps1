<#
.SYNOPSIS
  Quick end-to-end check: PowerPoint loads the add-in, a web page is inserted, a slide show
  shows it live, and ending the show removes every browser surface. Must run unelevated
  (PowerPoint ignores per-user add-in registration when running as administrator).
#>
param([string]$Url = "https://example.com/")
$ErrorActionPreference = "Stop"
$out = Join-Path $PSScriptRoot "results"
New-Item -ItemType Directory -Force $out | Out-Null
Start-Transcript -Path (Join-Path $out "smoke.log") -Force | Out-Null
. (Join-Path $PSScriptRoot "Common.ps1")
try {
    $ppt, $api = Connect-PowerPointWithAddIn
    "api version=$($api.Version) runtime=$($api.WebView2RuntimeVersion)"
    $pres = $ppt.Presentations.Add(-1)
    $null = $pres.Slides.Add(1, 12)
    $id = $api.InsertWebPage($pres, 1, $Url, "")
    "inserted $id"
    $show = $pres.SlideShowSettings.Run()
    Start-Sleep -Seconds 8
    "state during show: " + $api.GetState()
    Save-WindowScreenshot $show.HWND (Join-Path $out "smoke-show.png")
    $show.View.Exit()
    Start-Sleep -Seconds 2
    "state after show: " + $api.GetState()
    $pres.Saved = -1
    $pres.Close()
    "SMOKE DONE"
} catch {
    "SMOKE ERROR: $($_.Exception.Message)"
    $_.ScriptStackTrace
} finally {
    Stop-Transcript | Out-Null
}
