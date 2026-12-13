<#
.SYNOPSIS
  Installs Setup.exe quietly (per user), checks the add-in is registered and that the WebView2 step
  was detected or run, then uninstalls through the bundle. Run unelevated with PowerPoint closed.
#>
param([switch]$RestoreDev)
$repo = Resolve-Path (Join-Path $PSScriptRoot "..\..")
$out = Join-Path $PSScriptRoot "results"
Start-Transcript -Path (Join-Path $out "bundle.log") -Force | Out-Null
$setup = Get-ChildItem (Join-Path $repo "dist") -Filter "LiveWebPresenter-Setup-*.exe" | Where-Object Name -notmatch Offline | Select-Object -First 1
$addinKey = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\LiveWebPresenter.Connect"
try {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo "scripts\register-dev.ps1") -Unregister | Out-Null
    $p = Start-Process $setup.FullName -ArgumentList "/quiet", "/log", "`"$(Join-Path $out 'bundle-install.log')`"" -Wait -PassThru
    "[{0}] Setup.exe /quiet install - exit code {1}" -f $(if ($p.ExitCode -eq 0) { "PASS" } else { "FAIL" }), $p.ExitCode
    $ok = Test-Path $addinKey
    "[{0}] Add-in registered by Setup.exe - {1}" -f $(if ($ok) { "PASS" } else { "FAIL" }), $ok
    $wv = Select-String -Path (Join-Path $out "bundle-install*.log") -Pattern "Detected package: WebView2Runtime, state: (\w+)" | Select-Object -First 1
    "[INFO] WebView2 package: " + $(if ($wv) { $wv.Matches[0].Value } else { "not found in log" })
    $arp = Get-ChildItem "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall" | Where-Object { (Get-ItemProperty $_.PSPath).DisplayName -eq "LiveWeb Presenter" -and (Get-ItemProperty $_.PSPath).BundleCachePath }
    "[{0}] Listed in Apps (Settings) with repair/uninstall - {1}" -f $(if ($arp) { "PASS" } else { "FAIL" }), [bool]$arp
    $p = Start-Process $setup.FullName -ArgumentList "/uninstall", "/quiet", "/log", "`"$(Join-Path $out 'bundle-uninstall.log')`"" -Wait -PassThru
    "[{0}] Setup.exe /uninstall - exit code {1}" -f $(if ($p.ExitCode -eq 0) { "PASS" } else { "FAIL" }), $p.ExitCode
    $gone = -not (Test-Path $addinKey)
    "[{0}] Add-in removed - {1}" -f $(if ($gone) { "PASS" } else { "FAIL" }), $gone
} catch { "[FAIL] Bundle test - $($_.Exception.Message)" }
finally {
    if ($RestoreDev) { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo "scripts\register-dev.ps1") -DevMode | Out-Null; "dev registration restored" }
    "BUNDLE DONE"
    Stop-Transcript | Out-Null
}
