<#
.SYNOPSIS
  Installs the per-user MSI, checks files and registration, runs the smoke test against the installed
  add-in, uninstalls, checks removal, then reinstalls/uninstalls once more. Run unelevated with
  PowerPoint closed. Restores a development registration at the end if -RestoreDev is given.
#>
param([switch]$RestoreDev)
$ErrorActionPreference = "Stop"
$repo = Resolve-Path (Join-Path $PSScriptRoot "..\..")
$out = Join-Path $PSScriptRoot "results"
New-Item -ItemType Directory -Force $out | Out-Null
Start-Transcript -Path (Join-Path $out "installer.log") -Force | Out-Null
$msi = Get-ChildItem (Join-Path $repo "dist") -Filter "LiveWebPresenter-*.msi" | Select-Object -First 1
$installDir = Join-Path $env:LOCALAPPDATA "Programs\LiveWeb Presenter"
$clsid = "{6F2B7C3A-5E1D-4B8A-9C47-2D3E8F1A0B51}"
$results = @()
function Check($name, [bool]$ok, $detail) { $script:results += "[{0}] {1} - {2}" -f $(if ($ok) { "PASS" } else { "FAIL" }), $name, $detail; Write-Host $script:results[-1] }
function Msi([string[]]$msiArgs) { (Start-Process msiexec.exe -ArgumentList $msiArgs -Wait -PassThru).ExitCode }
function Registered {
    $a = Get-ItemProperty "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\LiveWebPresenter.Connect" -ErrorAction SilentlyContinue
    $c64 = (Get-ItemProperty "HKCU:\Software\Classes\CLSID\$clsid\InprocServer32" -ErrorAction SilentlyContinue).CodeBase
    $c32 = (Get-ItemProperty "HKCU:\Software\Classes\Wow6432Node\CLSID\$clsid\InprocServer32" -ErrorAction SilentlyContinue).CodeBase
    return @{ AddIn = [bool]$a; LoadBehavior = $a.LoadBehavior; Code64 = $c64; Code32 = $c32 }
}
try {
    if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw "Close PowerPoint first." }
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo "scripts\register-dev.ps1") -Unregister | Out-Null
    foreach ($round in 1, 2) {
        $code = Msi @("/i", "`"$($msi.FullName)`"", "/qn", "/l*v", "`"$(Join-Path $out "msi-install-$round.log")`"")
        Check "Install (round $round)" ($code -eq 0) "msiexec exit code $code"
        $files = @("LiveWebPresenter.dll", "LiveWebPresenter.Core.dll", "Microsoft.Web.WebView2.Core.dll", "Microsoft.Web.WebView2.WinForms.dll",
                   "runtimes\win-x64\native\WebView2Loader.dll", "runtimes\win-x86\native\WebView2Loader.dll", "Help\UserGuide.html", "THIRD_PARTY_NOTICES.txt")
        $missing = @($files | Where-Object { -not (Test-Path (Join-Path $installDir $_)) })
        Check "Files installed (round $round)" ($missing.Count -eq 0) $(if ($missing) { "missing: " + ($missing -join ", ") } else { "$($files.Count) checked in $installDir" })
        $reg = Registered
        $expected = Join-Path $installDir "LiveWebPresenter.dll"
        Check "Registered for 64- and 32-bit Office (round $round)" ($reg.AddIn -and $reg.LoadBehavior -eq 3 -and $reg.Code64 -eq $expected -and $reg.Code32 -eq $expected) "LoadBehavior $($reg.LoadBehavior); CodeBase $($reg.Code64)"
        if ($round -eq 1) {
            & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "Smoke.ps1") | Out-Null
            $smoke = Get-Content (Join-Path $out "smoke.log") -Raw
            Check "Installed add-in works (smoke test)" ($smoke -match "SMOKE DONE" -and $smoke -match '"Loaded":true') ($(if ($smoke -match "SMOKE ERROR: (.*)") { $Matches[1] } else { "live page loaded in slide show; cleaned up after" }))
            Start-Sleep 8
        }
        if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { Start-Sleep 8 }
        $code = Msi @("/x", "`"$($msi.FullName)`"", "/qn", "/l*v", "`"$(Join-Path $out "msi-uninstall-$round.log")`"")
        Check "Uninstall (round $round)" ($code -eq 0) "msiexec exit code $code"
        $reg = Registered
        Check "Registration removed (round $round)" (-not $reg.AddIn -and -not $reg.Code64 -and -not $reg.Code32) "add-in key present=$($reg.AddIn)"
        Check "Files removed (round $round)" (-not (Test-Path (Join-Path $installDir "LiveWebPresenter.dll"))) $installDir
    }
} catch {
    Check "Installer test" $false $_.Exception.Message
} finally {
    if ($RestoreDev) { & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo "scripts\register-dev.ps1") -DevMode | Out-Null; Write-Host "dev registration restored" }
    $p = @($results | Where-Object { $_ -like "[[]PASS*" }).Count; $f = @($results | Where-Object { $_ -like "[[]FAIL*" }).Count
    "INSTALLER DONE: $p passed, $f failed"
    Stop-Transcript | Out-Null
}
