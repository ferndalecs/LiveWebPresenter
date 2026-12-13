<#
.SYNOPSIS
  Checks that the registered add-in class can be created through COM (as PowerPoint does).
  Run from both 64-bit and 32-bit PowerShell to test both registry views.
#>
$ErrorActionPreference = "Stop"
$out = Join-Path $PSScriptRoot "results"
New-Item -ItemType Directory -Force $out | Out-Null
Start-Transcript -Path (Join-Path $out ("com-activation-" + $(if ([Environment]::Is64BitProcess) { "x64" } else { "x86" }) + ".log")) -Force | Out-Null
$bits = if ([Environment]::Is64BitProcess) { "64-bit" } else { "32-bit" }
try {
    $type = [Type]::GetTypeFromProgID("LiveWebPresenter.Connect")
    if (-not $type) { Write-Host "FAIL ($bits): ProgID not registered"; Stop-Transcript | Out-Null; exit 1 }
    $o = [Activator]::CreateInstance($type)
    Write-Host "PASS ($bits): created $($o.GetType().FullName)"
    Stop-Transcript | Out-Null
    exit 0
} catch {
    Write-Host "FAIL ($bits): $($_.Exception.GetBaseException().Message)"
    Write-Host ($_.Exception.ToString())
    Stop-Transcript | Out-Null
    exit 1
}
