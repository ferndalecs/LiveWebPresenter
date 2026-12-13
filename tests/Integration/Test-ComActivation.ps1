<#
.SYNOPSIS
  Checks that the registered add-in class can be created through COM (as PowerPoint does).
  Run from both 64-bit and 32-bit PowerShell to test both registry views.
#>
$ErrorActionPreference = "Stop"
$bits = if ([Environment]::Is64BitProcess) { "64-bit" } else { "32-bit" }
try {
    $type = [Type]::GetTypeFromProgID("LiveWebPresenter.Connect")
    if (-not $type) { Write-Host "FAIL ($bits): ProgID not registered"; exit 1 }
    $o = [Activator]::CreateInstance($type)
    Write-Host "PASS ($bits): created $($o.GetType().FullName)"
    exit 0
} catch {
    Write-Host "FAIL ($bits): $($_.Exception.GetBaseException().Message)"
    exit 1
}
