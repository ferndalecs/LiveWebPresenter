<#
.SYNOPSIS
  Registers (or unregisters) a locally built LiveWeb Presenter for the current user, for
  development and testing. End users use the installer instead.
.EXAMPLE
  .\scripts\register-dev.ps1                 # register bin\Release\LiveWebPresenter.dll
  .\scripts\register-dev.ps1 -Unregister
#>
param(
    [string]$Path = (Join-Path $PSScriptRoot "..\bin\Release\LiveWebPresenter.dll"),
    [switch]$Unregister,
    # Turns on the diagnostic log (and the integration-test hooks) for this user.
    [switch]$DevMode
)
$ErrorActionPreference = "Stop"
$clsid  = "{6F2B7C3A-5E1D-4B8A-9C47-2D3E8F1A0B51}"
$progId = "LiveWebPresenter.Connect"
$roots  = @("HKCU:\Software\Classes\CLSID\$clsid", "HKCU:\Software\Classes\Wow6432Node\CLSID\$clsid")
$addin  = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$progId"

if ($Unregister) {
    foreach ($k in $roots + @("HKCU:\Software\Classes\$progId", $addin, "HKCU:\Software\LiveWebPresenter")) { if (Test-Path $k) { Remove-Item $k -Recurse -Force } }
    # Undo -DevMode: switch the diagnostic log off again and remove the start-up trace.
    $data = Join-Path $env:LOCALAPPDATA "LiveWebPresenter"
    $settings = Join-Path $data "settings.json"
    if (Test-Path $settings) {
        $json = Get-Content $settings -Raw
        if ($json -match '"DiagnosticLogging":true') { ($json -replace '"DiagnosticLogging":true', '"DiagnosticLogging":false') | Set-Content -Encoding UTF8 -NoNewline $settings }
    }
    Remove-Item (Join-Path $data "startup-trace.txt") -ErrorAction SilentlyContinue
    Write-Host "LiveWeb Presenter unregistered for $env:USERNAME."
    return
}

$full = (Resolve-Path $Path).Path
$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($full)
# Like regasm /codebase: file:/// plus the path with forward slashes, NOT percent-escaped
# (the CLR does not unescape %20, so paths with spaces would fail to load).
$codeBase = "file:///" + $full.Replace("\", "/")
foreach ($k in $roots) {
    New-Item -Path $k -Force | Out-Null
    Set-ItemProperty $k -Name "(default)" -Value "LiveWebPresenter.AddIn.Connect"
    New-Item -Path "$k\ProgId" -Force | Out-Null
    Set-ItemProperty "$k\ProgId" -Name "(default)" -Value $progId
    New-Item -Path "$k\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}" -Force | Out-Null
    $ips = "$k\InprocServer32"
    New-Item -Path $ips -Force | Out-Null
    Set-ItemProperty $ips -Name "(default)" -Value "mscoree.dll"
    Set-ItemProperty $ips -Name "ThreadingModel" -Value "Both"
    Set-ItemProperty $ips -Name "Class" -Value "LiveWebPresenter.AddIn.Connect"
    Set-ItemProperty $ips -Name "Assembly" -Value $asmName.FullName
    Set-ItemProperty $ips -Name "RuntimeVersion" -Value "v4.0.30319"
    Set-ItemProperty $ips -Name "CodeBase" -Value $codeBase
}
New-Item -Path "HKCU:\Software\Classes\$progId\CLSID" -Force | Out-Null
Set-ItemProperty "HKCU:\Software\Classes\$progId" -Name "(default)" -Value "LiveWebPresenter.AddIn.Connect"
Set-ItemProperty "HKCU:\Software\Classes\$progId\CLSID" -Name "(default)" -Value $clsid
New-Item -Path $addin -Force | Out-Null
Set-ItemProperty $addin -Name "FriendlyName" -Value "LiveWeb Presenter"
Set-ItemProperty $addin -Name "Description" -Value "Live, interactive web pages in PowerPoint slides."
Set-ItemProperty $addin -Name "LoadBehavior" -Value 3 -Type DWord
# Re-enable LiveWeb Presenter if PowerPoint hard-disabled it after a failed load (same as
# File > Options > Add-ins > Disabled Items > Enable). Other add-ins' entries are left alone.
$disabledKey = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Resiliency\DisabledItems"
$disabled = Get-ItemProperty $disabledKey -ErrorAction SilentlyContinue
if ($disabled) {
    foreach ($prop in $disabled.PSObject.Properties | Where-Object { $_.Value -is [byte[]] }) {
        if ([Text.Encoding]::Unicode.GetString($prop.Value) -match "livewebpresenter") {
            Remove-ItemProperty $disabledKey -Name $prop.Name
            Write-Host "Re-enabled LiveWeb Presenter (removed PowerPoint 'Disabled Items' entry $($prop.Name))."
        }
    }
}

if ($DevMode) {
    $data = Join-Path $env:LOCALAPPDATA "LiveWebPresenter"
    New-Item -ItemType Directory -Force $data | Out-Null
    $settings = Join-Path $data "settings.json"
    if (-not (Test-Path $settings)) { '{"DiagnosticLogging":true}' | Set-Content -Encoding UTF8 $settings }
    New-Item -Path "HKCU:\Software\LiveWebPresenter" -Force | Out-Null
    Set-ItemProperty "HKCU:\Software\LiveWebPresenter" -Name "EnableTestHooks" -Value 1 -Type DWord
    Write-Host "Dev mode: diagnostic log on, test hooks enabled."
}
Write-Host "Registered $($asmName.FullName)`n  from $full"
