<#
.SYNOPSIS
  Prints LiveWeb Presenter's registration, data folder and the end of the diagnostic log.
  Safe to run at any time; it changes nothing.
#>
param([int]$Tail = 60)
$clsid = "{6F2B7C3A-5E1D-4B8A-9C47-2D3E8F1A0B51}"
Write-Host "== Registration =="
Get-ItemProperty "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\LiveWebPresenter.Connect" -ErrorAction SilentlyContinue | Select-Object FriendlyName, LoadBehavior | Format-List
foreach ($v in "", "Wow6432Node\") {
    $k = "HKCU:\Software\Classes\${v}CLSID\$clsid\InprocServer32"
    $p = Get-ItemProperty $k -ErrorAction SilentlyContinue
    Write-Host ("{0,-14} {1}" -f ($(if ($v) { "32-bit view" } else { "64-bit view" })), $(if ($p) { $p.CodeBase } else { "(not registered)" }))
}
$disabled = Get-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Resiliency\DisabledItems" -ErrorAction SilentlyContinue
if ($disabled) {
    Write-Host "PowerPoint 'Disabled Items' (File > Options > Add-ins > Manage: Disabled Items):"
    foreach ($prop in $disabled.PSObject.Properties | Where-Object { $_.Value -is [byte[]] }) {
        # Entries are binary records holding UTF-16 paths / names.
        $text = [Text.Encoding]::Unicode.GetString($prop.Value) -replace "[^\u0020-\u007E]", " " -replace "\s{2,}", " "
        $mark = if ($text -match "LiveWeb|mscoree") { "  <-- may be LiveWeb Presenter" } else { "" }
        Write-Host ("  {0}: {1}{2}" -f $prop.Name, $text.Trim(), $mark)
    }
}
Write-Host "`n== Data folder =="
$data = Join-Path $env:LOCALAPPDATA "LiveWebPresenter"
if (Test-Path $data) { Get-ChildItem $data -Recurse -File | Where-Object { $_.FullName -notlike "*\BrowserData\*" } | Select-Object FullName, Length | Format-Table -AutoSize }
else { Write-Host "(none yet: $data)" }
Write-Host "== Log (last $Tail lines) =="
$log = Get-ChildItem (Join-Path $data "Logs") -Filter *.log -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1
if ($log) { Get-Content $log.FullName -Tail $Tail } else { Write-Host "(no log: turn on LiveWeb > Settings > Write a diagnostic log)" }
