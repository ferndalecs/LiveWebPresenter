<#
.SYNOPSIS
  One-command build for LiveWeb Presenter: restore, compile, run unit tests, build the MSI and
  the Setup.exe bundle into .\dist.

.PARAMETER Configuration   Release (default) or Debug.
.PARAMETER SkipTests       Skip the unit tests.
.PARAMETER SkipInstaller   Only compile (and test).
.PARAMETER Offline         Also build LiveWebPresenter-Setup-Offline.exe, embedding Microsoft's standalone
                           WebView2 Runtime installers (place MicrosoftEdgeWebView2RuntimeInstallerX64.exe and
                           ...X86.exe in installer\redist first; see docs\DEVELOPER_GUIDE.md).
.PARAMETER CertificateThumbprint  Sign DLLs, MSI and Setup.exe with this code-signing certificate from the
                           current user's or machine's certificate store (needs signtool.exe from the Windows SDK).
.PARAMETER TimestampUrl    RFC 3161 timestamp server used when signing.

.EXAMPLE
  .\build.ps1
  .\build.ps1 -CertificateThumbprint 0123ABCD... -Offline
#>
[CmdletBinding()]
param(
    [ValidateSet("Release", "Debug")] [string]$Configuration = "Release",
    [switch]$SkipTests,
    [switch]$SkipInstaller,
    [switch]$Offline,
    [string]$CertificateThumbprint,
    [string]$TimestampUrl = "http://timestamp.digicert.com"
)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$bin = Join-Path $root "bin\$Configuration"
$dist = Join-Path $root "dist"
$redist = Join-Path $root "installer\redist"
$resources = Join-Path $root "src\Resources"
$wixVersion = "5.0.2"

function Step($text) { Write-Host "`n==> $text" -ForegroundColor Cyan }
function Run([string]$exe, [string[]]$arguments) {
    & $exe @arguments
    if ($LASTEXITCODE -ne 0) { throw "$exe failed with exit code $LASTEXITCODE" }
}

function Find-SignTool {
    $cmd = Get-Command signtool.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    $kits = Join-Path ${env:ProgramFiles(x86)} "Windows Kits\10\bin"
    $found = Get-ChildItem $kits -Recurse -Filter signtool.exe -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match "\\x64\\" } | Sort-Object FullName -Descending | Select-Object -First 1
    if (-not $found) { throw "signtool.exe not found. Install the Windows SDK (Signing Tools) or add signtool to PATH." }
    return $found.FullName
}

function Sign-Files([string[]]$files) {
    if (-not $CertificateThumbprint) { return }
    $signtool = Find-SignTool
    foreach ($f in $files) {
        Run $signtool @("sign", "/sha1", $CertificateThumbprint, "/fd", "SHA256", "/tr", $TimestampUrl, "/td", "SHA256", "/d", "LiveWeb Presenter", $f)
    }
}

# ---------------------------------------------------------------------------------------------
Step "Checking tools"
if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) { throw ".NET SDK not found. Install it from https://dotnet.microsoft.com/download" }
dotnet --version
$version = ([xml](Get-Content (Join-Path $root "Directory.Build.props"))).Project.PropertyGroup.Version | Select-Object -First 1
Write-Host "LiveWeb Presenter version $version"

Step "Restoring and compiling ($Configuration)"
Run dotnet @("build", (Join-Path $root "LiveWebPresenter.sln"), "-c", $Configuration, "-nologo", "-v", "minimal")

if (-not $SkipTests) {
    Step "Running unit tests"
    Run dotnet @("test", (Join-Path $root "tests\LiveWebPresenter.Tests\LiveWebPresenter.Tests.csproj"), "-c", $Configuration, "--no-build", "--nologo",
                 "--logger", "trx;LogFileName=unit-tests.trx", "--results-directory", (Join-Path $root "tests\TestResults"))
}

if ($SkipInstaller) { Write-Host "`nBuild complete (installer skipped). Output: $bin" -ForegroundColor Green; return }

Step "Preparing installer inputs"
Sign-Files @((Join-Path $bin "LiveWebPresenter.dll"), (Join-Path $bin "LiveWebPresenter.Core.dll"))
if (-not (Get-Command wix -ErrorAction SilentlyContinue)) {
    Write-Host "Installing the WiX Toolset $wixVersion .NET tool..."
    Run dotnet @("tool", "install", "--global", "wix", "--version", $wixVersion)
    $env:PATH += ";$env:USERPROFILE\.dotnet\tools"
}
foreach ($ext in "WixToolset.UI.wixext", "WixToolset.Util.wixext", "WixToolset.BootstrapperApplications.wixext") {
    $listed = (wix extension list -g) -join "`n"
    if ($listed -notmatch [regex]::Escape("$ext $wixVersion")) { Run wix @("extension", "add", "-g", "$ext/$wixVersion") }
}
New-Item -ItemType Directory -Force $redist, $dist | Out-Null
$bootstrapper = Join-Path $redist "MicrosoftEdgeWebview2Setup.exe"
if (-not (Test-Path $bootstrapper)) {
    Write-Host "Downloading Microsoft's WebView2 Evergreen bootstrapper..."
    Invoke-WebRequest -UseBasicParsing -Uri "https://go.microsoft.com/fwlink/p/?LinkId=2124703" -OutFile $bootstrapper
}
$sig = Get-AuthenticodeSignature $bootstrapper
if ($sig.Status -ne "Valid" -or $sig.SignerCertificate.Subject -notmatch "O=Microsoft Corporation") {
    throw "The WebView2 bootstrapper in installer\redist is not validly signed by Microsoft. Delete it and build again."
}
$asmName = [System.Reflection.AssemblyName]::GetAssemblyName((Join-Path $bin "LiveWebPresenter.dll")).FullName
$common = @("-d", "Version=$version", "-d", "BinDir=$bin", "-d", "ResourcesDir=$resources", "-d", "RootDir=$root",
            "-d", "InstallerDir=$(Join-Path $root 'installer')", "-d", "RedistDir=$redist", "-d", "AssemblyFullName=$asmName")

# Two variants: per user (no admin rights) and all users (machine-wide, needs admin rights).
$variants = @(
    @{ Scope = "perUser";    Msi = "LiveWebPresenter-$version.msi";          Setup = "LiveWebPresenter-Setup-$version.exe";          Offline = "LiveWebPresenter-Setup-Offline-$version.exe" },
    @{ Scope = "perMachine"; Msi = "LiveWebPresenter-AllUsers-$version.msi"; Setup = "LiveWebPresenter-AllUsers-Setup-$version.exe"; Offline = "LiveWebPresenter-AllUsers-Setup-Offline-$version.exe" }
)

function Build-Bundle([string]$output, [string]$msiPath, [string]$scope, [string]$offlineFlag) {
    Run wix (@("build", (Join-Path $root "installer\Bundle.wxs"), "-ext", "WixToolset.BootstrapperApplications.wixext", "-ext", "WixToolset.Util.wixext",
              "-d", "MsiPath=$msiPath", "-d", "Scope=$scope", "-d", "Offline=$offlineFlag", "-arch", "x86", "-o", $output) + $common)
    if ($CertificateThumbprint) {
        # Burn bundles are signed in two steps: the engine first, then the whole bundle.
        $engine = Join-Path $env:TEMP ("lwp-engine-" + [guid]::NewGuid().ToString("N") + ".exe")
        Run wix @("burn", "detach", $output, "-engine", $engine)
        Sign-Files @($engine)
        Run wix @("burn", "reattach", $output, "-engine", $engine, "-o", $output)
        Remove-Item $engine -Force
        Sign-Files @($output)
    }
}

if ($Offline) {
    foreach ($f in "MicrosoftEdgeWebView2RuntimeInstallerX64.exe", "MicrosoftEdgeWebView2RuntimeInstallerX86.exe") {
        $p = Join-Path $redist $f
        if (-not (Test-Path $p)) { throw "Offline build needs $f in installer\redist (download it from https://developer.microsoft.com/microsoft-edge/webview2/ - Evergreen Standalone Installer)." }
        $s = Get-AuthenticodeSignature $p
        if ($s.Status -ne "Valid" -or $s.SignerCertificate.Subject -notmatch "O=Microsoft Corporation") { throw "$f is not validly signed by Microsoft." }
    }
}

foreach ($v in $variants) {
    Step "Building $($v.Scope) MSI and Setup.exe"
    $msi = Join-Path $dist $v.Msi
    # x64 package: writes both registry views explicitly (64-bit and Wow6432Node) for 64- and 32-bit Office.
    Run wix (@("build", (Join-Path $root "installer\Package.wxs"), "-ext", "WixToolset.UI.wixext", "-arch", "x64", "-d", "Scope=$($v.Scope)", "-o", $msi) + $common)
    Sign-Files @($msi)
    Build-Bundle (Join-Path $dist $v.Setup) $msi $v.Scope "0"
    if ($Offline) { Build-Bundle (Join-Path $dist $v.Offline) $msi $v.Scope "1" }
}

Get-ChildItem $dist -Filter "*.wixpdb" | Remove-Item -Force
Step "Done"
Get-ChildItem $dist | Select-Object Name, @{ n = "Size (KB)"; e = { [math]::Round($_.Length / 1KB) } } | Format-Table -AutoSize
if (-not $CertificateThumbprint) { Write-Warning "The installer is NOT code-signed. Windows SmartScreen will warn users. See docs\DEVELOPER_GUIDE.md (Code signing)." }
