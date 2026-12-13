# Developer Guide

## Prerequisites (build machine)

| Tool | Version used | Notes |
|---|---|---|
| Windows 10/11 x64 | — | |
| .NET SDK | 10.0.401 (any 6.0+ works) | builds the `net48` projects; .NET Framework 4.8 reference assemblies come from NuGet |
| Microsoft Office with PowerPoint | 2021 LTSC x64 here | provides the PIAs in the GAC (`Microsoft.Office.Interop.PowerPoint`, `office`) |
| WiX Toolset .NET tool | 5.0.2 | `build.ps1` installs it if missing |
| Python 3 + Pillow + fontTools + brotli, FFmpeg | only to regenerate icons / test media | committed outputs are used otherwise |

No Visual Studio is required. To open the solution in Visual Studio 2022, use the
".NET desktop development" workload (the Office/VSTO workload is not needed).

If the Office PIAs are not in the GAC (Office installed without ".NET Programmability Support"),
pass their paths: `dotnet build -p:PowerPointPia=...\Microsoft.Office.Interop.PowerPoint.dll -p:OfficeCorePia=...\office.dll`.

## Build

```powershell
.\build.ps1                 # restore, compile, unit tests, MSI + Setup.exe into dist\
.\build.ps1 -SkipInstaller  # compile + tests only
.\build.ps1 -Offline        # also the offline Setup.exe (see below)
```

## Run your build in PowerPoint

```powershell
.\scripts\register-dev.ps1 -DevMode     # registers bin\Release for your account, turns on log + test hooks
# start PowerPoint normally (NOT as administrator)
.\scripts\show-diagnostics.ps1          # registration, data folder, last log lines
.\scripts\register-dev.ps1 -Unregister
```

Close PowerPoint before rebuilding (the DLL is locked while loaded). Debug by attaching Visual
Studio to `POWERPNT.EXE` (Managed (.NET Framework 4.x) code).

## Tests

- Unit tests (xUnit, 111 tests, Office-independent logic): `dotnet test tests\LiveWebPresenter.Tests`
- Integration tests in real PowerPoint: close PowerPoint, then from a **non-elevated** prompt
  `tests\Integration\run-integration.cmd` (add `-FullScreen` for full-screen and Presenter View).
  From an elevated prompt use `explorer.exe "<repo>\tests\Integration\run-integration.cmd"`.
  Results: `tests\Integration\results\integration-results.md`.
- Other unelevated test launchers in `tests\Integration`: `run-unelevated.cmd` (smoke test),
  `installer-test.cmd` (MSI install/uninstall/reinstall), `bundle-test.cmd` (Setup.exe),
  `shutdown-test.cmd` / `shutdown-test-show.cmd` (PowerPoint exits after Quit), `com-activation.cmd`.
  All tests refuse to start while PowerPoint is open and only close presentations they created.
- Start-up tracing: with `register-dev.ps1 -DevMode`, the add-in writes
  `%LOCALAPPDATA%\LiveWebPresenter\startup-trace.txt` (static constructor → OnConnection → ribbon),
  which pinpoints load failures before the normal log is available.
- Test website: `TestWebsite\index.html`; every card shows PASS / FAIL / TRY IT.
- Manual plan: [TEST_RESULTS.md](TEST_RESULTS.md#manual-test-plan).

## Project structure and conventions

- `LiveWebPresenter.Core` (Models, Services, Security) has no Office or WebView2 dependency and is
  fully unit-testable. Put logic there whenever possible.
- `LiveWebPresenter` (AddIn, Browser, UI, Interop) is the COM add-in.
- Everything runs on PowerPoint's UI thread (STA). Never touch PowerPoint COM objects or WebView2
  from a background thread; `UiThread.Post` marshals back, and async continuations return via the
  `WindowsFormsSynchronizationContext` installed at startup.
- Every PowerPoint callback must catch exceptions (`Guard` in `AddInController`).
- Don't add NuGet dependencies lightly: they load into PowerPoint's shared AppDomain, where
  binding conflicts with other add-ins are possible. JSON uses the in-box `DataContractJsonSerializer`.
- The strong-name key `src\LiveWebPresenter.snk` gives the assembly a stable identity (it is not a
  security measure). Keep the COM CLSID `6F2B7C3A-5E1D-4B8A-9C47-2D3E8F1A0B51` unchanged.

## Code signing

The project includes no certificate and does not create test certificates. For production:

1. Obtain an Authenticode code-signing certificate (OV or EV) from a public CA, or use Azure
   Trusted Signing. EV certificates or Trusted Signing avoid SmartScreen reputation warnings soonest.
2. Install the Windows SDK "Signing Tools" (signtool.exe).
3. Build signed: `.\build.ps1 -CertificateThumbprint <SHA1 thumbprint> [-TimestampUrl <RFC 3161 URL>]`.
   The script signs `LiveWebPresenter.dll` and `LiveWebPresenter.Core.dll`, the MSI, the Burn
   engine (detach → sign → reattach) and the final `Setup.exe`, all with SHA-256 and timestamps.
4. Verify: `signtool verify /pa /all dist\*.exe dist\*.msi`.

## Offline installer

Download Microsoft's **Evergreen Standalone Installer** (x64 and x86) from
https://developer.microsoft.com/microsoft-edge/webview2/ and save as
`installer\redist\MicrosoftEdgeWebView2RuntimeInstallerX64.exe` / `...X86.exe`, then
`.\build.ps1 -Offline`. The build checks both files are signed by Microsoft. Microsoft permits
redistributing the WebView2 Runtime installers with applications under its WebView2 distribution terms.

## Installer variants

`installer\Package.wxs` and `installer\Bundle.wxs` build two variants from one source, selected with
`-d Scope=perUser|perMachine` (build.ps1 builds both). perMachine installs to Program Files and writes
`HKLM\Software\Classes\(Wow6432Node\)CLSID` plus the add-in key in both HKLM views
(`Software\…\PowerPoint\Addins` for 64-bit Office, `Software\WOW6432Node\…` for 32-bit Office), with its own
UpgradeCode and component GUIDs. Keep both variants' GUIDs unchanged between releases.

## Releasing a new version

Change `<Version>` in `Directory.Build.props` (keep `AssemblyVersion` in step if the COM
registration should change), build, sign, and publish `dist\`. MajorUpgrade replaces older versions.
