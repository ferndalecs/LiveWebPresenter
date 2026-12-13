# Installing LiveWeb Presenter

## Requirements

- 64-bit Windows 10 version 1903 or later, or Windows 11.
- Microsoft PowerPoint 2021, 2021 LTSC, 2024, 2024 LTSC or Microsoft 365, 32-bit or 64-bit
  (both work; the installer registers the add-in for both).
- .NET Framework 4.8 (built into the Windows versions above).
- Microsoft Edge WebView2 Runtime. Already present on Windows 11 and most Windows 10 PCs;
  `Setup.exe` installs it when it is missing.

No administrator rights are needed. Nothing has to be changed in PowerPoint's security settings,
and no macros or ActiveX controls are used.

## Install

1. Close PowerPoint.
2. Run **`LiveWebPresenter-Setup-<version>.exe`**.
3. Read and accept the licence, then select **Install**. Setup:
   - checks that PowerPoint and .NET Framework 4.8 are present,
   - installs the WebView2 Runtime with Microsoft's official installer if needed,
   - installs the add-in to `%LOCALAPPDATA%\Programs\LiveWeb Presenter` and registers it for your account.
4. Start PowerPoint. The **LiveWeb** tab appears on the ribbon.

> The installer is not code-signed unless your organisation signs it (see
> [DEVELOPER_GUIDE.md](DEVELOPER_GUIDE.md#code-signing)). Windows SmartScreen may show
> "Windows protected your PC" for unsigned installers; choose **More info → Run anyway** only if
> you obtained the file from a trusted source.

### Alternatives

| Package | When to use |
|---|---|
| `LiveWebPresenter-<version>.msi` | IT deployment, or when WebView2 is already installed. Per user: `msiexec /i LiveWebPresenter-1.0.0.msi /qb` |
| `LiveWebPresenter-Setup-Offline-<version>.exe` | Computers without internet. Built with `.\build.ps1 -Offline` (embeds Microsoft's standalone WebView2 installers). |

Silent install: `LiveWebPresenter-Setup-1.0.0.exe /quiet` (or `/passive` for a progress bar).

## Repair, update, uninstall

- **Repair:** Windows Settings → Apps → Installed apps → LiveWeb Presenter → Modify → Repair
  (or run the same Setup.exe again).
- **Update:** run the newer Setup.exe; it replaces the old version.
- **Uninstall:** Settings → Apps → LiveWeb Presenter → Uninstall. The WebView2 Runtime stays
  (other apps use it). Your browser profile and settings remain in
  `%LOCALAPPDATA%\LiveWebPresenter`; delete that folder to remove sign-ins and settings too.

## Important: running PowerPoint as administrator

LiveWeb Presenter is installed for your Windows account. Windows deliberately hides per-user
add-ins from programs started **as administrator**, so if you run PowerPoint elevated, the
LiveWeb tab does not appear. Start PowerPoint normally.

## Verify the installation

Run `scripts\show-diagnostics.ps1` from the source package, or in PowerPoint open
File → Options → Add-ins → Manage: COM Add-ins → Go… and check that **LiveWeb Presenter** is ticked.
