# Installing LiveWeb Presenter

## Requirements

- 64-bit Windows 10 version 1903 or later, or Windows 11.
- Microsoft PowerPoint 2021, 2021 LTSC, 2024, 2024 LTSC or Microsoft 365, 32-bit or 64-bit
  (both work; the installer registers the add-in for both).
- .NET Framework 4.8 (built into the Windows versions above).
- Microsoft Edge WebView2 Runtime. Already present on Windows 11 and most Windows 10 PCs;
  `Setup.exe` installs it when it is missing.

Nothing has to be changed in PowerPoint's security settings, and no macros or ActiveX controls are used.

## Choose an installer

| Installer | Who gets LiveWeb | Admin rights | Installs to |
|---|---|---|---|
| **`LiveWebPresenter-AllUsers-Setup-<version>.exe`** | **Every user of the computer** | Yes (one UAC prompt) | `C:\Program Files\LiveWeb Presenter`, registered in HKEY_LOCAL_MACHINE |
| `LiveWebPresenter-Setup-<version>.exe` | Only the account that runs it | No | `%LOCALAPPDATA%\Programs\LiveWeb Presenter`, registered in HKEY_CURRENT_USER |

Both register the add-in for 64-bit and 32-bit PowerPoint. Settings, sign-ins and browser data are
always kept per user (`%LOCALAPPDATA%\LiveWebPresenter`), so users of a shared PC never share cookies.
Install only one of the two on a computer; to switch, uninstall the other first (Settings → Apps).
The all-users version also works when PowerPoint is started as administrator.

## Install

1. Close PowerPoint.
2. Run the Setup.exe you chose (above). For all users, approve the administrator prompt.
3. Read and accept the licence, then select **Install**. Setup:
   - checks that PowerPoint and .NET Framework 4.8 are present,
   - installs the WebView2 Runtime with Microsoft's official installer if needed,
   - installs and registers the add-in (for all users, or for your account).
4. Start PowerPoint. The **LiveWeb** tab appears on the ribbon.

> The installer is not code-signed unless your organisation signs it (see
> [DEVELOPER_GUIDE.md](DEVELOPER_GUIDE.md#code-signing)). Windows SmartScreen may show
> "Windows protected your PC" for unsigned installers; choose **More info → Run anyway** only if
> you obtained the file from a trusted source.

### Alternatives

| Package | When to use |
|---|---|
| `LiveWebPresenter-AllUsers-<version>.msi` | IT deployment for all users (Intune, Configuration Manager, Group Policy): `msiexec /i LiveWebPresenter-AllUsers-1.0.0.msi /qn` (elevated). WebView2 must already be present (it is on Windows 11 and up-to-date Windows 10), or deploy Microsoft's runtime first. |
| `LiveWebPresenter-<version>.msi` | Per-user deployment without admin rights: `msiexec /i LiveWebPresenter-1.0.0.msi /qb` |
| `…-Setup-Offline-<version>.exe` | Computers without internet. Built with `.\build.ps1 -Offline` (embeds Microsoft's standalone WebView2 installers). |

Silent install: `LiveWebPresenter-AllUsers-Setup-1.0.0.exe /quiet` from an elevated prompt (or `/passive` for a progress bar).

## Repair, update, uninstall

- **Repair:** Windows Settings → Apps → Installed apps → LiveWeb Presenter → Modify → Repair
  (or run the same Setup.exe again).
- **Update:** run the newer Setup.exe; it replaces the old version.
- **Uninstall:** Settings → Apps → LiveWeb Presenter → Uninstall. The WebView2 Runtime stays
  (other apps use it). Your browser profile and settings remain in
  `%LOCALAPPDATA%\LiveWebPresenter`; delete that folder to remove sign-ins and settings too.

## Important: running PowerPoint as administrator

With the **per-user** installer, Windows deliberately hides the add-in from PowerPoint started **as
administrator**, so the LiveWeb tab does not appear there. Start PowerPoint normally, or use the
all-users installer, which works in both cases (verified).

Uninstall through Settings → Apps. Running a *newer build* of Setup.exe with `/uninstall` does not
remove an older installed build; Settings → Apps always uses the installed copy.

## Verify the installation

Run `scripts\show-diagnostics.ps1` from the source package, or in PowerPoint open
File → Options → Add-ins → Manage: COM Add-ins → Go… and check that **LiveWeb Presenter** is ticked.
