# dist

`.\build.ps1` places the finished installers here:

| File | Use |
|------|-----|
| `LiveWebPresenter-AllUsers-Setup-<version>.exe` | **All users of the PC.** Needs administrator rights. Checks prerequisites, installs the WebView2 Runtime machine-wide if missing, installs to Program Files. |
| `LiveWebPresenter-Setup-<version>.exe` | **Current user only.** No administrator rights. Installs the WebView2 Runtime per user if missing. |
| `LiveWebPresenter-AllUsers-<version>.msi` / `LiveWebPresenter-<version>.msi` | The add-in alone, for IT deployment (all users / per user). |
| `…-Setup-Offline-<version>.exe` | Only with `.\build.ps1 -Offline`: embeds Microsoft's standalone WebView2 installers. |

Installers are not committed to source control; build them with `.\build.ps1`.
