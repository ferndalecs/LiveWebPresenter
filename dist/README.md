# dist

`.\build.ps1` places the finished installers here:

| File | Use |
|------|-----|
| `LiveWebPresenter-Setup-<version>.exe` | **Recommended.** Checks prerequisites, installs the Microsoft Edge WebView2 Runtime if missing, then the add-in. No administrator rights needed. |
| `LiveWebPresenter-<version>.msi` | The add-in alone (per user), for IT deployment or when WebView2 is already present. |
| `LiveWebPresenter-Setup-Offline-<version>.exe` | Only with `.\build.ps1 -Offline`: embeds Microsoft's standalone WebView2 installers for computers without internet. |

Installers are not committed to source control; build them with `.\build.ps1`.
