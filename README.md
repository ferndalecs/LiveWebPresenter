# LiveWeb Presenter

**Live, interactive websites inside Microsoft PowerPoint slides.**

LiveWeb Presenter is a PowerPoint add-in for Windows. Insert a web page on a slide, move and
resize it like any picture, then start the slide show: the website is live, interactive and
plays sound and video. It is rendered by the Microsoft Edge WebView2 (Chromium) engine as a real
top-level browser page, not an iframe and not a screenshot.

```
LiveWeb tab → Insert Web Page → paste an address → Insert → resize → Slide Show → interact
```

## Highlights

- Modern web: HTML5, CSS3, JavaScript modules, WebGL, WebAssembly, workers, media, web fonts.
- Works in **slide shows** (full screen, windowed, Presenter View, multiple monitors) and live in **editing view** (double-click to activate, Esc to return).
- **Local websites** (a folder with `index.html`) served through a secure virtual host, optionally **embedded in the presentation** so they work on any computer.
- Sound stops when you leave the slide; pages hide instantly on slide changes; everything is cleaned up when the show ends.
- Every web page object keeps its own settings in the presentation (`.pptx`, `.pptm`, `.ppsx`). Without the add-in, the slide shows a preview picture that links to the site.
- Friendly errors with Retry / Open in browser / Show saved preview, and automatic recovery from browser crashes.
- Security: sign-ins stay in your Windows profile, never in the file; warnings for addresses that contain tokens; trust prompt for presentations from others; unsafe schemes, downloads and external-app links blocked by default.
- Installers for all users of a PC (admin) or for one user (no admin rights); both install WebView2 when missing.

## Supported

PowerPoint 2021, 2021 LTSC, 2024, 2024 LTSC and Microsoft 365 (32-bit and 64-bit) on 64-bit
Windows 10 (1903 or later) and Windows 11. See [docs/COMPATIBILITY.md](docs/COMPATIBILITY.md) for what was tested.

## Quick start

| I want to… | Read |
|---|---|
| Install it | [docs/INSTALL.md](docs/INSTALL.md) |
| Use it | [docs/USER_GUIDE.md](docs/USER_GUIDE.md) |
| Fix a problem | [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) |
| Build or change it | [docs/DEVELOPER_GUIDE.md](docs/DEVELOPER_GUIDE.md) |
| Understand the design | [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) |
| Security model | [docs/SECURITY.md](docs/SECURITY.md) |
| Test status | [docs/TEST_RESULTS.md](docs/TEST_RESULTS.md) |

Build everything (add-in, unit tests, MSI, Setup.exe) with one command:

```powershell
.\build.ps1
```

Installers are written to `dist\`.

## Repository layout

```
LiveWebPresenter.sln
build.ps1                  one-command build
src/
  AddIn/      COM entry point, ribbon, controller, editing & slide show sessions, automation API
  Browser/    WebView2 environment, browser surface (live page window), sign-in pop-ups
  UI/         Insert/Edit dialog, settings, trust prompt, about, overlays, theme
  Interop/    Win32 and PowerPoint helpers, window tracking, DPI handling
  Models/     WebPageConfig, GlobalSettings, geometry
  Services/   URL handling, layout maths, local sites, packaging, settings, logging, errors
  Security/   URL safety, credential detection, log redaction, trust store
  Resources/  Ribbon XML, icons, help page
installer/    WiX 5 MSI (Package.wxs) and Setup.exe bundle (Bundle.wxs)
tests/        unit tests (xUnit) and PowerPoint integration tests
TestWebsite/  local feature test site with pass/fail indicators
scripts/      dev registration, diagnostics, icon and test-asset generators
docs/         documentation
dist/         build output (installers)
```

## Licence

MIT. See [LICENSE.txt](LICENSE.txt) and [THIRD_PARTY_NOTICES.txt](THIRD_PARTY_NOTICES.txt).
