# Test Results

Status legend: **Pass** · **Fail** · **Partial** · **Not tested** · **Unsupported**.
No result in this file is assumed or estimated; each row says how it was verified.

Environment: Windows 11 Pro 10.0.26200 (x64), PowerPoint 2021 LTSC 16.0.14334.21048 x64
(Click-to-Run), WebView2 Runtime 159.0.4402.55, .NET SDK 10.0.401, WiX 5.0.2. Date: 2026-12-13.

## 1. Build

| Item | Result | Evidence |
|---|---|---|
| `build.ps1` end to end (restore, compile, tests, MSI, Setup.exe) | **Pass** | 0 warnings, 0 errors; `dist\LiveWebPresenter-1.0.0.msi` (860 KB), `dist\LiveWebPresenter-Setup-1.0.0.exe` (3.4 MB) |
| MSI contents | **Pass** | Decompiled: per-user scope, COM registration in both registry views, CodeBase bound to installed DLL, 10 files |
| WebView2 bootstrapper authenticity | **Pass** | Authenticode valid, signed by Microsoft Corporation (checked by the build) |
| Offline Setup.exe | **Not tested** | Requires Microsoft's standalone runtime installers in `installer\redist` |
| Elevation behaviour | **Verified** | PowerPoint started *as administrator* does not load per-user add-ins (Windows rule); normal PowerPoint does. Documented in INSTALL.md. |
| Code signing | **Not tested** | No certificate available (none created, by design) |

## 2. Automated unit tests

**111 passed, 0 failed** (`dotnet test`, net48, xUnit). Covered: URL normalisation (13 accepted,
10 rejected forms), scheme safety, credential detection, log redaction, config round-trip/defaults/
damaged data/clamping, layout maths (letterbox, pillarbox, shared edges, zoom incl. DPI), size
presets, zoom steps, id generation and duplicate detection, error mapping and wording, local site
resolution and traversal protection, broad-folder refusal, packaging round-trip, zip-slip
rejection, XML packaging, trust store, settings persistence and damaged settings file.

## 3. Test website

| Where | Result |
|---|---|
| **Inside PowerPoint** (WebView2 in a slide show, local site served through the virtual host) | **20 pass, 0 fail, 3 manual** — CSS, classic and module JS, JPEG/PNG/SVG/WebP/AVIF/animated GIF, nested-folder asset, WOFF2 web font, CSS animation, canvas animation (72 fps), WebGL, Web Audio (AudioContext running), MP3 + WAV, MP4 (H.264) + WebM (VP9), scrolling area, dynamic updates, local JSON via fetch() and XHR, WebAssembly, Web Worker, local/session storage, Service Worker registration. Manual cards (button, text input, dropdown) need a person. |
| Chromium browser pane, served over HTTP (pre-check) | 19 pass, 0 fail, 3 manual; Service Worker reported *info* (not permitted in that preview context). |

## 4. Integration in real PowerPoint (automated)

PowerPoint 2021 LTSC 64-bit, run unelevated with `tests\Integration\run-integration-fullscreen.cmd`
(windowed show + full-screen + Presenter View on two monitors: primary 125% scaling, second monitor
1920x1080 at 100%). Final run: **23 passed, 0 failed, 0 skipped**. PowerPoint exited normally afterwards.

Additional rows from that run:

| Scenario | Result | Detail |
|---|---|---|
| Slide show: position matches the shape | Pass | WebView2 fills the surface (1375x773 device px); page viewport 1024 CSS px (shape width x 4/3, as designed) |
| Full-screen slide show | Pass | Audience monitor \\.\DISPLAY7 (100%); WebView2 fills the surface (1536x864 device px); viewport 1024 CSS px |
| Presenter View | Pass | Live page only on the audience monitor; WebView2 fills the surface (1536x864); viewport 1024 CSS px |

The full-screen result was also checked against a capture of the audience monitor itself (taken
only while the slide show covered that whole monitor): the page fills the shape's area exactly.

| Scenario | Result | Detail |
|---|---|---|
| Add-in loads in PowerPoint | Pass | PowerPoint 16.0 build 14334; add-in 1.0.0.0; WebView2 159.0.4402.55 |
| Insert local website (embedded) | Pass | id lwp-…; package embedded as custom XML part |
| Insert public website | Pass | id lwp-…, url stored, startMuted honoured |
| Fallback for computers without the add-in (link, alt text, preview fill) | Pass | picture fill; alt text set; click-through link 'https://example.com/' |
| Duplicate slide gets a new id | Pass | copy re-identified (lwp-…); settings copied with it |
| Copy web page to another presentation | Pass | settings travelled with the shape; embedded website copied on save |
| Save, close and reopen (.pptx) | Pass | config and id restored from roundtrip.pptx |
| Save as slide show (.ppsx) and macro-enabled (.pptm) | Pass | tags preserved in .ppsx and .pptm |
| Slide show: local website appears live on its slide | Pass | child of the slide show window (mdiClass); 1375x773 px at (253,97); zoom 1.074 |
| Slide show: position matches the shape (letterboxing) | Pass | aspect ratio matches (1.779); screenshot show-local-site.png |
| Test website feature checks (inside PowerPoint) | Pass | 20 passed, 0 failed, 3 manual (details in testsite-results.json) |
| Audio plays on the slide | Pass | WebView2 reports audio playing |
| Next slide hides the page and stops its audio | Pass | hidden, muted, media paused=true |
| Public website shows live (slide 2) | Pass | loaded https://example.com/, muted=True |
| Return to previous slide keeps website state | Pass | same page instance (1 navigation); page-load counter kept |
| Rapid slide changes leave only the current slide's page | Pass | no page from other slides visible after 12 rapid changes |
| Browser process crash is recovered automatically | Pass | killed browser process; page reloaded on its own |
| Ending the show removes every browser window | Pass | no slide show surfaces remain |
| Editing view: activate and deactivate | Pass | aligned with the shape on screen (830,513); deactivated cleanly |
| Capture Preview updates the picture | Pass | preview captured from the live page |
| Unreachable website shows a friendly error (no blank rectangle) | Pass | error 'DnsFailure' shown on an explanatory overlay; screenshot show-error.png |

Screenshots (`tests\Integration\results\*.png`) are rendered by PowerPoint's own window
(PrintWindow), so they never contain other applications.

### Slide show controls (added after user feedback)

Windowed run, `run-integration.cmd`: **22 passed, 0 failed, 2 skipped**.

| Scenario | Result | Detail |
|---|---|---|
| Control bar appears over a live page; its Next button changes the slide | Pass | Bar shown (screenshot `slide-bar.png`: ‹ 1 / 4 › ✕ at the bottom centre); slide 1 → 2 |
| The bar's End button ends the show and removes all surfaces | Pass | |
| Page Down (clicker) while the page has the keyboard | **Skipped** | Needs real keystrokes; the test only sends keys when PowerPoint is the focused window, and it was not (the tester's own app was). To verify by hand. |
| Esc twice while the page has the keyboard | **Skipped** | Same reason. To verify by hand. |

### Installer (automated, `Test-Installer.ps1` and `Test-Bundle.ps1`, run unelevated)

| Check | Result |
|---|---|
| MSI per-user silent install (`msiexec /i … /qn`), no elevation | **Pass** (exit 0) |
| Files in `%LOCALAPPDATA%\Programs\LiveWeb Presenter` (DLLs, x86/x64 loaders, help, notices) | **Pass** |
| COM registration in both registry views + PowerPoint add-in key (LoadBehavior 3) | **Pass** |
| Installed add-in shows a live page in a slide show (smoke test) | **Pass** |
| Uninstall removes registration and files | **Pass** |
| Reinstall + uninstall (second round) | **Pass** |
| `Setup.exe /quiet` install, Apps entry with repair/uninstall, `Setup.exe /uninstall` | **Pass** |
| Setup.exe installing the WebView2 Runtime when missing | **Not tested** (runtime already present; the bundle detected it and skipped the step) |

### 1.0.2: preview pictures at full size

User report on 1.0.1: with a real school intranet page the preview picture was the right pixel size but
the page content occupied only the top-left third, with oversized scrollbars. Cause: DevTools
`Page.captureScreenshot` with `clip.scale` enlarged the canvas without re-rendering that page's content.
1.0.2 raises the page's device pixel ratio instead (`Emulation.setDeviceMetricsOverride`, layout unchanged)
and captures the viewport. A new integration test scales the high-resolution picture down and compares it
pixel by pixel with an ordinary capture of the same page, so content shrunk into a corner fails the test
(the 1.0.1 test only checked the picture's size, which is why it passed).

### 1.0.1: sharp preview pictures

The preview picture in editing view was pixelated: it was captured from the Insert dialog's small
preview pane (about 640 px wide) and stretched over the shape. Previews are now re-rendered by
Chromium at high resolution (about 2400 px wide, any display scaling). Verified in PowerPoint:
Capture Preview produced a 2400 x 1366 px picture with crisp text (integration suite 22 passed,
0 failed, 2 skipped). Existing pictures stay as they are until *Capture Preview* is used.

### All-users installer (this PC switched to it)

| Check | Result |
|---|---|
| `LiveWebPresenter-AllUsers-Setup-1.0.0.exe /passive` (elevated) | **Pass** (exit 0) |
| Files in `C:\Program Files\LiveWeb Presenter` (10) | **Pass** |
| HKLM COM registration (64- and 32-bit views) and add-in key for 64- and 32-bit Office (LoadBehavior 3) | **Pass** |
| Normal (unelevated) PowerPoint loads it; live page in a slide show (smoke test) | **Pass** |
| PowerPoint started **as administrator** loads it (impossible with the per-user install) | **Pass** |
| Previous per-user install removed via its registered uninstaller; all-users install unaffected | **Pass** |
| Second Windows user account on the same PC | **Not tested** (no second account available) |

### Problems found by integration testing and fixed

| Problem | Cause | Fix |
|---|---|---|
| PowerPoint crashed on start-up (".NET Runtime internal error 0x80131506", "Exception Processing Message 0xc0000005") | Hand-declared `IDTExtensibility2` lacked `[MarshalAs(SafeArray, VT_VARIANT)]` on `custom`; the CLR failed while marshalling PowerPoint's native call to `OnConnection` | Declaration now matches Microsoft's Extensibility.dll / type library (verified by importing `MSADDNDR.OLB`); `System.Array` kept because PowerPoint passes a 1-based SAFEARRAY |
| Add-in failed to load from a path with spaces (dev registration only) | CodeBase written as an escaped URI (`%20`) | Dev script writes the plain path like regasm; the MSI always used the plain path |
| Automation calls touched WebView2 off the UI thread | .NET COM objects are free-threaded; cross-process calls arrive on COM worker threads | Every automation member marshals to PowerPoint's UI thread |
| Embedded interop types in IDispatch-exposed signatures | Risky for the CLR's type-info generation | Ribbon callbacks and automation parameters typed `object` |
| Live page not found in editing view | PowerPoint 2021 draws the slide in an `mdiClass` window, not `paneClassDC` | Pane search accepts both; picks the innermost window covering the shape |
| Live page 10 px off in **windowed** slide shows | PowerPoint reserves room for its own scrollbar and centres the slide in the remaining width | Slide area excludes the scrollbar width (DPI-scaled); verified pixel-accurate from a screenshot |
| PowerPoint stayed running invisibly after closing, once a slide show had run | Wrappers on show-window/presentation objects kept them referenced | Released on show end and presentation close |
| Live page clipped to 80% in **full-screen / Presenter View on a monitor with different scaling** (100% monitor, 125% primary) | The full-screen show window is per-monitor DPI aware while PowerPoint's thread is system aware; geometry, WinForms docking and WebView2's own window sizing ran in the thread's context and Windows scaled them | Geometry measured, child windows laid out and WebView2 bounds set inside the target window's DPI context; regression check added (WebView2 window must equal the surface) |

## 5. Manual test plan

Run on each row of the compatibility matrix. Record Pass/Fail/Partial with notes.

| # | Scenario | Steps | Expected |
|---|---|---|---|
| M1 | Install | Run Setup.exe as a standard user | LiveWeb tab appears in PowerPoint; WebView2 installed if it was missing |
| M2 | Insert public website | Insert Web Page → `example.com` → Preview → Insert | Preview picture on slide, 16:9, centred |
| M3 | Insert local website | Insert Local Website → `TestWebsite` → Insert (embed on) | Preview shows the test site |
| M4 | JS/CSS/media checks | Slide show on M3's slide | Test site summary: 0 failed |
| M5 | Interaction | Click button, type, choose dropdown, scroll | Cards turn PASS |
| M6 | Sound | Play beep, chime, MP3, unmute and play video | Audible |
| M7 | Leave slide | Next slide while audio plays | Silence immediately; page hidden |
| M8 | Return | Previous slide | Page state kept (counter, inputs) |
| M9 | Resize/move | Edit view: move, resize, Fit to Slide, Fit to Width, Reset Size | Live page (Activate) aligns with shape |
| M10 | Zoom/scroll editing | Activate, change PowerPoint zoom and scroll | Live page follows within ~150 ms, clipped to pane |
| M11 | Save/reopen | Save .pptx, close, reopen | All objects and settings intact |
| M12 | Duplicate slide / copy to other presentation | | Copies get own ids; embedded site travels |
| M13 | Full screen | F5 | No borders, no title bars, no desktop showing |
| M14 | Presenter View | Two monitors, Presenter View on | Page on audience screen only |
| M15 | Mixed DPI | Monitors at 100% and 150%; swap displays | Page aligned on both |
| M16 | Rapid navigation | Hold arrow keys through slides | Never a page from another slide visible |
| M17 | Offline | Disconnect network, show public site | "No internet connection" message with Show saved preview |
| M18 | Browser failure | End `msedgewebview2.exe` in Task Manager | Page recovers / Retry works; PowerPoint unaffected |
| M19 | End show | Esc | No leftover windows; PowerPoint editable |
| M20 | Without add-in | Open on a PC without it | Preview picture; click opens link in browser |
| M21 | Unfamiliar file | Open a file made by another user | Trust prompt before loading |
| M22 | Uninstall/reinstall | Settings → Apps → Uninstall, then Setup.exe | Clean removal; works again after reinstall |

## 6. Not tested (no environment available, or needs a person)

- PowerPoint 2021 retail, 2024, 2024 LTSC, Microsoft 365; any **32-bit** PowerPoint.
- Windows 10.
- Moving a running show between monitors / "swap displays" during a show (M15), touch input.
- Editing view on the secondary (100%) monitor.
- Manual interaction checks (M5 typing/clicking, M6 listening), the Insert/Edit dialog UI,
  Settings and trust prompt by hand, keyboard Esc/focus behaviour during a live show.
- Real network loss (simulated instead with an unresolvable host), WebView2 installation by Setup.exe.
