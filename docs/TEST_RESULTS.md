# Test Results

Status legend: **Pass** · **Fail** · **Partial** · **Not tested** · **Unsupported**.
No result in this file is assumed or estimated; each row says how it was verified.

Environment: Windows 11 Pro 10.0.26200 (x64), PowerPoint 2021 LTSC 16.0.14334.21048 x64
(Click-to-Run), WebView2 Runtime 159.0.4402.55, .NET SDK 10.0.401, WiX 5.0.2. Date: 2026-12-13.

## 1. Build

| Item | Result | Evidence |
|---|---|---|
| `build.ps1` end to end (restore, compile, tests, MSI, Setup.exe) | **Pass** | 0 warnings, 0 errors; `dist\LiveWebPresenter-1.0.0.msi` (856 KB), `dist\LiveWebPresenter-Setup-1.0.0.exe` (3.4 MB) |
| MSI contents | **Pass** | Decompiled: per-user scope, COM registration in both registry views, CodeBase bound to installed DLL, 10 files |
| WebView2 bootstrapper authenticity | **Pass** | Authenticode valid, signed by Microsoft Corporation (checked by the build) |
| Offline Setup.exe | **Not tested** | Requires Microsoft's standalone runtime installers in `installer\redist` |
| Code signing | **Not tested** | No certificate available (none created, by design) |

## 2. Automated unit tests

**111 passed, 0 failed** (`dotnet test`, net48, xUnit). Covered: URL normalisation (13 accepted,
10 rejected forms), scheme safety, credential detection, log redaction, config round-trip/defaults/
damaged data/clamping, layout maths (letterbox, pillarbox, shared edges, zoom incl. DPI), size
presets, zoom steps, id generation and duplicate detection, error mapping and wording, local site
resolution and traversal protection, broad-folder refusal, packaging round-trip, zip-slip
rejection, XML packaging, trust store, settings persistence and damaged settings file.

## 3. Test website in Chromium

`TestWebsite\index.html` served over HTTP and loaded in a Chromium browser (Claude's built-in
browser pane, not WebView2-in-PowerPoint): **19 pass, 0 fail, 3 manual** (button, text input,
dropdown need a person), Service Worker = *info* (registration not permitted in that context).
Renderer reported: ANGLE / Direct3D 11 on NVIDIA GeForce RTX 3070.

## 4. Integration in real PowerPoint

| Scenario | Result | Evidence |
|---|---|---|
| Add-in registration read by PowerPoint | **Partial** | Registry verified. An elevated PowerPoint (started from an elevated automation session) does not load per-user COM add-ins: confirmed Windows behaviour, documented. |
| All scenarios of `tests\Integration\Run-IntegrationTests.ps1` | **Not tested yet** | Needs PowerPoint closed and an unelevated run; awaiting the user's go-ahead because it opens PowerPoint windows on screen. |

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
