# Architecture

## 1. Decision summary

| Question | Decision | Why |
|---|---|---|
| Add-in model | **Shared COM add-in** (`IDTExtensibility2` + `IRibbonExtensibility`), C#, .NET Framework 4.8 | Supported by every desktop PowerPoint from 2010 to Microsoft 365, 32- and 64-bit. Unlike VSTO, it needs no VSTO runtime, no ClickOnce manifest signing and no Visual Studio Office workload to build. Office Web Add-ins (Office.js) cannot host a native browser over the slide show, so they cannot meet the slide show requirement. |
| Browser engine | **Microsoft Edge WebView2** (Evergreen runtime), SDK 1.0.4370.26 | Chromium engine maintained and patched by Microsoft; supported on Windows 10/11; usable from .NET Framework 4.6.2+. |
| How the page appears on a slide | **Native child window** of PowerPoint's window, placed over a normal rectangle shape | PowerPoint cannot host arbitrary native controls as slide objects without ActiveX (excluded by the requirements). A child window moves, clips and minimises with its parent, cannot float over other apps or appear on another monitor, and has no title bar or border. |
| Content loading | Top-level WebView2 navigation; local folders via `SetVirtualHostNameToFolderMapping` | Not an iframe, so sites that forbid framing (`X-Frame-Options`, `frame-ancestors`) still load. Virtual hosting gives local sites a real https origin (modules, fetch, workers, fonts work) limited to one folder. |
| Persistence | Shape **tags** (JSON per object) + **custom XML parts** for embedded local sites | Tags survive save/reopen, copy/paste, duplicate slide and moving slides between presentations, in .pptx/.pptm/.ppsx. |
| UI | Windows Forms | Ships with .NET Framework; hosts the WebView2 WinForms control; no extra dependencies in PowerPoint's process. |
| Installer | WiX 5: per-user MSI + Burn `Setup.exe` | No admin rights; Burn chains Microsoft's WebView2 installer; standard repair/uninstall. |

## 2. Feasibility findings (verified on this machine unless noted)

- **Toolchain:** builds with only the .NET SDK (SDK-style projects targeting `net48`). The Office
  primary interop assemblies are referenced from the GAC with *Embed Interop Types*, so nothing
  Office-specific is redistributed. `IDTExtensibility2` is declared in source with its original IID.
- **COM activation and elevation (verified):** Windows ignores per-user (HKCU) COM registrations in
  elevated processes. PowerPoint started *as administrator* therefore does not load a per-user
  add-in. Normal PowerPoint runs unelevated, so per-user registration works; this is documented.
- **Registry views:** 32-bit Office reads `HKCU\Software\Classes\Wow6432Node\CLSID`, 64-bit reads
  `HKCU\Software\Classes\CLSID`. The (x64) MSI writes both explicitly.
- **IDTExtensibility2 marshalling (verified, crash found and fixed):** the `custom` parameter must be
  `[In, MarshalAs(SafeArray, VT_VARIANT)] ref Array`. Without the attribute the CLR fails fatally when
  PowerPoint calls `OnConnection`; as `object[]` it fails because PowerPoint passes a 1-based array.
  The declaration was checked against Microsoft's type library (`MSADDNDR.OLB`).
- **Threading (verified):** calls from other processes into .NET COM objects arrive on COM worker
  threads, so the automation interface marshals every call to PowerPoint's UI thread.
- **Window classes (verified, PowerPoint 2021):** main window `PPTFrameClass` → `MDIClient` →
  `mdiClass` (the slide editing area; older builds use a `paneClassDC` child). The slide show window
  is also an `mdiClass` window; in a windowed show PowerPoint reserves width for an Office-drawn
  `NUIScrollbar` and centres the slide in the rest, which the placement accounts for.
- **Shutdown (verified):** wrappers on PowerPoint objects are released after a show ends and when a
  presentation closes; otherwise PowerPoint can keep running invisibly after it is closed.
- **Mixed DPI (verified, bug found and fixed):** PowerPoint's thread and editing windows are system
  DPI aware, but the full-screen slide show window is per-monitor aware. Windows scales coordinates
  for calls made in the "wrong" context, so on a monitor whose scaling differs from the primary the page
  was clipped to 80%. All geometry (client rectangles, SetWindowPos of the surface and its children,
  WebView2 controller bounds) is now done inside `DpiScope.MatchWindow(target)`, and the surface lays
  out its children natively instead of with WinForms docking.
- **Child windows and DPI:** a child window must share its parent's DPI awareness. Surfaces are
  created inside a `DpiScope` matching the PowerPoint window (`GetWindowDpiAwarenessContext`), so
  coordinates are device pixels in the parent's client space on every monitor and scaling.

## 3. Components

```
PowerPoint ──COM──> Connect (IDTExtensibility2, IRibbonExtensibility)
                       │
                       ├── Ribbon ───────────── commands ───────────┐
                       ├── AutomationApi (COMAddIn.Object, tests)    │
                       └── AddInController <───────────────────────┘
                              │  PowerPoint events: SlideShowBegin/NextSlide/End,
                              │  WindowSelectionChange, WindowBeforeDoubleClick, BeforeSave, …
                              ├── EditingSession  ── BrowserSurface (child of slide pane "paneClassDC")
                              └── SlideShowSession (one per slide show window)
                                      └── BrowserSurface × n (children of the show window)
BrowserSurface = UserControl(WS_CHILD) ⊃ Panel ⊃ CoreWebView2Controller
               + StatusOverlay (loading / error / start) + NavigationBar + toasts
BrowserEnvironment = one shared CoreWebView2Environment, profile in %LOCALAPPDATA%\LiveWebPresenter\BrowserData
Core library (no Office, unit tested): Models, URL normalisation & safety, layout maths,
                                       local sites, packaging, settings, logging, trust store
```

### Slide show

1. `SlideShowBegin`: duplicate ids are fixed, unfamiliar sources trigger the trust prompt, a
   `SlideShowSession` is created for the show window (`SlideShowWindow.HWND`).
2. `SlideShowNextSlide`: a generation counter cancels stale work. Pages from other slides are hidden
   **first**, then this slide's pages are placed and shown, then the next slide's pages are
   preloaded (hidden, muted). Least-recently-used hidden pages beyond the limit are released.
3. Placement: PowerPoint scales the slide to fit the window and centres it, so
   `LayoutMath.MapToLetterboxedSlide` maps shape points to client pixels exactly as PowerPoint does.
4. Window moves, resizes, monitor/DPI changes and minimise/restore arrive through `SetWinEventHook`
   (event-driven). A 300 ms check covers what PowerPoint raises no event for: black/white screen,
   the "end of slide show" screen, and a window that disappears without `SlideShowEnd`.
5. `SlideShowEnd` (or the window being destroyed): every surface is closed and disposed.

### Editing view

`EditingSession` places one live surface over the selected shape using
`DocumentWindow.PointsToScreenPixelsX/Y`, as a child of the slide pane, which clips it to the pane.
PowerPoint raises no zoom or scroll events, so while a page is active (only then) its position
is re-checked every 150 ms. Selecting anything else, changing slide or view, Esc, or switching
windows deactivates it, so the live page never blocks normal editing.

### Audio and state when leaving a slide

`HideSurface`: controller hidden → muted (`CoreWebView2.IsMuted`) → `<video>/<audio>` paused →
either suspended (`TrySuspendAsync`, state kept) or navigated to `about:blank` (state reset),
according to the object's settings. Returning resumes and restores the user's mute choice.

### Error handling and recovery

Navigation failures are mapped from `CoreWebView2WebErrorStatus` to friendly messages
(`ErrorCatalog`). A load timeout shows "taking too long" with *Keep waiting*. `ProcessFailed`:
browser-process exit resets the shared environment and the surface recreates its controller;
renderer exit/unresponsive reloads. One recovery happens automatically during a show. All
PowerPoint callbacks are wrapped so an exception can't take PowerPoint down.

## 4. Known limitations (by design or platform)

| Area | Limitation | Mitigation |
|---|---|---|
| Z-order | The live page is a window, so it is always **above** other slide content (overlapping shapes, text over the page). | Place the web page where nothing should cover it. In editing view, the preview picture participates normally in z-order. |
| Rotation, 3-D, cropping, effects | The live page is always upright and rectangular. Rotation is ignored while live. | The preview picture keeps the shape's formatting when not live. |
| Animations and transitions | Entrance/exit animations of the web page shape and slide transitions are not applied to the live page; it appears when the slide starts and disappears when it ends. | During transitions the preview picture is what animates. Use "Start automatically" off for a click-to-start page. |
| Groups | Web pages inside groups are found and shown, using their position on the slide. | — |
| Hidden shapes | Shapes hidden in the Selection Pane are not shown live. | — |
| Zoom/scroll in editing view | Tracked at 150 ms while active (no PowerPoint events exist). | Only while a page is active. |
| PowerPoint run as administrator | Per-user add-in not loaded (Windows rule). | Run PowerPoint normally, or deploy per-machine (see DEVELOPER_GUIDE). |
| Slide show recording / export to video | Exports and recordings contain the preview picture, not the live page. | Capture Preview before exporting. |
| Embedded local sites | 25 MB compressed limit; online sites cannot be embedded. | Link to the folder instead. |
| Keyboard | While a page has focus, keys go to the page; Esc returns focus (and still reaches the page). | Click outside the page to give PowerPoint the keyboard. |
| Autoplay with sound | Allowed by default via Chromium's `--autoplay-policy`; when disabled, pages may need a click first. A hint says so; the add-in never claims sound is enabled when it isn't. | Settings → sound option (takes effect after restarting PowerPoint). |
| PowerPoint for the web / Mac | Not supported (Windows COM add-in). | — |
