# Troubleshooting

Turn on **LiveWeb → Settings → Write a diagnostic log** to record what happens (no passwords,
cookies or page contents). Logs: `%LOCALAPPDATA%\LiveWebPresenter\Logs`. The script
`scripts\show-diagnostics.ps1` prints registration, files and the end of the log.

| Symptom | Cause | Fix |
|---|---|---|
| No **LiveWeb** tab | Add-in not loaded, disabled by PowerPoint, or (per-user install only) PowerPoint runs as administrator | Start PowerPoint normally, or use the all-users installer. File → Options → Add-ins → *COM Add-ins* → Go → tick LiveWeb Presenter. Check *Disabled Items* in the same Manage list. Reinstall or Repair. |
| PowerPoint says the add-in caused a problem / was disabled | A start-up failure. PowerPoint then records LiveWeb under *Disabled Items* and skips it on later starts, even after the cause is fixed | File → Options → Add-ins → Manage: *Disabled Items* → Go → select LiveWeb Presenter → Enable. `scripts\show-diagnostics.ps1` lists disabled items; `scripts\register-dev.ps1` re-enables LiveWeb (only) for development builds. |
| "Microsoft Edge WebView2 Runtime is missing" | Runtime not installed or removed | Run Setup.exe again, or install the Evergreen runtime from Microsoft. |
| Blank or grey area in editing view | The page is not active; you see the preview picture | Double-click it to activate. Use Capture Preview to refresh the picture. |
| "Website not found" / "No internet connection" | DNS or network problem | Check the connection; Retry. Use *Show saved preview* to continue the talk. |
| "Security certificate problem" | The site's certificate is invalid | Contact the site owner. LiveWeb Presenter never bypasses certificate checks. |
| "Sign-in required" | The site needs a login method that can't appear here | Sign in first in the Insert/Edit preview or in editing view (Activate); sign-ins are remembered. |
| Local website: "files are missing" | The folder was moved, or the presentation was copied without embedding | Edit → choose the folder again and tick *Embed*. |
| No sound | Object muted / *Allow audio* off / autoplay needs a click | Unmute; check Advanced settings; click inside the page once; check Settings → sound option (restart PowerPoint after changing it). |
| Sound continues on another slide | *Stop audio when leaving the slide* turned off for that object | Turn it back on in Advanced settings. |
| Arrow keys scroll the page instead of advancing | The page has keyboard focus (arrows belong to the page) | Use Page Down / your clicker, the control bar (move the mouse), Esc once, or click the slide outside the page. |
| Clicker scrolls the page | *Page Down / Page Up change slides…* is off in Settings | Turn it back on. |
| Live page covers text or shapes | Live pages are always on top while live | Move overlapping content, see Architecture → limitations. |
| Website looks too small/large | Page zoom / scaling | Page Zoom menu, or untick *Scale page with the slide*. |
| A site refuses to load in other embedding tools but works here | Expected: LiveWeb uses top-level navigation, not iframes | — |
| Downloads do nothing | Downloads are off by default | Settings → Allow downloads. |
| "Allow live web content?" appears | The presentation contains sources not yet trusted on this PC | Allow if you trust them; manage the list in Settings. |
| Browser stopped working message | The WebView2 process crashed | Retry (one automatic recovery happens during shows). If repeated, update the WebView2 Runtime and Windows graphics drivers. |
| Pages show at the wrong position after changing display settings | Rare DPI transition | Move the window or go to the next slide and back; report with a log. |
