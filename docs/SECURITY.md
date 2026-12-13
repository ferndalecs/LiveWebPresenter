# Security

LiveWeb Presenter runs real websites inside PowerPoint. Its design goal is that a page inside
PowerPoint has **no more power than the same page in Microsoft Edge**, and that presentations do
not leak secrets.

## Browser protections kept intact

- TLS certificate validation is never bypassed: certificate errors cancel the load
  (`ServerCertificateErrorDetected` → *Cancel*) and show an explanation.
- Chromium's sandbox, site isolation, same-origin policy, CORS, CSP and security headers are left
  untouched. No command-line switch weakens them; the only switch used is `--autoplay-policy`.
- No host objects, no web messaging: `AreHostObjectsAllowed = false`, `IsWebMessageEnabled = false`.
  Pages cannot call into PowerPoint, the add-in or the file system.
- DevTools and browser accelerator keys (print, save, view source) are disabled.

## Navigation rules

- Insertable: `http` and `https` only. Local content only through the virtual host mapping.
- Navigable inside pages: `http`, `https`, `about:blank`, `blob`, `data`. Always blocked:
  `javascript`, `file`, `vbscript`, `ms-msdt`, `search-ms`, `ms-officecmd`, Office URI schemes,
  `edge`, `chrome`, `view-source`, `devtools` and others (see `Security/UrlSafety.cs`).
- Links that launch other applications (`mailto:`, `ms-teams:`, …) are cancelled during
  presentations.
- Pop-ups: sign-in style windows open in a small owned window that keeps `window.opener`; other
  new-window requests open in the same view. Configurable (same view / external browser / block).
- Downloads are cancelled unless the user allows them in Settings.
- Camera, microphone, location, notifications and other permissions are **not** granted
  automatically: WebView2's standard permission prompt asks the user.

## Local websites

- A local folder is exposed at `https://lwp-<hash>.liveweb.example/` with
  `CoreWebView2HostResourceAccessKind.DenyCors`; paths outside the folder are unreachable.
- Single HTML files must be in their own folder; Desktop, Documents, Downloads, the profile root,
  drive roots and system folders are refused.
- Embedded packages are unpacked with zip-slip protection, file-count and size limits
  (`Services/SitePackager.cs`, unit tested).

## Secrets and privacy

- Cookies, local storage, cache and sign-ins live only in `%LOCALAPPDATA%\LiveWebPresenter\BrowserData`
  (the user's profile). They are never written into presentations. *Settings → Clear browsing data*
  removes them.
- The presentation stores only each object's address and display settings. Addresses that look
  like they contain credentials or tokens (`user:pass@`, `access_token=`, JWTs, signed URLs…)
  trigger a warning before insertion.
- Password autosave is disabled.
- Diagnostic logging is **off** by default. When on, URLs are redacted (`UrlRedactor`: query and
  fragment values removed, user info removed, long path segments shortened). Page contents,
  cookies and passwords are never logged.

## Unfamiliar presentations

Before live content loads, sources not yet trusted on this computer are listed with
*Allow and remember*, *Allow this time* and *Don't load*. Content the user inserted personally is
trusted automatically. Declined content shows only its preview picture.

## Automation interface

`COMAddIn.Object` offers insertion and status for scripts that already automate PowerPoint (same
user). Running script inside pages (used by the integration tests) is only possible when
`HKCU\Software\LiveWebPresenter\EnableTestHooks = 1`; it is off on normal installations.

## Installation

Per-user MSI, no elevation, no custom actions. The WebView2 runtime comes only from Microsoft's
signed installer; the build verifies its Authenticode signature. The project does not ship or
create signing certificates; see the developer guide for production code signing.

## Reporting issues

Report vulnerabilities privately to the maintainers of your distribution of this project, not in
public issue trackers.
