# Compatibility

Legend: **Tested** = verified on real software (see TEST_RESULTS.md) · **Partially tested** ·
**Not tested** = expected to work by design, no machine available · **Failed** · **Unsupported**.

## PowerPoint × architecture

| PowerPoint version | 32-bit | 64-bit |
|--------------------|--------|--------|
| 2021               | Not tested | Not tested (same build family as 2021 LTSC) |
| 2021 LTSC          | Not tested | **Tested** (16.0.14334.21048, Click-to-Run): 23/23 integration scenarios incl. full-screen and Presenter View on two monitors with different scaling; installer install/uninstall |
| 2024               | Not tested | Not tested |
| 2024 LTSC          | Not tested | Not tested |
| Microsoft 365      | Not tested | Not tested |

Why the untested cells are expected to work: all five products are PowerPoint 16.0 builds that
load COM add-ins through the same `HKCU\Software\Microsoft\Office\PowerPoint\Addins` mechanism,
and the add-in uses only object-model members available since PowerPoint 2010
(`SlideShowWindow.HWND`, `DocumentWindow.PointsToScreenPixelsX/Y`, `Shape.Tags`,
`CustomXMLParts`, application events). The same AnyCPU assembly runs in 32-bit and 64-bit
PowerPoint; the matching native `WebView2Loader.dll` is chosen at run time, and the installer
registers both registry views. 32-bit PowerPoint was not available for testing.

## Installation scope

| Installer | Status |
|---|---|
| Per user (HKCU, no admin) | Tested (install, uninstall, reinstall, Setup.exe) |
| All users (HKLM, Program Files, admin) | Tested on this PC incl. elevated PowerPoint; a second user account not tested |

## Windows

| Windows | Status |
|---|---|
| Windows 11 (64-bit) | Development machine: Windows 11 Pro 10.0.26200 — build, unit tests and installer build verified |
| Windows 10 1903+ (64-bit) | Not tested; supported by .NET 4.8 and WebView2 |
| 32-bit Windows 10 | **Unsupported by the installer** (x64 MSI). The add-in itself would run; deploy manually if required. |
| Windows on ARM | Not tested. ARM64 WebView2 loader is shipped; x64/ARM64EC Office not verified. |

## File formats

.pptx, .pptm and .ppsx store objects in shape tags: **tested** (save/reopen .pptx; tags preserved
in .ppsx and .pptm copies). .potx templates: not tested (same mechanism). Legacy .ppt (97–2003) keeps tags but custom XML parts (embedded local websites) are
not supported in that format: use .pptx.

## Displays

| Scenario | Status |
|---|---|
| Windowed ("browsed by an individual") show at 125% scaling | **Tested** — pixel-accurate placement verified from a screenshot |
| Editing view at 125% scaling | **Tested** — live page aligned with the shape |
| Full screen and Presenter View, two monitors (audience on a 100% monitor, primary 125%) | **Tested** — page fills its shape exactly (verified with a capture of the audience monitor) |
| Swapping displays / moving a running show between monitors | Not tested (window events trigger re-placement by design) |
| 4:3 slides | Unit-tested maths only (letterbox/pillarbox) |
