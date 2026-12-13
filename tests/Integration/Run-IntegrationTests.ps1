<#
.SYNOPSIS
  Automated integration tests in real PowerPoint. Drives PowerPoint through COM and the add-in's
  automation object, and records Pass / Fail / Skipped per scenario with evidence.

.DESCRIPTION
  Requirements: LiveWeb Presenter registered for this user (installer or scripts\register-dev.ps1 -DevMode,
  which also enables the test hooks), PowerPoint closed, and this script run UNELEVATED
  (from an elevated prompt use:  explorer.exe "<repo>\tests\Integration\run-integration.cmd").

  The slide show runs in a window by default. -FullScreen adds full-screen and Presenter View runs,
  which take over the display(s) for about a minute.

  Results: tests\Integration\results\integration-results.json and .md, plus window screenshots
  (only PowerPoint's own windows are captured).
#>
param(
    [switch]$FullScreen,
    [string]$PublicUrl = "https://example.com/",
    [switch]$SkipPublic
)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "Common.ps1")
$out = Join-Path $PSScriptRoot "results"
New-Item -ItemType Directory -Force $out | Out-Null
Start-Transcript -Path (Join-Path $out "integration.log") -Force | Out-Null

$results = New-Object System.Collections.Generic.List[object]
function Record([string]$name, [string]$status, [string]$detail) {
    $results.Add([pscustomobject]@{ Scenario = $name; Status = $status; Detail = $detail })
    Write-Host ("[{0}] {1} - {2}" -f $status.ToUpper(), $name, $detail)
}
function Test-Step([string]$name, [scriptblock]$body) {
    try {
        $r = & $body
        if ($r -is [array]) { $r = $r[-1] }
        if ($r -and $r.StartsWith("SKIP:")) { Record $name "Skipped" $r.Substring(5).Trim() }
        else { Record $name "Pass" ([string]$r) }
    } catch { Record $name "Fail" ($_.Exception.Message + " @ " + ($_.ScriptStackTrace -split "`n")[0]) }
}
function Assert([bool]$cond, [string]$msg) { if (-not $cond) { throw $msg } }
function State { $script:api.GetState() | ConvertFrom-Json }
function Show-Surfaces { @((State).Surfaces | Where-Object { $_.Mode -eq "slideshow" }) }
# With "scale with slide", the page lays out at the shape's width in CSS pixels (points x 4/3),
# whatever the screen, scaling or monitor. A wrong value means content drawn at the wrong size.
# WebView2's outer window must be exactly as large as the surface; if it is smaller, the page is
# clipped (happened on a monitor whose scaling differs from the primary one before the DPI fix).
function Assert-NotClipped($surface) {
    $sizes = [regex]::Matches($surface.Windows, '(\w[\w ]*?)=-?\d+,-?\d+ (\d+)x(\d+)')
    $surf = $sizes | Where-Object { $_.Groups[1].Value -eq "surface" } | Select-Object -First 1
    $outer = $sizes | Where-Object { $_.Groups[1].Value -eq "Chrome_WidgetWin_0" } | Select-Object -First 1
    Assert ($surf -and $outer) "window diagnostics missing: $($surface.Windows)"
    Assert ($surf.Groups[2].Value -eq $outer.Groups[2].Value -and $surf.Groups[3].Value -eq $outer.Groups[3].Value) "WebView2 window $($outer.Groups[2].Value)x$($outer.Groups[3].Value) inside surface $($surf.Groups[2].Value)x$($surf.Groups[3].Value)"
    return "$($outer.Groups[2].Value)x$($outer.Groups[3].Value)"
}

function Assert-Viewport([string]$id, [double]$shapeWidthPts) {
    $w = [double](Invoke-PageScript $api $id "window.innerWidth")
    $expected = $shapeWidthPts * 4 / 3
    Assert ([math]::Abs($w - $expected) / $expected -lt 0.03) "page viewport $w CSS px, expected about $([math]::Round($expected))"
    return $w
}

$repo = Resolve-Path (Join-Path $PSScriptRoot "..\..")
$testSite = Join-Path $repo "TestWebsite"
$work = Join-Path $env:TEMP ("lwp-it-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Force $work | Out-Null

try {
    # ---------------------------------------------------------------------------------------
    Test-Step "Add-in loads in PowerPoint" {
        $script:ppt, $script:api = Connect-PowerPointWithAddIn
        "PowerPoint $($ppt.Version) build $($ppt.Build); add-in $($api.GetVersion()); WebView2 $($api.GetWebView2RuntimeVersion())"
    }
    if (-not $api) { throw "Add-in not available; remaining tests cannot run." }

    $pres = Register-TestPresentation $ppt.Presentations.Add(-1)
    1..4 | ForEach-Object { $null = $pres.Slides.Add($_, 12) }   # four blank slides
    $pres.Slides(3).Shapes.AddTextbox(1, 40, 40, 600, 60).TextFrame.TextRange.Text = "Slide 3: no web page"

    Test-Step "Insert local website (embedded)" {
        $script:localId = $api.InsertLocalWebsite($pres, 1, $testSite, $true, "")
        $shape = $pres.Slides(1).Shapes($pres.Slides(1).Shapes.Count)
        Assert ($shape.Tags.Item("LIVEWEB_ID") -eq $localId) "tag id mismatch"
        Assert ($pres.CustomXMLParts.SelectByNamespace("urn:liveweb-presenter:package:v1").Count -eq 1) "package not embedded"
        "id $localId; package embedded as custom XML part"
    }

    Test-Step "Insert public website" {
        if ($SkipPublic) { return "SKIP: -SkipPublic" }
        $script:publicId = $api.InsertWebPage($pres, 2, $PublicUrl, '{"startMuted":true}')
        $cfg = $pres.Slides(2).Shapes(1).Tags.Item("LIVEWEB_CONFIG") | ConvertFrom-Json
        Assert ($cfg.url -eq $PublicUrl) "stored url $($cfg.url)"
        Assert ($cfg.startMuted -eq $true) "options not applied"
        "id $publicId, url stored, startMuted honoured"
    }

    Test-Step "Fallback for computers without the add-in (link, alt text, preview fill)" {
        $s = $pres.Slides(2).Shapes(1)
        if ($SkipPublic) { $s = $pres.Slides(1).Shapes(1) }
        $link = $s.ActionSettings(1).Hyperlink.Address
        Assert ($s.Fill.Type -eq 6) "fill type $($s.Fill.Type) is not a picture"
        Assert ($s.AlternativeText -match "Live web page") "alt text missing"
        if (-not $SkipPublic) { Assert ($link -eq $PublicUrl) "hyperlink '$link'" }
        "picture fill; alt text set; click-through link '$link'"
    }

    # ---------------------------------------------------------------------------------------
    Test-Step "Duplicate slide gets a new id" {
        $dup = $pres.Slides(1).Duplicate()
        $n = $api.FixDuplicateIds($pres)
        $ids = @($pres.Slides(1).Shapes(1).Tags.Item("LIVEWEB_ID"), $dup.Item(1).Shapes(1).Tags.Item("LIVEWEB_ID"))
        Assert ($n -ge 1) "no duplicate detected"
        Assert ($ids[0] -ne $ids[1]) "ids still equal"
        $dup.Item(1).Delete()
        "copy re-identified ($($ids[1])); settings copied with it"
    }

    Test-Step "Copy web page to another presentation" {
        $other = Register-TestPresentation $ppt.Presentations.Add(-1)
        $null = $other.Slides.Add(1, 12)
        $pres.Slides(1).Shapes(1).Copy()
        Start-Sleep -Milliseconds 500
        $null = $other.Slides(1).Shapes.Paste()
        $copied = $other.Slides(1).Shapes(1)
        Assert ($copied.Tags.Item("LIVEWEB") -eq "1") "tags lost on paste"
        $file = Join-Path $work "copy-target.pptx"
        $other.SaveAs($file)   # save triggers re-embedding of the local website package
        $parts = $other.CustomXMLParts.SelectByNamespace("urn:liveweb-presenter:package:v1").Count
        $other.Close()
        Assert ($parts -eq 1) "package not carried over ($parts parts)"
        "settings travelled with the shape; embedded website copied on save"
    }

    # ---------------------------------------------------------------------------------------
    Test-Step "Save, close and reopen (.pptx)" {
        $file = Join-Path $work "roundtrip.pptx"
        $pres.SaveAs($file)
        $pres.Close()
        $script:pres = Register-TestPresentation $ppt.Presentations.Open($file)
        $cfg = $pres.Slides(1).Shapes(1).Tags.Item("LIVEWEB_CONFIG") | ConvertFrom-Json
        Assert ($pres.Slides(1).Shapes(1).Tags.Item("LIVEWEB_ID") -eq $localId) "id changed"
        Assert ($cfg.kind -eq 1) "kind $($cfg.kind)"
        "config and id restored from $([IO.Path]::GetFileName($file))"
    }

    Test-Step "Save as slide show (.ppsx) and macro-enabled (.pptm)" {
        foreach ($fmt in @(@{ Ext = "ppsx"; Code = 28 }, @{ Ext = "pptm"; Code = 25 })) {
            $f = Join-Path $work ("roundtrip." + $fmt.Ext)
            $pres.SaveCopyAs($f, $fmt.Code)
            $p2 = Register-TestPresentation $ppt.Presentations.Open($f, -1, 0, 0)   # read-only, untitled, no window
            $ok = $p2.Slides(1).Shapes(1).Tags.Item("LIVEWEB_ID") -eq $localId
            $p2.Close()
            Assert $ok "tags missing in .$($fmt.Ext)"
        }
        "tags preserved in .ppsx and .pptm"
    }

    # ---------------------------------------------------------------------------------------
    $settings = $pres.SlideShowSettings
    $settings.ShowType = 2            # windowed (ppShowTypeWindow)
    $settings.StartingSlide = 1
    $settings.EndingSlide = $pres.Slides.Count
    $settings.RangeType = 2
    $show = $settings.Run()

    Test-Step "Slide show: local website appears live on its slide" {
        Assert (Wait-Until { @(Show-Surfaces | Where-Object { $_.Id -eq $localId -and $_.Shown -and $_.Loaded }).Count -eq 1 } 25) "not shown+loaded: $($api.GetState())"
        $s = Show-Surfaces | Where-Object { $_.Id -eq $localId }
        Assert ($s.Visible) "window not visible"
        $script:showHwnd = [long]$s.Parent
        $cls = [LwpWin]::ClassOf([IntPtr]$showHwnd)
        Assert ($cls -in "screenClass", "mdiClass", "paneClassDC") "parent window class '$cls'"
        "child of the slide show window ($cls); $($s.Width)x$($s.Height) px at ($($s.X),$($s.Y)); zoom $($s.Zoom)"
    }

    Test-Step "Slide show: position matches the shape (letterboxing)" {
        $s = Show-Surfaces | Where-Object { $_.Id -eq $localId }
        $shape = $pres.Slides(1).Shapes(1)
        $ratioShape = $shape.Width / $shape.Height
        $ratioSurface = $s.Width / $s.Height
        Assert ([math]::Abs($ratioShape - $ratioSurface) -lt 0.02) "aspect $ratioSurface vs $ratioShape"
        Save-WindowScreenshot $showHwnd (Join-Path $out "show-local-site.png")
        $vw = Assert-Viewport $localId $shape.Width
        $px = Assert-NotClipped (Show-Surfaces | Where-Object { $_.Id -eq $localId })
        "WebView2 fills the surface ($px device px); aspect ratio matches ($([math]::Round($ratioSurface,3))); page viewport $vw CSS px; screenshot show-local-site.png"
    }

    Test-Step "Test website feature checks (inside PowerPoint)" {
        Start-Sleep -Seconds 4
        $json = Invoke-PageScript $api $localId "JSON.stringify({s: window.__liveWebSummary, r: window.__liveWebResults})"
        $data = ($json | ConvertFrom-Json) | ConvertFrom-Json
        $fails = @($data.r.PSObject.Properties | Where-Object { $_.Value.status -eq "fail" } | ForEach-Object { "$($_.Name): $($_.Value.detail)" })
        $data | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $out "testsite-results.json")
        Assert ($fails.Count -eq 0) ("failed: " + ($fails -join "; "))
        "$($data.s.pass) passed, $($data.s.fail) failed, $($data.s.manual) manual (details in testsite-results.json)"
    }

    Test-Step "High-resolution preview has the same content as the screen" {
        $cmp = Join-Path $out "capture-compare"
        New-Item -ItemType Directory -Force $cmp | Out-Null
        Remove-Item (Join-Path $cmp "*.png") -ErrorAction SilentlyContinue
        $token = $api.StartCaptureCompare($localId, $cmp)
        $null = Wait-Until { [bool]$api.GetResult($token) } 30
        Assert ($api.GetResult($token) -eq "true") "capture failed: $($api.GetResult($token))"
        $native = [System.Drawing.Bitmap]::FromFile((Join-Path $cmp "native.png"))
        $hires = [System.Drawing.Bitmap]::FromFile((Join-Path $cmp "hires.png"))
        try {
            $hw = $hires.Width; $nw = $native.Width
            Assert ($hw -ge 2000) "high-resolution picture only $hw px wide"
            Assert ([math]::Abs($hires.Width / $hires.Height - $native.Width / $native.Height) -lt 0.03) "aspect ratio differs ($($hires.Width)x$($hires.Height) vs $($native.Width)x$($native.Height))"
            # Scale the high-resolution picture down to the screen capture's size and compare pixels.
            $small = New-Object System.Drawing.Bitmap $native.Width, $native.Height
            $g = [System.Drawing.Graphics]::FromImage($small)
            $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
            $g.DrawImage($hires, 0, 0, $native.Width, $native.Height); $g.Dispose()
            $sum = 0.0; $n = 0
            for ($y = 2; $y -lt $native.Height - 2; $y += 6) { for ($x = 2; $x -lt $native.Width - 2; $x += 6) {
                $a = $native.GetPixel($x, $y); $b = $small.GetPixel($x, $y)
                $sum += ([math]::Abs($a.R - $b.R) + [math]::Abs($a.G - $b.G) + [math]::Abs($a.B - $b.B)) / 3; $n++ } }
            $small.Dispose()
            $diff = [math]::Round($sum / $n, 1)
            # Animations on the test page (clock, canvas) differ slightly between the two captures.
            Assert ($diff -lt 15) "high-resolution picture does not match the screen (mean difference $diff/255)"
            "hires $($hires.Width)x$($hires.Height) vs screen $($native.Width)x$($native.Height); mean pixel difference $diff/255"
        } finally { $native.Dispose(); $hires.Dispose() }
    }

    Test-Step "Audio plays on the slide" {
        $null = Invoke-PageScript $api $localId "(function(){var a=document.getElementById('mp3');a.loop=true;a.currentTime=0;return a.play().then(()=>'playing',e=>'blocked:'+e.message);})()"
        Assert (Wait-Until { (Show-Surfaces | Where-Object { $_.Id -eq $localId }).PlayingAudio } 8) "IsDocumentPlayingAudio stayed false"
        "WebView2 reports audio playing"
    }

    Test-Step "Next slide hides the page and stops its audio" {
        $show.View.GotoSlide(2)
        Start-Sleep -Seconds 2
        $s = Show-Surfaces | Where-Object { $_.Id -eq $localId }
        Assert (-not $s.Shown -and -not $s.Visible) "still shown"
        Assert ($s.Muted) "not muted while hidden"
        $paused = Invoke-PageScript $api $localId "document.getElementById('mp3').paused"
        Assert (Wait-Until { -not (Show-Surfaces | Where-Object { $_.Id -eq $localId }).PlayingAudio } 6) "still reports audio"
        "hidden, muted, media paused=$paused"
    }

    Test-Step "Public website shows live (slide 2)" {
        if ($SkipPublic) { return "SKIP: -SkipPublic" }
        Assert (Wait-Until { @(Show-Surfaces | Where-Object { $_.Id -eq $publicId -and $_.Shown -and ($_.Loaded -or $_.Error) }).Count -eq 1 } 30) "never finished loading"
        $s = Show-Surfaces | Where-Object { $_.Id -eq $publicId }
        Save-WindowScreenshot $showHwnd (Join-Path $out "show-public-site.png")
        Assert ($s.Loaded) "error: $($s.Error)"
        "loaded $($s.Url), muted=$($s.Muted)"
    }

    Test-Step "Return to previous slide keeps website state" {
        $show.View.GotoSlide(1)
        Assert (Wait-Until { (Show-Surfaces | Where-Object { $_.Id -eq $localId }).Shown } 10) "not shown again"
        $s = Show-Surfaces | Where-Object { $_.Id -eq $localId }
        $loads = Invoke-PageScript $api $localId "localStorage.getItem('liveweb-test')"
        Assert ($s.Navigations -eq 1) "page was reloaded ($($s.Navigations) navigations)"
        "same page instance (1 navigation); page-load counter $loads"
    }

    Test-Step "Slide controls: bar appears, Next button changes slide" {
        Assert ($api.SlideShowControl($localId, "showbar")) "control bar did not appear"
        Assert ((Show-Surfaces | Where-Object { $_.Id -eq $localId }).SlideBar) "bar not reported visible"
        Start-Sleep -Milliseconds 300
        Save-WindowScreenshot $showHwnd (Join-Path $out "slide-bar.png")
        $null = $api.SlideShowControl($localId, "next")
        Assert (Wait-Until { $show.View.CurrentShowPosition -eq 2 } 5) "still on slide $($show.View.CurrentShowPosition)"
        $show.View.GotoSlide(1)
        Assert (Wait-Until { (Show-Surfaces | Where-Object { $_.Id -eq $localId }).Shown } 10) "page not back"
        "bar shown; Next moved to slide 2"
    }

    Test-Step "Clicker key (Page Down) inside the page advances the slide" {
        $null = $api.SlideShowControl($localId, "focus")    # the page has the keyboard, as after clicking into it
        Start-Sleep -Milliseconds 500
        if (-not (Test-PowerPointFocused)) { return "SKIP: PowerPoint is not the focused window, so no keystrokes were sent (verify by hand: Page Down while using a page)" }
        Send-KeyToPowerPoint "{PGDN}"
        Assert (Wait-Until { (Invoke-Com { $show.View.CurrentShowPosition }) -eq 2 } 5) "Page Down did not advance (slide $($show.View.CurrentShowPosition))"
        $show.View.GotoSlide(1)
        Assert (Wait-Until { (Show-Surfaces | Where-Object { $_.Id -eq $localId }).Shown } 10) "page not back"
        "real Page Down keystroke while the page had focus moved to slide 2"
    }

    Test-Step "Rapid slide changes leave only the current slide's page" {
        foreach ($i in 1..12) { $show.View.GotoSlide((($i % 4) + 1)); Start-Sleep -Milliseconds 120 }
        $show.View.GotoSlide(3)
        Start-Sleep -Seconds 2
        $shown = @(Show-Surfaces | Where-Object { $_.Shown -or $_.Visible })
        Assert ($shown.Count -eq 0) "visible on slide 3: $($shown.Id -join ',')"
        $show.View.GotoSlide(1)
        Assert (Wait-Until { @(Show-Surfaces | Where-Object { $_.Visible }).Count -eq 1 } 10) "slide 1 page not back"
        "no page from other slides visible after 12 rapid changes"
    }

    Test-Step "Browser process crash is recovered automatically" {
        $procs = Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" |
            Where-Object { $_.CommandLine -match "LiveWebPresenter\\BrowserData" -and $_.CommandLine -notmatch "--type=" }
        if (-not $procs) { return "SKIP: browser process not found" }
        $procs | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
        Start-Sleep -Seconds 2
        Assert (Wait-Until { $s = Show-Surfaces | Where-Object { $_.Id -eq $localId }; $s.Shown -and $s.Loaded -and -not $s.Error } 30) "not recovered: $($api.GetState())"
        "killed browser process; page reloaded on its own"
    }

    Test-Step "Ending the show removes every browser window" {
        $show.View.GotoSlide(1)
        Assert (Wait-Until { (Show-Surfaces | Where-Object { $_.Id -eq $localId }).Shown } 10) "page not shown"
        $null = $api.SlideShowControl($localId, "end")   # the control bar's End button
        Assert (Wait-Until { (State).SlideShows -eq 0 -and @((State).Surfaces).Count -eq 0 } 10) "left: $($api.GetState())"
        "no slide show surfaces remain"
    }

    Test-Step "Esc twice inside the page ends the slide show" {
        Start-Sleep -Seconds 2
        $esc = Invoke-Com { $settings.Run() }
        try {
            Assert (Wait-Until { @(Show-Surfaces | Where-Object { $_.Id -eq $localId -and $_.Shown -and $_.Loaded }).Count -eq 1 } 25) "page not shown"
            $null = Invoke-Com { $api.SlideShowControl($localId, "focus") }
            Start-Sleep -Milliseconds 500
            if (-not (Test-PowerPointFocused)) { return "SKIP: PowerPoint is not the focused window, so no keystrokes were sent (verify by hand: Esc twice while using a page)" }
            Send-KeyToPowerPoint "{ESC}"
            Start-Sleep -Milliseconds 400
            Send-KeyToPowerPoint "{ESC}"
            Assert (Wait-Until { (State).SlideShows -eq 0 } 8) "show still running"
            "real Esc, Esc keystrokes ended the show"
        } finally {
            try { foreach ($w in @($ppt.SlideShowWindows)) { $w.View.Exit() } } catch { }
            $null = Wait-Until { (State).SlideShows -eq 0 } 5
        }
    }

    if ($FullScreen) {
        foreach ($presenter in $false, $true) {
            $label = if ($presenter) { "Presenter View" } else { "Full-screen slide show" }
            Test-Step $label {
                if ($presenter -and [System.Windows.Forms.Screen]::AllScreens.Count -lt 2) { return "SKIP: needs two monitors" }
                $settings.ShowType = 1
                $settings.ShowPresenterView = $(if ($presenter) { -1 } else { 0 })
                $fs = $settings.Run()
                try {
                    Assert (Wait-Until { @(Show-Surfaces | Where-Object { $_.Id -eq $localId -and $_.Visible -and $_.Loaded }).Count -eq 1 } 25) "not shown"
                    Start-Sleep -Seconds 2
                    $s = Show-Surfaces | Where-Object { $_.Id -eq $localId }
                    Save-WindowScreenshot ([long]$s.Parent) (Join-Path $out ("fullscreen-" + $(if ($presenter) { "presenter" } else { "plain" }) + ".png"))
                    $vw = Assert-Viewport $localId $pres.Slides(1).Shapes(1).Width
                    $px = Assert-NotClipped $s
                    $mon = [System.Windows.Forms.Screen]::FromPoint((New-Object System.Drawing.Point ($s.ScreenX + 5), ($s.ScreenY + 5)))
                    "on monitor $($mon.DeviceName) ($($mon.Bounds.Width)x$($mon.Bounds.Height)); WebView2 fills the surface ($px device px); page viewport $vw CSS px"
                } finally { $fs.View.Exit(); Start-Sleep -Seconds 1 }
            }
        }
    }

    # ---------------------------------------------------------------------------------------
    Test-Step "Editing view: activate and deactivate" {
        $win = $ppt.ActiveWindow
        $win.ViewType = 9
        $win.View.GotoSlide(1)
        $pres.Slides(1).Shapes(1).Select()
        $api.ActivateSelected()
        Assert (Wait-Until { @((State).Surfaces | Where-Object { $_.Mode -eq "editing" -and $_.Visible }).Count -eq 1 } 10) "not activated"
        Start-Sleep -Seconds 3
        $e = (State).Surfaces | Where-Object { $_.Mode -eq "editing" }
        $sx = $win.PointsToScreenPixelsX($pres.Slides(1).Shapes(1).Left)
        $sy = $win.PointsToScreenPixelsY($pres.Slides(1).Shapes(1).Top)
        Save-WindowScreenshot ([long]$ppt.HWND) (Join-Path $out "editing-active.png")
        Assert ([math]::Abs($e.ScreenX - $sx) -le 2 -and [math]::Abs($e.ScreenY - $sy) -le 2) "at ($($e.ScreenX),$($e.ScreenY)) expected ($sx,$sy)"
        $api.Deactivate()
        Assert (@((State).Surfaces).Count -eq 0) "still active"
        "aligned with the shape on screen ($sx,$sy); deactivated cleanly"
    }

    Test-Step "Capture Preview updates the picture" {
        $pres.Slides(1).Shapes(1).Select()
        $token = $api.CaptureSelectedPreview()
        $r = $null
        $null = Wait-Until { $script:r = $api.GetResult($token); [bool]$script:r } 40
        Assert ($script:r -eq "true") "result '$($script:r)'"
        # The picture must be high resolution (it was ~640 px wide from the Insert dialog before 1.0.1).
        $png = Join-Path $env:LOCALAPPDATA ("LiveWebPresenter\Previews\" + $localId + ".png")
        $img = [System.Drawing.Image]::FromFile($png)
        $pw = $img.Width; $ph = $img.Height; $img.Dispose()
        Assert ($pw -ge 2000) "preview only $pw x $ph px"
        "preview captured from the live page at $pw x $ph px"
    }

    Test-Step "Unreachable website shows a friendly error (no blank rectangle)" {
        $badId = $api.InsertWebPage($pres, 4, "https://liveweb-test-nonexistent.invalid/", "")
        $show2 = $settings.Run()
        $show2.View.GotoSlide(4)
        $ok = Wait-Until { $s = Show-Surfaces | Where-Object { $_.Id -eq $badId }; $s -and $s.Error } 30
        $s = Show-Surfaces | Where-Object { $_.Id -eq $badId }
        if ($s) { Save-WindowScreenshot ([long]$s.Parent) (Join-Path $out "show-error.png") }
        $show2.View.Exit()
        Assert $ok "no error reported: $($api.GetState())"
        "error '$($s.Error)' shown on an explanatory overlay; screenshot show-error.png"
    }

} catch {
    Record "Test run" "Fail" $_.Exception.Message
} finally {
    try { foreach ($w in @($ppt.SlideShowWindows)) { $w.View.Exit() } } catch { }
    if ($ppt) { Close-TestPresentations $ppt }
    $results | ConvertTo-Json | Set-Content (Join-Path $out "integration-results.json")
    $md = @("| Scenario | Result | Detail |", "|---|---|---|") + ($results | ForEach-Object { "| $($_.Scenario) | $($_.Status) | $($_.Detail -replace '\|','/') |" })
    $md | Set-Content (Join-Path $out "integration-results.md")
    $pass = @($results | Where-Object Status -eq "Pass").Count
    $fail = @($results | Where-Object Status -eq "Fail").Count
    "INTEGRATION DONE: $pass passed, $fail failed, $(@($results | Where-Object Status -eq 'Skipped').Count) skipped"
    Stop-Transcript | Out-Null
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
