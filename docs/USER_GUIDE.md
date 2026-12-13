# LiveWeb Presenter — User Guide

## 1. Insert a website

1. Go to the slide (Normal view) and open the **LiveWeb** tab.
2. Select **Insert Web Page**.
3. Type or paste an address. `www.example.com` becomes `https://www.example.com/`; local and
   intranet names such as `localhost:3000` or `intranet/wiki` use `http://`. Complete addresses
   with query strings (`?a=1`) and fragments (`#section`) are kept exactly.
4. Select **Preview** (or press Enter). The preview shows the page at the size it will have on the
   slide. You can sign in to the site here if it needs it.
5. Select **Insert**. The page is added in the middle of the slide at 16:9, with a picture of the
   page as its preview.

If the address contains something that looks like a password, access key or sign-in token, a
yellow warning explains that the address will be stored inside the presentation.

## 2. Insert a local website

**Insert Local Website** → **Choose folder…** → pick the folder with `index.html` (or another
`.html` start page). Relative links, ES modules, `fetch()` of JSON files, fonts, images, audio and
video in that folder all work, because the folder is served from a private https address
(`https://lwp-….liveweb.example/`). Nothing outside the folder is reachable.

- **Embed the website in the presentation** (on by default) stores a compressed copy inside the
  `.pptx`, up to 25 MB, so it works on another computer. When the original folder exists, the
  original is used (so your edits show up); otherwise the embedded copy is.
- **Choose HTML file…** works for a single page, but the file must be in a folder of its own:
  the page can read every file in its folder, so broad folders such as Desktop, Documents or
  Downloads are refused.
- Online websites cannot be made available offline automatically.

## 3. Arrange it on the slide

The web page is an ordinary PowerPoint shape: move it, resize it with the handles, align it,
copy/paste it, duplicate it, put several on one slide, or duplicate the whole slide. Each object
keeps its own address and settings.

**Size** menu: *Fit to Slide*, *Fit to Width* (keeps proportions), *Reset Size* (16:9, centred).
**Page Zoom** menu: make the website's content larger or smaller inside its frame.

By default, the page is **scaled with the slide**: it lays out as if the object were shown at
100% and is then scaled, so it looks the same in editing view, on a laptop and on a 4K projector.

## 4. Use it live while editing

Double-click the web page (or **Activate**, or right-click → *Activate Live Web Page*). The live
page appears exactly over the object. Click elsewhere on the slide, press **Esc**, or select
**Deactivate** to return to editing. **Capture Preview** takes a new picture of the page.

## 5. Present

Start the slide show as usual. When a slide with a web page appears, the page shows its preview
picture for a moment and then becomes live. It hides as soon as you go to another slide.

| You want to… | Do this |
|---|---|
| Use the website | Click inside it, scroll, type |
| Next / previous slide while using a page | Move the mouse: a small bar appears at the bottom of the page with **‹ Previous**, the slide number, **Next ›** and **✕ End show**. It hides itself after a few seconds. |
| Use a presentation clicker | It just works: **Page Down / Page Up** change slides even while the page has the keyboard (arrow keys stay with the page, for games and forms) |
| Give the keyboard back to PowerPoint | Press **Esc** once, or click the slide outside the page |
| End the show | **Esc** twice, or **✕** on the bar |
| Show a video full screen | Use the video's own full-screen button; it fills the slide show window |

Loading problems are explained on the object with **Retry**, **Open in browser** and **Show saved
preview**. The rest of the presentation is never affected.

## 6. Sound and video

- Pages may play sound. Sound and video **stop when you leave the slide** (per-object setting).
- **Mute / Unmute** on the ribbon set whether the selected object starts with sound.
- By default pages may start sound without a click ("Let pages play sound and video without a
  click first" in Settings). If you turn that off, the browser's normal autoplay rule applies, and a
  small hint asks you to click inside the page once when a page is waiting for that.

## 7. Advanced settings (per web page)

Open **Edit** → **Advanced settings**.

| Setting | Default | Meaning |
|---|---|---|
| Start automatically during the slide show | On | Off shows a *Load live page* button instead |
| Start muted | Off | Start without sound |
| Allow audio | On | Off: never any sound |
| Stop audio when leaving the slide | On | Pause media and mute when another slide appears |
| Refresh each time the slide appears | Off | Reload whenever you come back |
| Remember website state between slides | On | Keep scroll position, inputs and game state |
| Show navigation controls | Off | Back / Forward / Reload / Home / Open in browser bar |
| Allow scrolling | On | Off hides the page's scroll bars |
| Enable interaction | On | Off makes the page display-only |
| Fit to slide during the slide show | Off | The live page covers the whole slide |
| Use a preview image when inactive | On | Show the captured picture while loading |
| Scale page with the slide | On | Same look on every screen size |
| Browser zoom (%) | 100 | Content size inside the frame |
| Loading timeout (seconds) | 30 | When to report "taking too long" |

## 8. Settings (all presentations)

**LiveWeb → Settings**: sound/autoplay, preloading the next slide's pages, Esc behaviour, how
many pages stay in memory, pop-ups (sign-in windows / same frame / your browser / block),
downloads, trusted sources, **Clear browsing data** (signs you out of all sites), and the
diagnostic log.

## 9. Sharing presentations

- People **without** LiveWeb Presenter see the preview picture; in their slide show, clicking it
  opens the website in their browser.
- People **with** it are asked before live content from unfamiliar sources loads.
- Your sign-ins are never stored in the presentation; viewers sign in themselves.
