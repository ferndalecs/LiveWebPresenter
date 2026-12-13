// Entry module: imports the check modules and wires up the interactive cards.
import { check, report } from "./modules/results.js";
import * as media from "./modules/media.js";
import * as graphics from "./modules/graphics.js";
import * as data from "./modules/data.js";

report("modules", "pass", "ES module graph loaded");
document.getElementById("moduleOut").textContent = "Imported 4 modules with import/export";

// External CSS: the probe's border colour comes only from css/styles.css.
const border = getComputedStyle(document.getElementById("cssProbe")).borderLeftColor;
report("externalCss", border === "rgb(16, 124, 16)" ? "pass" : "fail", border);

const legacy = window.legacyScriptLoaded;
document.getElementById("legacyOut").textContent = legacy ? legacy.message : "Not executed";
report("externalJs", legacy ? "pass" : "fail");

// Dynamic element: clock and ticker.
let ticks = 0;
const tick = () => {
  document.getElementById("clock").textContent = new Date().toLocaleTimeString();
  document.getElementById("ticker").textContent = String(ticks++);
};
tick();
setInterval(tick, 1000);
setTimeout(() => report("dynamic", ticks >= 2 ? "pass" : "fail", ticks + " updates"), 2200);

// Scrolling area content.
const scroller = document.getElementById("scroller");
for (let i = 1; i <= 40; i++) scroller.insertAdjacentHTML("beforeend", `<p>Scrollable line ${i}</p>`);
report("scrollArea", scroller.scrollHeight > scroller.clientHeight ? "pass" : "fail", "content taller than box");

// Interactive cards: marked "try it" until used, then pass.
report("button", "manual", "Click the button");
report("textInput", "manual", "Type in the box");
report("dropdown", "manual", "Choose an option");
let clicks = 0;
document.getElementById("countBtn").addEventListener("click", () => {
  clicks++;
  document.getElementById("countOut").textContent = clicks + (clicks === 1 ? " click" : " clicks");
  report("button", "pass", clicks + " clicks");
});
document.getElementById("textIn").addEventListener("input", e => {
  document.getElementById("textOut").textContent = "You typed: " + e.target.value;
  report("textInput", e.target.value ? "pass" : "manual");
});
document.getElementById("colourSel").addEventListener("change", e => {
  document.getElementById("selOut").textContent = "Selected: " + (e.target.value || "—");
  report("dropdown", e.target.value ? "pass" : "manual");
});

// Sound: Web Audio effects and an <audio> chime. Reports the real AudioContext state, never assumes.
const showCtx = s => (document.getElementById("audioCtxState").textContent = "AudioContext: " + s);
document.getElementById("beepBtn").addEventListener("click", () => {
  const state = media.beep();
  showCtx(state);
  report("webAudio", "pass", "beep played (" + state + ")");
});
document.getElementById("chimeBtn").addEventListener("click", () => {
  const a = document.getElementById("wav");
  a.currentTime = 0;
  a.play().then(() => report("webAudio", "pass", "chime played")).catch(e => report("webAudio", "fail", e.message));
});
check("webAudio", async () => {
  const s = media.audioContextState();
  showCtx(s + (s === "suspended" ? " (click a sound button to start)" : ""));
  return [s === "running" ? "pass" : "manual", "AudioContext " + s];
});

check("images", media.imagesLoaded);
check("nestedAsset", async () => {
  const img = document.getElementById("nestedImg");
  if (!img.complete) await new Promise(r => { img.onload = r; img.onerror = r; });
  return img.naturalWidth ? ["pass", "assets/images/nested/deep/badge.png"] : ["fail", "not found"];
});
check("webFont", media.webFont);
check("cssAnimation", graphics.cssAnimation);
check("canvas", graphics.startCanvas, 4000);
check("webgl", graphics.webgl);
check("htmlAudio", async () => {
  const [a] = await media.mediaCanPlay("mp3");
  const [b] = await media.mediaCanPlay("wav");
  const auto = await media.autoplayWithSound();
  document.getElementById("autoplayOut").textContent = "Autoplay with sound: " + auto;
  return a === "pass" && b === "pass" ? ["pass", "MP3 + WAV decodable; autoplay " + auto] : ["fail", `mp3 ${a}, wav ${b}`];
});
check("video", async () => {
  const [a] = await media.mediaCanPlay("mp4");
  const [b] = await media.mediaCanPlay("webm");
  return a === "pass" && b === "pass" ? ["pass", "MP4 (H.264) + WebM (VP9)"] : ["fail", `mp4 ${a}, webm ${b}`];
}, 12000);
check("jsonApi", data.jsonApi);
check("xhr", data.xhr);
check("wasm", data.wasm);
check("worker", data.worker);
check("storage", data.storage);
check("serviceWorker", data.serviceWorker);
