// Image, font, audio and video checks.
export function imagesLoaded() {
  const imgs = [...document.querySelectorAll("img[data-img]")];
  return Promise.all(imgs.map(img => img.complete
    ? Promise.resolve(img)
    : new Promise(res => { img.addEventListener("load", () => res(img), { once: true }); img.addEventListener("error", () => res(img), { once: true }); })))
    .then(list => {
      const broken = list.filter(i => !i.naturalWidth).map(i => i.alt);
      return broken.length ? ["fail", "Not loaded: " + broken.join(", ")] : ["pass", list.length + " formats decoded"];
    });
}

export async function webFont() {
  await document.fonts.load('24px "LiveWeb Test Pixel"');
  return document.fonts.check('24px "LiveWeb Test Pixel"') ? ["pass", "WOFF2 font loaded"] : ["fail", "Font not available"];
}

export function mediaCanPlay(id) {
  const el = document.getElementById(id);
  return new Promise(resolve => {
    if (el.readyState >= 3) return resolve(["pass", "ready"]);
    el.addEventListener("canplay", () => resolve(["pass", "ready"]), { once: true });
    el.addEventListener("error", () => resolve(["fail", "cannot decode"]), { once: true });
    el.load();
  });
}

/** Honest report of whether audible autoplay is allowed here (depends on browser policy). */
export async function autoplayWithSound() {
  const probe = new Audio("assets/audio/tone.mp3");
  probe.volume = 0.05;
  try {
    await probe.play();
    probe.pause();
    return "allowed";
  } catch (e) {
    return "blocked until you click the page";
  }
}

let audioCtx;
export function beep() {
  audioCtx = audioCtx || new AudioContext();
  const osc = audioCtx.createOscillator();
  const gain = audioCtx.createGain();
  osc.frequency.value = 660;
  gain.gain.setValueAtTime(0.2, audioCtx.currentTime);
  gain.gain.exponentialRampToValueAtTime(0.001, audioCtx.currentTime + 0.3);
  osc.connect(gain).connect(audioCtx.destination);
  osc.start();
  osc.stop(audioCtx.currentTime + 0.3);
  return audioCtx.state;
}

export function audioContextState() {
  const ctx = audioCtx || new AudioContext();
  audioCtx = ctx;
  return ctx.state;
}
