"""Generates the original media assets of the LiveWeb test website (all created from scratch here,
released under the project's MIT licence): images in six formats, an animated GIF, a pixel web
font (WOFF2 + WOFF), synthesised audio (MP3 + WAV), a test-pattern video (MP4 + WebM) and a tiny
WebAssembly module. Requires Pillow, fontTools (+brotli) and ffmpeg on PATH.

Run: python scripts/generate-test-assets.py
"""
import math, os, struct, subprocess, wave
from PIL import Image, ImageDraw

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "TestWebsite", "assets")
ACCENT = (196, 62, 28)


def p(*parts):
    path = os.path.join(ROOT, *parts)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    return path


def scene(w=480, h=270):
    img = Image.new("RGB", (w, h))
    d = ImageDraw.Draw(img)
    for y in range(h):  # sky gradient
        t = y / h
        d.line((0, y, w, y), fill=(int(90 + 120 * t), int(150 + 70 * t), int(230 - 40 * t)))
    d.ellipse((w * 0.72, h * 0.12, w * 0.86, h * 0.37), fill=(255, 214, 90))
    d.polygon([(0, h), (w * 0.3, h * 0.45), (w * 0.6, h)], fill=(70, 110, 80))
    d.polygon([(w * 0.35, h), (w * 0.7, h * 0.35), (w, h)], fill=(50, 90, 65))
    d.rectangle((0, h * 0.88, w, h), fill=(40, 70, 50))
    return img


def images():
    scene().save(p("images", "photo.jpg"), quality=88)
    logo = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
    d = ImageDraw.Draw(logo)
    d.rounded_rectangle((16, 16, 240, 240), radius=48, fill=ACCENT + (255,))
    d.ellipse((70, 70, 186, 186), outline=(255, 255, 255, 255), width=14)
    d.line((70, 128, 186, 128), fill=(255, 255, 255, 255), width=10)
    logo.save(p("images", "logo.png"))
    s = scene(320, 180)
    ImageDraw.Draw(s).text((12, 10), "WebP", fill=(255, 255, 255))
    s.save(p("images", "sample.webp"), quality=85)
    s = scene(320, 180)
    ImageDraw.Draw(s).text((12, 10), "AVIF", fill=(255, 255, 255))
    s.save(p("images", "sample.avif"), quality=70)
    frames = []
    for i in range(12):
        f = Image.new("RGB", (120, 120), (255, 255, 255))
        d = ImageDraw.Draw(f)
        a = i * 30
        d.arc((10, 10, 110, 110), a, a + 270, fill=ACCENT, width=12)
        d.text((48, 54), str(i % 10), fill=(40, 40, 40))
        frames.append(f.convert("P", palette=Image.ADAPTIVE))
    frames[0].save(p("images", "animated.gif"), save_all=True, append_images=frames[1:], duration=80, loop=0)
    badge = Image.new("RGBA", (96, 96), (0, 0, 0, 0))
    d = ImageDraw.Draw(badge)
    d.ellipse((4, 4, 92, 92), fill=(16, 124, 16, 255))
    d.line((26, 50, 42, 66, 72, 32), fill=(255, 255, 255, 255), width=10)
    badge.save(p("images", "nested", "deep", "badge.png"))
    with open(p("images", "icon.svg"), "w", encoding="utf-8") as f:
        f.write('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120" width="120" height="120">'
                '<title>LiveWeb test SVG</title><rect x="6" y="6" width="108" height="108" rx="22" fill="#c43e1c"/>'
                '<circle cx="60" cy="60" r="30" fill="none" stroke="#fff" stroke-width="8"/>'
                '<ellipse cx="60" cy="60" rx="12" ry="30" fill="none" stroke="#fff" stroke-width="5"/>'
                '<line x1="30" y1="60" x2="90" y2="60" stroke="#fff" stroke-width="5"/></svg>')


# 5x7 pixel glyphs for an original display font.
GLYPHS = {
    "A": ["01110", "10001", "10001", "11111", "10001", "10001", "10001"], "B": ["11110", "10001", "10001", "11110", "10001", "10001", "11110"],
    "C": ["01111", "10000", "10000", "10000", "10000", "10000", "01111"], "D": ["11110", "10001", "10001", "10001", "10001", "10001", "11110"],
    "E": ["11111", "10000", "10000", "11110", "10000", "10000", "11111"], "F": ["11111", "10000", "10000", "11110", "10000", "10000", "10000"],
    "G": ["01111", "10000", "10000", "10011", "10001", "10001", "01111"], "H": ["10001", "10001", "10001", "11111", "10001", "10001", "10001"],
    "I": ["11111", "00100", "00100", "00100", "00100", "00100", "11111"], "J": ["00111", "00010", "00010", "00010", "00010", "10010", "01100"],
    "K": ["10001", "10010", "10100", "11000", "10100", "10010", "10001"], "L": ["10000", "10000", "10000", "10000", "10000", "10000", "11111"],
    "M": ["10001", "11011", "10101", "10101", "10001", "10001", "10001"], "N": ["10001", "11001", "10101", "10011", "10001", "10001", "10001"],
    "O": ["01110", "10001", "10001", "10001", "10001", "10001", "01110"], "P": ["11110", "10001", "10001", "11110", "10000", "10000", "10000"],
    "Q": ["01110", "10001", "10001", "10001", "10101", "10010", "01101"], "R": ["11110", "10001", "10001", "11110", "10100", "10010", "10001"],
    "S": ["01111", "10000", "10000", "01110", "00001", "00001", "11110"], "T": ["11111", "00100", "00100", "00100", "00100", "00100", "00100"],
    "U": ["10001", "10001", "10001", "10001", "10001", "10001", "01110"], "V": ["10001", "10001", "10001", "10001", "10001", "01010", "00100"],
    "W": ["10001", "10001", "10001", "10101", "10101", "10101", "01010"], "X": ["10001", "10001", "01010", "00100", "01010", "10001", "10001"],
    "Y": ["10001", "10001", "01010", "00100", "00100", "00100", "00100"], "Z": ["11111", "00001", "00010", "00100", "01000", "10000", "11111"],
    "0": ["01110", "10011", "10101", "10101", "11001", "10001", "01110"], "1": ["00100", "01100", "00100", "00100", "00100", "00100", "01110"],
    "2": ["01110", "10001", "00001", "00010", "00100", "01000", "11111"], "3": ["11110", "00001", "00001", "01110", "00001", "00001", "11110"],
    "4": ["00010", "00110", "01010", "10010", "11111", "00010", "00010"], "5": ["11111", "10000", "11110", "00001", "00001", "10001", "01110"],
    "6": ["00110", "01000", "10000", "11110", "10001", "10001", "01110"], "7": ["11111", "00001", "00010", "00100", "01000", "01000", "01000"],
    "8": ["01110", "10001", "10001", "01110", "10001", "10001", "01110"], "9": ["01110", "10001", "10001", "01111", "00001", "00010", "01100"],
    "!": ["00100", "00100", "00100", "00100", "00100", "00000", "00100"], ".": ["00000", "00000", "00000", "00000", "00000", "00000", "00100"],
}


def font():
    from fontTools.fontBuilder import FontBuilder
    from fontTools.pens.ttGlyphPen import TTGlyphPen
    upm, cell = 1000, 100
    names = [".notdef", "space"] + ["g%d" % ord(c) for c in GLYPHS]
    cmap = {32: "space"}
    glyphs, metrics = {}, {}
    pen = TTGlyphPen(None); glyphs[".notdef"] = pen.glyph(); metrics[".notdef"] = (600, 0)
    pen = TTGlyphPen(None); glyphs["space"] = pen.glyph(); metrics["space"] = (600, 0)
    for ch, rows in GLYPHS.items():
        name = "g%d" % ord(ch)
        cmap[ord(ch)] = name
        if ch.isalpha():
            cmap[ord(ch.lower())] = name
        pen = TTGlyphPen(None)
        for r, row in enumerate(rows):
            for c, bit in enumerate(row):
                if bit == "1":
                    x0, y0 = 50 + c * cell, (6 - r) * cell
                    pen.moveTo((x0, y0)); pen.lineTo((x0, y0 + cell - 10)); pen.lineTo((x0 + cell - 10, y0 + cell - 10)); pen.lineTo((x0 + cell - 10, y0)); pen.closePath()
        glyphs[name] = pen.glyph()
        metrics[name] = (600, 50)
    fb = FontBuilder(upm, isTTF=True)
    fb.setupGlyphOrder(names)
    fb.setupCharacterMap(cmap)
    fb.setupGlyf(glyphs)
    fb.setupHorizontalMetrics(metrics)
    fb.setupHorizontalHeader(ascent=800, descent=-200)
    fb.setupNameTable({"familyName": "LiveWeb Test Pixel", "styleName": "Regular", "copyright": "Original test font for LiveWeb Presenter (MIT)."})
    fb.setupOS2(sTypoAscender=800, usWinAscent=800, usWinDescent=200)
    fb.setupPost()
    for flavor, ext in (("woff2", "woff2"), ("woff", "woff")):
        fb.font.flavor = flavor
        fb.font.save(p("fonts", "liveweb-test-pixel." + ext))


def audio():
    rate = 44100
    def tone_samples(freqs, seconds):
        n = int(rate * seconds)
        out = []
        for i in range(n):
            t = i / rate
            env = min(1.0, t * 20) * min(1.0, (seconds - t) * 8)
            out.append(int(9000 * env * sum(math.sin(2 * math.pi * f * t) for f in freqs) / len(freqs)))
        return out
    chime = tone_samples([880], 0.18) + tone_samples([1320], 0.32)
    with wave.open(p("audio", "chime.wav"), "wb") as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(rate)
        w.writeframes(b"".join(struct.pack("<h", s) for s in chime))
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "lavfi", "-i",
                    "sine=frequency=440:duration=1.5,volume=0.5,afade=t=out:st=1.2:d=0.3",
                    "-codec:a", "libmp3lame", "-b:a", "96k", p("audio", "tone.mp3")], check=True)


def video():
    src = ["-f", "lavfi", "-i", "testsrc2=size=640x360:rate=25:duration=6", "-f", "lavfi", "-i", "sine=frequency=330:duration=6,volume=0.3"]
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", *src, "-c:v", "libx264", "-pix_fmt", "yuv420p", "-profile:v", "main",
                    "-c:a", "aac", "-b:a", "96k", "-movflags", "+faststart", "-shortest", p("video", "clip.mp4")], check=True)
    subprocess.run(["ffmpeg", "-y", "-loglevel", "error", *src, "-c:v", "libvpx-vp9", "-b:v", "500k", "-c:a", "libopus",
                    "-shortest", p("video", "clip.webm")], check=True)


def wasm():
    module = bytes([0x00, 0x61, 0x73, 0x6D, 0x01, 0x00, 0x00, 0x00,
                    0x01, 0x07, 0x01, 0x60, 0x02, 0x7F, 0x7F, 0x01, 0x7F,
                    0x03, 0x02, 0x01, 0x00,
                    0x07, 0x07, 0x01, 0x03, 0x61, 0x64, 0x64, 0x00, 0x00,
                    0x0A, 0x09, 0x01, 0x07, 0x00, 0x20, 0x00, 0x20, 0x01, 0x6A, 0x0B])
    with open(p("wasm", "add.wasm"), "wb") as f:
        f.write(module)


if __name__ == "__main__":
    images(); font(); audio(); video(); wasm()
    for d, _, files in os.walk(ROOT):
        for f in files:
            print(os.path.relpath(os.path.join(d, f), ROOT), os.path.getsize(os.path.join(d, f)))
