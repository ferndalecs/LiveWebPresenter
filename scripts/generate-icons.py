"""Generates the LiveWeb Presenter ribbon icon set (original artwork, MIT licensed).

Drawn at 256 px with a consistent line style and downsampled to 32 and 64 px PNGs, plus the
multi-resolution application icon. Run: python scripts/generate-icons.py
"""
import math, os
from PIL import Image, ImageDraw

S = 256
INK = (68, 68, 68, 255)
ACCENT = (196, 62, 28, 255)
RED = (196, 43, 28, 255)
GREEN = (16, 124, 16, 255)
WHITE = (255, 255, 255, 255)
W = 14  # stroke width at 256 px
OUT = os.path.join(os.path.dirname(__file__), "..", "src", "Resources", "Icons")


def canvas():
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)


def browser(d, box=(28, 44, 228, 212), ink=INK):
    x0, y0, x1, y1 = box
    d.rounded_rectangle(box, radius=18, outline=ink, width=W)
    d.line((x0 + 4, y0 + 40, x1 - 4, y0 + 40), fill=ink, width=W)
    for i in range(3):
        cx = x0 + 26 + i * 22
        d.ellipse((cx - 6, y0 + 14, cx + 6, y0 + 26), fill=ink)


def globe(d, cx, cy, r, ink=ACCENT, w=W):
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=ink, width=w)
    d.ellipse((cx - r * 0.42, cy - r, cx + r * 0.42, cy + r), outline=ink, width=max(4, w - 4))
    d.line((cx - r, cy, cx + r, cy), fill=ink, width=max(4, w - 4))


def badge_plus(d, cx=196, cy=196, r=46, fill=ACCENT):
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=fill)
    d.line((cx - 24, cy, cx + 24, cy), fill=WHITE, width=12)
    d.line((cx, cy - 24, cx, cy + 24), fill=WHITE, width=12)


def arrow_head(d, tip, angle, size=34, fill=INK):
    a = math.radians(angle)
    left = (tip[0] - size * math.cos(a - 0.5), tip[1] - size * math.sin(a - 0.5))
    right = (tip[0] - size * math.cos(a + 0.5), tip[1] - size * math.sin(a + 0.5))
    d.polygon([tip, left, right], fill=fill)


def circular_arrows(d, cx=128, cy=128, r=84, ink=INK, double=True):
    box = (cx - r, cy - r, cx + r, cy + r)
    d.arc(box, 200, 340, fill=ink, width=W + 2)
    arrow_head(d, (cx + r * math.cos(math.radians(340)) + 6, cy + r * math.sin(math.radians(340)) + 18), 70, fill=ink)
    if double:
        d.arc(box, 20, 160, fill=ink, width=W + 2)
        arrow_head(d, (cx + r * math.cos(math.radians(160)) - 6, cy + r * math.sin(math.radians(160)) - 18), 250, fill=ink)


def magnifier(d, sign):
    d.ellipse((30, 30, 170, 170), outline=INK, width=W + 2)
    d.line((150, 150, 222, 222), fill=INK, width=W + 12)
    if sign in "+-":
        d.line((64, 100, 136, 100), fill=ACCENT, width=W + 2)
    if sign == "+":
        d.line((100, 64, 100, 136), fill=ACCENT, width=W + 2)
    if sign == "1":
        d.line((78, 72, 92, 64), fill=ACCENT, width=10)
        d.line((92, 64, 92, 136), fill=ACCENT, width=12)
        d.ellipse((104, 84, 116, 96), fill=ACCENT)
        d.ellipse((104, 112, 116, 124), fill=ACCENT)
        d.line((128, 72, 142, 64), fill=ACCENT, width=10)
        d.line((142, 64, 142, 136), fill=ACCENT, width=12)


def speaker(d):
    d.polygon([(40, 100), (84, 100), (136, 52), (136, 204), (84, 156), (40, 156)], outline=INK, fill=None, width=W)
    d.line([(40, 100), (84, 100), (136, 52), (136, 204), (84, 156), (40, 156), (40, 100)], fill=INK, width=W, joint="curve")


def draw(name):
    img, d = canvas()
    if name == "insert_web":
        browser(d); globe(d, 112, 150, 46); badge_plus(d)
    elif name == "insert_local":
        d.polygon([(28, 64), (100, 64), (124, 88), (228, 88), (228, 212), (28, 212)], fill=None)
        d.line([(28, 64), (100, 64), (124, 88), (228, 88), (228, 212), (28, 212), (28, 64)], fill=INK, width=W, joint="curve")
        d.line((70, 150, 46, 170, 70, 190), fill=ACCENT, width=W)
        d.line((120, 150, 144, 170, 120, 190), fill=ACCENT, width=W)
        badge_plus(d, 196, 196, 40)
    elif name == "edit":
        browser(d)
        d.line((92, 196, 196, 92), fill=ACCENT, width=W + 14)
        d.polygon([(78, 210), (84, 180), (108, 204)], fill=ACCENT)
    elif name == "refresh":
        circular_arrows(d)
    elif name == "reload":
        d.arc((40, 40, 216, 216), 300, 600 - 20, fill=INK, width=W + 4)
        arrow_head(d, (214, 92), 80, 46)
        d.ellipse((108, 108, 148, 148), fill=ACCENT)
    elif name == "replace":
        d.line((40, 92, 200, 92), fill=INK, width=W + 2); arrow_head(d, (222, 92), 0, 44)
        d.line((216, 164, 56, 164), fill=ACCENT, width=W + 2); arrow_head(d, (34, 164), 180, 44, ACCENT)
    elif name == "capture":
        d.rounded_rectangle((24, 72, 232, 212), radius=22, outline=INK, width=W)
        d.rectangle((88, 48, 168, 76), fill=INK)
        d.ellipse((84, 98, 172, 186), outline=ACCENT, width=W)
        d.ellipse((190, 92, 210, 112), fill=INK)
    elif name == "remove":
        d.line((52, 70, 204, 70), fill=INK, width=W)
        d.rectangle((104, 44, 152, 70), outline=INK, width=W)
        d.polygon([(70, 82), (186, 82), (174, 220), (82, 220)], outline=None)
        d.line([(70, 82), (82, 220), (174, 220), (186, 82)], fill=INK, width=W, joint="curve")
        for x in (104, 128, 152):
            d.line((x, 108, x, 194), fill=RED, width=10)
    elif name == "fit_slide":
        d.rounded_rectangle((60, 76, 196, 180), radius=10, outline=INK, width=W)
        for (x0, y0, x1, y1, ang) in ((60, 76, 30, 46, 225), (196, 76, 226, 46, 315), (60, 180, 30, 210, 135), (196, 180, 226, 210, 45)):
            d.line((x0, y0, x1 - (8 if x1 > x0 else -8), y1 - (8 if y1 > y0 else -8)), fill=ACCENT, width=10)
            arrow_head(d, (x1, y1), ang, 34, ACCENT)
    elif name == "fit_width":
        d.rounded_rectangle((64, 64, 192, 192), radius=10, outline=INK, width=W)
        d.line((30, 128, 226, 128), fill=ACCENT, width=W)
        arrow_head(d, (16, 128), 180, 40, ACCENT); arrow_head(d, (240, 128), 0, 40, ACCENT)
    elif name == "reset_size":
        d.rounded_rectangle((28, 40, 176, 150), radius=10, outline=INK, width=W)
        d.arc((120, 120, 220, 220), 300, 600 - 20, fill=ACCENT, width=W)
        arrow_head(d, (218, 150), 80, 36, ACCENT)
    elif name == "zoom_in":
        magnifier(d, "+")
    elif name == "zoom_out":
        magnifier(d, "-")
    elif name == "zoom_reset":
        magnifier(d, "1")
    elif name == "activate":
        d.ellipse((24, 24, 232, 232), outline=ACCENT, width=W)
        d.polygon([(100, 74), (100, 182), (188, 128)], fill=ACCENT)
    elif name == "deactivate":
        d.ellipse((24, 24, 232, 232), outline=INK, width=W)
        d.rounded_rectangle((88, 88, 168, 168), radius=8, fill=INK)
    elif name == "mute":
        speaker(d); d.line((168, 92, 224, 164), fill=RED, width=W); d.line((224, 92, 168, 164), fill=RED, width=W)
    elif name == "unmute":
        speaker(d)
        d.arc((120, 80, 200, 176), -50, 50, fill=GREEN, width=W)
        d.arc((120, 44, 236, 212), -50, 50, fill=GREEN, width=W)
    elif name == "settings":
        cx = cy = 128
        for i in range(8):
            a = math.radians(i * 45)
            d.line((cx + 70 * math.cos(a), cy + 70 * math.sin(a), cx + 108 * math.cos(a), cy + 108 * math.sin(a)), fill=INK, width=34)
        d.ellipse((46, 46, 210, 210), fill=INK)
        d.ellipse((92, 92, 164, 164), fill=(0, 0, 0, 0))
        d.ellipse((96, 96, 160, 160), outline=ACCENT, width=10)
    elif name == "help":
        d.ellipse((24, 24, 232, 232), outline=INK, width=W)
        d.arc((86, 62, 170, 146), 180, 400, fill=ACCENT, width=W + 4)
        d.line((128, 146, 128, 166), fill=ACCENT, width=W + 4)
        d.ellipse((116, 180, 140, 204), fill=ACCENT)
    elif name == "about":
        d.ellipse((24, 24, 232, 232), outline=INK, width=W)
        d.ellipse((114, 62, 142, 90), fill=ACCENT)
        d.line((128, 112, 128, 194), fill=ACCENT, width=W + 8)
    else:
        raise ValueError(name)
    return img


def app_icon():
    img, d = canvas()
    d.rounded_rectangle((8, 8, 248, 248), radius=48, fill=ACCENT)
    d.rounded_rectangle((44, 60, 212, 196), radius=14, outline=WHITE, width=12)
    globe(d, 128, 132, 46, WHITE, 11)
    return img


NAMES = ["insert_web", "insert_local", "edit", "refresh", "reload", "replace", "capture", "remove",
         "fit_slide", "fit_width", "reset_size", "zoom_in", "zoom_out", "zoom_reset", "activate",
         "deactivate", "mute", "unmute", "settings", "help", "about"]

if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    for n in NAMES:
        big = draw(n)
        for size in (32, 64):
            big.resize((size, size), Image.LANCZOS).save(os.path.join(OUT, f"{n}_{size}.png"))
    icon = app_icon()
    res = os.path.join(OUT, "..")
    icon.save(os.path.join(res, "AppIcon.ico"), sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (256, 256)])
    icon.resize((64, 64), Image.LANCZOS).save(os.path.join(OUT, "app_64.png"))
    # Contact sheet for review.
    sheet = Image.new("RGBA", (len(NAMES) * 72 + 8, 150), (255, 255, 255, 255))
    for i, n in enumerate(NAMES):
        sheet.paste(Image.open(os.path.join(OUT, f"{n}_64.png")), (8 + i * 72, 8), Image.open(os.path.join(OUT, f"{n}_64.png")))
        sheet.paste(Image.open(os.path.join(OUT, f"{n}_32.png")), (24 + i * 72, 90), Image.open(os.path.join(OUT, f"{n}_32.png")))
    sheet.save(os.path.join(os.path.dirname(__file__), "..", "docs", "icon-sheet.png"))
    print("generated", len(NAMES), "icons")
