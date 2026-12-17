"""Generate two fictional illustrative images for the demo slides (not client material)."""
import os, math
from PIL import Image, ImageDraw, ImageFilter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "assets")
os.makedirs(ASSETS, exist_ok=True)


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def gradient(w, h, top, bottom):
    img = Image.new("RGB", (w, h), top)
    d = ImageDraw.Draw(img)
    for y in range(h):
        d.line([(0, y), (w, y)], fill=lerp(top, bottom, y / (h - 1)))
    return img


def img_full():
    w, h = 1920, 1080
    img = gradient(w, h, (15, 23, 42), (37, 99, 235))
    d = ImageDraw.Draw(img, "RGBA")
    for i, (cx, cy, r, col) in enumerate([
        (1450, 300, 380, (13, 148, 136, 110)),
        (1150, 760, 300, (245, 158, 11, 80)),
        (380, 520, 260, (124, 58, 237, 90)),
        (760, 180, 150, (255, 255, 255, 40)),
    ]):
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=col)
    d.rectangle([0, h - 260, w, h], fill=(15, 23, 42, 170))
    img = img.filter(ImageFilter.GaussianBlur(2.5))
    # subtle grid lines for texture
    d = ImageDraw.Draw(img, "RGBA")
    for x in range(0, w, 120):
        d.line([(x, 0), (x, h)], fill=(255, 255, 255, 18))
    p = os.path.join(ASSETS, "img_full.png")
    img.save(p, optimize=True)
    return p


def img_left():
    w, h = 1400, 1212  # matches 5.6 x 4.85 in ratio
    img = gradient(w, h, (241, 245, 249), (226, 232, 240))
    d = ImageDraw.Draw(img)
    # abstract building blocks
    d.rectangle([0, 0, 120, h], fill=(37, 99, 235))
    d.rectangle([180, 140, 620, 900], fill=(255, 255, 255), outline=(203, 213, 225), width=3)
    d.rectangle([680, 300, 1120, 900], fill=(255, 255, 255), outline=(203, 213, 225), width=3)
    d.rectangle([1180, 220, 1400, 900], fill=(13, 148, 136))
    for r in range(6):
        for c in range(3):
            d.rectangle([230 + c * 130, 230 + r * 110, 230 + c * 130 + 70, 230 + r * 110 + 60],
                        fill=(241, 245, 249))
    for r in range(4):
        for c in range(2):
            d.rectangle([730 + c * 170, 390 + r * 120, 730 + c * 170 + 100, 390 + r * 120 + 70],
                        fill=(241, 245, 249))
    d.rectangle([0, 900, w, h], fill=(15, 23, 42))
    d.rectangle([180, 880, 1400, 900], fill=(37, 99, 235))
    p = os.path.join(ASSETS, "img_left.png")
    img.save(p, optimize=True)
    return p


if __name__ == "__main__":
    for p in (img_full(), img_left()):
        print(p, os.path.getsize(p) // 1024, "KB")
