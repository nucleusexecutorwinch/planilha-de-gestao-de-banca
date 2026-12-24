"""Gera assets/banner.webp (1280x640), ilustracao abstrata sem texto."""
import math
import os

from PIL import Image, ImageDraw

W, H = 1280, 640
BG, AM, BR = (15, 61, 46), (255, 212, 0), (255, 255, 255)
img = Image.new("RGB", (W, H), BG)
d = ImageDraw.Draw(img, "RGBA")

for x in range(0, W, 80):
    d.line([(x, 0), (x, H)], fill=(255, 255, 255, 14), width=1)
for y in range(0, H, 80):
    d.line([(0, y), (W, y)], fill=(255, 255, 255, 14), width=1)

pts = []
for i in range(121):
    t = i / 120
    pts.append((80 + t * 1120, 330 - 90 * math.sin(t * 5.2) - 70 * t + 40 * math.sin(t * 13)))
d.polygon(pts + [(1200, 600), (80, 600)], fill=(255, 212, 0, 28))
d.line(pts, fill=AM, width=7, joint="curve")

pico = min(range(80), key=lambda i: pts[i][1])
vale = max(range(pico, len(pts)), key=lambda i: pts[i][1])
for idx, cor in ((pico, BR), (vale, AM)):
    x, y = pts[idx]
    d.ellipse([x - 14, y - 14, x + 14, y + 14], fill=cor)
xp, yp = pts[pico]
xv, yv = pts[vale]
d.line([(xp, yp), (xp, yv)], fill=(255, 255, 255, 150), width=3)
d.line([(xp, yv), (xv, yv)], fill=(255, 255, 255, 150), width=3)

for k in range(14):
    x = 90 + k * 80
    h = 40 + (k * 37 % 90)
    d.rectangle([x, 600 - h, x + 36, 600], fill=(255, 255, 255, 60 if k % 3 else 130))
d.line([(60, 600), (1220, 600)], fill=(255, 255, 255, 120), width=3)

os.makedirs("assets", exist_ok=True)
img.save("assets/banner.webp", quality=88)
print(img.size)
