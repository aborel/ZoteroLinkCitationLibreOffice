#!/usr/bin/env python3
"""
Regenerates the toolbar button icons and prints out fresh base64-encoded
ICONS_24/ICONS_16 blocks ready to paste into build_ott_template.py.

This is a one-off developer utility, NOT needed to run build_ott_template.py
itself - the icons it produces are already embedded there as base64 data.
Only run this if you want to redesign the icons.

Requires Pillow (`pip install Pillow`), which nothing else in this project
depends on.

Usage:
    python3 gen_icons.py
    # then copy the printed ICONS_24 / ICONS_16 dicts into
    # build_ott_template.py, replacing the existing ones.
"""
from PIL import Image, ImageDraw
import math
import os

os.makedirs("icons", exist_ok=True)

SCALE = 4
SIZE = 24
S = SIZE * SCALE

# A calm, muted blue-grey palette that reads clearly at small sizes and
# doesn't clash with LibreOffice's default icon theme.
INK = (55, 71, 94, 255)        # primary stroke
ACCENT = (43, 130, 191, 255)   # accent (links, active states)
WARN = (191, 74, 43, 255)      # unlink / removal actions
FILL_LIGHT = (225, 233, 240, 255)

def new_canvas():
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)

def save(img, name):
    img = img.resize((SIZE, SIZE), Image.LANCZOS)
    img.save("icons/%s.png" % name)

def stroke_width(px):
    return max(1, int(px * SCALE))

def draw_ring(d, cx, cy, r, width, color):
    d.ellipse([cx - r, cy - r, cx + r, cy + r], outline=color, width=width)

# 1. Link All Citations - two interlocking rings (chain link)
img, d = new_canvas()
w = stroke_width(2.4)
r = int(5.5 * SCALE)
draw_ring(d, int(9 * SCALE), int(12 * SCALE), r, w, ACCENT)
draw_ring(d, int(15 * SCALE), int(12 * SCALE), r, w, ACCENT)
save(img, "link_all")

# 2. Unlink Citations - same two rings, separated, with a break mark
img, d = new_canvas()
draw_ring(d, int(7 * SCALE), int(9 * SCALE), r, w, WARN)
draw_ring(d, int(17 * SCALE), int(15 * SCALE), r, w, WARN)
save(img, "unlink")

# 3. Activate Bibliography URLs - globe with a small link arrow
img, d = new_canvas()
r = int(8 * SCALE)
cx, cy = int(11 * SCALE), int(13 * SCALE)
draw_ring(d, cx, cy, r, w, INK)
d.ellipse([cx - r, cy - int(r*0.45), cx + r, cy + int(r*0.45)], outline=INK, width=w)
d.line([cx, cy - r, cx, cy + r], fill=INK, width=w)
d.line([cx - int(r*0.75), cy - int(r*0.85), cx + int(r*0.75), cy - int(r*0.85)], fill=INK, width=stroke_width(1.6))
d.line([cx - int(r*0.75), cy + int(r*0.85), cx + int(r*0.75), cy + int(r*0.85)], fill=INK, width=stroke_width(1.6))
# small arrow badge, bottom-right
ax, ay = int(18*SCALE), int(19*SCALE)
d.line([ax-5*SCALE, ay, ax+5*SCALE, ay-5*SCALE], fill=ACCENT, width=stroke_width(2.2))
d.line([ax+1*SCALE, ay-5*SCALE, ax+5*SCALE, ay-5*SCALE], fill=ACCENT, width=stroke_width(2.2))
d.line([ax+5*SCALE, ay-5*SCALE, ax+5*SCALE, ay-1*SCALE], fill=ACCENT, width=stroke_width(2.2))
save(img, "bibliography_urls")

# 4. Activate Emails - envelope
img, d = new_canvas()
x0, y0, x1, y1 = int(3*SCALE), int(6*SCALE), int(21*SCALE), int(18*SCALE)
d.rounded_rectangle([x0, y0, x1, y1], radius=int(1.5*SCALE), outline=INK, width=w)
d.line([x0+int(0.5*SCALE), y0+int(0.5*SCALE), (x0+x1)//2, (y0+y1)//2+int(1*SCALE)], fill=INK, width=w)
d.line([x1-int(0.5*SCALE), y0+int(0.5*SCALE), (x0+x1)//2, (y0+y1)//2+int(1*SCALE)], fill=INK, width=w)
save(img, "activate_emails")

# 5. Unlink URLs & Emails - broken envelope/link combo (envelope with a slash)
img, d = new_canvas()
d.rounded_rectangle([x0, y0, x1, y1], radius=int(1.5*SCALE), outline=INK, width=w)
d.line([x0+int(0.5*SCALE), y0+int(0.5*SCALE), (x0+x1)//2, (y0+y1)//2+int(1*SCALE)], fill=INK, width=stroke_width(2))
d.line([x1-int(0.5*SCALE), y0+int(0.5*SCALE), (x0+x1)//2, (y0+y1)//2+int(1*SCALE)], fill=INK, width=stroke_width(2))
d.line([int(2*SCALE), int(20*SCALE), int(22*SCALE), int(4*SCALE)], fill=WARN, width=stroke_width(2.6))
save(img, "unlink_urls_mail")

# 6. Change Citation Color - paint droplet / swatch
img, d = new_canvas()
cx, cy = int(12*SCALE), int(11*SCALE)
r = int(7*SCALE)
pts = []
n = 40
for i in range(n+1):
    t = i / n
    ang = math.pi * (0.15 + 1.7 * t)
    rad = r * (1.0 if 0.05 < t < 0.95 else 1.0)
    px = cx + rad * math.cos(ang)
    py = cy - int(2*SCALE) + rad * math.sin(ang) * 1.15
    pts.append((px, py))
d.polygon(pts, outline=INK, width=w)
d.ellipse([cx-int(3*SCALE), cy+int(4*SCALE), cx+int(3*SCALE), cy+int(9*SCALE)], fill=ACCENT, outline=INK, width=stroke_width(1.4))
save(img, "change_color")

# 7. Set Citation Style - letter "A" with underline
img, d = new_canvas()
fx0, fy0, fx1, fy1 = int(5*SCALE), int(4*SCALE), int(19*SCALE), int(17*SCALE)
d.line([(fx0+fx1)//2, fy0, fx0, fy1], fill=INK, width=w)
d.line([(fx0+fx1)//2, fy0, fx1, fy1], fill=INK, width=w)
d.line([fx0+int(2.5*SCALE), int((fy0+fy1)*0.62), fx1-int(2.5*SCALE), int((fy0+fy1)*0.62)], fill=INK, width=stroke_width(2))
d.line([int(4*SCALE), int(20*SCALE), int(20*SCALE), int(20*SCALE)], fill=ACCENT, width=stroke_width(2.4))
save(img, "set_style")

# 8. Supported Styles Info - "i" in a circle
img, d = new_canvas()
cx, cy = int(12*SCALE), int(12*SCALE)
r = int(9*SCALE)
draw_ring(d, cx, cy, r, w, INK)
d.ellipse([cx-int(1.3*SCALE), cy-int(6.5*SCALE), cx+int(1.3*SCALE), cy-int(3.9*SCALE)], fill=INK)
d.line([cx, cy-int(1.5*SCALE), cx, cy+int(6*SCALE)], fill=INK, width=stroke_width(2.6))
save(img, "info")

# Also save 16px downsamples, and print base64 blocks ready to paste into
# build_ott_template.py's ICONS_24 / ICONS_16 dicts.
import base64

ICON_NAMES = ["link_all", "unlink", "bibliography_urls", "activate_emails",
              "unlink_urls_mail", "change_color", "set_style", "info"]

def print_dict(var_name, size):
    print("%s = {" % var_name)
    for name in ICON_NAMES:
        im = Image.open("icons/%s.png" % name).convert("RGBA")
        im = im.resize((size, size), Image.LANCZOS)
        buf_path = "/tmp/_icon_tmp.png"
        im.save(buf_path)
        with open(buf_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        os.remove(buf_path)
        print('    "%s": (' % name)
        for i in range(0, len(b64), 100):
            print('        "%s"' % b64[i:i+100])
        print("    ),")
    print("}")
    print()

print_dict("ICONS_24", 24)
print_dict("ICONS_16", 16)
print("done")
