"""Generates banner.png and architecture-diagram.png for the portfolio README.
These are original design assets (not screenshots) - drawn programmatically.
Run at 3x scale then downsampled with LANCZOS for crisp anti-aliased edges.
"""
import math
from PIL import Image, ImageDraw, ImageFont, ImageFilter

SCALE = 3
FONT_DIR = "/usr/share/fonts/truetype/liberation/"

def font(name, size):
    return ImageFont.truetype(FONT_DIR + name, size * SCALE)

NAVY_DARK = (10, 22, 38)
NAVY = (15, 30, 50)
NAVY_LIGHT = (22, 43, 70)
GOLD = (245, 185, 66)
EMERALD = (52, 211, 153)
WHITE = (240, 244, 248)
GREY = (148, 168, 190)
LINE_GREY = (40, 58, 82)

def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))

def vertical_gradient(size, top, bottom):
    w, h = size
    img = Image.new("RGB", size, top)
    d = ImageDraw.Draw(img)
    for y in range(h):
        d.line([(0, y), (w, y)], fill=lerp(top, bottom, y / h))
    return img

def center_text(d, xy, text, fnt, fill, tracking=0):
    x, y = xy
    if tracking == 0:
        w = d.textlength(text, font=fnt)
        d.text((x - w / 2, y), text, font=fnt, fill=fill)
        return
    total_w = sum(d.textlength(ch, font=fnt) + tracking for ch in text) - tracking
    cx = x - total_w / 2
    for ch in text:
        d.text((cx, y), ch, font=fnt, fill=fill)
        cx += d.textlength(ch, font=fnt) + tracking

# ---------------- BANNER ----------------
W, H = 1280 * SCALE, 640 * SCALE
img = vertical_gradient((W, H), NAVY_DARK, NAVY_LIGHT)
d = ImageDraw.Draw(img, "RGBA")

# soft radial glow behind title
glow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
gd = ImageDraw.Draw(glow)
gd.ellipse([W/2 - 420*SCALE, H/2 - 420*SCALE, W/2 + 420*SCALE, H/2 + 420*SCALE], fill=(245, 185, 66, 26))
glow = glow.filter(ImageFilter.GaussianBlur(80 * SCALE))
img.paste(glow, (0, 0), glow)
d = ImageDraw.Draw(img, "RGBA")

# rising line-chart motif across the lower half, faint
import random
random.seed(7)
pts = []
n = 40
base_y = H * 0.78
for i in range(n + 1):
    x = i * W / n
    trend = (i / n) ** 1.4
    noise = math.sin(i * 0.9) * 10 * SCALE
    y = base_y - trend * 230 * SCALE + noise
    pts.append((x, y))
d.line(pts, fill=(52, 211, 153, 70), width=3 * SCALE, joint="curve")
fill_pts = pts + [(W, H), (0, H)]
d.polygon(fill_pts, fill=(52, 211, 153, 18))

# thin top accent rule
d.rectangle([0, 0, W, 6 * SCALE], fill=GOLD)

# Eyebrow label
f_eyebrow = font("LiberationSans-Bold.ttf", 20)
center_text(d, (W/2, 118*SCALE), "PERSONAL FINANCE INTELLIGENCE", f_eyebrow, GOLD, tracking=6*SCALE)

# Title
f_title = font("LiberationSans-Bold.ttf", 84)
center_text(d, (W/2, 168*SCALE), "WEALTH ANALYTICS", f_title, WHITE, tracking=4*SCALE)

# Subtitle
f_sub = font("LiberationSans-Regular.ttf", 26)
center_text(d, (W/2, 288*SCALE), "One dashboard for bank accounts, mutual funds, ULIPs, insurance, and taxes -", f_sub, GREY)
center_text(d, (W/2, 328*SCALE), "with live market pricing and a built-in Privacy Mode.", f_sub, GREY)

# Feature pills
pills = ["Bank & Cards", "Mutual Funds", "ULIP / XIRR", "Insurance", "Income Tax", "Live NAV & Gold", "Privacy Mode"]
f_pill = font("LiberationSans-Bold.ttf", 17)
pad_x, pad_y, gap = 22*SCALE, 12*SCALE, 14*SCALE
widths = [d.textlength(p, font=f_pill) + pad_x*2 for p in pills]
total_w = sum(widths) + gap * (len(pills) - 1)
cx = W/2 - total_w/2
py = 430 * SCALE
pill_h = 44 * SCALE
for p, pw in zip(pills, widths):
    accent = EMERALD if p == "Privacy Mode" else (255, 255, 255)
    border = EMERALD if p == "Privacy Mode" else (255, 255, 255, 60)
    d.rounded_rectangle([cx, py, cx + pw, py + pill_h], radius=pill_h/2,
                         outline=border, width=2*SCALE, fill=(255, 255, 255, 14))
    tw = d.textlength(p, font=f_pill)
    d.text((cx + pw/2 - tw/2, py + pill_h/2 - 12*SCALE), p, font=f_pill, fill=accent if p == "Privacy Mode" else WHITE)
    cx += pw + gap

# Footer credit line
f_foot = font("LiberationSans-Regular.ttf", 18)
center_text(d, (W/2, 560*SCALE), "Built by Tanmay Srivastava  -  developed collaboratively with Claude", f_foot, GREY)

img = img.resize((1280, 640), Image.LANCZOS)
img.save("assets/banner.png")
print("banner.png done", img.size)

# ---------------- ARCHITECTURE DIAGRAM ----------------
W2, H2 = 1400 * SCALE, 560 * SCALE
img2 = Image.new("RGB", (W2, H2), (250, 251, 253))
d2 = ImageDraw.Draw(img2, "RGBA")

f_stage_num = font("LiberationSans-Bold.ttf", 22)
f_stage_title = font("LiberationSans-Bold.ttf", 24)
f_stage_item = font("LiberationSans-Regular.ttf", 17)
f_h2 = font("LiberationSans-Bold.ttf", 15)

stages = [
    {
        "title": "Source Documents",
        "items": ["Bank / Card statements", "Mutual Fund CAS (CAMS)", "ULIP consolidated statements", "Demat holdings", "Insurance policies", "Income tax reports"],
        "color": (100, 116, 139),
    },
    {
        "title": "Parsing & Classification",
        "items": ["app.py orchestration", "classify.py rules engine", "utils/loader.py parsers", "Rule-based transaction tagging"],
        "color": (37, 99, 235),
    },
    {
        "title": "Computed Metrics",
        "items": ["Live NAV / gold / equity pricing", "ULIP XIRR calculation", "Daily net worth history", "utils/calculations.py"],
        "color": (124, 58, 237),
    },
    {
        "title": "Dashboard Output",
        "items": ["Home / MFC / ULIP / Insurance", "Tax & Bank views", "KPIs, filters, charts", "Privacy Mode (blur toggle)"],
        "color": (16, 150, 105),
    },
]

margin = 60 * SCALE
gap = 40 * SCALE
box_w = (W2 - margin*2 - gap*3) / 4
box_top = 130 * SCALE
box_h = 340 * SCALE

d2.text((margin, 46*SCALE), "How a source file becomes a dashboard", font=font("LiberationSans-Bold.ttf", 30), fill=(15, 23, 42))
d2.text((margin, 92*SCALE), "Wealth Analytics - data pipeline overview", font=font("LiberationSans-Regular.ttf", 18), fill=(100, 116, 139))

x = margin
centers = []
for i, s in enumerate(stages):
    # card
    d2.rounded_rectangle([x, box_top, x + box_w, box_top + box_h], radius=16*SCALE,
                          fill=(255, 255, 255), outline=(226, 232, 240), width=2*SCALE)
    # top color bar
    d2.rounded_rectangle([x, box_top, x + box_w, box_top + 8*SCALE], radius=4*SCALE, fill=s["color"])
    d2.rectangle([x, box_top + 4*SCALE, x + box_w, box_top + 8*SCALE], fill=s["color"])

    # number badge
    bx, by, br = x + 34*SCALE, box_top + 44*SCALE, 20*SCALE
    d2.ellipse([bx-br, by-br, bx+br, by+br], fill=s["color"])
    numtxt = str(i+1)
    tw = d2.textlength(numtxt, font=f_stage_num)
    d2.text((bx - tw/2, by - 16*SCALE), numtxt, font=f_stage_num, fill=(255,255,255))

    # title (auto-shrink to fit available width)
    avail_w = box_w - 78*SCALE
    title_size = 24
    while True:
        f_try = font("LiberationSans-Bold.ttf", title_size)
        if d2.textlength(s["title"], font=f_try) <= avail_w or title_size <= 15:
            break
        title_size -= 1
    d2.text((x + 66*SCALE, box_top + 30*SCALE + (24 - title_size)*SCALE*0.4), s["title"], font=f_try, fill=(15, 23, 42))

    # items
    iy = box_top + 100*SCALE
    for item in s["items"]:
        d2.ellipse([x + 30*SCALE, iy + 8*SCALE, x + 38*SCALE, iy + 16*SCALE], fill=s["color"])
        d2.text((x + 50*SCALE, iy), item, font=f_stage_item, fill=(51, 65, 85))
        iy += 34*SCALE

    centers.append((x + box_w, box_top + box_h/2))
    x += box_w + gap

# arrows between stages
for i in range(len(centers) - 1):
    x1 = centers[i][0] + 6*SCALE
    x2 = x1 + gap - 24*SCALE
    y = centers[i][1]
    d2.line([(x1, y), (x2, y)], fill=(148, 163, 184), width=3*SCALE)
    ah = 9*SCALE
    d2.polygon([(x2 + ah, y), (x2 - ah/2, y - ah), (x2 - ah/2, y + ah)], fill=(148, 163, 184))

# footer note
d2.text((margin, box_top + box_h + 36*SCALE),
        "Supporting scripts (update_mf_navs.py, update_demat_prices.py, update_gold_price.py) refresh live market data independently of each dashboard rebuild.",
        font=font("LiberationSans-Regular.ttf", 16), fill=(100, 116, 139))

img2 = img2.resize((1400, 560), Image.LANCZOS)
img2.save("assets/architecture-diagram.png")
print("architecture-diagram.png done", img2.size)
