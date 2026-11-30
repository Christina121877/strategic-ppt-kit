# -*- coding: utf-8 -*-
"""生成一组中性占位图（不包含任何客户照片）

用法：
    python3 make_placeholders.py            # 生成 ../photos/ph01.jpg ... ph12.jpg

设计：
    每张图是「抽象色场」——渐变底 + 柔化光斑 + 极细网格 + 角标编号。
    12 张各不相同，视觉节奏像真实摄影，但不含任何可识别内容，
    因此技能包对外分发不会泄露客户素材。
"""
import os, math
from PIL import Image, ImageDraw, ImageFilter

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "..", "photos")
os.makedirs(OUT, exist_ok=True)

W, H = 1600, 900

# 三套配色循环：深蓝海风 / 暖金 / 灰青
PALETTES = [
    [(0x0B, 0x3A, 0x4A), (0x0B, 0x2B, 0x38), (0x1E, 0x6B, 0x74)],
    [(0x1E, 0x1A, 0x16), (0x33, 0x2A, 0x1E), (0x7A, 0x5A, 0x28)],
    [(0x22, 0x2E, 0x38), (0x14, 0x24, 0x30), (0x3F, 0x6B, 0x72)],
]
ACCENTS = [(0x3F, 0xBF, 0xB0), (0xE8, 0xB9, 0x23), (0x7F, 0xE3, 0xD8)]


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def make(idx, path):
    pal = PALETTES[idx % len(PALETTES)]
    acc = ACCENTS[idx % len(ACCENTS)]
    angle = (idx * 37) % 180
    rad = math.radians(angle)

    # 底：对角线性渐变
    img = Image.new("RGB", (W, H))
    px = img.load()
    dx, dy = math.cos(rad), math.sin(rad)
    denom = abs(W * dx) + abs(H * dy)
    for y in range(H):
        for x in range(0, W, 4):
            t = (x * dx + y * dy) / denom
            t = min(1.0, max(0.0, t if dx >= 0 else 1 - t))
            c = lerp(pal[0], pal[1], t)
            for k in range(4):
                if x + k < W:
                    px[x + k, y] = c
    # 横向二次渐变叠加第三色
    ov = Image.new("RGB", (W, H))
    op = ov.load()
    for y in range(H):
        for x in range(0, W, 4):
            t = (1 - abs(2 * y / H - 1)) ** 2
            c = lerp(pal[2], pal[0], t)
            for k in range(4):
                if x + k < W:
                    op[x + k, y] = c
    img = Image.blend(img, ov, 0.38)

    # 柔化光斑
    glow = Image.new("RGB", (W, H), (0, 0, 0))
    gd = ImageDraw.Draw(glow)
    blobs = 3 + idx % 3
    for b in range(blobs):
        cx = int(W * (0.12 + 0.76 * ((b * 0.37 + idx * 0.19) % 1.0)))
        cy = int(H * (0.15 + 0.70 * ((b * 0.53 + idx * 0.31) % 1.0)))
        r = int(min(W, H) * (0.16 + 0.12 * ((b + idx) % 3) / 2))
        gc = (acc[0] // 3, acc[1] // 3, acc[2] // 3)
        gd.ellipse([cx - r, cy - r, cx + r, cy + r], fill=gc)
    glow = glow.filter(ImageFilter.GaussianBlur(min(W, H) // 6))
    img = Image.blend(img, Image.blend(img, glow, 0.0), 0.0)
    # 叠加光斑（screen 近似）
    from PIL import ImageChops
    img = ImageChops.screen(img, glow)

    # 极细网格
    grid = Image.new("RGB", (W, H), (0, 0, 0))
    gdr = ImageDraw.Draw(grid)
    step = 64
    gc = tuple(int(c * 0.06) for c in acc)
    for x in range(0, W, step):
        gdr.line([(x, 0), (x, H)], fill=gc, width=1)
    for y in range(0, H, step):
        gdr.line([(0, y), (W, y)], fill=gc, width=1)
    img = ImageChops.screen(img, grid)

    # 一道斜向光带
    band = Image.new("RGB", (W, H), (0, 0, 0))
    bd = ImageDraw.Draw(band)
    off = (idx * 90) % (W + 400) - 200
    bd.polygon([(off, H), (off + 260, H), (off + 620, 0), (off + 360, 0)],
               fill=tuple(int(c * 0.16) for c in acc))
    band = band.filter(ImageFilter.GaussianBlur(40))
    img = ImageChops.screen(img, band)

    # 角标编号
    d = ImageDraw.Draw(img)
    label = f"PHOTO {idx + 1:02d}"
    try:
        from PIL import ImageFont
        f = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 26)
    except Exception:
        f = ImageFont.load_default()
    d.text((W - 190, H - 52), label, fill=tuple(int(c * 0.55) for c in acc), font=f)

    img.save(path, "JPEG", quality=88, optimize=True)
    return path


if __name__ == "__main__":
    n = 12
    made = []
    for i in range(n):
        p = os.path.join(OUT, f"ph{i + 1:02d}.jpg")
        make(i, p)
        made.append(os.path.basename(p))
    print(f"生成 {n} 张中性占位图 → {os.path.abspath(OUT)}")
    print(" ".join(made))
