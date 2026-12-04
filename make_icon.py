"""生成客户端图标：python make_icon.py -> assets/icon.png / icon.ico / icon.icns"""
import os

from PIL import Image, ImageChops, ImageDraw, ImageFilter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
SS = 4                      # 超采样倍数
INDIGO_TOP = (52, 86, 196)
INDIGO_BOTTOM = (16, 28, 88)
IVORY = (248, 243, 232, 255)
IVORY_SHADE = (226, 216, 196, 255)
GOLD = (222, 182, 104, 255)
NAVY = (22, 38, 110, 255)


def vgrad(w, h, top, bottom):
    g = Image.new("RGB", (1, 256))
    for y in range(256):
        t = y / 255
        g.putpixel((0, y), tuple(round(a + (b - a) * t) for a, b in zip(top, bottom)))
    return g.resize((w, h), Image.BICUBIC).convert("RGBA")


def render(size, simple):
    S = size * SS
    u = S / 1024                                  # 以 1024 为设计基准
    P = lambda *v: tuple(round(x * u) for x in v)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))

    pad = 56 if not simple else 24
    rad = 228 if not simple else 200
    tile = P(pad, pad, 1024 - pad, 1024 - pad)

    if not simple:
        sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        ImageDraw.Draw(sh).rounded_rectangle(P(pad, pad + 22, 1024 - pad, 1024 - pad + 22), round(rad * u),
                                             fill=(8, 14, 50, 120))
        img.alpha_composite(sh.filter(ImageFilter.GaussianBlur(26 * u)))

    m = Image.new("L", (S, S), 0)
    ImageDraw.Draw(m).rounded_rectangle(tile, round(rad * u), fill=255)
    img.paste(vgrad(S, S, INDIGO_TOP, INDIGO_BOTTOM), (0, 0), m)

    if not simple:
        hl = Image.new("L", (S, S), 0)
        ImageDraw.Draw(hl).ellipse(P(-300, -760, 1324, 420), fill=34)
        hl = ImageChops.multiply(hl.filter(ImageFilter.GaussianBlur(120 * u)), m)
        img.alpha_composite(Image.merge("RGBA", (*[Image.new("L", (S, S), 255)] * 3, hl)))
        ring = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        ImageDraw.Draw(ring).rounded_rectangle(P(pad + 3, pad + 3, 1021 - pad, 1021 - pad), round((rad - 3) * u),
                                               outline=(255, 255, 255, 40), width=round(4 * u))
        img.alpha_composite(ring)

    # ---- 衣形（单独图层，便于整体加投影）----
    g = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(g)
    cx = 512
    sl, sr, st, sb = 168, 856, 318, 470          # 袖展
    bl, br, bt, bb = 330, 694, 400, 806          # 衣身
    flare = 34
    body = [P(bl, bt), P(br, bt), P(br + flare, bb), P(bl - flare, bb)]
    sleeve = [P(sl, st + 24), P(cx - 90, st - 6), P(cx + 90, st - 6), P(sr, st + 24),
              P(sr, sb), P(br, sb - 6), P(bl, sb - 6), P(sl, sb)]
    d.polygon(sleeve, fill=IVORY)
    d.polygon(body, fill=IVORY)
    d.rounded_rectangle(P(bl - flare, bb - 40, br + flare, bb + 6), round(18 * u), fill=IVORY)
    d.rounded_rectangle(P(sl, st + 20, sl + 40, sb), round(16 * u), fill=IVORY)
    d.rounded_rectangle(P(sr - 40, st + 20, sr, sb), round(16 * u), fill=IVORY)

    # 袖口、下摆描金镶边
    cuff = 46 if not simple else 70
    d.rounded_rectangle(P(sl, st + 20, sl + cuff, sb), round(16 * u), fill=GOLD)
    d.rectangle(P(sl + cuff - 16, st + 22, sl + cuff, sb), fill=GOLD)
    d.rounded_rectangle(P(sr - cuff, st + 20, sr, sb), round(16 * u), fill=GOLD)
    d.rectangle(P(sr - cuff, st + 22, sr - cuff + 16, sb), fill=GOLD)
    hem = 40 if not simple else 64
    d.rounded_rectangle(P(bl - flare, bb - hem, br + flare, bb + 6), round(18 * u), fill=GOLD)
    d.rectangle(P(bl - flare + 2, bb - hem, br + flare - 2, bb - hem + 20), fill=GOLD)

    if not simple:
        # 镶边内的细线，增加层次
        lw = round(6 * u)
        d.line([P(sl + cuff + 14, st + 30), P(sl + cuff + 14, sb - 4)], fill=GOLD, width=lw)
        d.line([P(sr - cuff - 14, st + 30), P(sr - cuff - 14, sb - 4)], fill=GOLD, width=lw)
        d.line([P(bl - flare + 26, bb - hem - 16), P(br + flare - 26, bb - hem - 16)], fill=GOLD, width=lw)

    # 立领
    d.rounded_rectangle(P(cx - 64, 236, cx + 64, 322), round(30 * u), fill=IVORY)
    d.rounded_rectangle(P(cx - 64, 300, cx + 64, 322), round(8 * u), fill=NAVY)

    # 大襟：领口中点弯向右腋下
    lw = round((14 if not simple else 26) * u)
    d.arc(P(cx - 4, 120, cx + 364, 474), 92, 178, fill=GOLD, width=lw)
    if not simple:
        for i, y in enumerate((360, 420)):
            x = cx + (56 if i == 0 else 128)
            d.ellipse(P(x - 11, y - 11, x + 11, y + 11), fill=NAVY)

    # 胸前团窠
    if not simple:
        rx, ry, r = cx, 618, 92
        d.ellipse(P(rx - r, ry - r, rx + r, ry + r), outline=NAVY, width=round(12 * u))
        d.ellipse(P(rx - r + 26, ry - r + 26, rx + r - 26, ry + r - 26), fill=(52, 86, 196, 255))
        for k in range(8):
            import math
            a = k * math.pi / 4
            px, py = rx + math.cos(a) * 40, ry + math.sin(a) * 40
            d.ellipse(P(px - 13, py - 13, px + 13, py + 13), fill=IVORY)
        d.ellipse(P(rx - 16, ry - 16, rx + 16, ry + 16), fill=GOLD)

    # 衣身投影
    a = g.split()[3]
    shadow = Image.new("RGBA", (S, S), (6, 12, 48, 0))
    shadow.putalpha(a.point(lambda v: v * 0.45))
    off = round((14 if not simple else 10) * u)
    shadow = shadow.transform(shadow.size, Image.AFFINE, (1, 0, 0, 0, 1, -off))
    img.alpha_composite(shadow.filter(ImageFilter.GaussianBlur((16 if not simple else 6) * u)))
    img.alpha_composite(g)

    return img.resize((size, size), Image.LANCZOS)


def main():
    os.makedirs(OUT, exist_ok=True)
    big = render(1024, simple=False)
    big.save(os.path.join(OUT, "icon.png"))

    sizes = [16, 24, 32, 48, 64, 128, 256]
    frames = [render(s, simple=s <= 48) for s in sizes]
    frames[-1].save(os.path.join(OUT, "icon.ico"), sizes=[(s, s) for s in sizes], append_images=frames[:-1])
    big.save(os.path.join(OUT, "icon.icns"))

    preview = Image.new("RGBA", (16 + 24 + 32 + 48 + 64 + 128 + 8 * 20, 160), (30, 34, 44, 255))
    x = 20
    for s, f in zip(sizes[:-1], frames[:-1]):
        preview.alpha_composite(f, (x, 80 - s // 2))
        x += s + 20
    preview.save(os.path.join(OUT, "icon_preview_small.png"))
    print("已生成", OUT)


if __name__ == "__main__":
    main()
