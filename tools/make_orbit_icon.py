"""Renders Orbit's app icon: a black hole 'O' with a tilted glowing ring over it, on the
app's dark rounded tile. Writes PNGs at the icon sizes plus app_icon.ico."""
import sys
from PIL import Image, ImageDraw, ImageFilter, ImageChops

S = 1024                      # drawn big, then scaled down for smooth edges
TILT = -20                    # ring tilt in degrees


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(len(a)))


def tile():
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    grad = Image.new("RGBA", (S, S))
    gd = ImageDraw.Draw(grad)
    for y in range(S):
        gd.line([(0, y), (S, y)], fill=lerp((28, 31, 46, 255), (10, 11, 18, 255), y / S))
    mask = Image.new("L", (S, S), 0)
    pad = int(S * 0.055)
    ImageDraw.Draw(mask).rounded_rectangle([pad, pad, S - pad, S - pad], radius=int(S * 0.2), fill=255)
    img.paste(grad, (0, 0), mask)
    edge = Image.new("RGBA", (S, S), (0, 0, 0, 0))     # faint rim light
    ImageDraw.Draw(edge).rounded_rectangle([pad, pad, S - pad, S - pad], radius=int(S * 0.2),
                                           outline=(255, 255, 255, 28), width=max(2, S // 170))
    return Image.alpha_composite(img, edge)


def ring_layers(cx, cy, a, b, width):
    """The ring's back half (behind the hole) and front half, already tilted."""
    band = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(band)
    steps = 26                                         # warm gradient across the band
    for i in range(steps):
        t = i / (steps - 1)
        col = lerp((255, 120, 40), (255, 236, 190), 1 - abs(t - 0.55) * 1.6 if abs(t - 0.55) < 0.62 else 0)
        w = width * (1 - t)
        d.ellipse([cx - a - w / 2, cy - b - w / 2, cx + a + w / 2, cy + b + w / 2],
                  outline=col + (255,), width=max(1, int(width / steps) + 2))
    inner = Image.new("L", (S, S), 0)                  # cut the middle out
    ImageDraw.Draw(inner).ellipse([cx - a + width / 2, cy - b + width / 2, cx + a - width / 2, cy + b - width / 2],
                                  fill=255)
    band.putalpha(ImageChops.subtract(band.getchannel("A"), inner))
    back_mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(back_mask).rectangle([0, 0, S, cy], fill=255)
    back = band.copy()
    back.putalpha(ImageChops.multiply(band.getchannel("A"), back_mask))
    front = band.copy()
    front.putalpha(ImageChops.subtract(band.getchannel("A"), back_mask))
    rot = lambda im: im.rotate(-TILT, resample=Image.BICUBIC, center=(cx, cy))   # noqa: E731
    return rot(back), rot(front)


def glow(layer, radius, strength=1.0):
    g = layer.filter(ImageFilter.GaussianBlur(radius))
    if strength != 1.0:
        g.putalpha(g.getchannel("A").point(lambda v: min(255, int(v * strength))))
    return g


def icon(with_tile=True):
    cx = cy = S / 2
    r = S * 0.2                                        # the hole
    img = tile() if with_tile else Image.new("RGBA", (S, S), (0, 0, 0, 0))
    back, front = ring_layers(cx, cy, S * 0.355, S * 0.105, S * 0.075)
    # soft glow of the whole system
    halo = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(halo).ellipse([cx - r * 1.35, cy - r * 1.35, cx + r * 1.35, cy + r * 1.35], fill=(255, 150, 70, 120))
    img = Image.alpha_composite(img, glow(halo, S * 0.06))
    img = Image.alpha_composite(img, glow(back, S * 0.025, 1.4))
    img = Image.alpha_composite(img, back)
    # the hole: black, edged by a thin bright photon ring
    hole = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    hd = ImageDraw.Draw(hole)
    pw = S * 0.016
    hd.ellipse([cx - r - pw, cy - r - pw, cx + r + pw, cy + r + pw], fill=(255, 214, 150, 255))
    img = Image.alpha_composite(img, glow(hole, S * 0.02, 1.2))
    img = Image.alpha_composite(img, hole)
    ImageDraw.Draw(img).ellipse([cx - r, cy - r, cx + r, cy + r], fill=(0, 0, 0, 255))
    img = Image.alpha_composite(img, glow(front, S * 0.025, 1.4))
    img = Image.alpha_composite(img, front)
    return img


if __name__ == "__main__":
    out = sys.argv[1]
    big = icon(True)
    sizes = [16, 24, 32, 48, 64, 128, 256]
    imgs = {s: big.resize((s, s), Image.LANCZOS) for s in sizes}
    for s, im in imgs.items():
        im.save(f"{out}/icon_{s}.png")
    big.resize((512, 512), Image.LANCZOS).save(f"{out}/icon_preview.png")
    imgs[256].save(f"{out}/app_icon.ico", sizes=[(s, s) for s in sizes],
                   append_images=[imgs[s] for s in sizes[:-1]])
