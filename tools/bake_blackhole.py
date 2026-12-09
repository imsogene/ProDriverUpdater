"""Bake the Orbit page's black hole (pdu_art.PLANET_ART['planet_blackhole']['art']) from NASA's
picture of a black hole seen almost edge-on, its far side bent up over the top by the hole's pull.

    python tools/bake_blackhole.py [--preview]

Source in webui/maps (NASA Goddard Space Flight Center / Jeremy Schnittman, SVS 13326,
public domain): nasa_black_hole_edge_on.jpg, 1024 x 1024, the hole's middle at (512, 512).
It is recoloured icy blue and white (NASA's is orange). The black sky becomes see-through (alpha is brightness, colour
lifted to match), but the hole's shadow stays solid black so the planets behind are hidden."""
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bake_saturn as B  # noqa: E402

SRC = "nasa_black_hole_edge_on.jpg"
CX, CY = 512, 512            # the hole's middle in the source
SHADOW = 80                  # its dark shadow's radius there (the thin bright ring is at ~68)
HALF_W, HALF_H = 400, 180    # the crop round the middle: everything that glows
LIFT = 1.15                  # the glow is brightened this much (a whiter middle)

# the colours of the glow, dim to bright: deep navy, blue, ice, white
RAMP = ((0.00, (2, 10, 26)), (0.22, (12, 52, 104)), (0.45, (38, 120, 196)), (0.68, (120, 196, 240)),
        (0.86, (214, 240, 255)), (1.00, (255, 255, 255)))


def ramp(v):
    v = max(0.0, min(1.0, v))
    for (a, ca), (b, cb) in zip(RAMP, RAMP[1:]):
        if v <= b:
            f = (v - a) / (b - a)
            return tuple(x + (y - x) * f for x, y in zip(ca, cb))
    return RAMP[-1][1]


def still(src):
    """'art' as RGBA bytes."""
    w, h = 2 * HALF_W, 2 * HALF_H
    out = bytearray(w * h * 4)
    for y in range(h):
        sy = CY - HALF_H + y
        for x in range(w):
            sx = CX - HALF_W + x
            k = (sy * 1024 + sx) * 4
            r, g, b = src[k], src[k + 1], src[k + 2]
            lum = (0.5 * max(r, g, b) + 0.5 * (r + g + b) / 3) / 255 * LIFT
            lum = min(1.0, lum) ** 0.75
            dim = min(1.0, lum * 1.8)                  # dark stays dark
            d = [c * dim for c in ramp(lum)]           # its colour over black
            hole = max(0.0, min(1.0, (SHADOW - math.hypot(sx - CX, sy - CY)) / 6.0))
            a = max(max(d), 255 * hole)
            if a < 0.5:
                continue
            o = (y * w + x) * 4
            out[o:o + 4] = bytes([min(255, int(round(c * 255 / a))) for c in d] + [int(round(a))])
    return w, h, bytes(out)


def main():
    src = B.resized(os.path.join(B.MAPS, SRC), 1024, 1024)
    w, h, rgba = still(src)
    data = B.png(w, h, rgba)
    os.makedirs(B.OUT, exist_ok=True)
    with open(os.path.join(B.OUT, "blackhole.png"), "wb") as fh:
        fh.write(data)
    print(f"{w} x {h}, {len(data) // 1024} KB", flush=True)
    if "--preview" not in sys.argv:
        B.put_art({"art": data}, "blackhole")
        print("pdu_art.py updated", flush=True)


if __name__ == "__main__":
    main()
