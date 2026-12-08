"""Bake the Orbit page's black hole (pdu_art.PLANET_ART['planet_blackhole']['art']) from NASA's
picture of a black hole seen almost edge-on, its far side bent up over the top by the hole's pull.

    python tools/bake_blackhole.py [--preview]

Source in webui/maps (NASA Goddard Space Flight Center / Jeremy Schnittman, SVS 13326,
public domain): nasa_black_hole_edge_on.jpg, 1024 x 1024, the hole's middle at (512, 512).
The black sky becomes see-through (each pixel's alpha is its brightness, its colour lifted to
match, so over any dark page it looks the same), but the hole's shadow stays solid black so the
planets passing behind it are hidden."""
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bake_saturn as B  # noqa: E402

SRC = "nasa_black_hole_edge_on.jpg"
CX, CY = 512, 512            # the hole's middle in the source
SHADOW = 80                  # its dark shadow's radius there (the thin bright ring is at ~68)
HALF_W, HALF_H = 400, 180    # the crop round the middle: everything that glows


def main():
    src = B.resized(os.path.join(B.MAPS, SRC), 1024, 1024)
    w, h = 2 * HALF_W, 2 * HALF_H
    out = bytearray(w * h * 4)
    for y in range(h):
        sy = CY - HALF_H + y
        for x in range(w):
            sx = CX - HALF_W + x
            o = (y * w + x) * 4
            if not (0 <= sx < 1024 and 0 <= sy < 1024):
                continue
            k = (sy * 1024 + sx) * 4
            r, g, b = src[k], src[k + 1], src[k + 2]
            m = max(r, g, b)
            # solid inside the shadow, fading out over its last 6 px
            d = math.hypot(sx - CX, sy - CY)
            hole = max(0.0, min(1.0, (SHADOW - d) / 6.0))
            a = max(m, int(round(255 * hole)))
            if a == 0:
                continue
            if m:                                   # the colour that, at alpha a over black, gives (r, g, b)
                r, g, b = (min(255, c * 255 // a) for c in (r, g, b))
            out[o:o + 4] = bytes((r, g, b, a))
    data = B.png(w, h, bytes(out))
    os.makedirs(B.OUT, exist_ok=True)
    with open(os.path.join(B.OUT, "blackhole.png"), "wb") as fh:
        fh.write(data)
    print(f"{w} x {h}, {len(data) // 1024} KB", flush=True)
    if "--preview" not in sys.argv:
        B.put_art({"art": data}, "blackhole")
        print("pdu_art.py updated", flush=True)


if __name__ == "__main__":
    main()
