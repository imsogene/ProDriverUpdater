"""Paint design three's planets (our own, from noise; nothing copied from any app) and write
them as PNGs to art/planets/, plus pdu_art-style table text to art/planets/table.py.

    py -3.14 tools/make_planets.py [size]

Each picture is a square `size` px wide: the planet's disc has radius 0.42 * size, the rest
is room for its soft atmosphere glow (transparent elsewhere). Light comes from the upper left.
Pure Python (no numpy), so it takes a little while."""
import base64
import math
import os
import struct
import sys
import zlib

SIZE = int(sys.argv[1]) if len(sys.argv) > 1 else 384
DISC = 0.42                                   # disc radius / picture size
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "art", "planets")


# ---- noise ----------------------------------------------------------------------
def _hash(i, j, k, seed):
    h = (i * 374761393 + j * 668265263 + k * 2147483647 + seed * 144269504) & 0xFFFFFFFF
    h = ((h ^ (h >> 13)) * 1274126177) & 0xFFFFFFFF
    return ((h ^ (h >> 16)) & 0xFFFF) / 65535.0


def vnoise(x, y, z, seed=0):
    xi, yi, zi = math.floor(x), math.floor(y), math.floor(z)
    xf, yf, zf = x - xi, y - yi, z - zi
    u, v, w = xf * xf * (3 - 2 * xf), yf * yf * (3 - 2 * yf), zf * zf * (3 - 2 * zf)
    c000 = _hash(xi, yi, zi, seed); c100 = _hash(xi + 1, yi, zi, seed)
    c010 = _hash(xi, yi + 1, zi, seed); c110 = _hash(xi + 1, yi + 1, zi, seed)
    c001 = _hash(xi, yi, zi + 1, seed); c101 = _hash(xi + 1, yi, zi + 1, seed)
    c011 = _hash(xi, yi + 1, zi + 1, seed); c111 = _hash(xi + 1, yi + 1, zi + 1, seed)
    x00 = c000 + (c100 - c000) * u; x10 = c010 + (c110 - c010) * u
    x01 = c001 + (c101 - c001) * u; x11 = c011 + (c111 - c011) * u
    y0 = x00 + (x10 - x00) * v; y1 = x01 + (x11 - x01) * v
    return y0 + (y1 - y0) * w


def fbm(x, y, z, octaves=5, seed=0, lac=2.03, gain=0.5):
    total, amp, norm = 0.0, 1.0, 0.0
    for o in range(octaves):
        total += amp * vnoise(x, y, z, seed + o * 31)
        norm += amp
        amp *= gain
        x, y, z = x * lac, y * lac, z * lac
    return total / norm


def smooth(e0, e1, x):
    t = max(0.0, min(1.0, (x - e0) / (e1 - e0)))
    return t * t * (3 - 2 * t)


def mix(a, b, t):
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t, a[2] + (b[2] - a[2]) * t)


# ---- craters (for the moon and the rocky planet) -----------------------------------------
def craters(n, seed, rmin, rmax):
    out = []
    for k in range(n):
        a = _hash(k, 1, 7, seed) * 2 * math.pi
        zc = _hash(k, 2, 7, seed) * 2 - 1
        s = math.sqrt(1 - zc * zc)
        r = rmin + (rmax - rmin) * _hash(k, 3, 7, seed) ** 2.2
        out.append((s * math.cos(a), s * math.sin(a), zc, r))
    return out


def crater_shade(p, cl):
    """(floor darkening, rim lift) from the craters at surface point p."""
    dark, rim = 0.0, 0.0
    for cx, cy, cz, r in cl:
        d2 = (p[0] - cx) ** 2 + (p[1] - cy) ** 2 + (p[2] - cz) ** 2
        if d2 > (r * 1.35) ** 2:
            continue
        d = math.sqrt(d2) / r
        if d < 1:
            dark = max(dark, 0.30 * (1 - d * d))
        else:
            rim = max(rim, 0.22 * (1 - (d - 1) / 0.35))
    return dark, rim


# ---- the planets: colour at surface point p (unit vector, y up) ----------------------------
def ocean(p):
    x, y, z = p
    h = fbm(x * 1.5 + 3, y * 1.5, z * 1.5, 6, 11)
    deep, shallow = (14, 42, 104), (36, 92, 168)
    if h < 0.52:
        col = mix(deep, shallow, smooth(0.40, 0.52, h))
    else:
        dry = fbm(x * 3 + 9, y * 3, z * 3, 4, 5)
        col = mix((52, 104, 50), (150, 136, 92), smooth(0.50, 0.75, dry + 0.15 * (1 - abs(y))))
        col = mix(col, (96, 88, 70), smooth(0.66, 0.80, h))
    col = mix(col, (232, 238, 245), smooth(0.80, 0.86, abs(y) + 0.08 * fbm(x * 4, y * 4, z * 4, 3, 2)))
    cl = fbm(x * 2.4 + 20, y * 3.2, z * 2.4, 5, 77)
    return mix(col, (246, 248, 252), 0.88 * smooth(0.52, 0.72, cl))


def ice(p):
    x, y, z = p
    band = fbm(x * 1.2, y * 6.0, z * 1.2, 5, 41)
    col = mix((150, 205, 214), (226, 244, 246), smooth(0.30, 0.70, band))
    crack = abs(fbm(x * 3 + 1, y * 3, z * 3, 4, 9) - 0.5)
    col = mix(col, (70, 140, 160), 0.65 * (1 - smooth(0.0, 0.018, crack)))
    return col


def moon(p, _cl=craters(70, 3, 0.04, 0.22)):
    x, y, z = p
    g = 120 + 90 * fbm(x * 2.2, y * 2.2, z * 2.2, 6, 23)
    mare = smooth(0.52, 0.62, fbm(x * 1.1 + 5, y * 1.1, z * 1.1, 4, 8))
    g -= 38 * mare
    dark, rim = crater_shade(p, _cl)
    g = g * (1 - dark) + 255 * rim * 0.5
    return (g, g, g * 1.02)


def rust(p):
    x, y, z = p
    h = fbm(x * 1.6, y * 1.6, z * 1.6, 6, 61)
    col = mix((196, 96, 52), (226, 140, 84), smooth(0.35, 0.65, fbm(x * 4, y * 4, z * 4, 4, 3)))
    col = mix(col, (104, 46, 30), smooth(0.55, 0.66, h))
    col = mix(col, (240, 232, 226), smooth(0.86, 0.91, y + 0.06 * fbm(x * 5, y * 5, z * 5, 3, 4)))
    return col


def rock(p, _cl=craters(90, 9, 0.03, 0.16)):
    x, y, z = p
    g = fbm(x * 2.6, y * 2.6, z * 2.6, 6, 91)
    col = mix((96, 86, 78), (176, 160, 142), g)
    dark, rim = crater_shade(p, _cl)
    return mix(mix(col, (40, 36, 34), dark), (230, 222, 210), rim * 0.6)


def sun(p):
    x, y, z = p
    gran = fbm(x * 9, y * 9, z * 9, 3, 13)
    big = fbm(x * 2, y * 2, z * 2, 4, 17)
    return mix((255, 132, 34), (255, 214, 104), smooth(0.25, 0.75, 0.6 * gran + 0.4 * big))


PLANETS = {   # name: (surface, atmosphere colour, atmosphere strength, glows by itself)
    "ocean": (ocean, (110, 170, 255), 0.55, False),
    "ice": (ice, (150, 235, 240), 0.40, False),
    "moon": (moon, (200, 200, 210), 0.10, False),
    "rust": (rust, (255, 150, 110), 0.30, False),
    "rock": (rock, (210, 190, 170), 0.12, False),
    "sun": (sun, (255, 170, 60), 0.85, True),
}


def render(name, size=SIZE):
    surf, atmos, strength, emissive = PLANETS[name]
    c = (size - 1) / 2
    r = DISC * size
    tilt = math.radians(-18)
    ct, st = math.cos(tilt), math.sin(tilt)
    L = (-0.55, 0.50, 0.67)
    ln = math.sqrt(sum(v * v for v in L))
    L = (L[0] / ln, L[1] / ln, L[2] / ln)
    px = bytearray(size * size * 4)
    for j in range(size):
        for i in range(size):
            dx, dy = (i - c) / r, (c - j) / r
            d = math.sqrt(dx * dx + dy * dy)
            o = (j * size + i) * 4
            if d < 1.0 + 1.5 / r:
                nz = math.sqrt(max(0.0, 1 - dx * dx - dy * dy))
                n = (dx, dy, nz)
                # turn the globe a little so the poles lean
                p = (n[0] * ct - n[1] * st, n[0] * st + n[1] * ct, n[2])
                col = surf(p)
                if emissive:
                    shade = 0.70 + 0.30 * nz ** 0.5
                else:
                    lam = max(0.0, n[0] * L[0] + n[1] * L[1] + n[2] * L[2])
                    shade = 0.06 + 1.02 * lam ** 0.85
                rim = (1 - nz) ** 3 * strength * (0.5 + 0.5 * max(0.0, n[0] * L[0] + n[1] * L[1] + 0.3))
                col = mix((col[0] * shade, col[1] * shade, col[2] * shade), atmos, min(1.0, rim))
                a = max(0.0, min(1.0, (1.0 - d) * r + 0.5))
                halo = halo_alpha(d, dx, dy, L, strength, emissive) if d > 1 - 1.5 / r else 0.0
                if a < 1:                        # the edge: planet over its own glow
                    ha = halo
                    out_a = a + ha * (1 - a)
                    if out_a > 0:
                        col = tuple((col[k] * a + atmos[k] * ha * (1 - a)) / out_a for k in range(3))
                    a = out_a
                px[o:o + 4] = bytes((clamp(col[0]), clamp(col[1]), clamp(col[2]), clamp(a * 255)))
            else:
                ha = halo_alpha(d, dx, dy, L, strength, emissive)
                if ha > 0:
                    px[o:o + 4] = bytes((atmos[0], atmos[1], atmos[2], clamp(ha * 255)))
    return px


def halo_alpha(d, dx, dy, L, strength, emissive):
    reach = 0.18 if emissive else 0.09
    if d < 1 or d > 1 + reach:
        return 0.0
    k = 1 - (d - 1) / reach
    side = 1.0 if emissive else 0.35 + 0.65 * max(0.0, (dx * L[0] + dy * L[1]) / max(d, 1e-6))
    return k * k * strength * 0.55 * side


def clamp(v):
    return max(0, min(255, int(round(v))))


def png(w, h, rgba):
    raw = b"".join(b"\x00" + bytes(rgba[y * w * 4:(y + 1) * w * 4]) for y in range(h))
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def main():
    os.makedirs(OUT, exist_ok=True)
    names = [a for a in sys.argv[2:]] or list(PLANETS)
    table = ["PLANET_ART = {"]
    for name in names:
        data = png(SIZE, SIZE, render(name))
        with open(os.path.join(OUT, f"{name}.png"), "wb") as fh:
            fh.write(data)
        b = base64.b64encode(data).decode()
        table.append(f"    'planet_{name}': {{")
        table.append("        'art': {\"pivot\": (0.5000, 0.5000), \"png\": (")
        table += [f"            '{b[i:i + 100]}'" for i in range(0, len(b), 100)]
        table.append("        )},")
        table.append("    },")
        print(name, len(data) // 1024, "KB", flush=True)
    table.append("}")
    with open(os.path.join(OUT, "table.py"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(table) + "\n")


if __name__ == "__main__":
    main()
