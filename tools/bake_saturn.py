"""Bake Saturn for the app: its flat map (pdu_maps.PLANET_MAPS['saturn']), its still picture
and its rings seen from above (pdu_art.PLANET_ART['planet_saturn']: 'art', 'ring_top').

    python tools/bake_saturn.py

Sources (Solar System Scope, CC BY 4.0, from NASA data) in webui/maps:
    saturn_2k.jpg             2048 x 1024 map
    saturn_ring_alpha_2k.png  2048 x 125 ring strip (inner edge on the left)
They are resized by Windows' own System.Drawing (no Pillow needed). The globe is lit with the same
light and tilt as PlanetSpin, so the turning planet lines up with the still one. The rings are
baked seen from straight above; the app squashes them to the globe's tilt as it is turned."""
import base64
import math
import os
import subprocess
import sys
import tempfile
import zlib

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MAPS = os.path.join(ROOT, "webui", "maps")
OUT = os.path.join(ROOT, "art", "planets")
MAP_W, MAP_H = 512, 256                 # (as pdu_maps)
SIZE = 384                              # the still picture; the disc is 0.42 of it
TILT, LIGHT = 0.32, (-0.48, 0.34, 0.81)  # (as PlanetSpin)
RING_IN, RING_OUT = 1.24, 2.27          # ring radii, in planet radii
TOP = 512                               # the top-down ring picture (RINGED in the app follows it)
GLOW = (127, 178, 255)                  # (as the other planets' pictures)
RING_TINT = (1.06, 0.95, 0.78)          # the ring strip is grey: Saturn's rings are sand-coloured

PS = r"""
param([string]$Src, [int]$W, [int]$H, [string]$Out)
Add-Type -AssemblyName System.Drawing
$img = [System.Drawing.Image]::FromFile($Src)
$bmp = New-Object System.Drawing.Bitmap($W, $H, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
$g.CompositingMode = [System.Drawing.Drawing2D.CompositingMode]::SourceCopy
$att = New-Object System.Drawing.Imaging.ImageAttributes
$att.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)
$g.DrawImage($img, (New-Object System.Drawing.Rectangle(0, 0, $W, $H)), 0, 0, $img.Width, $img.Height, [System.Drawing.GraphicsUnit]::Pixel, $att)
$data = $bmp.LockBits((New-Object System.Drawing.Rectangle(0, 0, $W, $H)), [System.Drawing.Imaging.ImageLockMode]::ReadOnly, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$bytes = New-Object byte[] ($W * $H * 4)
[System.Runtime.InteropServices.Marshal]::Copy($data.Scan0, $bytes, 0, $bytes.Length)
$bmp.UnlockBits($data)
[System.IO.File]::WriteAllBytes($Out, $bytes)
"""


def resized(src, w, h):
    """The image at w x h as RGBA bytes (System.Drawing gives BGRA)."""
    tmp = tempfile.mkdtemp()
    ps, out = os.path.join(tmp, "r.ps1"), os.path.join(tmp, "r.bgra")
    with open(ps, "w", encoding="utf-8") as fh:
        fh.write(PS)
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps, "-Src", src,
                    "-W", str(w), "-H", str(h), "-Out", out], check=True, capture_output=True)
    with open(out, "rb") as fh:
        b = bytearray(fh.read())
    b[0::4], b[2::4] = b[2::4], b[0::4]
    return bytes(b)


def png(w, h, rgba):
    def chunk(t, d):
        c = t + d
        return len(d).to_bytes(4, "big") + c + zlib.crc32(c).to_bytes(4, "big")
    raw = b"".join(b"\0" + rgba[y * w * 4:(y + 1) * w * 4] for y in range(h))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", w.to_bytes(4, "big") + h.to_bytes(4, "big") + b"\x08\x06\0\0\0")
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def norm(v):
    n = math.sqrt(sum(c * c for c in v))
    return tuple(c / n for c in v)


def globe(rgb_map, air=(0.95, 0.88, 0.7)):
    """The still picture: the lit globe (PlanetSpin's light) and its soft glow."""
    S, R = SIZE, SIZE * 0.42
    off = (S - 1) / 2
    lx, ly, lz = norm(LIGHT)
    ct, st = math.cos(TILT), math.sin(TILT)
    air_k, gain = 0.25, 1.35
    out = bytearray(S * S * 4)
    sub = (0.25, 0.75)
    for j in range(S):
        for i in range(S):
            acc, cov = [0.0, 0.0, 0.0], 0
            for sy in sub:
                for sx in sub:
                    dx, dy = (i + sx - 0.5 - off) / R, (j + sy - 0.5 - off) / R
                    q = dx * dx + dy * dy
                    if q >= 1:
                        continue
                    nz = math.sqrt(1 - q)
                    py, pz = ct * dy - st * nz, st * dy + ct * nz
                    u = math.atan2(dx, pz) / (2 * math.pi) + 0.5
                    v = math.asin(max(-1.0, min(1.0, py))) / math.pi + 0.5
                    k3 = ((min(MAP_H - 1, int(v * MAP_H)) * MAP_W) + int(u * MAP_W) % MAP_W) * 3
                    lam = max(0.0, dx * lx + dy * ly + nz * lz)
                    m = max(0.0, 1 - nz)
                    rim = m * m * (0.6 + 0.4 * m)
                    k = min(1.0, math.sqrt((0.008 + gain * lam) * (1 - rim * air_k * 0.5)))
                    for c in range(3):
                        base = rgb_map[k3 + c] / 255
                        add = math.sqrt(air[c] * rim * air_k * (0.08 + 0.9 * lam)) * 0.6
                        acc[c] += min(1.0, base * k + add * (1 - k))
                    cov += 1
            p = (j * S + i) * 4
            d = math.hypot(i - off, j - off) / S - 0.42      # glow beyond the disc
            ga = 0.17 * math.exp(-max(0.0, d) / 0.022) if d > -0.01 else 0.0
            if cov:
                a = cov / 4
                col = [acc[c] / cov for c in range(3)]
                ta = a + ga * (1 - a)
                for c in range(3):
                    out[p + c] = min(255, int((col[c] * a + GLOW[c] / 255 * ga * (1 - a)) / ta * 255))
                out[p + 3] = int(ta * 255)
            elif ga > 0.003:
                out[p:p + 4] = bytes((*GLOW, int(ga * 255)))
    return S, S, bytes(out)


def ring_top(strip):
    """The rings seen from straight above (TOP px square, the ring's outer edge 2 px in from the
    sides): squashed by sin(tilt) it is the ring seen at any tilt (see ring_photos in the app)."""
    S = TOP
    R = (S - 4) / (2 * RING_OUT)
    c0 = (S - 1) / 2
    n = len(strip) // 4
    out = bytearray(S * S * 4)
    sub = (1 / 6, 1 / 2, 5 / 6)
    for j in range(S):
        for i in range(S):
            acc = [0.0, 0.0, 0.0, 0.0]
            for sy in sub:
                for sx in sub:
                    r = math.hypot(i + sx - 0.5 - c0, j + sy - 0.5 - c0) / R
                    if not RING_IN <= r <= RING_OUT:
                        continue
                    t = (r - RING_IN) / (RING_OUT - RING_IN) * (n - 1)
                    k0 = int(t)
                    k1, f = min(n - 1, k0 + 1), t - k0
                    px = [strip[k0 * 4 + c] * (1 - f) + strip[k1 * 4 + c] * f for c in range(4)]
                    a = px[3] / 255
                    for c in range(3):
                        acc[c] += min(1.0, px[c] / 255 * RING_TINT[c]) * 0.92 * a
                    acc[3] += a
            if acc[3] > 0:
                p = (j * S + i) * 4
                out[p:p + 4] = bytes((min(255, int(acc[0] / acc[3] * 255)), min(255, int(acc[1] / acc[3] * 255)),
                                      min(255, int(acc[2] / acc[3] * 255)), min(255, int(acc[3] / 9 * 255))))
    return S, S, bytes(out)


def b64_lines(b, indent):
    return [f"{indent}'{b[i:i + 100]}'" for i in range(0, len(b), 100)]


def put_map(rgb, name="saturn"):
    path = os.path.join(ROOT, "pdu_maps.py")
    src = open(path, encoding="utf-8").read()
    b = base64.b64encode(zlib.compress(rgb, 9)).decode("ascii")
    entry = f"    '{name}': (\n" + "\n".join(f"        {b[i:i + 100]!r}" for i in range(0, len(b), 100)) + "\n    ),\n"
    if f"    '{name}': (" in src:
        a = src.index(f"    '{name}': (")
        z = src.index("    ),\n", a) + len("    ),\n")
        src = src[:a] + entry + src[z:]
    else:
        z = src.rstrip().rindex("}")
        src = src[:z] + entry + src[z:]
    open(path, "w", encoding="utf-8", newline="\n").write(src)


def put_art(pngs, name="saturn"):
    path = os.path.join(ROOT, "pdu_art.py")
    src = open(path, encoding="utf-8").read()
    lines = [f"    'planet_{name}': {{"]
    for part, data in pngs.items():
        b = base64.b64encode(data).decode()
        lines.append(f"        '{part}': {{\"pivot\": (0.5000, 0.5000), \"png\": (")
        lines += b64_lines(b, "            ")
        lines.append("        )},")
    lines.append("    },")
    entry = "\n".join(lines) + "\n"
    if f"    'planet_{name}': {{" in src:
        a = src.index(f"    'planet_{name}': {{")
        z = src.index("\n    },\n", a) + len("\n    },\n")
        src = src[:a] + entry + src[z:]
    else:
        z = src.rstrip().rindex("}")
        src = src[:z] + entry + src[z:]
    open(path, "w", encoding="utf-8", newline="\n").write(src)


def main():
    rgba = resized(os.path.join(MAPS, "saturn_2k.jpg"), MAP_W, MAP_H)
    rgb = bytes(b for k in range(0, len(rgba), 4) for b in rgba[k:k + 3])
    strip = resized(os.path.join(MAPS, "saturn_ring_alpha_2k.png"), 1024, 1)
    print("maps resized", flush=True)
    g = globe(rgb)
    print("globe drawn", flush=True)
    top = ring_top(strip)
    print("rings drawn", flush=True)
    os.makedirs(OUT, exist_ok=True)
    pngs = {}
    for part, (w, h, px) in (("art", g), ("ring_top", top)):
        data = png(w, h, px)
        pngs[part] = data
        name = "saturn.png" if part == "art" else f"saturn_{part}.png"
        with open(os.path.join(OUT, name), "wb") as fh:
            fh.write(data)
    if "--preview" not in sys.argv:
        put_map(rgb)
        put_art(pngs)
        print("pdu_maps.py and pdu_art.py updated", flush=True)


if __name__ == "__main__":
    main()
