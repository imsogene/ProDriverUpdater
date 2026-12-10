"""Bake the Earth's flat map into pdu_maps.py at a higher size than the other planets.

    py -3.14 tools/bake_earth_map.py

The Earth is the biggest planet on screen (the Clean page), and at 512 x 256 its map was
stretched about 2x near the middle of the disc, so it looked blocky. This makes it EARTH_W x
EARTH_H from webui/maps (NASA Blue Marble, with its clouds laid on exactly as
bake_planet_maps.py / bakeMap in webui/index.html do), with GDI+ (no browser needed), and
stores its size in pdu_maps.MAP_SIZES."""
import base64
import ctypes
import os
import re
import zlib

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MAPS = os.path.join(ROOT, "webui", "maps")
EARTH_W, EARTH_H = 1024, 512


def load_scaled(path, w, h):
    """The picture at path scaled to w x h (high-quality bicubic), as BGRA bytes."""
    gp = ctypes.WinDLL("gdiplus")
    token = ctypes.c_size_t()
    start = (ctypes.c_uint32 * 6)(1, 0, 0, 0, 0, 0)
    assert gp.GdiplusStartup(ctypes.byref(token), start, None) == 0
    img, bmp, g = ctypes.c_void_p(), ctypes.c_void_p(), ctypes.c_void_p()
    assert gp.GdipLoadImageFromFile(ctypes.c_wchar_p(path), ctypes.byref(img)) == 0, path
    sw, sh = ctypes.c_uint(), ctypes.c_uint()
    gp.GdipGetImageWidth(img, ctypes.byref(sw))
    gp.GdipGetImageHeight(img, ctypes.byref(sh))
    buf = (ctypes.c_ubyte * (w * h * 4))()
    assert gp.GdipCreateBitmapFromScan0(w, h, w * 4, 0x0026200A, buf, ctypes.byref(bmp)) == 0
    gp.GdipGetImageGraphicsContext(bmp, ctypes.byref(g))
    gp.GdipSetInterpolationMode(g, 7)
    gp.GdipSetPixelOffsetMode(g, 4)
    attr = ctypes.c_void_p()                       # (tile-flip at the edges: no dark seam where it wraps)
    gp.GdipCreateImageAttributes(ctypes.byref(attr))
    gp.GdipSetImageAttributesWrapMode(attr, 3, 0, 0)
    gp.GdipDrawImageRectRectI(g, img, 0, 0, w, h, 0, 0, sw.value, sh.value, 2, attr, None, None)
    gp.GdipDisposeImageAttributes(attr)
    gp.GdipDeleteGraphics(g)
    gp.GdipDisposeImage(bmp)
    gp.GdipDisposeImage(img)
    return bytes(buf)


def earth_rgb(w, h, gain=1.0):
    land = load_scaled(os.path.join(MAPS, "earth_atmos_2048.jpg"), w, h)
    cloud = load_scaled(os.path.join(MAPS, "earth_clouds_2048.png"), w, h)
    out = bytearray(w * h * 3)
    for i in range(w * h):
        b, g, r = land[i * 4] / 255, land[i * 4 + 1] / 255, land[i * 4 + 2] / 255
        k = (cloud[i * 4 + 3] / 255) * (cloud[i * 4 + 2] / 255) * 0.95     # (as bakeMap: alpha x red)
        r += (0.93 - r) * k
        g += (0.93 - g) * k
        b += (0.94 - b) * k
        out[i * 3] = min(255, round(r * gain * 255))
        out[i * 3 + 1] = min(255, round(g * gain * 255))
        out[i * 3 + 2] = min(255, round(b * gain * 255))
    return bytes(out)


def main():
    rgb = earth_rgb(EARTH_W, EARTH_H)
    packed = base64.b64encode(zlib.compress(rgb, 9)).decode("ascii")
    path = os.path.join(ROOT, "pdu_maps.py")
    with open(path, encoding="utf-8") as fh:
        src = fh.read()
    entry = "    'ocean': (\n" + "".join(f"        {packed[i:i + 100]!r}\n" for i in range(0, len(packed), 100)) + "    ),\n"
    src, n = re.subn(r"    'ocean': \(\n(?:        '[^']*'\n)+    \),\n", lambda _m: entry, src)
    assert n == 1, "no 'ocean' entry in pdu_maps.py"
    sizes = f"MAP_SIZES = {{'ocean': ({EARTH_W}, {EARTH_H})}}   # (maps not at MAP_W x MAP_H: tools/bake_earth_map.py)\n"
    if "MAP_SIZES = " in src:
        src = re.sub(r"MAP_SIZES = .*\n", lambda _m: sizes, src)
    else:
        src = re.sub(r"(MAP_W, MAP_H = .*\n)", lambda m: m.group(1) + sizes, src, count=1)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(src)
    print(f"Earth map {EARTH_W}x{EARTH_H}: {len(packed) // 1024} KB written to pdu_maps.py")


if __name__ == "__main__":
    main()
