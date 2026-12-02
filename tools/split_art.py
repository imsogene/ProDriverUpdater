"""Split the app's KIE images into the parts that move on their own.

    py -3.14 tools/split_art.py welcome      (the Welcome cards' icons)
    py -3.14 tools/split_art.py uninstall    (the Uninstaller's picture)
    py -3.14 tools/split_art.py cleanup      (the Cleanup page's category icons)
    py -3.14 tools/split_art.py intro        (the pictures on the scan screens)
    py -3.14 tools/split_art.py orb          (the pictures inside the scan orbs)

Reads art/<set>/*.png (1:1 RGBA images made with KIE's gpt-image-2-6/economy-text-to-image,
transparent background), and for each:
  - drops stray specks (the model leaves a few semi-transparent dots round the edges),
  - crops a square round what is left and scales it to SIZE x SIZE,
  - sorts its pieces into parts (bin + lid, rocket + flame, ring + arrow), each a full
    SIZE x SIZE picture in the same frame, so they line up when drawn at the same place,
  - finds each part's pivot (where it turns or stretches from), as fractions of the frame.
Writes art/<set>/parts/*.png to look at, and art/<set>/<set>_art.py with the
WELCOME_ART / UNINSTALL_ART table to paste into pdu_art.py.
"""
import base64
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
import driver_updater as du  # noqa: E402  (its PNG reader/writer)

SIZE = 256
ART = OUT = ""                # set by main(): art/<set> and its parts folder
STEP = 3                     # first shrink: 1254 -> 418, cheap to search for pieces
MIN_ALPHA = 24               # below this a pixel counts as empty
SPECK = 0.004                # pieces smaller than this share of the biggest are dropped


def load(name):
    with open(os.path.join(ART, name + ".png"), "rb") as f:
        dec = du.png_rgba_decode(f.read())
    if dec is None:
        raise SystemExit(f"{name}.png is not an 8-bit RGBA PNG")
    return dec


def premultiplied(w, h, px):
    """Four float planes (r*a, g*a, b*a, a), alpha cleaned of near-empty pixels."""
    n = w * h
    r, g, b, a = [0.0] * n, [0.0] * n, [0.0] * n, [0.0] * n
    for i in range(n):
        al = px[4 * i + 3]
        if al < MIN_ALPHA:
            continue
        k = al / 255.0
        r[i], g[i], b[i], a[i] = px[4 * i] * k, px[4 * i + 1] * k, px[4 * i + 2] * k, float(al)
    return r, g, b, a


def resample(planes, w, h, x0, y0, sw, sh, nw, nh):
    """Area-average the box (x0, y0, sw, sh) of the planes down to nw x nh (separable)."""
    def weights(src0, slen, n):
        f = slen / n
        out = []
        for o in range(n):
            lo, hi = src0 + o * f, src0 + (o + 1) * f
            ws = []
            s = int(lo)
            while s < hi:
                cover = min(hi, s + 1) - max(lo, s)
                if cover > 1e-9:
                    ws.append((s, cover / f))
                s += 1
            out.append(ws)
        return out
    wx, wy = weights(x0, sw, nw), weights(y0, sh, nh)
    res = []
    for pl in planes:
        rows = []                                  # rows of the source, squeezed across
        cache = {}
        for ws in wy:
            for s, _ in ws:
                if s not in cache and 0 <= s < h:
                    base = s * w
                    cache[s] = [sum(pl[base + xs] * c for xs, c in wsx if 0 <= xs < w) for wsx in wx]
        for ws in wy:
            acc = [0.0] * nw
            for s, c in ws:
                row = cache.get(s)
                if row:
                    for i in range(nw):
                        acc[i] += row[i] * c
            rows.append(acc)
        res.append([v for row in rows for v in row])
    return res


def pieces(a, w, h):
    """Connected pieces of non-empty pixels: list of (pixel indices, (x0, y0, x1, y1))."""
    seen = bytearray(w * h)
    out = []
    for start in range(w * h):
        if seen[start] or a[start] <= 0:
            continue
        stack, idx = [start], []
        seen[start] = 1
        while stack:
            i = stack.pop()
            idx.append(i)
            x, y = i % w, i // w
            for j in ((i - 1) if x > 0 else -1, (i + 1) if x < w - 1 else -1,
                      (i - w) if y > 0 else -1, (i + w) if y < h - 1 else -1):
                if j >= 0 and not seen[j] and a[j] > 0:
                    seen[j] = 1
                    stack.append(j)
        xs, ys = [i % w for i in idx], [i // w for i in idx]
        out.append((idx, (min(xs), min(ys), max(xs) + 1, max(ys) + 1)))
    big = max(len(p[0]) for p in out)
    return [p for p in out if len(p[0]) >= big * SPECK]


def to_png(planes, keep):
    """RGBA PNG of the planes, only the pixels in `keep` (a set of indices)."""
    r, g, b, a = planes
    px = bytearray(SIZE * SIZE * 4)
    for i in keep:
        al = a[i]
        if al <= 0.5:
            continue
        k = 255.0 / al                             # undo the premultiplying
        px[4 * i:4 * i + 4] = bytes((min(255, int(r[i] * k + 0.5)), min(255, int(g[i] * k + 0.5)),
                                     min(255, int(b[i] * k + 0.5)), min(255, int(al + 0.5))))
    return du.png_rgba_encode(SIZE, SIZE, px)


def split(name, classify, pivots, cut=None):
    """cut(x, y, (r, g, b)) -> part: sort pixel by pixel instead of piece by piece (x, y in
    the original image), for parts that touch once shrunk."""
    w, h, px = load(name)
    full = premultiplied(w, h, px)
    sw, sh = w // STEP, h // STEP
    small = resample(full, w, h, 0, 0, sw * STEP, sh * STEP, sw, sh)
    found = pieces(small[3], sw, sh)
    x0 = min(p[1][0] for p in found) * STEP
    y0 = min(p[1][1] for p in found) * STEP
    x1 = max(p[1][2] for p in found) * STEP
    y1 = max(p[1][3] for p in found) * STEP
    side = max(x1 - x0, y1 - y0) + 8 * STEP                         # a little room all round
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    fx, fy = cx - side / 2, cy - side / 2
    # Specks go: blank every full-size pixel not under a kept piece.
    keep_small = set()
    for idx, _ in found:
        keep_small.update(idx)
    for i in range(w * h):
        if ((i // w) // STEP) * sw + (i % w) // STEP not in keep_small:
            for pl in full:
                pl[i] = 0.0
    frame = resample(full, w, h, fx, fy, side, side, SIZE, SIZE)
    a = frame[3]
    parts = {}
    if cut is not None:
        for idx, _ in pieces(a, SIZE, SIZE):
            for i in idx:
                ox = fx + (i % SIZE + 0.5) * side / SIZE
                oy = fy + (i // SIZE + 0.5) * side / SIZE
                k = 255.0 / a[i]                   # back from premultiplied (alpha is 0..255)
                part = cut(ox, oy, (frame[0][i] * k, frame[1][i] * k, frame[2][i] * k))
                parts.setdefault(part, (set(), []))
                parts[part][0].add(i)
        for part, (keep, boxes) in parts.items():
            xs, ys = [i % SIZE for i in keep], [i // SIZE for i in keep]
            boxes.append((min(xs), min(ys), max(xs) + 1, max(ys) + 1))
    for idx, box in (pieces(a, SIZE, SIZE) if cut is None else ()):
        # the piece's box in the original image, for classify()
        ob = (fx + box[0] * side / SIZE, fy + box[1] * side / SIZE,
              fx + box[2] * side / SIZE, fy + box[3] * side / SIZE)
        part = classify(ob, w, h)
        parts.setdefault(part, (set(), []))
        parts[part][0].update(idx)
        parts[part][1].append(box)
    # Soft edge pixels just outside a piece (alpha 0 < a, but not joined) belong to the nearest
    # part; pieces() already includes every non-empty pixel that touches, so nothing is lost.
    entry = {}
    os.makedirs(OUT, exist_ok=True)
    for part, (keep, boxes) in parts.items():
        png = to_png(frame, keep)
        with open(os.path.join(OUT, f"{name}_{part}.png"), "wb") as f:
            f.write(png)
        bx0 = min(b[0] for b in boxes) / SIZE
        by0 = min(b[1] for b in boxes) / SIZE
        bx1 = max(b[2] for b in boxes) / SIZE
        by1 = max(b[3] for b in boxes) / SIZE
        entry[part] = {"png": base64.b64encode(png).decode("ascii"),
                       "pivot": pivots.get(part, lambda *_: (0.5, 0.5))(bx0, by0, bx1, by1)}
        print(f"  {name}/{part}: {len(keep)} px, box ({bx0:.3f}, {by0:.3f})-({bx1:.3f}, {by1:.3f}), "
              f"pivot {entry[part]['pivot']}, {len(png)} bytes")
    return entry


def welcome():
    art = {}
    # Recycle bin: the lid is everything above the gap over the bin's rim (rows 284-288).
    art["trash"] = split(
        "cleanup",
        lambda b, w, h: "bin",
        {"lid": lambda x0, y0, x1, y1: (x0 + 0.02, y1 - 0.01)},          # its hinge: bottom left
        cut=lambda x, y, rgb: "lid" if y < 287 else "bin")
    # Rocket: the flame is the piece below the nozzle.
    art["rocket"] = split(
        "rocket",
        lambda b, w, h: "flame" if b[1] > h * 0.68 else "rocket",
        {"flame": lambda x0, y0, x1, y1: ((x0 + x1) / 2, y0)})           # it grows from its top
    # Updates: the download arrow is the piece in the middle, the rest is the turning ring.
    art["sync"] = split(
        "updates",
        lambda b, w, h: "arrow" if abs((b[0] + b[2]) / 2 - w / 2) < w * 0.12
        and abs((b[1] + b[3]) / 2 - h / 2) < h * 0.15 and (b[2] - b[0]) < w * 0.4 else "ring",
        {"ring": lambda x0, y0, x1, y1: ((x0 + x1) / 2, (y0 + y1) / 2)})  # it turns round its middle
    return art


def uninstall():
    art = {}
    # The tray: its front panel (lighter blue, from the lip down) goes over the papers and
    # its inside behind them, so the papers can sink into it. The papers float clear above.
    art["tray"] = split(
        "tray",
        lambda b, w, h: "papers",
        {},
        cut=lambda x, y, rgb: ("papers" if y < 820 else
                               "front" if y >= 930 and rgb[1] > 110 else "back"))
    # The bin glyph: the lid is above the gap (rows ~370-435).
    art["bin"] = split(
        "bin",
        lambda b, w, h: "bin",
        {"lid": lambda x0, y0, x1, y1: (x0 + 0.03, y1 - 0.01)},          # its hinge: bottom left
        cut=lambda x, y, rgb: "lid" if y < 400 else "bin")
    return art


def crisp(w, h, px, radius=3, passes=2, steep=4.0):
    """White line art made crisp: the outline is smoothed (the model's edges wobble a little)
    and redrawn as a sharp edge about 3 px soft, and every pixel is made pure white, so
    shrinking it later gives clean anti-aliasing instead of a blur."""
    a = [float(px[i * 4 + 3]) for i in range(w * h)]

    def box(vals, n, stride, count, step):
        """Running-mean blur of `count` lines of n values (stride between values)."""
        out = vals[:]
        for line in range(count):
            base = line * step
            acc = 0.0
            win = []
            for k in range(-radius, n + radius):
                kk = min(n - 1, max(0, k))
                win.append(vals[base + kk * stride])
                acc += win[-1]
                if len(win) > 2 * radius + 1:
                    acc -= win.pop(0)
                j = k - radius
                if 0 <= j < n and len(win) == 2 * radius + 1:
                    out[base + j * stride] = acc / (2 * radius + 1)
        return out
    for _ in range(passes):
        a = box(a, w, 1, h, w)                     # across
        a = box(a, h, w, w, 1)                     # down
    out = bytearray(w * h * 4)
    for i in range(w * h):
        v = max(0.0, min(255.0, (a[i] - 128.0) * steep + 128.0))
        if v > 0:
            out[i * 4:i * 4 + 4] = bytes((255, 255, 255, int(v + 0.5)))
    return out


def updaters():
    """The update ring and the four symbols of the Programs, Python, .NET and VC++ logos,
    made crisp (see crisp()) and kept at 512 px, as they are fine line art.
    symbols.png is a 2x2 sheet (one image, so the four match); each quarter is cut out to its
    own file first. Python's lower-right square is tinted Python yellow (the model drew it
    white)."""
    global SIZE
    SIZE = 512
    w, h, px = load("ring")
    with open(os.path.join(ART, "_ring.png"), "wb") as f:
        f.write(du.png_rgba_encode(w, h, crisp(w, h, px)))
    w, h, px = load("symbols")
    px = crisp(w, h, px)
    half = w // 2
    yellow = (0xff, 0xd4, 0x3b)
    for kind, (qx, qy) in {"programs": (0, 0), "python": (1, 0), "dotnet": (0, 1), "vcredist": (1, 1)}.items():
        q = bytearray(half * half * 4)
        for y in range(half):
            src = ((qy * half + y) * w + qx * half) * 4
            q[y * half * 4:(y + 1) * half * 4] = px[src:src + half * 4]
        if kind == "python":
            # The squares cross over and under each other, so each is one piece of its own:
            # tint the lower-right one (its pixels' middle is further down and right).
            # They touch where they cross, so go by shape: each pixel belongs to the square
            # whose outline (the middle of its stroke, measured on the sheet) is nearer.
            def to_outline(X, Y, r):
                x0, y0, x1, y1 = r
                if x0 <= X <= x1 and y0 <= Y <= y1:
                    return min(X - x0, x1 - X, Y - y0, y1 - Y)
                return math.hypot(max(x0 - X, 0, X - x1), max(y0 - Y, 0, Y - y1))
            ul_r, lr_r = (778, 163, 977, 362), (891, 283, 1092, 479)
            for y in range(half):
                for x in range(half):
                    i = (y * half + x) * 4
                    if q[i + 3] and to_outline(x + half, y, lr_r) < to_outline(x + half, y, ul_r):
                        q[i:i + 3] = bytes(yellow)
        with open(os.path.join(ART, f"_{kind}.png"), "wb") as f:
            f.write(du.png_rgba_encode(half, half, q))
    art = {"ring": split("_ring", lambda b, w, h: "ring", {})}
    for kind in ("programs", "python", "dotnet", "vcredist"):
        art[kind] = split("_" + kind, lambda b, w, h: "symbol", {})
    return art


def cleanup():
    """The Cleanup page's category icons. sheet.png is a 3x2 sheet (one image, so the six
    match); each cell is cut out to its own file, then trimmed and scaled like the others.
    (The model paints coloured glows round them, but only in fully see-through pixels.)
    Kept at 160 px: they are shown at about 40-60 px, and full-colour art is heavy."""
    global SIZE
    SIZE = 160
    w, h, px = load("sheet")
    cw, ch = w // 3, h // 2
    names = (("temp", "reports", "dumps"), ("recycle", "cookie", "web"))
    art = {}
    for row in range(2):
        for col in range(3):
            q = bytearray(cw * ch * 4)
            for y in range(ch):
                src = ((row * ch + y) * w + col * cw) * 4
                q[y * cw * 4:(y + 1) * cw * 4] = px[src:src + cw * 4]
            name = names[row][col]
            with open(os.path.join(ART, f"_{name}.png"), "wb") as f:
                f.write(du.png_rgba_encode(cw, ch, q))
            art[name] = split("_" + name, lambda b, w, h: "icon", {})
    return art


def intro():
    """The pictures beside each scan screen's 'what a scan does' notes. sheet_a.png and
    sheet_b.png are 2x2 sheets (four drawings each, so they match); each quarter is cut
    out to its own file, then trimmed and scaled like the others; sheet_c.png is a single
    drawing (the Uninstaller's). Kept at 300 px."""
    global SIZE
    SIZE = 300
    art = {}
    for sheet, names in (("sheet_a", (("drivers", "programs"), ("cleanup", "startup"))),
                         ("sheet_b", (("python", "dotnet"), ("vcredist", None)))):
        w, h, px = load(sheet)
        cw, ch = w // 2, h // 2
        for row in range(2):
            for col in range(2):
                name = names[row][col]
                if not name:
                    continue
                q = bytearray(cw * ch * 4)
                for y in range(ch):
                    src = ((row * ch + y) * w + col * cw) * 4
                    q[y * cw * 4:(y + 1) * cw * 4] = px[src:src + cw * 4]
                with open(os.path.join(ART, f"_{name}.png"), "wb") as f:
                    f.write(du.png_rgba_encode(cw, ch, q))
                art["intro_" + name] = split("_" + name, lambda b, w, h: "art", {})
    w, h, px = load("sheet_c")                     # one drawing on its own (the Uninstaller's)
    with open(os.path.join(ART, "_uninstall.png"), "wb") as f:
        f.write(du.png_rgba_encode(w, h, px))
    art["intro_uninstall"] = split("_uninstall", lambda b, w, h: "art", {})
    return art


def thicken(png, name):
    """The line art's lines made about a pixel bolder (they thin out when shrunk): a 3x3
    max of the alpha, twice, softened so the edges stay smooth. White, like the input."""
    dec = du.png_rgba_decode(png)
    if dec is None:
        raise SystemExit("couldn't read the scaled line art back")
    w, h, px = dec
    a = [px[i] for i in range(3, len(px), 4)]
    for _ in range(2):
        b = a[:]
        for y in range(h):
            for x in range(w):
                m = max(a[yy * w + xx] for yy in range(max(0, y - 1), min(h, y + 2))
                        for xx in range(max(0, x - 1), min(w, x + 2)))
                b[y * w + x] = max(a[y * w + x], int(m * 0.85))
        a = b
    q = bytearray(w * h * 4)
    for i, v in enumerate(a):
        q[4 * i:4 * i + 4] = bytes((255, 255, 255, v))
    out = du.png_rgba_encode(w, h, q)
    with open(os.path.join(OUT, name + "_bold.png"), "wb") as f:
        f.write(out)
    return out


def orb():
    """The pictures inside the scan orbs (so far the Cleanup page's broom mascot), 256 px.
    _cleanup_lines.png is _cleanup.png's dark ink lines only, in white (the app tints it to
    its text colour). It is cut by place into the parts that move when the orb is pointed
    at: the push broom's head (sweeps), the dust and speed lines (drift off), the body
    (rocks on its feet)."""
    global SIZE
    SIZE = 256

    def cut(x, y, _rgb):                 # x, y in the 1254 px original
        if (x > 868 and y > 890 and not (x < 925 and y > 1120)) or (255 < x < 425 and 1040 < y < 1185):
            return "dust"
        if y > 1072 and 440 < x < 915:
            return "brush"
        return "body"

    art = split("_cleanup_lines", None, {"body": lambda x0, y0, x1, y1: ((x0 + x1) / 2, y1),
                                         "brush": lambda x0, y0, x1, y1: ((x0 + x1) / 2, y0)}, cut=cut)
    for part, e in art.items():
        e["png"] = base64.b64encode(thicken(base64.b64decode(e["png"]), "_cleanup_" + part)).decode("ascii")
    return {"orb_cleanup": art}


def main():
    global ART, OUT
    which = sys.argv[1] if len(sys.argv) > 1 else "welcome"
    ART = os.path.join(ROOT, "art", which)
    OUT = os.path.join(ART, "parts")
    art = {"welcome": welcome, "uninstall": uninstall, "updaters": updaters, "cleanup": cleanup, "intro": intro,
           "orb": orb}[which]()
    table = which.upper() + "_ART"
    lines = [f"# Made by tools/split_art.py from art/{which}/*.png (KIE, gpt-image-2-6 economy).",
             table + " = {"]
    for icon, parts in art.items():
        lines.append(f"    {icon!r}: {{")
        for part, e in parts.items():
            px_, py_ = e["pivot"]
            lines.append(f"        {part!r}: {{\"pivot\": ({px_:.4f}, {py_:.4f}), \"png\": (")
            b = e["png"]
            for k in range(0, len(b), 96):
                lines.append(f"            {b[k:k + 96]!r}")
            lines.append("        )},")
        lines.append("    },")
    lines.append("}")
    dest = os.path.join(ART, which + "_art.py")
    with open(dest, "w", encoding="ascii") as f:
        f.write("\n".join(lines) + "\n")
    print("wrote", dest)


if __name__ == "__main__":
    main()
