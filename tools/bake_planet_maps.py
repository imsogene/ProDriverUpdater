"""Write pdu_maps.py: each planet's flat map, small, for the app's turning planets.

    <python with pywebview> tools/bake_planet_maps.py

Opens webui/index.html in bake mode (a pywebview window), shrinks each map in webui/maps to
MAP_W x MAP_H (the Earth with its clouds laid on) and stores them zlib-packed, as base64."""
import base64
import os
import time
import zlib

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WEB = os.path.join(ROOT, "webui")
MAP_W, MAP_H = 512, 256
# app name: (map, clouds or None, brightness). ocean = Earth, ice = Uranus, rust = Mars, rock = Mercury
MAPS = {"ocean": ("earth_atmos_2048.jpg", "earth_clouds_2048.png", 1.0), "ice": ("uranus_2k.jpg", None, 1.0),
        "moon": ("moon_2k.jpg", None, 1.0), "rust": ("mars_2k.jpg", None, 1.0), "rock": ("mercury_2k.jpg", None, 1.0),
        "sun": ("sun_2k.jpg", None, 1.38), "jupiter": ("jupiter_2k.jpg", None, 1.0)}

import webview  # noqa: E402


def main():
    with open(os.path.join(WEB, "index.html"), encoding="utf-8") as fh:
        page = fh.read().replace("<body>", "<body><script>window.BAKE = true</script>", 1)
    bake_page = os.path.join(WEB, "_bake.html")
    with open(bake_page, "w", encoding="utf-8") as fh:
        fh.write(page)
    win = webview.create_window("bake maps", bake_page, width=300, height=200)
    out = {}

    def work(window):
        try:
            for name, (file, clouds, gain) in MAPS.items():
                window.evaluate_js(f"bakeMap({file!r}, {clouds!r} || null, {MAP_W}, {MAP_H}, {gain})"
                                   .replace("None", "null"))
                t0 = time.time()
                while True:
                    got = window.evaluate_js("window.mapOut")
                    if got:
                        break
                    if time.time() - t0 > 60:
                        got = "ERROR"
                        break
                    time.sleep(0.3)
                if got == "ERROR":
                    print(name, "failed", flush=True)
                    return
                rgb = base64.b64decode(got)
                assert len(rgb) == MAP_W * MAP_H * 3, len(rgb)
                out[name] = base64.b64encode(zlib.compress(rgb, 9)).decode("ascii")
                print(name, len(out[name]) // 1024, "KB", flush=True)
        finally:
            window.destroy()

    try:
        webview.start(work, win, gui="edgechromium", http_server=True)
    finally:
        try:
            os.remove(bake_page)
        except OSError:
            pass
    if len(out) != len(MAPS):
        raise SystemExit("not every map was made")
    lines = ['"""The planets\' flat maps (made by tools/bake_planet_maps.py from webui/maps): the Earth from',
             "NASA Blue Marble (public domain); Mars, the Moon, Mercury, the Sun and Uranus from Solar System",
             'Scope (CC BY 4.0, from NASA data). Each is MAP_W x MAP_H RGB bytes, zlib-packed, as base64."""',
             f"MAP_W, MAP_H = {MAP_W}, {MAP_H}", "PLANET_MAPS = {"]
    for name, b in out.items():
        lines.append(f"    {name!r}: (")
        lines += [f"        {b[i:i + 100]!r}" for i in range(0, len(b), 100)]
        lines.append("    ),")
    lines.append("}")
    with open(os.path.join(ROOT, "pdu_maps.py"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines) + "\n")
    print("pdu_maps.py written", flush=True)


if __name__ == "__main__":
    main()
