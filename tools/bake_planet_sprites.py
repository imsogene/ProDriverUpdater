"""Render the app's planet pictures from the real maps, with the GPU planet shader in webui/.

    <python with pywebview> tools/bake_planet_sprites.py [--preview OUTDIR]

Opens webui/index.html in bake mode (a hidden pywebview window), draws each planet on a
see-through square (the disc is 0.42 of it, the rest its glow), saves art/planets/<name>.png
and rewrites the PLANET_ART table at the end of pdu_art.py. --preview instead saves each planet
at four turns into OUTDIR, for choosing the side to show."""
import base64
import os
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WEB = os.path.join(ROOT, "webui")
OUT = os.path.join(ROOT, "art", "planets")
SIZE = 384
# app name: (shader kind, turn in radians). ocean = Earth, ice = Uranus, rust = Mars, rock = Mercury
PLANETS = {"ocean": (0, 0.0), "ice": (1, 0.0), "moon": (2, 0.0), "rust": (3, 0.0), "rock": (5, 1.57), "sun": (4, 0.0),
           "jupiter": (6, 0.0)}

import webview  # noqa: E402


def png_table(names):
    lines = ["PLANET_ART = {"]
    for name in names:
        with open(os.path.join(OUT, f"{name}.png"), "rb") as fh:
            b = base64.b64encode(fh.read()).decode()
        lines.append(f"    'planet_{name}': {{")
        lines.append("        'art': {\"pivot\": (0.5000, 0.5000), \"png\": (")
        lines += [f"            '{b[i:i + 100]}'" for i in range(0, len(b), 100)]
        lines.append("        )},")
        lines.append("    },")
    lines.append("}")
    return "\n".join(lines) + "\n"


def write_table():
    path = os.path.join(ROOT, "pdu_art.py")
    with open(path, encoding="utf-8") as fh:
        src = fh.read()
    lines = src[:src.index("PLANET_ART = {")].rstrip("\n").split("\n")
    while lines and (lines[-1].startswith("#") or not lines[-1].strip()):
        lines.pop()                                # the old comment block goes; it is written afresh
    head = "\n".join(lines) + "\n"
    note = ("\n# --------------------------------------------------------------------------\n"
            "# Design three's planets, rendered by tools/bake_planet_sprites.py from real maps: the Earth from\n"
            "# NASA Blue Marble (public domain); Mars, the Moon, Mercury, the Sun, Uranus and Jupiter from Solar System\n"
            "# Scope (CC BY 4.0, from NASA data). The disc is 0.42 of the square; the rest is its glow.\n"
            "# --------------------------------------------------------------------------\n")
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(head + "\n" + note + png_table(PLANETS))


def main():
    preview = sys.argv[sys.argv.index("--preview") + 1] if "--preview" in sys.argv else None
    with open(os.path.join(WEB, "index.html"), encoding="utf-8") as fh:
        page = fh.read().replace("<body>", "<body><script>window.BAKE = true</script>", 1)
    bake_page = os.path.join(WEB, "_bake.html")
    with open(bake_page, "w", encoding="utf-8") as fh:
        fh.write(page)
    win = webview.create_window("bake planets", bake_page, width=SIZE + 40, height=SIZE + 80, hidden=False)

    def work(window):
        try:
            t0 = time.time()
            while not window.evaluate_js("typeof baked !== 'undefined' && baked === true"):
                if time.time() - t0 > 30:
                    print("the maps didn't load", flush=True)
                    return
                time.sleep(0.3)
            os.makedirs(OUT, exist_ok=True)
            for name, (kind, spin) in PLANETS.items():
                spins = (0.0, 1.57, 3.14, 4.71) if preview else (spin,)
                for k, s in enumerate(spins):
                    url = window.evaluate_js(f"bakePlanet({kind}, {s}, {SIZE // 2 if preview else SIZE})")
                    data = base64.b64decode(url.split(",", 1)[1])
                    target = os.path.join(preview, f"{name}_{k}.png") if preview else os.path.join(OUT, f"{name}.png")
                    with open(target, "wb") as fh:
                        fh.write(data)
                    print(name, s, len(data) // 1024, "KB", flush=True)
            if not preview:
                write_table()
                print("pdu_art.py PLANET_ART rewritten", flush=True)
        finally:
            window.destroy()

    try:
        webview.start(work, win, gui="edgechromium", http_server=True)
    finally:
        try:
            os.remove(bake_page)
        except OSError:
            pass


if __name__ == "__main__":
    main()
