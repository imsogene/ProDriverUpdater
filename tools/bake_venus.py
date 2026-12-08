"""Bake Venus for the app: its flat map (pdu_maps.PLANET_MAPS['venus']) and its still picture
(pdu_art.PLANET_ART['planet_venus']['art']), with the same light and tilt as the other planets.

    python tools/bake_venus.py

Source (Solar System Scope, CC BY 4.0, from NASA data) in webui/maps:
    venus_atmosphere_2k.jpg   2048 x 1024 map of the cloud tops (how Venus looks from space)
Uses the helpers in bake_saturn.py (System.Drawing resizing, the globe's lighting, the tables)."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bake_saturn as B  # noqa: E402


def main():
    rgba = B.resized(os.path.join(B.MAPS, "venus_atmosphere_2k.jpg"), B.MAP_W, B.MAP_H)
    rgb = bytes(b for k in range(0, len(rgba), 4) for b in rgba[k:k + 3])
    w, h, px = B.globe(rgb, air=(1.0, 0.86, 0.6))
    data = B.png(w, h, px)
    os.makedirs(B.OUT, exist_ok=True)
    with open(os.path.join(B.OUT, "venus.png"), "wb") as fh:
        fh.write(data)
    if "--preview" not in sys.argv:
        B.put_map(rgb, "venus")
        B.put_art({"art": data}, "venus")
        print("pdu_maps.py and pdu_art.py updated", flush=True)


if __name__ == "__main__":
    main()
