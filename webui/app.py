"""Design three, GPU test: the interface drawn by Edge WebView2 (part of Windows) through
pywebview, with the app's own Python code (pdu_core) answering behind it.

    <python with pywebview> webui/app.py [--shot out.png]

The page is webui/index.html. The planet is a WebGL shader written for this app."""
import base64
import ctypes
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import webview          # noqa: E402
import pdu_core         # noqa: E402
from pdu_art import FONT_DATA   # noqa: E402


def write_fonts():
    """The fonts the app embeds, written next to the page so it can load them."""
    folder = os.path.join(HERE, "fonts")
    os.makedirs(folder, exist_ok=True)
    for name, data in FONT_DATA.items():
        path = os.path.join(folder, name)
        if not os.path.exists(path):
            with open(path, "wb") as fh:
                fh.write(base64.b64decode(data))


class _MEM(ctypes.Structure):
    _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]


class Api:
    """What the page can ask Python (each call runs off the page's thread)."""

    def status(self):
        m = _MEM()
        m.dwLength = ctypes.sizeof(_MEM)
        ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(m))
        total, used = m.ullTotalPhys / 2 ** 30, (m.ullTotalPhys - m.ullAvailPhys) / 2 ** 30
        ctypes.windll.kernel32.GetTickCount64.restype = ctypes.c_ulonglong
        secs = ctypes.windll.kernel32.GetTickCount64() // 1000
        d, h = divmod(secs // 3600, 24)
        drives = [{"letter": x["letter"], "free": x["free"], "pct": x["pct"]} for x in pdu_core.list_drives()]
        worst = max((x["pct"] for x in drives), default=0)
        health = int(max(40, 100 - max(0, worst - 80) * 1.5 - max(0, m.dwMemoryLoad - 80)))
        return {"mem_used": used, "mem_total": total, "mem_pct": m.dwMemoryLoad,
                "uptime": f"{d}d {h}h" if d else f"{h}h {secs % 3600 // 60}m",
                "drives": drives, "health": health}

    def temp_size(self):
        """Bytes in the temp folders (read only), the way Quick clean measures them."""
        total, t0 = 0, time.perf_counter()
        for root in {os.environ.get("TEMP", ""), os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "Temp")}:
            for base, _dirs, files in os.walk(root):
                for f in files:
                    try:
                        total += os.path.getsize(os.path.join(base, f))
                    except OSError:
                        pass
                if time.perf_counter() - t0 > 8:
                    return total
        return total


def main():
    write_fonts()
    shot = sys.argv[sys.argv.index("--shot") + 1] if "--shot" in sys.argv else None
    win = webview.create_window("PRO Driver Updater · design three (GPU test)", os.path.join(HERE, "index.html"),
                                js_api=Api(), width=1280, height=820, min_size=(900, 600),
                                background_color="#1b2338")

    def auto(window):
        """--shot: click through the tabs, then save a picture of each and close."""
        if not shot:
            return
        time.sleep(3)
        for k in ("clean", "apps", "drivers", "optimize", "status"):
            window.evaluate_js(f'go("{k}")')
            time.sleep(1.6)
            window.evaluate_js("void 0")
            _grab(window, shot.replace(".png", f"_{k}.png"))
        print("fps:", window.evaluate_js('document.getElementById("fps").textContent'), flush=True)
        window.destroy()

    webview.start(auto, win, gui="edgechromium", http_server=True)   # (served, so the GPU may read the maps)


def _grab(window, path):
    """Save what the window shows: a screen grab of its real rectangle (found by its title)."""
    import subprocess
    script = os.path.join(HERE, "grab.ps1")
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script,
                    "-ProcId", str(os.getpid()), "-Out", path], check=False)


if __name__ == "__main__":
    main()
